import base64
import json
import os
import subprocess
import sys
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from examples.make_studio_template import make_template


def example_plan(topic, layout="reference", with_art=True):
    return {"slides": [{"layout": layout, "title": f"先验证{topic}方案",
                        "bullets": [f"记录{topic}试点的基线", "约定每周回看数据"],
                        "image_prompt": "illustration of a glass pane" if with_art else ""}]}


class StudioTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.template = self.root / "template.pptx"
        self.output = self.root / "output.pptx"
        self.reference = self.root / "reference.png"
        make_template(self.template)
        Image.new("RGB", (320, 180), "white").save(self.reference)

    def cli(self, *args):
        env = {key: value for key, value in os.environ.items()
               if not key.startswith("PPTX_") and key != "OPENAI_API_KEY"}
        return subprocess.run([sys.executable, "-m", "pptx_lint", *map(str, args)], env=env,
                              capture_output=True, encoding="utf-8", timeout=30)

    def generate(self, *args, template=None):
        return self.cli("build", "--template", template or self.template, "--slides", "1",
                        "--output", self.output, *args)

    def test_offline_preserves_template_and_editability(self):
        plan = self.root / "plan.json"
        plan.write_text(json.dumps(example_plan("校招", "page-1", False)), encoding="utf-8")
        result = self.generate("--plan", plan)
        self.assertEqual(result.returncode, 0, result.stderr)
        source, deck = Presentation(self.template), Presentation(self.output)
        self.assertEqual((deck.slide_width, deck.slide_height), (source.slide_width, source.slide_height))
        self.assertEqual(len(source.slides), 3)
        self.assertEqual(len(deck.slides), 1)
        slide = deck.slides[0]
        self.assertEqual(str(slide.background.fill.fore_color.rgb), "101A30")
        self.assertEqual(slide.shapes[0].name, "pptx-lint:keep accent")
        self.assertEqual(slide.shapes[1].text, "先验证校招方案")
        self.assertEqual(slide.shapes[1].text_frame.paragraphs[0].runs[0].font.name, "Microsoft YaHei")
        self.assertEqual(self.cli("check", self.output).returncode, 0)
        self.assertEqual(self.cli("inspect", self.template).returncode, 0)

    def test_invalid_plan_cannot_replace_output(self):
        plan = self.root / "plan.json"
        bad_plan = example_plan("校招", "page-1", False)
        bad_plan["slides"][0]["title"] = "文字" * 200
        plan.write_text(json.dumps(bad_plan), encoding="utf-8")
        self.output.write_bytes(b"existing")
        result = self.generate("--plan", plan)
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertIn("标题太长", result.stderr)
        self.assertEqual(self.output.read_bytes(), b"existing")

    def test_rejects_overlapping_layout(self):
        plan = self.root / "plan.json"
        bad_plan = example_plan("校招", "page-1", False)
        bad_plan["layouts"] = [{"name": "page-1", "sample": 1, "title": [0.05, 0.1, 0.6, 0.2],
                                "body": [0.05, 0.2, 0.6, 0.3]}]
        plan.write_text(json.dumps(bad_plan), encoding="utf-8")
        result = self.generate("--plan", plan)
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertIn("不能重叠", result.stderr)
        self.assertFalse(self.output.exists())

    def test_custom_command_uses_brief(self):
        adapter = self.root / "adapter.py"
        adapter.write_text(
            "import json, sys\n"
            "user = json.loads(json.load(sys.stdin)['messages'][1]['content'])\n"
            "print(json.dumps({'slides':[{'layout':'page-1','title':user['brief'],'bullets':['Run a pilot']}]}))\n",
            encoding="utf-8",
        )
        for prompt in ("Hiring plan", "Energy review"):
            result = self.generate("--prompt", prompt, "--writer-command", json.dumps([sys.executable, str(adapter)]))
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertEqual(Presentation(self.output).slides[0].shapes[1].text, prompt)

    def test_vision_writer_retry_and_image_end_to_end(self):
        calls = []
        art = BytesIO()
        Image.new("RGB", (200, 400), "blue").save(art, "PNG")
        encoded = base64.b64encode(art.getvalue()).decode("ascii")
        layout = {"name": "reference", "sample": 1, "title": [0.07, 0.1, 0.85, 0.2],
                  "body": [0.07, 0.42, 0.43, 0.44], "image": [0.57, 0.35, 0.36, 0.53],
                  "background": "101A30", "foreground": "FFFFFF"}

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *_):
                pass

            def do_POST(self):
                request = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
                calls.append((self.path, request))
                if self.path.endswith("/images/generations"):
                    response = {"data": [{"b64_json": encoded}]}
                else:
                    messages = request["messages"]
                    if request["model"] == "vision" and len(messages) == 2:
                        answer = json.dumps({"layouts": [{**layout, "foreground": "101A30"}]})
                    elif request["model"] == "vision":
                        answer = json.dumps({"layouts": [layout]})
                    elif len(messages) == 2:
                        answer = '{"slides":[]}'
                    else:
                        brief = json.loads(messages[1]["content"])["brief"]
                        answer = json.dumps(example_plan(brief))
                    response = {"choices": [{"message": {"content": answer}}]}
                body = json.dumps(response).encode()
                self.send_response(200)
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

        with ThreadingHTTPServer(("127.0.0.1", 0), Handler) as server:
            worker = threading.Thread(target=server.serve_forever, daemon=True)
            worker.start()
            try:
                base = f"http://127.0.0.1:{server.server_port}/v1"
                plan = self.root / "saved.json"
                result = self.generate("--prompt", "校招", "--model", "writer", "--vision-model", "vision",
                                       "--image-model", "artist", "--base-url", base, "--save-plan", plan,
                                       template=self.reference)
            finally:
                server.shutdown()
                worker.join()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual([request["model"] for _, request in calls], ["vision", "vision", "writer", "writer", "artist"])
        self.assertTrue(calls[0][1]["messages"][1]["content"][2]["image_url"]["url"].startswith("data:image/png"))
        self.assertIn("4.5:1", calls[1][1]["messages"][-1]["content"])
        self.assertIn("恰好包含 1 页", calls[3][1]["messages"][-1]["content"])
        self.assertIn("#101A30", calls[4][1]["prompt"])
        deck = Presentation(self.output)
        self.assertAlmostEqual(deck.slide_width / deck.slide_height, 16 / 9, places=4)
        art, title, body = deck.slides[0].shapes
        self.assertEqual(art.shape_type, MSO_SHAPE_TYPE.PICTURE)
        self.assertGreater(art.crop_top, 0)
        self.assertEqual(title.text, "先验证校招方案")
        self.assertIn("记录校招试点的基线", body.text)
        replay = self.generate("--plan", plan, "--image", f"1={self.reference}", template=self.reference)
        self.assertEqual(replay.returncode, 0, replay.stderr)


if __name__ == "__main__":
    unittest.main()
