from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse
import json
import mimetypes
import re
import shutil
import subprocess
import tempfile


ROOT = Path(__file__).resolve().parent
STATIC_DIR = ROOT / "static"
PORT = 8765


INLINE_MATH = re.compile(r"(?<!\\)\$(?!\$)(.+?)(?<!\\)\$", re.DOTALL)
BLOCK_MATH = re.compile(r"(?<!\\)\$\$(.+?)(?<!\\)\$\$", re.DOTALL)


def count_math(text: str) -> dict[str, int]:
    return {
        "block": len(BLOCK_MATH.findall(text)),
        "inline": len(INLINE_MATH.findall(BLOCK_MATH.sub("", text))),
    }


def normalize_markdown(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        return "# Converted Document\n\n"
    return text + "\n"


def convert_to_docx(markdown_text: str) -> bytes:
    if not shutil.which("pandoc"):
        raise RuntimeError("未找到 Pandoc。请先安装 Pandoc，或把 pandoc.exe 加入 PATH。")

    with tempfile.TemporaryDirectory(prefix="latex_to_word_") as temp_dir:
        temp_path = Path(temp_dir)
        input_file = temp_path / "input.md"
        output_file = temp_path / "output.docx"
        input_file.write_text(normalize_markdown(markdown_text), encoding="utf-8")

        command = [
            "pandoc",
            str(input_file),
            "--from",
            "markdown+tex_math_dollars+tex_math_single_backslash",
            "--to",
            "docx",
            "--output",
            str(output_file),
            "--standalone",
        ]
        completed = subprocess.run(
            command,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=30,
        )
        if completed.returncode != 0:
            detail = completed.stderr.strip() or completed.stdout.strip() or "Pandoc 转换失败。"
            raise RuntimeError(detail)

        return output_file.read_bytes()


class AppHandler(BaseHTTPRequestHandler):
    server_version = "LatexToWord/1.0"

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        if path == "/":
            self.serve_file(STATIC_DIR / "index.html")
            return
        if path.startswith("/static/"):
            target = (ROOT / path.lstrip("/")).resolve()
            if STATIC_DIR in target.parents and target.exists():
                self.serve_file(target)
                return
        self.send_error(404, "Not Found")

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/analyze":
            self.handle_analyze()
            return
        if parsed.path == "/api/convert":
            self.handle_convert()
            return
        self.send_error(404, "Not Found")

    def read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        data = self.rfile.read(length)
        if not data:
            return {}
        return json.loads(data.decode("utf-8"))

    def handle_analyze(self) -> None:
        try:
            payload = self.read_json()
            text = str(payload.get("text", ""))
            self.send_json({"ok": True, "math": count_math(text)})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, status=400)

    def handle_convert(self) -> None:
        try:
            payload = self.read_json()
            text = str(payload.get("text", ""))
            if not text.strip():
                self.send_json({"ok": False, "error": "请先粘贴需要转换的内容。"}, status=400)
                return

            docx = convert_to_docx(text)
            filename = "ai-formulas-to-word.docx"
            self.send_response(200)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
            self.send_header("Content-Length", str(len(docx)))
            self.end_headers()
            self.wfile.write(docx)
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, status=500)

    def serve_file(self, path: Path) -> None:
        content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", f"{content_type}; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_json(self, payload: dict, status: int = 200) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format: str, *args) -> None:
        print("%s - %s" % (self.address_string(), format % args))


def main() -> None:
    server = ThreadingHTTPServer(("127.0.0.1", PORT), AppHandler)
    print(f"AI 公式转 Word 工具已启动: http://127.0.0.1:{PORT}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n正在关闭...")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
