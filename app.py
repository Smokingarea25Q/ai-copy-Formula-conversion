from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, urlparse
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
BACKSLASH_INLINE_MATH = re.compile(r"\\\((.+?)\\\)", re.DOTALL)
BACKSLASH_BLOCK_MATH = re.compile(r"\\\[(.+?)\\\]", re.DOTALL)
FENCE_START = re.compile(r"^\s*(```|~~~)")
LIST_ITEM = re.compile(r"^\s*(?:[-+*]\s+|\d+[.)]\s+)")
STRUCTURAL_LINE = re.compile(
    r"^\s*(?:#{1,6}\s+|>\s*|[-*_]{3,}\s*$| {4,}|\|.*\|\s*$|:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)+$)"
)
INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
RESERVED_FILENAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    "COM1",
    "COM2",
    "COM3",
    "COM4",
    "COM5",
    "COM6",
    "COM7",
    "COM8",
    "COM9",
    "LPT1",
    "LPT2",
    "LPT3",
    "LPT4",
    "LPT5",
    "LPT6",
    "LPT7",
    "LPT8",
    "LPT9",
}
DEFAULT_FILENAME = "ai-formulas-to-word.docx"
DISPLAY_MATH_DELIMITERS = {"$$", r"\[", r"\]"}


def count_math(text: str) -> dict[str, int]:
    without_block_math = BACKSLASH_BLOCK_MATH.sub("", BLOCK_MATH.sub("", text))
    return {
        "block": len(BLOCK_MATH.findall(text)) + len(BACKSLASH_BLOCK_MATH.findall(text)),
        "inline": len(INLINE_MATH.findall(without_block_math))
        + len(BACKSLASH_INLINE_MATH.findall(without_block_math)),
    }


def sanitize_docx_filename(filename: str) -> str:
    clean = INVALID_FILENAME_CHARS.sub("_", filename).strip().strip(".")
    clean = re.sub(r"\s+", " ", clean)
    if not clean:
        clean = DEFAULT_FILENAME
    if clean.lower().endswith(".docx"):
        stem = clean[:-5].strip().strip(".")
    else:
        stem = clean
    if not stem:
        stem = DEFAULT_FILENAME[:-5]
    if stem.upper() in RESERVED_FILENAMES:
        stem = f"{stem}_document"
    return f"{stem}.docx"


def content_disposition_for(filename: str) -> str:
    ascii_fallback = filename.encode("ascii", "ignore").decode("ascii") or DEFAULT_FILENAME
    ascii_fallback = INVALID_FILENAME_CHARS.sub("_", ascii_fallback).replace('"', "_")
    encoded = quote(filename)
    return f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded}'


def is_structural_line(line: str) -> bool:
    return bool(LIST_ITEM.match(line) or STRUCTURAL_LINE.match(line))


def collapse_inline_match(match: re.Match) -> str:
    content = re.sub(r"\s*\n\s*", " ", match.group(1)).strip()
    return f"${content}$"


def collapse_inline_math_newlines(text: str) -> str:
    parts: list[str] = []
    last_index = 0

    for match in BLOCK_MATH.finditer(text):
        before = text[last_index : match.start()]
        parts.append(INLINE_MATH.sub(collapse_inline_match, before))
        parts.append(match.group(0))
        last_index = match.end()

    tail = text[last_index:]
    parts.append(INLINE_MATH.sub(collapse_inline_match, tail))
    return "".join(parts)


def preserve_source_paragraphs(text: str) -> str:
    lines = text.split("\n")
    output: list[str] = []
    in_fence = False
    in_display_math = False

    for index, line in enumerate(lines):
        stripped = line.strip()
        starts_fence = bool(FENCE_START.match(line))
        if starts_fence:
            in_fence = not in_fence

        output.append(line)

        if index == len(lines) - 1:
            continue

        next_line = lines[index + 1]
        next_stripped = next_line.strip()

        if stripped == "$$":
            in_display_math = not in_display_math
        elif stripped == r"\[":
            in_display_math = True
        elif stripped == r"\]":
            in_display_math = False

        if (
            in_fence
            or in_display_math
            or not stripped
            or not next_stripped
            or starts_fence
            or FENCE_START.match(next_line)
            or stripped in DISPLAY_MATH_DELIMITERS
            or next_stripped in DISPLAY_MATH_DELIMITERS
            or is_structural_line(line)
            or is_structural_line(next_line)
        ):
            continue

        output.append("")

    return "\n".join(output)


def normalize_markdown(text: str, preserve_breaks: bool = True) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        return "# Converted Document\n\n"
    text = collapse_inline_math_newlines(text)
    if preserve_breaks:
        text = preserve_source_paragraphs(text)
    return text + "\n"


def convert_to_docx(markdown_text: str, preserve_breaks: bool = True) -> bytes:
    if not shutil.which("pandoc"):
        raise RuntimeError("未找到 Pandoc。请先安装 Pandoc，或把 pandoc.exe 加入 PATH。")

    with tempfile.TemporaryDirectory(prefix="latex_to_word_") as temp_dir:
        temp_path = Path(temp_dir)
        input_file = temp_path / "input.md"
        output_file = temp_path / "output.docx"
        input_file.write_text(normalize_markdown(markdown_text, preserve_breaks), encoding="utf-8")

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
            preserve_breaks = bool(payload.get("preserveBreaks", True))
            filename = sanitize_docx_filename(str(payload.get("filename", "")))
            if not text.strip():
                self.send_json({"ok": False, "error": "请先粘贴需要转换的内容。"}, status=400)
                return

            docx = convert_to_docx(text, preserve_breaks)
            self.send_response(200)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
            self.send_header("Content-Disposition", content_disposition_for(filename))
            self.send_header("X-Download-Filename", quote(filename))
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
