import type { Config, Context } from "@netlify/functions";
import { convert as pandocConvert } from "pandoc-wasm";

const inlineMath = /(?<!\\)\$(?!\$)(.+?)(?<!\\)\$/gs;
const blockMath = /(?<!\\)\$\$(.+?)(?<!\\)\$\$/gs;
const backslashInlineMath = /\\\((.+?)\\\)/gs;
const backslashBlockMath = /\\\[(.+?)\\\]/gs;
const fenceStart = /^\s*(```|~~~)/;
const listItem = /^\s*(?:[-+*]\s+|\d+[.)]\s+)/;
const structuralLine =
  /^\s*(?:#{1,6}\s+|>\s*|[-*_]{3,}\s*$| {4,}|\|.*\|\s*$|:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)+$)/;
const invalidFilenameChars = /[<>:"/\\|?*\x00-\x1f]/g;
const reservedFilenames = new Set([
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
]);
const defaultFilename = "ai-formulas-to-word.docx";
const displayMathDelimiters = new Set(["$$", "\\[", "\\]"]);

function isStructuralLine(line: string): boolean {
  return listItem.test(line) || structuralLine.test(line);
}

function sanitizeDocxFilename(filename: string): string {
  let clean = filename.replace(invalidFilenameChars, "_").trim().replace(/^\.+|\.+$/g, "");
  clean = clean.replace(/\s+/g, " ");
  if (!clean) {
    clean = defaultFilename;
  }

  let stem = clean.toLowerCase().endsWith(".docx")
    ? clean.slice(0, -5).trim().replace(/^\.+|\.+$/g, "")
    : clean;
  if (!stem) {
    stem = defaultFilename.slice(0, -5);
  }
  if (reservedFilenames.has(stem.toUpperCase())) {
    stem = `${stem}_document`;
  }

  return `${stem}.docx`;
}

function contentDispositionFor(filename: string): string {
  const asciiFallback = filename.replace(/[^\x20-\x7e]/g, "").replace(invalidFilenameChars, "_") || defaultFilename;
  return `attachment; filename="${asciiFallback}"; filename*=UTF-8''${encodeURIComponent(filename)}`;
}

function collapseInlineMathNewlines(text: string): string {
  let output = "";
  let lastIndex = 0;

  const displayMatches = [
    ...Array.from(text.matchAll(blockMath)),
    ...Array.from(text.matchAll(backslashBlockMath)),
  ].sort((left, right) => Number(left.index) - Number(right.index));

  for (const match of displayMatches) {
    output += text.slice(lastIndex, match.index).replace(inlineMath, (_full, content) => {
      return `$${String(content).replace(/\s*\n\s*/g, " ").trim()}$`;
    });
    output += match[0];
    lastIndex = match.index + match[0].length;
  }

  output += text.slice(lastIndex).replace(inlineMath, (_full, content) => {
    return `$${String(content).replace(/\s*\n\s*/g, " ").trim()}$`;
  });

  return output;
}

function preserveSourceParagraphs(text: string): string {
  const lines = text.split("\n");
  const output: string[] = [];
  let inFence = false;
  let inDisplayMath = false;

  lines.forEach((line, index) => {
    const stripped = line.trim();
    const startsFence = fenceStart.test(line);
    if (startsFence) {
      inFence = !inFence;
    }

    output.push(line);

    if (index === lines.length - 1) {
      return;
    }

    const nextLine = lines[index + 1];
    const nextStripped = nextLine.trim();

    if (stripped === "$$") {
      inDisplayMath = !inDisplayMath;
    } else if (stripped === "\\[") {
      inDisplayMath = true;
    } else if (stripped === "\\]") {
      inDisplayMath = false;
    }

    if (
      inFence ||
      inDisplayMath ||
      !stripped ||
      !nextStripped ||
      startsFence ||
      fenceStart.test(nextLine) ||
      displayMathDelimiters.has(stripped) ||
      displayMathDelimiters.has(nextStripped) ||
      isStructuralLine(line) ||
      isStructuralLine(nextLine)
    ) {
      return;
    }

    output.push("");
  });

  return output.join("\n");
}

function normalizeMarkdown(text: string, preserveBreaks: boolean): string {
  const normalized = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
  if (!normalized) {
    return "# Converted Document\n\n";
  }

  const collapsed = collapseInlineMathNewlines(normalized);
  return `${preserveBreaks ? preserveSourceParagraphs(collapsed) : collapsed}\n`;
}

async function convertToDocx(markdown: string): Promise<Buffer> {
  const result = await pandocConvert(
    {
      from: "markdown+tex_math_dollars+tex_math_single_backslash",
      to: "docx",
      "output-file": "output.docx",
      standalone: true,
    },
    markdown,
    {},
  );

  const output = result.files["output.docx"];
  if (!(output instanceof Blob)) {
    const detail = result.stderr || "Pandoc did not produce output.docx.";
    throw new Error(detail);
  }

  return Buffer.from(await output.arrayBuffer());
}

export default async (req: Request, _context: Context) => {
  if (req.method !== "POST") {
    return Response.json({ ok: false, error: "Method not allowed" }, { status: 405 });
  }

  try {
    const payload = await req.json().catch(() => ({}));
    const text = String(payload.text ?? "");
    const preserveBreaks = Boolean(payload.preserveBreaks ?? true);
    const filename = sanitizeDocxFilename(String(payload.filename ?? ""));

    if (!text.trim()) {
      return Response.json({ ok: false, error: "请先粘贴需要转换的内容。" }, { status: 400 });
    }

    const docx = await convertToDocx(normalizeMarkdown(text, preserveBreaks));
    return new Response(docx, {
      headers: {
        "Content-Disposition": contentDispositionFor(filename),
        "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "X-Download-Filename": encodeURIComponent(filename),
      },
    });
  } catch (error) {
    return Response.json(
      { ok: false, error: error instanceof Error ? error.message : "Convert failed" },
      { status: 500 },
    );
  }
};

export const config: Config = {
  path: "/api/convert",
};
