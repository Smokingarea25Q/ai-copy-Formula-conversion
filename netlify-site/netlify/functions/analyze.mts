import type { Config, Context } from "@netlify/functions";

const inlineMath = /(?<!\\)\$(?!\$)(.+?)(?<!\\)\$/gs;
const blockMath = /(?<!\\)\$\$(.+?)(?<!\\)\$\$/gs;
const backslashInlineMath = /\\\((.+?)\\\)/gs;
const backslashBlockMath = /\\\[(.+?)\\\]/gs;

function countMatches(text: string, pattern: RegExp): number {
  return Array.from(text.matchAll(pattern)).length;
}

export default async (req: Request, _context: Context) => {
  if (req.method !== "POST") {
    return Response.json({ ok: false, error: "Method not allowed" }, { status: 405 });
  }

  try {
    const payload = await req.json().catch(() => ({}));
    const text = String(payload.text ?? "");
    const withoutBlocks = text.replace(blockMath, "").replace(backslashBlockMath, "");

    return Response.json({
      ok: true,
      math: {
        block: countMatches(text, blockMath) + countMatches(text, backslashBlockMath),
        inline: countMatches(withoutBlocks, inlineMath) + countMatches(withoutBlocks, backslashInlineMath),
      },
    });
  } catch (error) {
    return Response.json(
      { ok: false, error: error instanceof Error ? error.message : "Analyze failed" },
      { status: 400 },
    );
  }
};

export const config: Config = {
  path: "/api/analyze",
};
