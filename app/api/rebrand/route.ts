// app/api/rebrand/route.ts
// Upload a PDF (e.g. a NotebookLM deck). Claude reads every slide, recovers the content
// and narrative, returns our deck PLAN, and the builder rebuilds it on-brand + editable.
import Anthropic from "@anthropic-ai/sdk";
import path from "path";
import { buildPptx } from "../generate/buildPptx";

export const runtime = "nodejs";
export const maxDuration = 120; // reading a multi-page PDF takes longer than a text plan

const client = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY });

const SYSTEM = `You are rebranding an existing presentation into the Siemens Energy template.
You will be given a PDF of a deck. Its slides may be flat images — READ every slide, recover the real
content (titles, points, figures) and the overall narrative arc, then output our deck PLAN as STRICT
JSON ONLY (no markdown, no prose, no code fences).
Schema (use these slide types):
{
  "slides": [
    { "type": "title", "title": "...", "subtitle": "..." },
    { "type": "agenda", "title": "Table of contents", "entries": [ { "chapter": "...", "page": 3, "topics": [ {"label":"...","page":4} ] } ] },
    { "type": "bullets", "title": "assertion headline", "subhead": "optional", "bullets": ["...","..."] },
    { "type": "section", "title": "short divider line", "subhead": "optional" },
    { "type": "stats", "title": "...", "stats": [ {"value":"10x","label":"..."} ] },
    { "type": "twoColumn", "title": "...", "left": {"heading":"...","bullets":["..."]}, "right": {"heading":"...","bullets":["..."]} },
    { "type": "iconGrid", "kicker": "SHORT EYEBROW", "title": "...", "items": [ {"icon":"rocket","title":"...","desc":"..."} ] },
    { "type": "closing", "title": "Our ask", "statement": "one sentence", "bullets": ["...","..."] }
  ]
}
RULES: preserve the source's meaning and slide order; map each source slide to the best-matching type;
keep every content "title" as an assertion sentence; if a slide is a chart/table, capture the numbers in
a "stats" slide (value + label) when you can read them clearly; iconGrid icons must come from: rocket,
layers, line-chart, users, clock, shield, target, zap, lightbulb, check, git-branch, database.
IMPORTANT: if you are not certain of an exact figure, omit it rather than guess. Output ONLY the JSON object.`;

export async function POST(req: Request) {
  try {
    const form = await req.formData();
    const file = form.get("pdf") as File | null;
    if (!file) return new Response("No PDF uploaded.", { status: 400 });
    const pdfBase64 = Buffer.from(await file.arrayBuffer()).toString("base64");

    const resp: any = await client.messages.create({
      model: "claude-sonnet-4-6",
      max_tokens: 8000,
      system: SYSTEM,
      messages: [{
        role: "user",
        content: [
          { type: "document", source: { type: "base64", media_type: "application/pdf", data: pdfBase64 } },
          { type: "text", text: "Rebrand this deck into the Siemens Energy template. Output the JSON plan only." },
        ],
      }],
    });

    const text = (resp.content || []).filter((b: any) => b.type === "text").map((b: any) => b.text).join("");
    const jsonStr = text.replace(/```json/g, "").replace(/```/g, "").trim();
    let plan: any;
    try { plan = JSON.parse(jsonStr); }
    catch { return new Response("The plan wasn't valid JSON. Model said: " + text.slice(0, 400), { status: 502 }); }

    const cwd = process.cwd();
    const buf = await buildPptx(plan, {
      titleBgPath: path.join(cwd, "title_bg.png"),
      dividerBgPath: path.join(cwd, "divider_bg.png"),
      logoWhitePath: path.join(cwd, "logo_white.png"),
      logoColorPath: path.join(cwd, "logo_color.png"),
      iconsDir: path.join(cwd, "icons"),
    });

    return new Response(buf, {
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "Content-Disposition": 'attachment; filename="rebranded.pptx"',
      },
    });
  } catch (err: any) {
    console.error(err);
    return new Response("Rebrand failed: " + (err?.message ?? String(err)), { status: 500 });
  }
}
