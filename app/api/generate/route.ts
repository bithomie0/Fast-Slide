import Anthropic from "@anthropic-ai/sdk";
import path from "path";
import { buildPptx } from "./buildPptx";

export const runtime = "nodejs";
export const maxDuration = 60;

const client = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY });

// Cheap step: the model only returns a PLAN as JSON. No skills, no code execution, no file churn.
const SYSTEM = `You are an expert executive-presentation planner for Siemens Energy.
Given a topic, return a deck PLAN as STRICT JSON ONLY — no markdown, no prose, no code fences.
Schema:
{
  "slides": [
    { "type": "title", "title": "...", "subtitle": "..." },
    { "type": "agenda", "title": "Table of contents", "entries": [ { "chapter": "...", "page": 3, "topics": [ {"label":"...","page":4} ] } ] },
    { "type": "bullets", "title": "assertion headline (a full-sentence takeaway)", "subhead": "optional Arial-bold sub-heading", "bullets": ["...","..."] },
    { "type": "section", "title": "a SHORT divider line (max ~7 words)", "subhead": "optional one-line subhead" },
    { "type": "stats", "title": "...", "stats": [ {"value":"10x","label":"..."} ] },
    { "type": "twoColumn", "title": "...", "left": {"heading":"...","bullets":["..."]}, "right": {"heading":"...","bullets":["..."]} },
    { "type": "iconGrid", "kicker": "SHORT EYEBROW", "title": "...", "items": [ {"icon":"rocket","title":"...","desc":"..."} ] },
    { "type": "kpiCards", "kicker": "SHORT EYEBROW", "title": "...", "items": [ {"icon":"clock","value":"~50%","label":"..."} ], "recommendation": "..." },
    { "type": "chartCallout", "kicker": "SHORT EYEBROW", "title": "...", "chart": { "categories": ["..."], "series": [ {"name":"...","values":[1,2]} ] }, "callout": { "label":"Net effect", "big1":"~32 days", "mid":"...", "big2":"13 days", "foot":"..." } },
    { "type": "closing", "title": "Our ask", "statement": "the explicit ask in one sentence", "bullets": ["next step","..."] }
  ]
}
RULES: answer-first (put the recommendation early); include an "agenda" right after the title slide when the deck has 3+ sections (list the chapters, optional topics; "page" is optional); every content "title" is an assertion sentence, not a label; section/divider titles stay SHORT; about 8-10 slides; start with a "title" slide and end with a "closing" slide; vary the slide types; keep bullets short. use "kpiCards" for 2-3 headline metrics; use "chartCallout" to compare numeric series across categories (real bar chart) with a summary callout; use "iconGrid" for 3-4 parallel capabilities/use cases (each item needs an "icon" from: rocket, layers, line-chart, users, clock, shield, target, zap, lightbulb, check, git-branch, database). "subhead" and "kicker" are optional. Output ONLY the JSON object.`;

export async function POST(req: Request) {
  try {
    const { topic = "", notes = "", includeAgenda } = await req.json();
    let userText = [topic ? `Topic: ${topic}` : "", notes ? `Notes: ${notes}` : ""].filter(Boolean).join("\n") || "Create an executive presentation.";
    if (includeAgenda === true) userText += "\nInclude an \"agenda\" table-of-contents slide right after the title.";
    else if (includeAgenda === false) userText += "\nDo NOT include any agenda or table-of-contents slide.";

    const resp: any = await client.messages.create({
      model: "claude-sonnet-4-6",
      max_tokens: 4000,
      system: SYSTEM,
      messages: [{ role: "user", content: userText }],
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
      logoWhitePath: path.join(cwd, "logo_white.png"), // white wordmark -> dark slides (title/closing)
      logoColorPath: path.join(cwd, "logo_color.png"), // colour wordmark -> white content slides
      iconsDir: path.join(cwd, "icons"),
    });

    return new Response(buf, {
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "Content-Disposition": 'attachment; filename="presentation.pptx"',
      },
    });
  } catch (err: any) {
    console.error(err);
    return new Response("Generation failed: " + (err?.message ?? String(err)), { status: 500 });
  }
}
