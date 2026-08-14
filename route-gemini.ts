// app/api/ai-gemini/route.ts
//
// Optional: swap-in proxy for Google's Gemini API, for use AFTER you deploy
// this app outside of Claude.ai. Verified against Google's current docs
// (generativelanguage.googleapis.com) before writing this.
//
// IMPORTANT — read before wiring this in:
// 1. "No limits" isn't real for any hosted AI. Gemini's free tier (as of
//    mid-2026) is generous but capped per-model, roughly:
//      gemini-2.5-flash-lite  — ~15 requests/min, ~1,000/day
//      gemini-2.5-flash       — ~10 requests/min, ~250/day
//      gemini-2.5-pro         — ~5  requests/min, ~100/day
//    Check https://ai.google.dev/gemini-api/docs/rate-limits for the live
//    numbers — these move often (there was a ~50-80% cut in Dec 2025).
// 2. Free-tier commercial use is NOT permitted in the UK, EEA, or
//    Switzerland under Google's current terms. You're in the UK, so if this
//    ever becomes something other than a personal tool, you'd need a paid
//    Gemini tier, not the free one. Worth re-checking Google's terms
//    yourself before relying on this for anything beyond personal use:
//    https://ai.google.dev/gemini-api/terms
// 3. Free-tier prompts/responses may be used by Google to improve their
//    models. Don't route anything sensitive (e.g. a real CV with personal
//    details) through the free tier without being comfortable with that.
//
// Setup:
//   1. Get a key at https://aistudio.google.com/apikey (no card needed)
//   2. Add GEMINI_API_KEY to your environment
//   3. In your client code, swap calls from
//        fetch("https://api.anthropic.com/v1/messages", ...)
//      to
//        fetch("/api/ai-gemini", ...)
//      passing { prompt: "..." } as the body instead of Anthropic's
//      messages shape — see the request/response shapes below.

import { NextRequest, NextResponse } from "next/server";

const MODEL = "gemini-2.5-flash"; // swap for gemini-2.5-flash-lite for a higher daily cap, or gemini-2.5-pro for quality over volume
const API_BASE = "https://generativelanguage.googleapis.com/v1beta/models";

export async function POST(request: NextRequest) {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    return NextResponse.json({ error: "Missing GEMINI_API_KEY environment variable." }, { status: 500 });
  }

  let body: { prompt?: string; system?: string; model?: string };
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: "Request body must be JSON with a 'prompt' field." }, { status: 400 });
  }

  if (!body.prompt) {
    return NextResponse.json({ error: "Missing 'prompt' field." }, { status: 400 });
  }

  const model = body.model || MODEL;
  const payload: Record<string, unknown> = {
    contents: [{ role: "user", parts: [{ text: body.prompt }] }],
  };
  if (body.system) payload.system_instruction = { parts: [{ text: body.system }] };

  const response = await fetch(`${API_BASE}/${model}:generateContent`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "x-goog-api-key": apiKey },
    body: JSON.stringify(payload),
    cache: "no-store",
  });

  if (!response.ok) {
    const errBody = await response.text().catch(() => "");
    // 429 here means you've hit the free-tier rate limit — surface it plainly
    // rather than retrying silently, so the UI can tell the person what happened.
    return NextResponse.json(
      { error: `Gemini API returned ${response.status}: ${errBody || response.statusText}` },
      { status: response.status === 429 ? 429 : 502 }
    );
  }

  const data = await response.json();
  const text: string = data?.candidates?.[0]?.content?.parts?.map((p: { text?: string }) => p.text || "").join("") ?? "";

  return NextResponse.json({ text, raw: data });
}
