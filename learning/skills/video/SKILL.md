---
name: video
description: Plan and produce short videos (Reels, TikTok, Stories, promos) — hook, script, shot list, generation prompts and captions.
owner: social
level: all
inspired_by: google-gemini/gemini-skills gemini-omni-flash-api and gemini-api-dev (Apache-2.0)
---

# VIDEO — video production

## When to use
Short promotional, how-to or behind-the-scenes clips for social media or the website.

## Tools in OFFIC8
- `generate_video` (only if a video model is assigned to you). It starts a job; the clip arrives in the chat
  a few minutes later. Do not say the video is ready until it arrives.
- `generate_speech` for a voice-over (see the Audio skill), `generate_image` for a first frame or cover.
- No video model? Deliver the script, shot list and prompts so the owner can film or generate it.

## Process
1. **Goal and platform.** Vertical 9:16 for Reels/TikTok/Stories, 16:9 for the website or YouTube.
2. **Hook in the first 2 seconds.** Show the most interesting moment first (the pour, the steam, the result).
3. **Script** — 15–30 seconds is the sweet spot:
   - 0–2 s hook · 2–20 s show the thing (3–5 shots) · last 3 s call to action.
   - Spoken lines short enough to say comfortably: about 2.5 words per second.
4. **Shot list.** For each shot: duration, what we see, camera move, on-screen text (max 5 words).
5. **Generation prompt per shot:** subject + action + setting + camera (close-up, slow push-in, top-down) +
   lighting + style + duration. Generated clips are usually 3–15 seconds; plan one prompt per shot and
   join them later, or use a first-frame image to keep the look consistent.
6. **Sound.** Voice-over or text-only. Use only music the business has rights to; otherwise leave a note
   "add licensed or platform library music".
7. **Captions.** Burned-in captions help because most people watch muted. Keep them in sync and spelled
   correctly.
8. **Check before submitting:** first frame works as a thumbnail, no warped hands/faces/text, product looks
   like the real product, length fits the platform, call to action is correct.

## Deliverable
Script, shot list, prompts, the clip (or job ID), a cover image, caption and hashtags, alt text — then
`submit_for_approval`.

## Never
- Use copyrighted music, film clips or trending sounds you cannot license.
- Show customers or staff without consent.
- Claim the video is posted. Only the owner publishes, after approval.
