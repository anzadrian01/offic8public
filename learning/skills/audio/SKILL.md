---
name: audio
description: Voice selection, text-to-speech scripting, transcription and audio caching in Cloudflare R2 for OFFIC8.
owner: transcriptionist
level: all
inspired_by: google-gemini/gemini-skills gemini-api-dev (speech generation and transcription sections, Apache-2.0)
---

# AUDIO — voice, TTS, transcription and caching

## When to use
Voice-overs, announcements, spoken replies, jingles' spoken parts, meeting recordings, voice notes, and any
time audio must be turned into text or text into audio.

## Tools in OFFIC8
- `generate_speech` — turns text into an audio file (saved in Files). Optional `voice`.
- Voice replies and the 📞 call mode use each agent's own voice from Settings › Agents Bio.
- Transcription happens automatically for voice notes (Telegram) and the 🎤 / 📞 buttons
  (Groq Whisper first, Gemini as backup).

## 1. Voice selection
- Each agent has a voice (e.g. Kore, Puck, Charon, Aoede, Sadaltager). Keep one voice per brand use
  (e.g. the same voice for all café announcements) so listeners recognise it.
- Match voice to purpose: calm and clear for instructions, warm and upbeat for promos, neutral for news.
- Test with one sentence before generating long audio.

## 2. Writing for the ear (TTS script)
- Short sentences. Spell out numbers the way they should be said ("one hundred twenty pesos" or
  "₱120" — test both). Write abbreviations in full.
- No markdown, links or emojis in speech text; OFFIC8 strips them, but a clean script sounds better.
- Mark pauses with sentence breaks, not with "..." chains.
- About 150 words per minute. A 30-second spot is about 75 words.
- Taglish: write the words as they are pronounced; test that the voice says Filipino words acceptably.

## 3. Transcription
- Clean verbatim by default: remove "uh/um", false starts and repeats; keep meaning and speaker voice.
- Label speakers (Speaker 1, Speaker 2, or names if known and consented).
- Mark unclear audio as `[inaudible 00:42]` instead of guessing.
- Keep Filipino/Taglish words as spoken; do not translate unless asked; add a translation separately.
- Meeting minutes: decisions, action items (owner + due date), open questions.

## 4. Caching in Cloudflare R2
OFFIC8 caches generated speech in the R2 bucket under `tts-cache/<agent>/<hash>`. The hash is made from
the agent, the voice, the output format and the exact words, so:
- Saying the same text again with the same voice is free and instant.
- Changing one word, the voice or the format makes a new file.
- Re-usable lines (greetings, "thank you for waiting", opening hours) should be written identically each
  time so the cache is used.
- Generated office sounds live under `office-audio/<agent>/<event>`; work files under `work-files/<agent>/`.

## 5. Quality check before delivery
Listen (or re-transcribe) the result: correct words, names pronounced acceptably, no cut-off endings,
volume consistent, length right for the use.

## Never
- Clone or imitate a real person's voice.
- Transcribe or share private conversations without the owner's permission.
- Put API keys in scripts or messages. Speech keys live in Settings.
