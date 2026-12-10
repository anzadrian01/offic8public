# OFFIC8 Agent Learning Center — skills and lessons

This folder is the GitHub home of what OFFIC8 agents learn. The Worker reads these files at run time
(served as static assets), so a change merged to `main` reaches the agents on the next deploy.
Operational data (progress, exercise results, content waiting for approval) lives in Cloudflare D1. Generated
media and published pages live in Cloudflare R2.

| What | Where |
|---|---|
| Hub Brand Guide (every agent reads it) | [hub-brand-guide.md](hub-brand-guide.md) |
| Skills written for OFFIC8 | [skills/](skills/) |
| Installed skill bundles (digests, with licenses) | [installed/](installed/) |
| Lessons: LOW / MEDIUM / HIGH per agent | [lessons/](lessons/) |
| Agent ↔ skill table, sources, licenses | [ASSIGNMENTS.md](ASSIGNMENTS.md) |
| Not installed and why | [EXCLUDED.md](EXCLUDED.md) |
| Machine-readable manifest | [catalog.json](catalog.json) |

## How agents use it
- Every chat and task includes the Hub Brand Guide, the owner's Brand details (Settings › Learning
  Center), a list of the agent's skills, and the key points of the lessons the agent has passed.
- Agents open a full skill with the `read_skill` tool when they need it.
- Curriculum: for each level the agent studies the lesson, does the exercise (the Inspector grades it
  against the pass criteria), and takes the knowledge check (graded automatically, 75% to pass; the answer
  key never goes to the agent). Passing all three unlocks the next level.
- ▶ Train (per agent) and ▶ Train all run the steps in a row, retry once with the Inspector's notes and stop
  when a level is passed or a step fails twice. At night (12–5 AM PH) the agents also train by themselves:
  "Curriculum steps per night" (default 6) in Learning Center settings.
- Agents remember the Inspector's notes from failed real work and failed exercises (last 3, two weeks) and
  see them in every chat, so the same mistake is less likely twice.

## Publishing workflow (enforced in the Worker)
Agent creates → `submit_for_approval` → Inspector check (automatic) → Secretary prepares the approval
request → owner approves in Settings › Approvals (sign-in required) → owner presses Publish.
Agents have no tool that approves or publishes, and the publish endpoint refuses anything not approved.

## Editing rules
- No API keys, tokens or passwords in any file here. Credentials live in Settings / Worker secrets.
- Lessons keep the format: `## Lesson`, `## Key points`, `## Exercise`, `### Pass criteria`,
  `## Knowledge check` (numbered questions, options `- [ ]`, correct option `- [x]`).
- New upstream skills: check `SKILL.md` and the LICENSE, write a short digest with attribution and the
  pinned commit, add it to `catalog.json`, and record anything rejected in `EXCLUDED.md`.
