---
name: social-posting
description: Platform specifications, captions, hashtags, content calendars, approval requests and the official publishing APIs for OFFIC8 social content.
owner: social
level: all
inspired_by: anthropics/skills internal-comms (Apache-2.0); vercel-labs/agent-skills writing-guidelines (MIT)
---

# SOCIAL POSTING — specs, captions, calendars and publishing

## The rule
**Agent creates → Inspector checks → Secretary prepares approval request → owner approves → publishing
is allowed.** OFFIC8 enforces this in the backend. Agents cannot publish or approve. Use
`submit_for_approval` when a post is ready.

## 1. Platform specifications (check the platform's help pages when in doubt; they change)
| Platform | Feed media | Caption | Hashtags |
|---|---|---|---|
| Facebook Page | 1080×1080 or 1080×1350 image; video 9:16 or 1:1 | First 1–2 lines show before "See more"; keep under ~500 characters for promos | 0–3 |
| Instagram | 1080×1350 (4:5) best; carousel up to 10 (20 in some accounts); Reels 1080×1920 | Up to 2,200 characters; first line is the hook | 3–8 relevant |
| TikTok | 1080×1920 vertical video | Short; hook in the first words | 3–5 |
| Stories (FB/IG) | 1080×1920; keep text away from top/bottom 250 px | — | — |

## 2. Captions
- Line 1 = hook (benefit, question, or surprising fact). Line 2–3 = details. Last line = one call to
  action with the right contact/link.
- Write for the audience's language: English or Taglish as the Brand Guide says.
- Prices, dates and promos only from the owner; otherwise `[confirm]`.
- Emojis: 0–3, purposeful.

## 3. Hashtags
- Mix: 1–2 brand tags (from the Brand Guide), 2–3 local tags (e.g. town/province), 2–3 topic tags.
- No banned, misleading or unrelated trending tags. Check that a tag is not used for something
  embarrassing before using it.

## 4. Content calendar (Secretary owns it)
- Plan by week: date, platform, content pillar, format, owner agent, status
  (idea → drafting → Inspector check → awaiting approval → approved → published).
- Pillars for a small business: product/menu, behind the scenes, customer value (tips), community/events,
  promos. Rotate them; at most 1 in 5 posts should be a hard sell.
- Use the `scheduled_for` field in `submit_for_approval` to record the intended date. It is a plan only:
  nothing is posted automatically.

## 5. Approval requests (Secretary)
A good approval request fits on one phone screen:
1. What: platform, format, the caption's first line, media count.
2. When: intended date/time.
3. Why: goal and pillar.
4. Inspector result and any risk to know (claims, prices to confirm, consent).
5. Recommendation: approve / approve with edits / reject — and why.

## 6. Official publishing APIs (owner-controlled)
- **Facebook Pages**: connected. Text, link shares, up to 10 photos, or one video. Cross-posts to several
  Pages and schedules posts when the owner approves. See the Facebook Page management skill. The access
  tokens live in Cloudflare (`FACEBOOK_PAGE_TOKEN`, optional `FACEBOOK_USER_TOKEN` for every Page the
  owner manages) and never go in a post, a skill file or a lesson.
- **Instagram** (Content Publishing API) and **TikTok** (Content Posting API) need app review and a
  business account; until they are connected, the owner posts manually and marks the item as posted.
- **Websites** — published to OFFIC8's `/sites/<slug>/` after approval.

## Never
- Post, schedule or say "posted" — only the owner publishes after approving.
- Buy followers, use engagement bait ("comment YES to win" without a real promo), or fake reviews.
- Use other people's photos, music or logos without rights.
