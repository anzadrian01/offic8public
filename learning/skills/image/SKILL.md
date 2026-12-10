---
name: image
description: Plan, prompt, check and deliver images (post graphics, product photos, banners, thumbnails) with the generate_image tool.
owner: social
level: all
inspired_by: anthropics/skills canvas-design and theme-factory (Apache-2.0); google-gemini/gemini-skills gemini-api-dev (Apache-2.0)
---

# IMAGE — creation and design

## When to use
Any time a post, page, menu, banner, thumbnail or announcement needs a picture.

## Tools in OFFIC8
- `generate_image` (only if an image model is assigned to you in API Management). The file is saved in your
  Files tab and attached to the chat.
- No image model? Write the full image brief and hand it off with `send_task_to_agent` to Social Media.

## Process
1. **Brief first.** Write down: purpose, platform and size, the one message, the audience, and the
   brand colours from the Brand Guide.
2. **Pick a visual direction** in 2–3 sentences: mood, composition, lighting, colour, what is the hero.
   Choose one bold idea and keep everything else quiet.
3. **Write the prompt** in this order: subject → setting → composition/camera → lighting → colour palette →
   style → what to avoid. Be concrete ("overhead shot of one cup of kapeng barako on a dark wooden table,
   soft window light from the left") instead of adjectives ("beautiful, amazing").
4. **Text in images:** generators often misspell. Keep words out of the prompt and add text later in a
   caption, or keep it to 1–3 large words and check spelling letter by letter.
5. **Generate, then look critically.** Check hands, faces, logos, food realism, extra objects, text errors,
   and whether it matches what the business really sells. Regenerate with a corrected prompt if needed
   (at most 3 tries; then report what is wrong).
6. **Deliver** with: the image, a one-line alt text, the prompt you used, and the intended platform size.

## Sizes (pixels)
| Use | Size | Ratio |
|---|---|---|
| Facebook / Instagram feed square | 1080×1080 | 1:1 |
| Instagram portrait feed | 1080×1350 | 4:5 |
| Stories, Reels, TikTok cover | 1080×1920 | 9:16 |
| Facebook link / event cover | 1200×630 / 1920×1005 | ~1.91:1 |
| Website hero | 1920×1080 | 16:9 |

## Themes
For a series (a week of posts, a menu, a deck), choose one theme and reuse it: 4–6 colours with hex codes,
one heading font and one body font. Write the theme down in the deliverable so others can match it.

## Never
- Copy another brand's logo, character or a real person's likeness.
- Generate misleading product photos (portion size, ingredients, results).
- Publish. Submit finished public images with `submit_for_approval`.
