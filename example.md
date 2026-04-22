# Example Deck
## md_to_pptx — Feature Showcase

A minimal example demonstrating every supported element.

---

## Slide 1 — Text and inline formatting

Plain body text sits here with no special markup.

**Bold text** draws attention to key terms.
*Italic text* is used for titles, emphasis, or foreign phrases.

Visit [the python-pptx documentation](https://python-pptx.readthedocs.io) for the underlying library reference.

> **Speaker note:** This slide shows plain paragraphs, bold, italic, and a clickable hyperlink. Open the exported .pptx and click the link to confirm it resolves.

---

## Slide 2 — Bullet and numbered lists

Bullet lists use a hyphen or asterisk:

- First bullet point
- Second bullet point with **bold** emphasis
- Third bullet point with *italic* emphasis
- Fourth bullet with a [linked resource](https://example.com)

Numbered lists use a digit and full stop:

1. Step one — do this first
2. Step two — then this
3. Step three — finally this

> **Speaker note:** Lists auto-scale font size based on total line count. This slide sits in the 18 pt range (≤ 10 non-blank lines).

---

## Slide 3 — Sub-headings

### Primary sub-heading

Text beneath a `###` sub-heading renders bold in the title colour, slightly larger than the body font.

### Secondary sub-heading

Another sub-heading to show the rhythm. Keep sub-headings short — they are labels, not sentences.

> **Speaker note:** Sub-headings use ### only. Do not use ## inside a slide body — that prefix is reserved for the slide title.

---

## Slide 4 — Table

Comparison tables use standard GFM pipe syntax. The separator row is stripped automatically.

| Feature | Supported | Notes |
|---|---|---|
| **Bold** in cells | Yes | Works in any cell |
| *Italic* in cells | Yes | Works in any cell |
| [Links](https://example.com) in cells | Yes | Clickable in exported .pptx |
| Nested lists | No | Renders as plain text |
| Images | No | Not supported |

> **Speaker note:** The first row is always treated as a header row — dark background, white text. Subsequent rows alternate white and light blue.

---

## Slide 5 — Mixed content

A slide can mix paragraphs, lists, and a table on the same slide.

Introductory sentence before the list.

- Bullet one
- Bullet two

### Summary table

| Item | Status |
|---|---|
| Parsing | Complete |
| Rendering | Complete |

> **Speaker note:** When a table follows a text block, a y-cursor tracks vertical position so elements do not overlap. Keep mixed-content slides concise — font size drops to 14 pt above 14 non-blank lines.

---

## Slide 6 — Speaker notes only

This slide has body text but the notes pane carries the detailed content for the presenter.

Key point to communicate to the audience.

> **Speaker note:** This is a longer speaker note demonstrating multi-sentence content.
> It continues on a second line — both lines are joined into one note paragraph in the .pptx notes pane.
> Use this pattern to keep slides visually clean while giving the presenter full context.

---

# End of deck
