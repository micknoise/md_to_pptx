# md_to_pptx

Convert lecture slides written in a lightweight Markdown format into a clean PowerPoint (`.pptx`) file.

## Requirements

```
pip install python-pptx
```

Python 3.10+.

## Usage

```bash
python md_to_pptx.py input.md              # saves input.pptx alongside the source
python md_to_pptx.py input.md output.pptx  # explicit output path
```

---

## Markdown Format

The input file is a single UTF-8 Markdown document.  
Each slide is separated by a `---` line (with a blank line above and below).

### Preamble (title slide)

The block before the first `---` becomes slide 1. The converter uses the first `#` or `##` heading as the slide title; everything else becomes the body.

```markdown
# Course Name
## Lecture N — Subtitle

Presenter Name — Institution

*Optional italicised descriptor.*
```

### Regular slides

Every subsequent section must open with a heading in this form:

```markdown
## Slide N — Slide title text
```

- `N` is any integer (slides are ordered by document position, not by number).
- The separator between N and the title may be an em dash `—`, en dash `–`, or plain hyphen `-`.
- The title may contain inline markdown.

### Body elements

| Element | Syntax | Notes |
|---|---|---|
| Bullet list | `- item` or `* item` | Hanging-indent bullet |
| Numbered list | `1. item`, `2. item` … | Number is preserved |
| Sub-heading | `### Sub-heading text` | Bold, slightly larger than body font |
| Table | GFM pipe table | First row = dark header; rows alternate white/light blue |
| Plain paragraph | Any other line | Rendered as plain body text |
| Blank line | Empty line | Inserts a small vertical spacer |

### Inline markdown (supported everywhere)

| Syntax | Output |
|---|---|
| `**bold text**` | Bold run |
| `*italic text*` | Italic run |
| `[display](url)` | Display text only — URL is discarded |

Nested formatting (e.g. `***bold-italic***`) and raw HTML are **not** supported.

### Speaker notes

A blockquote at the **end** of a slide section whose first content is `**Speaker note:**` is written to the PowerPoint notes pane — it does not appear on the slide itself.

```markdown
> **Speaker note:** Text for the presenter here.
> Additional sentences can continue on further > lines.
```

Only one speaker note block per slide is supported.

---

## Auto font sizing

Body font size is chosen automatically based on non-blank line count:

| Lines | Font size |
|---|---|
| ≤ 6 | 20 pt |
| ≤ 10 | 18 pt |
| ≤ 14 | 16 pt |
| > 14 | 14 pt |

Keep slides to **≤ 14 lines** for comfortable reading.

---

## Not supported

- Images (`![]()`)
- Nested bullet lists (sub-bullets render flat)
- Code fences (` ``` ` blocks appear as plain text)
- More than one table per slide
- Blockquotes used for anything other than speaker notes

---

## Complete single-slide example

```markdown
## Slide 5 — Three core ideas

A brief introductory sentence.

- **First idea** — short description
- *Second idea* — short description
- Third idea — short description

### Supporting sub-section

1. Step A
2. Step B

| Concept | Source | Key claim |
|---|---|---|
| Iterative cycle | Smith & Dean | Practice and research interleave |
| Evidence types  | Candy        | Artefact, docs, commentary |

> **Speaker note:** Explain the three ideas briefly. Ask students
> which one resonates most with their current project.
```

---

## Full file skeleton

```markdown
# Course Name
## Lecture N — Lecture subtitle

Presenter Name — Institution

---

## Slide 1 — First slide title

Body content here.

> **Speaker note:** Notes here.

---

## Slide 2 — Second slide title

More body content.

---

# End of deck
```

> A final section with no `## Slide N` heading and no body content (e.g. `# End of deck`) is silently dropped.
