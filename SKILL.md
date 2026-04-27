---
name: lyfx-corporate-design
description: lyfX.ai corporate design guidelines for consistent brand identity. Use when creating documents, websites, presentations, UI designs, or any visual material for lyfX.ai. Covers logo usage, color palette, typography, text hierarchy, button styling, and a branded PPTX template (with 10 slide layouts and 11 example slides) for PowerPoint presentations.
---

# lyfX.ai Corporate Design

Apply these guidelines when creating any visual material for lyfX.ai.

## Logo

Two variants available in `assets/`:

- **logo-dark.png** - Dark logo for light backgrounds
- **logo-white.png** - White logo for dark backgrounds
- **favicon.png** - Favicon/app icon

The logo consists of a molecular node icon + "lyfX.ai" wordmark (the "X" has a gradient).

## Color Palette

### Primary Color - Violet

| Variant | HEX       | RGB          |
| ------- | --------- | ------------ |
| Light   | `#9133eb` | 145, 51, 235 |
| Dark    | `#611c94` | 97, 28, 148  |

### Secondary Color - Soft Mint

| Variant | HEX       | RGB           |
| ------- | --------- | ------------- |
| Light   | `#9ef2cc` | 158, 242, 204 |
| Dark    | `#4ac2ab` | 74, 194, 171  |

### Accent Colors

| Color           | HEX (dark/light)      | RGB (dark)   |
| --------------- | --------------------- | ------------ |
| Light Coral     | `#e54059` / `#f0807a` | 229, 64, 89  |
| Apricot         | `#ed783d` / `#f5a670` | 237, 120, 61 |
| Cornflower Blue | `#5245e5` / `#6e8aeb` | 82, 69, 229  |

### Base Colors

| Color            | HEX       | RGB           | Use                       |
| ---------------- | --------- | ------------- | ------------------------- |
| Dark Purple Grey | `#453d45` | 69, 61, 69    | Text on light backgrounds |
| Light Grey       | `#f0f0f0` | 240, 240, 240 | Light backgrounds         |
| White            | `#ffffff` | 255, 255, 255 | Backgrounds, text on dark |

## Typography

**Google Fonts required:**

- **Maven Pro** (Semibold) - Headlines & buttons
- **Inter** (Medium, Extrabold, Medium Italic) - Body text

### Text Hierarchy

**Light backgrounds:**
| Element | Font | Size | Color |
|---------|------|------|-------|
| H1 | Maven Pro Semibold | 36pt | Violet `#9133eb` |
| H2 | Maven Pro Semibold | 24pt | Violet `#9133eb` |
| H3 | Maven Pro Semibold | 18pt | Dark Purple Grey `#453d45` |
| Body | Inter Medium | 10pt | Dark Purple Grey `#453d45` |
| Emphasis | Inter Extrabold | 10pt | Dark Purple Grey `#453d45` |
| Note/small | Inter Medium | 8pt | Dark Purple Grey `#453d45` |

**Dark backgrounds:**
| Element | Font | Size | Color |
|---------|------|------|-------|
| H1 | Maven Pro Semibold | 36pt | Soft Mint `#9ef2cc` |
| H2 | Maven Pro Semibold | 24pt | Soft Mint `#9ef2cc` |
| H3 | Maven Pro Semibold | 18pt | White `#ffffff` |
| Body | Inter Medium | 10pt | White `#ffffff` |
| Emphasis | Inter Extrabold | 10pt | White `#ffffff` |
| Note/small | Inter Medium | 8pt | White `#ffffff` |

Sizes are relative - maintain proportions across applications.

## Buttons

| Background                | Button Color        | Text Color                 |
| ------------------------- | ------------------- | -------------------------- |
| Light (white, light grey) | Violet `#9133eb`    | White                      |
| Dark (violet, dark grey)  | Soft Mint `#4ac2ab` | Dark Purple Grey `#453d45` |

Use rounded corners for buttons.

## PowerPoint Template

A branded PPTX template is available at `assets/lyfx Q1 2026 TEMPLATE.pptx`. Use it as the base when creating presentations for lyfX.ai — load it via `python-pptx`'s `Presentation()` constructor so all slide masters, fonts, and colors carry over. The template is widescreen (10" x 5.625").

### Available Layouts

| Index | Name | Background | Placeholders (idx → type) |
|-------|------|------------|---------------------------|
| 0 | TITLE | Dark (branded circuit board) | 0 → center title, 1 → subtitle, 12 → slide number |
| 1 | SECTION_HEADER | Light | 0 → title, 12 → slide number |
| 2 | TITLE_AND_TWO_COLUMNS | Light | 0 → title, 1 → body (left), 2 → body (right), 12 → slide number |
| 3 | TITLE_ONLY | Light | 0 → title, 12 → slide number |
| 4 | MAIN_POINT | Dark (violet) | 0 → title (centered), 12 → slide number |
| 5 | SECTION_TITLE_AND_DESCRIPTION | Dark (violet) | 0 → title, 1 → subtitle, 2 → body, 12 → slide number |
| 6 | BLANK | Light | 12 → slide number |
| 7 | BLANK_1 | Dark (branded) | 12 → slide number |
| 8 | TITLE_ONLY_1 | Dark (violet) | 0 → title, 12 → slide number |
| 9 | TITLE_AND_BODY | Light | 0 → title, 1 → body, 12 → slide number |

**Choosing light vs dark layouts:**
- Use TITLE_ONLY (3) for most content slides on light backgrounds (cards, tables, stat grids).
- Use TITLE_ONLY_1 (8) for highlight/emphasis slides on dark backgrounds (key signals, synthesis, numbered takeaways).
- **Avoid MAIN_POINT (4)** for slides with custom content — its title placeholder is centered in the slide body and will overlap with added shapes. Use TITLE_ONLY_1 (8) instead and add a title text box manually.

### Example Slides in Template

The template includes 11 example slides demonstrating common patterns:

| Slide | Layout Used | Pattern |
|-------|-------------|---------|
| 1 | TITLE | Title slide |
| 2 | TITLE_ONLY | Title + bullet body text |
| 3 | TITLE_ONLY | Section divider (minimal) |
| 4 | SECTION_TITLE_AND_DESCRIPTION | Dark bg with title + subtitle + body |
| 5 | TITLE_ONLY | 3-column cards with icons |
| 6 | TITLE_ONLY_1 | Dark bg with rounded callout + icon rows |
| 7 | TITLE_ONLY | Table with rounded callout box above |
| 8 | TITLE_ONLY | Stat metric cards row + text analysis |
| 9 | TITLE_ONLY | 2-column card grid with accent bars |
| 10 | TITLE_ONLY_1 | Dark bg with rounded numbered cards |
| 11 | BLANK_1 | Contact/closing slide |

### Usage pattern

```python
from pptx import Presentation

template_path = "<skill-assets>/lyfx Q1 2026 TEMPLATE.pptx"
prs = Presentation(template_path)

# Delete the 11 example slides (keep only slide masters/layouts)
while len(prs.slides) > 0:
    sldId = prs.slides._sldIdLst[0]
    rId = sldId.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
    if rId is None:
        rId = sldId.get('r:id')
    if rId:
        prs.part.drop_rel(rId)
    del prs.slides._sldIdLst[0]

# Add slides using the branded layouts
title_layout = prs.slide_layouts[0]  # TITLE
slide = prs.slides.add_slide(title_layout)
slide.placeholders[0].text = "My Presentation"
slide.placeholders[1].text = "Subtitle here"
```

The slide masters define the lyfX brand colors, backgrounds, and font defaults so new slides inherit the corporate design automatically.

## Presentation Style Preferences

These rules reflect the owner's visual preferences and should guide all slide generation.

### Shapes & Containers

- **Callout/highlight boxes**: Use **rounded rectangles**, not squared. Rounded shapes feel more harmonious.
- **Info cards on light backgrounds**: Squared rectangles with a **colored left accent bar** (0.07" wide) are the preferred pattern. Fill with light grey (`#f0f0f0`), accent bar in a brand color.
- **Stat/metric cards**: Use **rounded rectangles** with light grey fill.
- **Content shapes on dark backgrounds**: Use **rounded rectangles** with **lighter violet** fill (`#9133eb`) against the dark violet background (`#611c94`). This creates depth and contrast.

### Text & Layering

- **Never layer text on top of shapes.** When highlighting text with a background shape (callout box, card, etc.), write the text **inside** the shape, not as a separate text box positioned over it. In python-pptx, use `shape.text_frame` rather than a separate `add_textbox` call. In pptxgenjs, set fill on the text element directly.
- **Tables must be real tables**, not collections of text boxes or shapes arranged to look like tables. Use `slide.shapes.add_table()` in python-pptx or `slide.addTable()` in pptxgenjs. Fake tables are impossible for humans to edit in PowerPoint — these decks are collaborative, not AI-only. Style: solid violet (`#9133eb`) header row with white text, alternating white / light grey data rows, subtle borders.

### Numbered vs Plain Circles

- **Numbered circles** (mint fill, dark text): Use only for **ordered, sequential, or prioritized** items where the number communicates rank or sequence.
- **Plain circles** (mint fill, no text): Use for **unordered lists** where items have equal weight and numbering could falsely imply priority.

### General

- **Title slides**: Keep minimal — title + subtitle. Footer attribution lines are optional and case-by-case.
- **Dark-bg slides** are for emphasis and synthesis moments — don't overuse them. Most content should be on light backgrounds.
- **Accent bar colors** on cards should use brand colors (violet, mint, blue, apricot, coral) — they are decorative, not semantic.

## CSS Variables

```css
:root {
  /* Primary */
  --lyfx-violet: #9133eb;
  --lyfx-violet-dark: #611c94;

  /* Secondary */
  --lyfx-mint: #9ef2cc;
  --lyfx-mint-dark: #4ac2ab;

  /* Accents */
  --lyfx-coral: #e54059;
  --lyfx-coral-light: #f0807a;
  --lyfx-apricot: #ed783d;
  --lyfx-apricot-light: #f5a670;
  --lyfx-blue: #5245e5;
  --lyfx-blue-light: #6e8aeb;

  /* Base */
  --lyfx-text: #453d45;
  --lyfx-bg-light: #f0f0f0;
  --lyfx-white: #ffffff;

  /* Typography */
  --font-heading: "Maven Pro", sans-serif;
  --font-body: "Inter", sans-serif;
}
```
