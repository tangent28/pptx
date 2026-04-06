# Complete PowerPoint Generation Prompt (python-pptx)
### Paste this entire file as your prompt prefix when asking any AI to generate a PowerPoint Python script.
### Works for: pitch decks, reports, training, data, storytelling, product, finance, education — any content type.

---

## YOUR TASK

Generate a **complete, runnable Python script** using the `python-pptx` library.
- Run with: `python generate_presentation.py`
- Output: `presentation.pptx` in the same directory
- Install: `pip install python-pptx Pillow`

Do NOT use placeholder comments like `# add content here`. Write every slide fully.

---

## PART 1 — DESIGN STRATEGY

### 1.1 Before You Write a Single Line of Code

Answer these mentally before coding:
- What is the **tone**? (corporate, creative, educational, startup, scientific)
- What **content types** are on slides? (text, data, steps, comparisons, quotes, timelines)
- What **color palette** fits this specific topic? (see Part 2)
- What **visual motif** will repeat across every slide? (see Part 3)

### 1.2 Slide Structure — The "Sandwich" Rule

| Slide Type | Background |
|------------|------------|
| Title slide | DARK (primary color) |
| Section dividers | DARK or ACCENT color |
| Content slides | LIGHT (off-white or pale tint) |
| Closing / Thank You | DARK (match title) |

Dark → Light → Light → ... → Dark = professional, intentional feel.
OR go fully dark throughout for a premium/tech aesthetic. Never mix randomly.

### 1.3 One Visual Per Slide — No Exceptions

Every slide must contain at least ONE of:
- A colored shape panel or background block
- A data callout (big number + label)
- An icon represented as a unicode character in a colored circle shape
- A styled table or chart
- A timeline or process flow built from shapes
- A quote block with a thick left border

**Text-only slides are not acceptable.**

---

## PART 2 — COLOR PALETTES

### Rule of Three
- **Primary (60–70%)**: Backgrounds, large shapes, headers
- **Secondary (20–30%)**: Cards, panels, supporting elements
- **Accent (10%)**: Highlights, icons, key numbers, CTAs

Never give all three colors equal weight.

### Ready-to-Use Palettes

| Theme | Primary | Secondary | Accent | Dark BG | Light BG |
|-------|---------|-----------|--------|---------|----------|
| **Midnight Executive** | `1E2761` navy | `CADCFC` ice blue | `E8B86D` gold | `12183A` | `F5F7FF` |
| **Forest & Moss** | `2C5F2D` forest | `97BC62` moss | `F5F5F5` cream | `1A3A1B` | `F4F8F0` |
| **Coral Energy** | `F96167` coral | `2F3C7E` navy | `F9E795` gold | `1C2352` | `FFF9F0` |
| **Warm Terracotta** | `B85042` terracotta | `A7BEAE` sage | `E7E8D1` sand | `7A3028` | `FAF8F3` |
| **Ocean Gradient** | `065A82` deep blue | `1C7293` teal | `9EDDFF` sky | `021D2E` | `F0F8FF` |
| **Charcoal Minimal** | `36454F` charcoal | `84A9B5` steel | `F2F2F2` off-white | `212121` | `F8F8F8` |
| **Teal Trust** | `028090` teal | `02C39A` mint | `F0F3F4` pale | `014F5A` | `F0FAFA` |
| **Berry & Cream** | `6D2E46` berry | `A26769` dusty rose | `ECE2D0` cream | `3D1A28` | `FDF6F0` |
| **Sage Calm** | `84B59F` sage | `50808E` slate | `F9F5F0` warm white | `2D4A40` | `F5FAF7` |
| **Cherry Bold** | `990011` cherry | `2F3C7E` navy | `FCF6F5` off-white | `5C0009` | `FFF8F8` |
| **Deep Violet** | `3B1F8C` violet | `7B5EA7` lavender | `F4EFFF` pale | `1E0F4A` | `F9F7FF` |
| **Amber Focus** | `D97706` amber | `1E293B` slate | `FEF3C7` pale yellow | `1E293B` | `FFFBEB` |

### How to Define Colors in Python

```python
from pptx.dml.color import RGBColor

# Define ALL palette colors as constants at the top of your script
PRIMARY    = RGBColor(0x1E, 0x27, 0x61)
SECONDARY  = RGBColor(0xCA, 0xDC, 0xFC)
ACCENT     = RGBColor(0xE8, 0xB8, 0x6D)
DARK_BG    = RGBColor(0x12, 0x18, 0x3A)
LIGHT_BG   = RGBColor(0xF5, 0xF7, 0xFF)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
BODY_TEXT  = RGBColor(0x33, 0x33, 0x33)
MUTED_TEXT = RGBColor(0x88, 0x88, 0x99)
```

---

## PART 3 — VISUAL MOTIFS

Pick ONE motif and apply it consistently across EVERY content slide:

| Motif | Description |
|-------|-------------|
| **Side panel** | Colored rectangle on left edge (0.3"–0.5" wide), full slide height |
| **Top bar** | Colored rectangle across top (full width, 0.15" tall) below title |
| **Card grid** | Content in rounded-corner white cards with subtle shadow color behind |
| **Icon circles** | Every section header has an icon letter/symbol in a colored filled circle |
| **Left border accent** | Each content block has a thick (0.08") colored left-edge rectangle |
| **Number callouts** | Data slides always show a large (60pt+) number with a small label |
| **Step connectors** | Process slides use numbered circles connected by thin lines |

---

## PART 4 — TYPOGRAPHY

### Font Pairings (use fonts available on all systems)

| Header Font | Body Font | Feel |
|-------------|-----------|------|
| Georgia | Calibri | Classic, trustworthy |
| Arial Black | Arial | Bold, modern |
| Trebuchet MS | Calibri | Friendly, clear |
| Cambria | Calibri Light | Refined, editorial |
| Calibri | Calibri Light | Clean, corporate |
| Palatino Linotype | Garamond | Premium, literary |
| Consolas | Calibri | Technical, precise |

### Size Scale

| Element | Size | Weight |
|---------|------|--------|
| Main slide title | 36–44pt | Bold |
| Section / card header | 20–28pt | Bold |
| Sub-header | 16–18pt | Bold or regular |
| Body paragraph | 13–16pt | Regular |
| Caption / label | 10–12pt | Regular, muted color |
| Data callout number | 52–72pt | Bold |
| Data callout label | 12–14pt | Regular, muted |
| Quote text | 18–22pt | Italic |
| Footer / source | 9–10pt | Regular, very muted |

### Alignment Rules

- **Titles**: Center OR left (pick one, stay consistent)
- **Body text / paragraphs / bullets**: ALWAYS left-aligned
- **Data callout numbers**: Center
- **Never center body or bullet text**

---

## PART 5 — SLIDE LAYOUTS

Use a different layout for each slide. Never repeat the same structure back-to-back.

### Layout A — Title Slide (dark background)
```
┌─────────────────────────────────────┐
│  [full dark background]             │
│                                     │
│        PRESENTATION TITLE           │  ← 40–44pt bold, white, centered
│        Subtitle or tagline          │  ← 18–20pt, accent color
│                                     │
│        Name · Date · Context        │  ← 11pt, muted, bottom
└─────────────────────────────────────┘
```

### Layout B — Two Column (text + visual)
```
┌──────────────┬──────────────────────┐
│ TITLE        │                      │
├──────────────┤   [colored panel     │
│ • Point one  │    or stat block     │
│ • Point two  │    or shape art]     │
│ • Point three│                      │
└──────────────┴──────────────────────┘
```

### Layout C — Card Grid (2×2 or 3×1)
```
┌──────────────────────────────────────┐
│ TITLE                                │
├──────────┬──────────┬────────────────┤
│ [Card 1] │ [Card 2] │   [Card 3]     │
│  Header  │  Header  │    Header      │
│  body    │  body    │    body        │
└──────────┴──────────┴────────────────┘
```

### Layout D — Data / Stats Callout
```
┌──────────────────────────────────────┐
│ TITLE                                │
├────────────┬────────────┬────────────┤
│            │            │            │
│    72%     │   $4.2M    │   3.1×     │
│  label     │  label     │  label     │
│            │            │            │
└────────────┴────────────┴────────────┘
```

### Layout E — Full Left Panel
```
┌──────────┬───────────────────────────┐
│          │ TITLE                     │
│ [colored │                           │
│  panel   │ Body text or bullets here │
│  with    │                           │
│  icon or │ More content here         │
│  number] │                           │
└──────────┴───────────────────────────┘
```

### Layout F — Timeline / Process Steps
```
┌──────────────────────────────────────┐
│ TITLE                                │
│  ①─────────②─────────③─────────④    │
│  Step 1    Step 2    Step 3   Step 4 │
│  desc      desc      desc     desc   │
└──────────────────────────────────────┘
```

### Layout G — Quote / Testimonial
```
┌──────────────────────────────────────┐
│                                      │
│  ▌  "The quote text goes here in     │
│  ▌   italic, 20–22pt, centered or    │
│  ▌   left-aligned."                  │
│                                      │
│     — Attribution, Title             │
└──────────────────────────────────────┘
```

### Layout H — Section Divider (dark background)
```
┌──────────────────────────────────────┐
│  [full dark or accent background]    │
│                                      │
│         SECTION 02                  │
│         Section Title Here          │
│                                      │
└──────────────────────────────────────┘
```

### Layout I — Comparison (side by side)
```
┌──────────────────────────────────────┐
│ TITLE                                │
├───────────────────┬──────────────────┤
│   OPTION A        │   OPTION B       │
│   [dark panel]    │   [light panel]  │
│   • point         │   • point        │
│   • point         │   • point        │
└───────────────────┴──────────────────┘
```

### Layout J — Closing Slide (dark background)
```
┌──────────────────────────────────────┐
│  [full dark background]              │
│                                      │
│         Thank You                    │
│         Closing message              │
│                                      │
│         contact@email.com            │
│         www.website.com              │
└──────────────────────────────────────┘
```

---

## PART 6 — PYTHON-PPTX COMPLETE CODE REFERENCE

### 6.1 Setup & Slide Creation

```python
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.dml import MSO_THEME_COLOR
import copy, os

prs = Presentation()
prs.slide_width  = Inches(13.33)   # 16:9 widescreen
prs.slide_height = Inches(7.5)

BLANK_LAYOUT = prs.slide_layouts[6]  # Always use blank layout — build everything manually

def new_slide():
    return prs.slides.add_slide(BLANK_LAYOUT)
```

### 6.2 Helper Functions (include all of these in your script)

```python
# --- RECTANGLE SHAPE ---
def add_rect(slide, left, top, width, height, color, border=False, border_color=None, border_width=1):
    from pptx.util import Pt
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if border and border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_width)
    else:
        shape.line.fill.background()
    return shape


# --- TEXT BOX ---
def add_text(slide, text, left, top, width, height,
             size=14, color=None, bold=False, italic=False,
             align=PP_ALIGN.LEFT, font="Calibri", wrap=True):
    if color is None:
        color = RGBColor(0x33, 0x33, 0x33)
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.italic = italic
    p.font.color.rgb = color
    p.font.name = font
    p.alignment = align
    return txBox


# --- MULTI-PARAGRAPH TEXT BOX ---
def add_multiline_text(slide, lines, left, top, width, height,
                       size=14, color=None, bold=False,
                       align=PP_ALIGN.LEFT, font="Calibri",
                       line_spacing=None, space_after=None):
    """lines = list of strings OR list of dicts: {'text': str, 'bold': bool, 'size': int, 'color': RGBColor}"""
    if color is None:
        color = RGBColor(0x33, 0x33, 0x33)
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        if isinstance(line, dict):
            p.text = line.get('text', '')
            p.font.size = Pt(line.get('size', size))
            p.font.bold = line.get('bold', bold)
            p.font.color.rgb = line.get('color', color)
            p.font.name = line.get('font', font)
        else:
            p.text = line
            p.font.size = Pt(size)
            p.font.bold = bold
            p.font.color.rgb = color
            p.font.name = font
        p.alignment = align
        if line_spacing:
            from pptx.util import Pt as ptutil
            from pptx.oxml.ns import qn
            from lxml import etree
            pPr = p._pPr if p._pPr is not None else p._p.get_or_add_pPr()
            lnSpc = etree.SubElement(pPr, qn('a:lnSpc'))
            spcPts = etree.SubElement(lnSpc, qn('a:spcPts'))
            spcPts.set('val', str(int(line_spacing * 100)))
        if space_after:
            from pptx.oxml.ns import qn
            from lxml import etree
            pPr = p._p.get_or_add_pPr()
            spcAft = etree.SubElement(pPr, qn('a:spcAft'))
            spcPts = etree.SubElement(spcAft, qn('a:spcPts'))
            spcPts.set('val', str(int(space_after * 100)))
    return txBox


# --- BULLET LIST ---
def add_bullets(slide, items, left, top, width, height,
                size=14, color=None, font="Calibri",
                bold_first=False, indent=False):
    """items = list of strings"""
    if color is None:
        color = RGBColor(0x33, 0x33, 0x33)
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.name = font
        p.font.bold = (bold_first and i == 0)
        # Proper bullet (not unicode)
        from pptx.oxml.ns import qn
        from lxml import etree
        pPr = p._p.get_or_add_pPr()
        buChar = etree.SubElement(pPr, qn('a:buChar'))
        buChar.set('char', '•')
        if indent:
            buNone = pPr.find(qn('a:buNone'))
            if buNone is not None:
                pPr.remove(buNone)
            p._p.get_or_add_pPr().set('lvl', '1')
    return txBox


# --- OVAL / CIRCLE SHAPE ---
def add_oval(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(
        9,  # MSO_SHAPE_TYPE.OVAL
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


# --- LINE ---
def add_line(slide, left, top, length, color, width_pt=1.5, vertical=False):
    from pptx.util import Pt
    if vertical:
        shape = slide.shapes.add_shape(
            32,  # LINE shape
            Inches(left), Inches(top), Inches(0), Inches(length)
        )
    else:
        shape = slide.shapes.add_shape(
            32,
            Inches(left), Inches(top), Inches(length), Inches(0)
        )
    shape.line.color.rgb = color
    shape.line.width = Pt(width_pt)
    return shape


# --- SLIDE BACKGROUND ---
def set_background(slide, color):
    from pptx.oxml.ns import qn
    from lxml import etree
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


# --- ROUNDED RECTANGLE ---
# NOTE: Use ONLY for standalone cards — never pair with rectangular accent bars
def add_rounded_rect(slide, left, top, width, height, color, radius=0.05):
    shape = slide.shapes.add_shape(
        5,  # ROUNDED_RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    # Set corner radius via XML
    from pptx.oxml.ns import qn
    sp_pr = shape._element.spPr
    prstGeom = sp_pr.find(qn('a:prstGeom'))
    if prstGeom is not None:
        avLst = prstGeom.find(qn('a:avLst'))
        if avLst is None:
            from lxml import etree
            avLst = etree.SubElement(prstGeom, qn('a:avLst'))
        gd = avLst.find(qn('a:gd'))
        if gd is None:
            from lxml import etree
            gd = etree.SubElement(avLst, qn('a:gd'))
        gd.set('name', 'adj')
        gd.set('fmla', f'val {int(radius * 100000)}')
    return shape
```

### 6.3 Slide Background

```python
# Solid color background
set_background(slide, DARK_BG)

# Light background
set_background(slide, LIGHT_BG)

# Full-bleed colored panel (alternative — more controllable)
add_rect(slide, 0, 0, 13.33, 7.5, DARK_BG)
```

### 6.4 Tables

```python
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

def add_table(slide, data, left, top, width, height,
              header_bg=None, header_text_color=None,
              row_alt_color=None, font="Calibri",
              header_size=13, body_size=12):
    """
    data = list of lists. First row = headers.
    """
    rows = len(data)
    cols = len(data[0])
    table = slide.shapes.add_table(rows, cols,
                                   Inches(left), Inches(top),
                                   Inches(width), Inches(height)).table
    col_width = Inches(width / cols)
    for col in table.columns:
        col.width = col_width

    for r_idx, row_data in enumerate(data):
        for c_idx, cell_text in enumerate(row_data):
            cell = table.cell(r_idx, c_idx)
            cell.text = str(cell_text)
            p = cell.text_frame.paragraphs[0]
            p.font.name = font
            is_header = (r_idx == 0)
            p.font.size = Pt(header_size if is_header else body_size)
            p.font.bold = is_header
            if is_header and header_text_color:
                p.font.color.rgb = header_text_color
            if is_header and header_bg:
                cell.fill.solid()
                cell.fill.fore_color.rgb = header_bg
            elif row_alt_color and r_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = row_alt_color
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    return table
```

Usage:
```python
data = [
    ["Metric", "Q1", "Q2", "Q3"],
    ["Revenue", "$1.2M", "$1.8M", "$2.4M"],
    ["Growth", "12%", "18%", "24%"],
    ["Margin", "34%", "36%", "41%"],
]
add_table(slide, data,
          left=0.8, top=1.5, width=11.5, height=4.5,
          header_bg=PRIMARY, header_text_color=WHITE,
          row_alt_color=RGBColor(0xF0, 0xF4, 0xFF))
```

### 6.5 Charts

```python
from pptx.util import Inches
from pptx.chart.data import ChartData
from pptx import presentation
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

# --- BAR CHART ---
def add_bar_chart(slide, categories, series_data, left, top, width, height,
                  title=None, colors=None):
    """
    series_data = [{'name': 'Series 1', 'values': [10, 20, 30]}, ...]
    colors = list of hex strings without '#', e.g. ['1E2761', 'CADCFC']
    """
    chart_data = ChartData()
    chart_data.categories = categories
    for s in series_data:
        chart_data.add_series(s['name'], s['values'])

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(left), Inches(top), Inches(width), Inches(height),
        chart_data
    ).chart

    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title
        chart.chart_title.text_frame.paragraphs[0].font.size = Pt(14)
        chart.chart_title.text_frame.paragraphs[0].font.bold = True

    # Style: remove gridlines, clean background
    chart.has_legend = len(series_data) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False

    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.font.size = Pt(10)

    # Apply custom colors
    if colors:
        for i, series in enumerate(plot.series):
            if i < len(colors):
                c = colors[i]
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = RGBColor(
                    int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
                )
    return chart


# --- LINE CHART ---
def add_line_chart(slide, categories, series_data, left, top, width, height,
                   title=None, colors=None):
    chart_data = ChartData()
    chart_data.categories = categories
    for s in series_data:
        chart_data.add_series(s['name'], s['values'])

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.LINE,
        Inches(left), Inches(top), Inches(width), Inches(height),
        chart_data
    ).chart

    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title

    if colors:
        plot = chart.plots[0]
        for i, series in enumerate(plot.series):
            if i < len(colors):
                c = colors[i]
                series.format.line.color.rgb = RGBColor(
                    int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
                )
                series.format.line.width = Pt(2.5)
    return chart


# --- PIE CHART ---
def add_pie_chart(slide, categories, values, left, top, width, height,
                  title=None, colors=None):
    chart_data = ChartData()
    chart_data.categories = categories
    chart_data.add_series('Series', values)

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.PIE,
        Inches(left), Inches(top), Inches(width), Inches(height),
        chart_data
    ).chart

    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.RIGHT

    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title

    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.number_format = '0%'

    if colors:
        for i, point in enumerate(plot.series[0].points):
            if i < len(colors):
                c = colors[i]
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = RGBColor(
                    int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
                )
    return chart
```

### 6.6 Images

```python
from pptx.util import Inches

# From file
slide.shapes.add_picture("path/to/image.png",
    Inches(left), Inches(top), Inches(width), Inches(height))

# From URL (download first)
import urllib.request, tempfile, os

def add_image_from_url(slide, url, left, top, width, height):
    suffix = os.path.splitext(url.split('?')[0])[1] or '.jpg'
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as f:
        urllib.request.urlretrieve(url, f.name)
        slide.shapes.add_picture(f.name,
            Inches(left), Inches(top), Inches(width), Inches(height))
        os.unlink(f.name)
```

### 6.7 Icons (Unicode in Colored Circles)

No icon library needed — use unicode symbols inside colored oval shapes:

```python
def add_icon_circle(slide, symbol, cx, cy, diameter,
                    circle_color, symbol_color=None, font_size=18):
    """
    cx, cy = CENTER of circle (in inches). Converts to top-left for positioning.
    symbol = unicode character, e.g. '✓', '→', '★', '●', '⚡', '📊'
    """
    if symbol_color is None:
        symbol_color = RGBColor(0xFF, 0xFF, 0xFF)
    left = cx - diameter / 2
    top  = cy - diameter / 2
    # Draw circle
    oval = slide.shapes.add_shape(
        9, Inches(left), Inches(top), Inches(diameter), Inches(diameter)
    )
    oval.fill.solid()
    oval.fill.fore_color.rgb = circle_color
    oval.line.fill.background()
    # Add symbol text centered on circle
    add_text(slide, symbol,
             left, top, diameter, diameter,
             size=font_size, color=symbol_color,
             bold=True, align=PP_ALIGN.CENTER, font="Segoe UI Symbol")
```

Useful unicode symbols for slides:
```
✓ ✗ → ← ↑ ↓ ★ ☆ ● ○ ◆ ▲ ▼
⚡ 🔑 📊 📈 📉 💡 🎯 🔒 🌐 ⚙️
① ② ③ ④ ⑤ ⑥ ⑦ ⑧ ⑨ ⑩
```

### 6.8 Process / Timeline Steps

```python
def add_process_steps(slide, steps, top_y, color_active, color_inactive,
                      text_color, start_x=0.8, end_x=12.5):
    """
    steps = list of {'label': str, 'description': str}
    Draws numbered circles connected by horizontal lines.
    """
    n = len(steps)
    spacing = (end_x - start_x) / (n - 1) if n > 1 else 0
    circle_d = 0.55
    line_y = top_y + circle_d / 2

    # Draw connecting lines first (so circles appear on top)
    for i in range(n - 1):
        x1 = start_x + i * spacing + circle_d
        x2 = start_x + (i + 1) * spacing
        line_len = x2 - x1
        add_line(slide, x1, line_y, line_len, color_inactive, width_pt=1.5)

    # Draw circles and labels
    for i, step in enumerate(steps):
        cx = start_x + i * spacing
        is_active = (i == 0)  # highlight first step, or pass in an index
        c_color = color_active if is_active else color_inactive

        add_oval(slide, cx, top_y, circle_d, circle_d, c_color)
        add_text(slide, str(i + 1),
                 cx, top_y, circle_d, circle_d,
                 size=16, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

        # Step label below circle
        add_text(slide, step['label'],
                 cx - 0.3, top_y + circle_d + 0.1, circle_d + 0.6, 0.35,
                 size=11, color=text_color, bold=True, align=PP_ALIGN.CENTER)

        # Description below label
        if step.get('description'):
            add_text(slide, step['description'],
                     cx - 0.3, top_y + circle_d + 0.5, circle_d + 0.6, 0.8,
                     size=10, color=MUTED_TEXT, align=PP_ALIGN.CENTER)
```

### 6.9 Data Callout (Big Number)

```python
def add_stat_callout(slide, number, label, cx, cy, width=2.2,
                     num_color=None, label_color=None,
                     num_size=64, label_size=13):
    """
    cx, cy = center of the callout block (in inches)
    """
    if num_color is None:
        num_color = PRIMARY
    if label_color is None:
        label_color = MUTED_TEXT

    block_h = 2.0
    left = cx - width / 2
    top  = cy - block_h / 2

    # Big number
    add_text(slide, number,
             left, top, width, 1.1,
             size=num_size, color=num_color,
             bold=True, align=PP_ALIGN.CENTER)
    # Label
    add_text(slide, label,
             left, top + 1.0, width, 0.4,
             size=label_size, color=label_color, align=PP_ALIGN.CENTER)
```

### 6.10 Quote Block

```python
def add_quote_block(slide, quote, attribution,
                    left, top, width, height,
                    bar_color=None, quote_color=None, attr_color=None):
    if bar_color is None:
        bar_color = PRIMARY
    if quote_color is None:
        quote_color = RGBColor(0x22, 0x22, 0x33)
    if attr_color is None:
        attr_color = MUTED_TEXT

    # Left accent bar
    add_rect(slide, left, top, 0.07, height, bar_color)

    # Quote text
    add_text(slide, f'"{quote}"',
             left + 0.2, top, width - 0.2, height - 0.45,
             size=19, color=quote_color, italic=True,
             align=PP_ALIGN.LEFT)
    # Attribution
    add_text(slide, f'— {attribution}',
             left + 0.2, top + height - 0.4, width - 0.2, 0.35,
             size=12, color=attr_color, align=PP_ALIGN.LEFT)
```

### 6.11 Card with Header

```python
def add_card(slide, title, body_lines, left, top, width, height,
             card_color=None, title_color=None, body_color=None,
             accent_bar=True, accent_color=None):
    if card_color is None:
        card_color = RGBColor(0xFF, 0xFF, 0xFF)
    if title_color is None:
        title_color = PRIMARY
    if body_color is None:
        body_color = RGBColor(0x44, 0x44, 0x55)
    if accent_color is None:
        accent_color = PRIMARY

    # Card background
    add_rect(slide, left, top, width, height, card_color)

    # Accent bar on left
    if accent_bar:
        add_rect(slide, left, top, 0.07, height, accent_color)
        text_left = left + 0.2
        text_width = width - 0.25
    else:
        text_left = left + 0.15
        text_width = width - 0.3

    # Title
    add_text(slide, title,
             text_left, top + 0.15, text_width, 0.4,
             size=15, color=title_color, bold=True)

    # Body lines
    body_top = top + 0.55
    line_height = (height - 0.65) / max(len(body_lines), 1)
    for i, line in enumerate(body_lines):
        add_text(slide, line,
                 text_left, body_top + i * line_height,
                 text_width, line_height,
                 size=12, color=body_color)
```

---

## PART 7 — SPACING & LAYOUT RULES

```
Slide dimensions:  13.33" wide × 7.5" tall

Minimum margins:   0.5" from all edges (left, right, top, bottom)
Safe zone:         x: 0.5"–12.83"   y: 0.5"–7.0"

Title zone:        x: 0.5"–12.83"   y: 0.4"–1.3"   (height ~0.8")
Content zone:      x: 0.5"–12.83"   y: 1.4"–6.8"

Gap between blocks:  0.3" minimum, 0.5" preferred
Gap between columns: 0.3" minimum

Two-column split:
  Left col:  x: 0.5" → 6.3"   (width ~5.8")
  Right col: x: 6.8" → 12.83" (width ~6.0")

Three-column split:
  Col 1: x: 0.5" → 4.5"    (width ~4.0")
  Col 2: x: 4.8" → 8.8"    (width ~4.0")
  Col 3: x: 9.1" → 12.83"  (width ~3.73")

Four-column split:
  Col 1: x: 0.5"  → 3.5"
  Col 2: x: 3.83" → 6.83"
  Col 3: x: 7.16" → 10.16"
  Col 4: x: 10.5" → 12.83"
```

---

## PART 8 — COMPLETE SCRIPT TEMPLATE

Copy this scaffold and fill in slide-by-slide:

```python
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
import os

# ─────────────────────────────────────────
# COLOR PALETTE  (change these to match topic)
# ─────────────────────────────────────────
PRIMARY    = RGBColor(0x1E, 0x27, 0x61)   # navy
SECONDARY  = RGBColor(0xCA, 0xDC, 0xFC)   # ice blue
ACCENT     = RGBColor(0xE8, 0xB8, 0x6D)   # gold
DARK_BG    = RGBColor(0x12, 0x18, 0x3A)   # near-black navy
LIGHT_BG   = RGBColor(0xF5, 0xF7, 0xFF)   # very pale blue-white
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
BODY_TEXT  = RGBColor(0x33, 0x33, 0x44)
MUTED_TEXT = RGBColor(0x88, 0x88, 0x99)

# ─────────────────────────────────────────
# FONTS  (change to your chosen pairing)
# ─────────────────────────────────────────
FONT_HEADER = "Georgia"
FONT_BODY   = "Calibri"

# ─────────────────────────────────────────
# SETUP
# ─────────────────────────────────────────
prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

# ── paste all helper functions here ──────

# ─────────────────────────────────────────
# SLIDE 1 — TITLE  (dark background)
# ─────────────────────────────────────────
s1 = prs.slides.add_slide(BLANK)
set_background(s1, DARK_BG)

# Decorative accent bar on left
add_rect(s1, 0, 0, 0.45, 7.5, ACCENT)

# Main title
add_text(s1, "YOUR PRESENTATION TITLE",
         1.0, 2.5, 11.0, 1.2,
         size=44, color=WHITE, bold=True,
         align=PP_ALIGN.LEFT, font=FONT_HEADER)

# Subtitle
add_text(s1, "Subtitle or tagline goes here",
         1.0, 3.9, 9.0, 0.6,
         size=20, color=SECONDARY,
         align=PP_ALIGN.LEFT, font=FONT_BODY)

# Footer: name + date
add_text(s1, "Author Name  ·  Month Year",
         1.0, 6.8, 8.0, 0.4,
         size=11, color=MUTED_TEXT, font=FONT_BODY)


# ─────────────────────────────────────────
# SLIDE 2 — SECTION DIVIDER  (dark)
# ─────────────────────────────────────────
s2 = prs.slides.add_slide(BLANK)
set_background(s2, PRIMARY)

add_text(s2, "01",
         0.5, 1.8, 3.0, 1.8,
         size=96, color=ACCENT, bold=True,
         align=PP_ALIGN.LEFT, font=FONT_HEADER)

add_text(s2, "SECTION TITLE",
         0.5, 3.8, 12.0, 0.8,
         size=36, color=WHITE, bold=True,
         align=PP_ALIGN.LEFT, font=FONT_HEADER)

add_text(s2, "Brief section description or context",
         0.5, 4.75, 9.0, 0.5,
         size=16, color=SECONDARY, font=FONT_BODY)


# ─────────────────────────────────────────
# SLIDE 3 — TWO COLUMN (light background)
# ─────────────────────────────────────────
s3 = prs.slides.add_slide(BLANK)
set_background(s3, LIGHT_BG)
add_rect(s3, 0, 0, 13.33, 0.12, PRIMARY)  # top rule

add_text(s3, "Slide Title Here",
         0.5, 0.3, 12.0, 0.7,
         size=36, color=PRIMARY, bold=True,
         font=FONT_HEADER)

# Left column — bullets
add_text(s3, "Key Points",
         0.5, 1.3, 5.8, 0.5,
         size=20, color=PRIMARY, bold=True, font=FONT_HEADER)

add_bullets(s3,
    ["First important point goes here",
     "Second point with supporting detail",
     "Third point to reinforce the message",
     "Fourth point for completeness"],
    left=0.5, top=1.9, width=5.6, height=3.5,
    size=14, color=BODY_TEXT, font=FONT_BODY)

# Right column — colored panel with stat
add_rect(s3, 6.9, 1.2, 5.9, 4.8, SECONDARY)
add_stat_callout(s3, "84%", "of users reported improvement",
                 cx=9.85, cy=3.1, width=4.0,
                 num_color=PRIMARY, label_color=BODY_TEXT,
                 num_size=72, label_size=14)


# ─────────────────────────────────────────
# SLIDE 4 — CARD GRID (3 cards)
# ─────────────────────────────────────────
s4 = prs.slides.add_slide(BLANK)
set_background(s4, LIGHT_BG)
add_rect(s4, 0, 0, 13.33, 0.12, PRIMARY)

add_text(s4, "Three Key Areas",
         0.5, 0.3, 12.0, 0.7,
         size=36, color=PRIMARY, bold=True, font=FONT_HEADER)

card_data = [
    ("Strategy",    ["Define goals", "Set priorities", "Align teams"]),
    ("Execution",   ["Deploy quickly", "Measure results", "Iterate fast"]),
    ("Outcomes",    ["Track KPIs", "Report progress", "Celebrate wins"]),
]
card_w, card_h = 3.9, 4.5
card_tops = 1.3
starts = [0.5, 4.7, 8.93]

for i, (title, bullets) in enumerate(card_data):
    add_card(s4, title, bullets,
             left=starts[i], top=card_tops,
             width=card_w, height=card_h,
             card_color=WHITE, title_color=PRIMARY,
             accent_color=ACCENT)


# ─────────────────────────────────────────
# SLIDE 5 — DATA / STATS (3 callouts)
# ─────────────────────────────────────────
s5 = prs.slides.add_slide(BLANK)
set_background(s5, DARK_BG)

add_text(s5, "By The Numbers",
         0.5, 0.4, 12.0, 0.8,
         size=38, color=WHITE, bold=True, font=FONT_HEADER)

stats = [
    ("$2.4M",  "Annual Revenue"),
    ("320+",   "Active Clients"),
    ("98.6%",  "Uptime SLA"),
    ("4.8★",   "Customer Rating"),
]
xs = [1.5, 4.6, 7.7, 10.8]
for stat, (val, lbl) in zip(xs, stats):
    add_stat_callout(s5, val, lbl,
                     cx=stat, cy=4.0, width=2.5,
                     num_color=ACCENT, label_color=SECONDARY,
                     num_size=60, label_size=13)


# ─────────────────────────────────────────
# SLIDE 6 — CHART
# ─────────────────────────────────────────
s6 = prs.slides.add_slide(BLANK)
set_background(s6, LIGHT_BG)
add_rect(s6, 0, 0, 13.33, 0.12, PRIMARY)

add_text(s6, "Quarterly Performance",
         0.5, 0.3, 12.0, 0.7,
         size=36, color=PRIMARY, bold=True, font=FONT_HEADER)

add_bar_chart(s6,
    categories=["Q1", "Q2", "Q3", "Q4"],
    series_data=[
        {'name': 'Revenue', 'values': [1200000, 1800000, 2100000, 2400000]},
        {'name': 'Target',  'values': [1000000, 1600000, 2000000, 2200000]},
    ],
    left=0.7, top=1.3, width=11.8, height=5.2,
    title=None,
    colors=["1E2761", "CADCFC"]
)


# ─────────────────────────────────────────
# SLIDE 7 — PROCESS STEPS
# ─────────────────────────────────────────
s7 = prs.slides.add_slide(BLANK)
set_background(s7, LIGHT_BG)
add_rect(s7, 0, 0, 13.33, 0.12, PRIMARY)

add_text(s7, "How It Works",
         0.5, 0.3, 12.0, 0.7,
         size=36, color=PRIMARY, bold=True, font=FONT_HEADER)

add_process_steps(s7,
    steps=[
        {'label': 'Discover',    'description': 'Research & define the problem'},
        {'label': 'Design',      'description': 'Prototype solutions & test'},
        {'label': 'Build',       'description': 'Develop & integrate'},
        {'label': 'Launch',      'description': 'Deploy & communicate'},
        {'label': 'Optimise',    'description': 'Measure & improve'},
    ],
    top_y=2.5,
    color_active=ACCENT,
    color_inactive=PRIMARY,
    text_color=BODY_TEXT,
    start_x=0.9, end_x=12.3
)


# ─────────────────────────────────────────
# SLIDE 8 — QUOTE
# ─────────────────────────────────────────
s8 = prs.slides.add_slide(BLANK)
set_background(s8, LIGHT_BG)
add_rect(s8, 0, 0, 13.33, 0.12, ACCENT)

add_quote_block(s8,
    quote="The best way to predict the future is to create it.",
    attribution="Peter Drucker, Management Consultant",
    left=1.5, top=1.8, width=10.0, height=2.5,
    bar_color=PRIMARY, quote_color=PRIMARY, attr_color=MUTED_TEXT
)


# ─────────────────────────────────────────
# SLIDE 9 — TABLE
# ─────────────────────────────────────────
s9 = prs.slides.add_slide(BLANK)
set_background(s9, LIGHT_BG)
add_rect(s9, 0, 0, 13.33, 0.12, PRIMARY)

add_text(s9, "Comparison Overview",
         0.5, 0.3, 12.0, 0.7,
         size=36, color=PRIMARY, bold=True, font=FONT_HEADER)

table_data = [
    ["Feature",        "Basic", "Standard", "Enterprise"],
    ["Users",          "1–5",   "6–50",     "Unlimited"],
    ["Storage",        "10 GB", "100 GB",   "1 TB"],
    ["Support",        "Email", "Chat",     "24/7 Phone"],
    ["Analytics",      "Basic", "Advanced", "Custom"],
    ["Price / month",  "$9",    "$49",      "$199"],
]
add_table(s9, table_data,
          left=0.8, top=1.4, width=11.7, height=5.0,
          header_bg=PRIMARY, header_text_color=WHITE,
          row_alt_color=RGBColor(0xEE, 0xF2, 0xFF))


# ─────────────────────────────────────────
# SLIDE 10 — CLOSING  (dark background)
# ─────────────────────────────────────────
s10 = prs.slides.add_slide(BLANK)
set_background(s10, DARK_BG)
add_rect(s10, 0, 0, 0.45, 7.5, ACCENT)

add_text(s10, "Thank You",
         1.0, 2.2, 11.0, 1.3,
         size=52, color=WHITE, bold=True,
         align=PP_ALIGN.LEFT, font=FONT_HEADER)

add_text(s10, "Questions? Let's talk.",
         1.0, 3.7, 9.0, 0.6,
         size=20, color=SECONDARY,
         align=PP_ALIGN.LEFT, font=FONT_BODY)

add_text(s10, "name@email.com  ·  www.yourwebsite.com",
         1.0, 6.5, 10.0, 0.5,
         size=13, color=MUTED_TEXT, font=FONT_BODY)


# ─────────────────────────────────────────
# SAVE
# ─────────────────────────────────────────
output = "presentation.pptx"
prs.save(output)
print(f"✅ Saved: {os.path.abspath(output)}")
```

---

## PART 9 — CRITICAL RULES (violations cause broken files or ugly output)

### ❌ NEVER DO THIS

```python
# 1. NEVER use "#" in hex colors
color = "#1E2761"                    # ❌ crashes or corrupts
color = RGBColor(0x1E, 0x27, 0x61)  # ✅

# 2. NEVER use unicode bullets manually
p.text = "• First item"    # ❌ creates double-bullet
# ✅ Use the add_bullets() helper above which adds <a:buChar> properly

# 3. NEVER leave placeholder text
# ❌ "Your content here", "TODO", "Insert title"

# 4. NEVER use accent underlines below titles
# ❌ thin line shape immediately under title text

# 5. NEVER center body/paragraph text
p.alignment = PP_ALIGN.CENTER  # ❌ for body text
p.alignment = PP_ALIGN.LEFT    # ✅ for body text

# 6. NEVER create text-only slides (no visual element)

# 7. NEVER use the same layout for every slide

# 8. NEVER place content outside safe zone (0.5" margins)
```

### ✅ ALWAYS DO THIS

```python
# Define colors as named constants at top of file
# Use Inches() and Pt() for all measurements
# Set slide background explicitly on every slide
# Include at least one shape/visual per slide
# Vary layouts: title → divider → 2-col → cards → data → chart → closing
# Left-align all body text
# Use consistent font pairing throughout
# Keep title zone: y=0.3"–1.1"  Content zone: y=1.3"–6.8"
```

---

## PART 10 — QUALITY CHECKLIST

Before finishing the script, verify mentally:

- [ ] Every slide has a visual element (colored shape, chart, table, icon circle, or stat callout)
- [ ] Title and closing slides use DARK_BG
- [ ] Content slides use LIGHT_BG  
- [ ] No two consecutive slides share the identical layout
- [ ] All body text is LEFT-aligned
- [ ] Titles are 36pt+ bold
- [ ] Colors contrast sufficiently (light text on dark, dark text on light)
- [ ] Color constants defined at top, not scattered inline
- [ ] Font pairing used consistently across all slides
- [ ] All margins ≥ 0.5" from slide edges
- [ ] No placeholder or TODO text remains
- [ ] No "#" prefixes on any hex colors anywhere
- [ ] Script runs end-to-end with no import errors
- [ ] Output saved as `presentation.pptx`

---

## HOW TO USE THIS PROMPT

1. Copy this entire file
2. Paste it into ChatGPT, Gemini, or any AI as your prompt prefix
3. Add at the end:

> *"Using all the rules, helpers, and scaffold above, generate a complete Python script for a presentation on: [YOUR TOPIC]. Include [N] slides covering: [your slide topics]. Use the [THEME NAME] color palette."*

4. Save the generated script as `generate_presentation.py`
5. Run:
   ```bash
   pip install python-pptx
   python generate_presentation.py
   ```
6. Open `presentation.pptx` in PowerPoint or Google Slides

---

*End of prompt. Version: Exhaustive Edition.*
