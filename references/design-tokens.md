# Bento Slides Design Tokens (`bento-slides`)

Pixel-accurate surface, ink, shadow, corner-radius, and typography specifications calibrated for `13.333" × 7.500"` (`16:9` widescreen) native `.pptx` decks.

---

## 1. Canvas & Grid Geometry

- **Canvas Dimensions:** `13.333" × 7.500"` (`960 pt × 540 pt`, widescreen `16:9`)
- **Content Slides (`02–11, 13`):**
  - Horizontal outer margins: `0.667"` (`48 pt`) left and right -> usable span `12.000"` (`x = 0.667"` to `12.667"`)
  - Top header chrome zone: `y = 0.45"` to `1.22"`
  - Main body zone: `y = 1.38"` to `7.05"` (bottom safe floor `7.05"`, leaving `>= 0.45"` bottom breathing space)
  - Standard inter-card gutter: `0.300"` (range `0.26"`–`0.35"`; 4-step pipeline uses `0.533"` gaps for centered arrows)
- **Dark Navy Bookend Slides (`01`, `12`):**
  - Horizontal outer margins: `0.750"` (`54 pt`) left and right -> usable span `11.833"` (`x = 0.750"` to `12.583"`)
  - Cover top metadata: `y = 0.56"`, bottom hairline: `y = 6.46"`, footer metadata: `y = 6.68"`–`6.98"`

---

## 2. Surface & Structural Neutrals

| Token | Hex | Usage |
|---|---|---|
| `CANVAS_ICE` | `#F6FAFD` | Slide background for all content slides (`02–11, 13`). Never use stark `#FFFFFF` for slide background. |
| `SURFACE_WHITE` | `#FFFFFF` | Elevated bento cards, nested pills inside pastel containers, equation pills, stat strips. |
| `SURFACE_NAVY` | `#1B2A4B` | Slide background for `cover_hero`, `closing_synthesis`, and dark contrast target card (`bento_2x2_to_target`). |
| `SURFACE_NAVY_CARD` | `#24365E` | Translucent dark cards on `closing_synthesis`. |
| `TRACK_GRAY` | `#F1F4F9` | Background tracks for horizontal progress bars and severity-neutral table headers. |
| `ZEBRA_GRAY` | `#F9FAFC` | Subtle alternating zebra row background inside data tables. |
| `BORDER_HAIRLINE` | `#E2E8F0` | Horizontal dividers inside cards and horizontal table row hairlines (`0.75 pt`). |
| `BORDER_CARD_EDGE` | `#E8EFF7` | Subtle `0.5 pt` crisp edge hairline on elevated `#FFFFFF` cards for non-shadow viewers. |
| `BORDER_NAVY_CARD` | `#334876` | `0.75 pt` stroke on `#24365E` closing cards (`#2E416B` for cover footer hairline). |
| `ARROW_MUTED` | `#94A3B8` | Pipeline connector arrows (`→`) and baseline chart axis (`#CBD5E1`). |

---

## 3. Typography Ink Tokens

| Token | Hex | Contrast & Role |
|---|---|---|
| `INK_DARK` | `#1E293B` | Content slide titles, card titles, primary table headers, bold inline metrics. |
| `INK_BODY` | `#334155` | Body bullets, descriptions, table cells, secondary text on light surfaces. |
| `INK_MUTED` | `#64748B` | Captions, axis notes, non-significant or reference table rows. |
| `INK_ON_DARK_HERO` | `#F9FAFC` | Display title on Cover and `THANK YOU` heading on Closing. |
| `INK_ON_DARK_BLUE` | `#A4D8FF` | Cover institution meta & subtitle, closing section breadcrumb, sky closing card heading. |
| `INK_ON_DARK_GOLD` | `#FFD5A0` | Cover right/bottom-left meta, dark target card eyebrow, gold closing card heading. |
| `INK_ON_DARK_MINT` | `#A8F2BF` | Cover category eyebrow (`BÁO CÁO NGHIÊN CỨU KHOA HỌC`), mint closing card heading. |
| `INK_ON_DARK_BODY` | `#CBD5E1` | Closing card body text, target card formula, cover date (`#C6D8F0`). |

---

## 4. Five Semantic Pastel + Accent Pairs (+ Neutral Slate)

| Key | Card Tint (`bg_hex`) | Deep Accent Text (`fg_hex`) | Vivid Chart Bar (`bar_hex`) | Secondary Bar (`bar_alt_hex`) | Primary Semantic Role |
|---|---|---|---|---|---|
| `blue` | `#E7F5FE` | `#1169B8` | `#74C0FC` | `#4DABF7` | Section 1, baseline metrics, general structure |
| `green` | `#EBFBEE` | `#1B7A3B` | `#8CE99A` | `#69DB7C` | Section 2, optimal status (`LoS A–B`), passing thresholds |
| `peach` *(aliases: `amber`, `orange`)* | `#FFF4E6` | `#C9440D` | `#FFA94D` | `#FFC078` | Section 3, primary driver / featured highlight, warning (`LoS D`) |
| `lavender` *(aliases: `purple`, `violet`)* | `#F3F1FF` | `#5F3DC4` | `#B197FC` | `#9775FA` | Section 4, agenda container, multi-part empirical insights |
| `coral` *(alias: `red`)* | `#FFE2E4` | `#C92A2A` | `#FF8787` | `#FA5252` | Bottleneck / critical alert (`LoS E`, critical spike) |
| `slate` *(alias: `neutral`)* | `#F1F4F9` | `#64748B` | `#94A3BA` | `#CBD5E1` | Non-significant controls, empty progress tracks |

**Section Color Consistency Rule:** Slide 2's Agenda maps Section `1..N` sequentially across `DEFAULT_SECTION_ORDER = ["blue", "green", "peach", "lavender", "green"]`. Every content slide's top-left breadcrumb uses the exact deep accent color of its assigned section.

---

## 5. Shadows & Physical Corner Radii

### Soft Ambient Shadow vs Flat Shape Suppression

- **Master Drop-Shadow Fix:** PowerPoint's default slide master assigns `<p:style><a:effectRef idx="2">...` to every `add_shape(...)`. Every flat shape (pastel bento cards, nested pills, progress tracks, progress bars, stacked column segments, dividers) MUST set `shape.shadow.inherit = False` and write `<a:effectLst/>` inside `<p:spPr>`.
- **Elevated `#FFFFFF` Card Shadow Only:**

```xml
<a:effectLst>
  <a:outerShdw blurRad="228600" dist="50800" dir="5400000" algn="ctr" rotWithShape="0">
    <a:srgbClr val="0F172A"><a:alpha val="7000"/></a:srgbClr>
  </a:outerShdw>
</a:effectLst>
```

### Physical Corner Radius Calibration

PowerPoint scales `ROUNDED_RECTANGLE` `adjustments[0]` relative to `min(width, height)`:

```python
adj = min(0.5, radius_in / max(1e-6, min(width_in, height_in)))
```

- Large container / white bento cards (`w >= 5.5"`): `r = 0.165"` (`12 pt`)
- Medium bento cards / pipeline cards (`2.5" <= w < 5.5"`): `r = 0.130"` (`9.5 pt`)
- Nested pills, callout banners, stat strips: `r = 0.095"` (`7 pt`)
- Progress bar tracks & fills: `r = 0.095"` (`0.42"–0.50"` tall) or `r = 0.060"–0.070"` (`0.22"–0.28"` slim bars), clamped for tiny bars (`min(r, w / 2)`)
- Stacked column top segment (`ROUND_2_SAME_RECTANGLE`): `adjustments[0] = min(0.5, 0.070 / min(w, h))`, `adjustments[1] = 0.0` (top-only rounded corners, zero seam shadow)

---

## 6. Typography Scale & Vietnamese Font Safety

| Role | Size (pt) | Weight | Color Token | Line Spacing |
|---|---|---|---|---|
| Hero Cover Title | `42` | Bold | `INK_ON_DARK_HERO` | `1.15` |
| Hero KPI Metric | `52–58` | Bold | Deep Semantic (`#C9440D`) | `1.02` |
| Content Slide Title | `28` | Bold | `INK_DARK` | `1.15` |
| Closing `THANK YOU` | `24` | Bold (+tracking) | `INK_ON_DARK_HERO` | `1.15` |
| Cover Subtitle | `18` | Regular | `INK_ON_DARK_BLUE` | `1.25` |
| Card Heading (`h2`) | `16.5` | Bold | Semantic Deep / `INK_DARK` | `1.20` |
| Nested Pill / Step Title | `14–15` | Bold | `INK_DARK` / Semantic Deep | `1.22` |
| Cover Eyebrow | `13.5` | Bold (Uppercase) | `INK_ON_DARK_MINT` | `1.20` |
| Body / Bullet / Table Cell | `13` | Regular + Bold lead-in | `INK_BODY` | `1.28` |
| Slide Breadcrumb | `11.5` | Bold | Active Section Deep Accent | `1.15` |
| Card Eyebrow | `10.5–11` | Bold (Uppercase) | Card Deep Accent | `1.15` |
| Chart Data Label / Caption | `11.5–12.5` | Bold / Regular | `INK_DARK` / `INK_MUTED` | `1.18` |

### Vietnamese Font Rules

- **Default Font:** `Segoe UI` (`0` missing glyphs across all 92 Vietnamese diacritics in `C:\Windows\Fonts`; 1:1 `Pillow` text-bbox matching with PowerPoint 16.0).
- **Safe Fallbacks:** `Calibri`, `Arial`, `Tahoma`, `Verdana`, `Noto Sans`.
- **Forbidden for Vietnamese:** `Century Gothic`, `Franklin Gothic`, `Trebuchet MS`, `Georgia` (missing 92 diacritics), and `Bahnschrift` (missing `ỷ`).
- Keep title line spacing `1.12–1.18` and body `1.25–1.32` with explicit `margin_top/bottom >= 0.04"` so stacked diacritics (`Ế`, `Ể`, `Ộ`, `Ầ`) and bottom dots (`ạ`, `ộ`, `ụ`) never clip or collide. Preserve full Vietnamese diacritics in uppercase eyebrows and headers.
