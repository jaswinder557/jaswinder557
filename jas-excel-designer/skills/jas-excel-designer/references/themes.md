# Themes

The hex values live in `scripts/xlsx_style.py` (`THEMES`). Pick a theme by purpose and reader. If the user's brand colours are given, make a new theme from them: brand colour as `primary`, a lighter partner as `accent`, then derive `light` (about 92% tint) and `mid` (about 80% tint).

| Theme | Feel | Use for | primary / accent |
|---|---|---|---|
| corporate | Calm navy and blue | Board packs, bank or investor models, client reports | 1F3864 / 2E75B6 |
| ocean | Fresh teal and cyan | Dashboards, personal finance, SaaS metrics | 0B4F6C / 01BAEF |
| emerald | Green, growth | Sales, savings, farm or health trackers, ESG | 1B5E20 / 43A047 |
| sunset | Warm red-orange | Marketing, events, restaurant or retail | 7B2D26 / F46036 |
| royal | Purple | Education, HR, creative studios, premium | 3C1A78 / 7E57C2 |
| festive | Magenta and saffron | Weddings, Diwali or festival budgets, party planners, school events | 8E1B5A / FF6F00 |
| mono | Greys | Printing in black and white, formal audits, legal schedules | 212121 / 455A64 |
| midnight | Slate with neon accents | Tech, project or product dashboards, modern look | 0F172A / 38BDF8 |

## Colour rules (all themes)

- **Status colours mean one thing everywhere:** good = green, bad = red, warn = amber. Never use them for decoration.
- **Input cells:** cream fill (`input`) with blue text. **Formulas:** black text, no fill (or the zebra band). **Totals:** `mid` fill, bold, `dark` text, a medium line above and a double line below.
- At most **one** strong colour per area. Headers use `primary`; the accent goes only on KPI values, highlights and the first chart series.
- Zebra bands use `light` only, never two strong colours.
- Gridlines are off on presentation sheets (Dashboard, README, Inputs) and on for raw data sheets if the user prefers.
- Chart series follow `series` in order, so the same category gets the same colour on every chart. Keep a category's colour fixed when it appears in several charts.
- Text on a coloured fill: white on `primary`/`accent`/status colours, `dark` on `light`/`mid`.
- Contrast check: body text is never lighter than 595959 on white.
- For colour-blind safety, never let red vs green be the only signal: add an icon, sign (+/-) or word ("Over", "Under").

## Fonts and sizes

- One font family per workbook (Calibri by default; Aptos or Segoe UI if the user has Office 365 and wants a modern look).
- Title 18 bold, section labels 12 bold, headers 11 bold white, body 10, notes 9 italic grey, KPI values 20 bold.
- Row height: title 34, header 22, KPI value 38.
