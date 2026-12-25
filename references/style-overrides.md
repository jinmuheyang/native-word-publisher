# Style Overrides & Prompt-Driven Typography (`--style-override` / `--set`)

Use `--style-override <partial.json>` and/or repeatable `--set key=value` flags on `nwp build` to match exact user typography requirements without editing full theme files. Sparse overrides deep-merge cleanly onto any built-in theme OR any user template (`--from-template`).

## Supported Human-Friendly Units

- **Chinese font sizes**: `初号` (42pt), `小初` (36pt), `一号` (26pt), `小一` (24pt), `二号` (22pt), `小二` (18pt), `三号` (16pt), `小三` (15pt), `四号` (14pt), `小四` (12pt), `五号` (10.5pt), `小五` (9pt), `六号` (7.5pt), plus `"12pt"`, `"10.5pt"`, or raw half-points (`24`).
- **Physical lengths**: `"2.54cm"`, `"31.8mm"`, `"1in"`, `"12pt"`, or raw twips (`1440`).
- **Line spacing**:
  - Multiplier (`auto`): `"1.5x"`, `"1.25x"`, `"1.5"`
  - Fixed exact leading (`exact`): `"exact:20pt"`, `"22pt"`, `"固定值20磅"`
  - Minimum leading (`atLeast`): `"atLeast:20pt"`, `"最小值20磅"`
- **First-line indent**: `2` or `"2字符"` (automatically converted to `200` hundredths of a character), `0` for none, or `body.first_line_indent: "0.74cm"` for physical indent.
- **Colors**: 6-digit hex (`"#1B365D"`, `"1B365D"`) or aliases (`black`, `ink`, `charcoal`, `slate`, `gray`, `navy`, `blue`, `red`, `crimson`, `burgundy`, `green`, `teal`, `amber`, `white`).

## Override Schema & Dot-Paths

| Section | Supported Keys |
|---|---|
| `page` | `size` (`A4`/`Letter`/`B5`/`A3`), `orientation` (`portrait`/`landscape`), `width`, `height`, `margins`, `margin_top`, `margin_bottom`, `margin_left`, `margin_right`, `header`, `footer`, `gutter`, `different_first_page`, `odd_even_headers`, `wide_bleed` |
| `body` | `font_cjk`, `font_latin`, `size`, `color`, `line_spacing`, `space_before`, `space_after`, `first_line_chars`, `first_line_indent`, `align` (`both`/`left`/`center`/`right`) |
| `headings` | Shared `font_cjk`, `font_latin`, `color`; per-level `headings.h1`..`headings.h4`: `font_cjk`, `font_latin`, `size`, `color`, `bold`, `italic`, `align`, `first_line_chars`, `space_before`, `space_after`, `line_spacing`, `page_break_before`, `style` (`plain`/`left_bar`/`bottom_rule`) |
| `table` | `style` (`booktabs`/`grid`/`minimal_rows`/`modern_tinted`/`business_clean`), `header_bg`, `header_text`, `header_bold`, `zebra_bg`, `border_color`, `border_strong_color`, `font_size`, `dense_font_size`, `threeparttable`, `wide_bleed` |
| `header_footer` | `header_left`, `header_center`, `header_right`, `header_even_left`, `header_even_center`, `header_even_right`, `header_rule` (`#HEX` or `none`), `footer_style` (`dash_number`/`page_of_total`/`plain_number`/`gov_dash_page`/`none`), `footer_align` (`left`/`center`/`right`), `size` |
| `callout` | `font_cjk`, `font_latin`, `size`, `bg`, `border`, `style` |
| `code` / `math` | `code.font_latin`, `code.font_cjk`, `code.size`, `code.color`, `code.bg`, `code.pill`; `math.font` |

## Example Commands

Starter JSON override: [examples/style_override_sample.json](../examples/style_override_sample.json).

```bash
# Quick CLI overrides for Chinese government/thesis spec
<skill_dir>/scripts/nwp build report.md \
  --set body.font_cjk=FangSong --set body.size=小四 --set body.line_spacing=exact:22pt \
  --set page.margin_top=2.54cm --set page.margin_left=3.18cm \
  --set headings.h1.size=三号 --set headings.h1.align=center \
  --set table.style=grid --set header_footer.footer_style=plain_number \
  --out report.docx

# Reusable JSON override file
<skill_dir>/scripts/nwp build report.md \
  --style-override style_override.json --out report.docx
```
