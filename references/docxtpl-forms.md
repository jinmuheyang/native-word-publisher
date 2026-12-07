# Fixed-Structure Word Forms (`docxtpl`)

Use `nwp fill` when an institution provides a `.docx` template already marked with Jinja2 placeholders (`{{ var }}`, `{%tr for ... %}`).

## 1. Template Placeholders (Jinja2 inside `.docx`)

- **Scalar field**: `{{ student_name }}`, `{{ title }}`
- **Table row loop**: put `{%tr for item in milestones %}` in the first cell of the template row, `{{ item.stage }}` / `{{ item.deliverable }}` in row cells, and `{%tr endfor %}` in the last cell.
- **Conditional paragraph**: `{%p if has_funding %}资助项目：{{ funding_id }}{%p endif %}`

## 2. Fill, Export, and Verify

```bash
<skill_dir>/scripts/nwp fill --template <form.docx> --data <data.json> --out <filled.docx>
<skill_dir>/scripts/nwp export <filled.docx> --pdf <filled.pdf> --embed-fonts
<skill_dir>/scripts/nwp verify <filled.docx> --pdf <filled.pdf> --preview-dir /tmp/nwp_preview --expect-fonts
```

Inspect every PNG under `/tmp/nwp_preview` via `read_file` to confirm table borders, text wrapping, and alignment stayed intact, then remove `/tmp/nwp_preview`.
