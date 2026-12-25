# Jinja2 Word Forms (`docxtpl`)

Use `nwp fill` when an institution provides a `.docx` template already marked with Jinja2 placeholders (`{{ var }}`, `{%tr for ... %}`).

## 1. Template Placeholders

- **Scalar field**: `{{ student_name }}`, `{{ title }}`
- **Table row loop**: put `{%tr for item in milestones %}` in the first cell of the template row, `{{ item.stage }}` / `{{ item.deliverable }}` in row cells, and `{%tr endfor %}` in the last cell.
- **Conditional paragraph**: `{%p if has_funding %}资助项目：{{ funding_id }}{%p endif %}`

## 2. Fill & Complete

```bash
<skill_dir>/scripts/nwp fill --template <form.docx> --data <data.json> --out <filled.docx>
```

Then complete the **Export & Completion Gate** in [SKILL.md](../SKILL.md). During the visual audit, confirm zero raw `{{ ... }}` placeholders remain and table borders, text wrapping, and alignment stayed intact.
