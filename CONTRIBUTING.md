# Contributing / مشارکت

Thank you for improving Excel AI Skills. English and Persian contributions are welcome.

1. Open an issue with the objective, affected module and reproducible evidence; use synthetic or redacted data.
2. Fork the repository and create a focused branch from main. Keep the internal skill ID and existing metric IDs stable; document a migration if changes are essential.
3. For a new KPI, define unique namespaced ID, bilingual labels, business purpose, scope, grain, numerator, denominator, aggregation, unit, direction, evidence, owner and threshold policy. Cite relevant official sources; do not reproduce copyrighted standards or invent legal thresholds.
4. For workbook changes, preserve data/formulas and compatibility; add independent numeric and structural regression tests. Verify in target Excel if available; report what was not tested.
5. Run:
```bash
python -m pip install -r requirements.txt
node --test tests/calendar.test.mjs
python -m unittest discover -s tests -v
python scripts/audit_project.py
```
6. Submit a PR with change summary, scope, test outputs, example using synthetic data, limitations and migration notes. All code is contributed under the repository's MIT license. Do not post company data, credentials, private spreadsheets or proprietary standard tables.

## فارسی
ابتدا Issue با هدف و نمونه قابل تکرار؛ شاخه مستقل از main؛ شناسه‌های پایدار؛ شاخص با تعریف، واحد، صورت/مخرج، روش تجمیع، شاهد و مرجع؛ تست مستقل و ساختاری؛ PR با نتایج آزمون و محدودیت. داده واقعی شرکت، رمز و استاندارد دارای حق نشر منتشر نشود. مجوز مشارکت MIT است.

[Architecture](references/enterprise-architecture.md) · [Audit](references/project-audit.md) · [Security](SECURITY.md)
