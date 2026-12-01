# نصب اسکیل Excel AI Skills

[English](INSTALL.md) | [صفحه اصلی](README.fa.md)

## نصب Codex در ویندوز

در PowerShell اجرا کنید. این مسیر برای همه پروژه‌های حساب کاربری است؛ نام داخلی اسکیل عمداً حفظ شده:

```powershell
$root = Join-Path $env:USERPROFILE ".agents\skills"
$skill = Join-Path $root "excel-professional-master"
New-Item -ItemType Directory -Force -Path $root | Out-Null
if (Test-Path $skill) { throw "Skill directory exists; inspect/update it instead of overwriting." }
git clone --branch v2.0.0 --depth 1 https://github.com/vahabnejati-sudo/excel-ai-skills.git $skill
```

برای نصب فقط در یک پروژه، از مسیر پروژه دستور بالا را با `$root = Join-Path (Get-Location).Path ".agents\skills"` اجرا کنید. جلسه جدید Codex را باز کنید و از آن بخواهید اسکیل `excel-professional-master` را استفاده کند یا در صورت وجود از منوی اسکیل انتخاب کنید.

## macOS و Linux

```bash
mkdir -p "$HOME/.agents/skills"
git clone --branch v2.0.0 --depth 1 https://github.com/vahabnejati-sudo/excel-ai-skills.git "$HOME/.agents/skills/excel-professional-master"
```

## نصب با ZIP و سایر ابزارها

فایل ZIP اسکیل را از [Release](https://github.com/vahabnejati-sudo/excel-ai-skills/releases/tag/v2.0.0) دانلود و کل پوشه `excel-professional-master` را استخراج کنید. فایل SKILL.md باید مستقیم در پوشه باشد؛ فقط آن فایل را جدا نکنید. برای GitHub Copilot، Gemini CLI، Cursor و سایر ابزارهای سازگار با [Agent Skills](https://agentskills.io/specification)، مسیر یا قابلیت Import نسخه نصب‌شده را از راهنمای رسمی همان ابزار بررسی کنید. پشتیبانی خودکار در ChatGPT تحت وب یا همه نسخه‌ها تضمین نمی‌شود.

## ابزارهای اجرایی اختیاری

برای خواندن دستورالعمل‌ها نیاز به نصب وابستگی نیست. برای ساخت Excel به Python 3.10 به بالا، Node 20 به بالا با ICU و محیط محلی مجاز نیاز دارید. در پوشه اسکیل، ترجیحاً محیط مجازی پایتون:

```powershell
python -m pip install -r requirements.txt
node --test tests/calendar.test.mjs
python -m unittest discover -s tests -v
python scripts/audit_project.py
python scripts/build_enterprise.py enterprise.xlsx --lang fa --calendar jalali --year 1405 --scope "My site" --currency IRR
```

برای به‌روزرسانی ابتدا وضعیت تغییرات محلی را بررسی و نسخه پشتیبان تهیه کنید. نام پوشه داخلی را تغییر ندهید. فایل SHA256SUMS را با بسته دریافتی تطبیق دهید. فایل‌های Release نمونه خالی هستند؛ داده واقعی، حدود قانونی یا کلید دسترسی همراه آن‌ها نیست. [معماری](references/enterprise-architecture.md) و [محدودیت ممیزی](references/project-audit.md).
