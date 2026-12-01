# Security policy / سیاست امنیتی

## Supported versions

The current maintained line is 2.x; previous versions are not promised security updates. This repository is an instruction and local calculation toolkit, not a hosted service or an access-controlled QMS.

## Reporting vulnerabilities

Use GitHub's [private vulnerability reporting](https://github.com/vahabnejati-sudo/excel-ai-skills/security/advisories/new) if enabled. If the private form is unavailable, open a public issue only to request a confidential reporting channel; do not post exploit details, credentials, proprietary spreadsheets, identifying employee data or affected customer records. No response-time guarantee is made.

Include affected version/commit, platform, reproducible minimal steps with synthetic data, impact and possible mitigation. Do not test against others' systems without permission.

## Safe deployment

Review code and dependencies before execution. Use trusted, reviewed versions; run with least privilege and isolated Python environments. Never publish API keys, SSH private keys, bank data, personnel records, product recipes or proprietary standards. Treat incoming spreadsheet contents as untrusted; avoid executing macros, external connections or embedded formulas from unknown sources. Sheet protection is for accidental edits, not access control. The generators and CI do not establish a complete security audit, regulatory compliance, or authorized release.

## فارسی

نسخه نگهداری‌شده ۲.x است. گزارش آسیب‌پذیری از مسیر خصوصی GitHub در صورت فعال بودن؛ در غیر این صورت فقط درخواست کانال خصوصی در Issue عمومی، بدون شرح حساس. نسخه، بازتولید با داده ساختگی، اثر و راهکار را ارائه کنید. اجرا با حداقل دسترسی و بررسی کد/وابستگی؛ رمز، کلید خصوصی و داده سازمانی منتشر نشود. حفاظت شیت کنترل دسترسی نیست و آزمون‌های پروژه گواهی امنیت نیستند.
