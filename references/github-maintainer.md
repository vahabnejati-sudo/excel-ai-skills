# Repository maintenance / نگهداری مخزن

## Social preview
Download social-preview-1280x640.png from the [release](https://github.com/vahabnejati-sudo/excel-ai-skills/releases/tag/v2.0.0); in GitHub Settings → General → Social preview → Edit → Upload an image. The file is 1280×640 and is validated below 1 MB by release packaging. The source is [SVG](../assets/branding/social-preview.svg). Uploading the SVG to the repository is not the same as setting the repository social preview.

## Main protection
Open [branch settings](https://github.com/vahabnejati-sudo/excel-ai-skills/settings/branches), create a branch protection rule for main (or an active branch ruleset targeting the default branch). Require a pull request, require status checks and select the existing GitHub Actions job `test` from Skill checks. Require branches to be up to date before merging, disallow force pushes and deletions, require conversation resolution. Enforce for administrators / no bypass if appropriate. For a single maintainer use zero required approvals unless an independent reviewer is available; otherwise at least one. Do not require the one-shot release publishing job, because it is skipped on ordinary pull requests. If using a merge queue, add merge_group trigger before requiring checks. Confirm rule is Active, not Evaluate.
This is an administrative action, not applied merely by committing this document. Verify Settings and test via a feature-branch PR. [GitHub official docs](https://docs.github.com/en/repositories/configuring-branches-and-merges-in-your-repository/managing-protected-branches/managing-a-branch-protection-rule).

## Release
The v2.0.0 publication job is explicitly tied to a single main push commit message and runs only after Skill checks succeeds. It downloads the exact run's blank workbooks, builds a skill ZIP with the stable folder name, validates the PNG, writes checksums, and creates a release with assets. It does not overwrite an existing tag/release. Future releases require explicit maintainer authorization, a new version and updated workflow. Do not grant release write permissions to ordinary PR jobs.

## Security and community
Enable private vulnerability reporting in Security and quality if available. Keep Issues open, use the templates, and do not request confidential production data. Use review and branch checks rather than accepting arbitrary external code.

فارسی: تصویر از Release دانلود و دستی در General ثبت شود؛ حفاظت main از Settings/Branches یا Rulesets با PR، موفقیت job test، به‌روز بودن شاخه و جلوگیری از حذف/force push. برای مخزن تک‌نفره تأیید اجباری مستقل نگذارید مگر بازبین وجود داشته باشد. وضعیت فعال بررسی شود. انتشار خودکار فقط پس از آزمون و برای کامیت مشخص انجام می‌شود؛ دسترسی نوشتن به PR معمولی داده نشده است.
