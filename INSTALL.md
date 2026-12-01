# Install Excel AI Skills

[راهنمای فارسی](INSTALL.fa.md) | [Home](README.md)

## Codex (Windows PowerShell)

Use Git and a current Codex client supporting Agent Skills. The stable internal name and folder is **excel-professional-master**, even though the repository name is excel-ai-skills.

**User-wide installation** (all projects):
```powershell
$root = Join-Path $env:USERPROFILE ".agents\skills"
$skill = Join-Path $root "excel-professional-master"
New-Item -ItemType Directory -Force -Path $root | Out-Null
if (Test-Path $skill) { throw "Skill directory exists; inspect/update it instead of overwriting." }
git clone --branch v2.0.0 --depth 1 https://github.com/vahabnejati-sudo/excel-ai-skills.git $skill
```

For project-only installation run from the project root, using `$root = Join-Path (Get-Location).Path ".agents\skills"` instead. Start a new Codex session; ask it to use `$excel-professional-master` or choose the skill in the client UI if offered. [Codex skill directory guidance](https://developers.openai.com/api/reference/cli).

## Codex (macOS/Linux)

```bash
mkdir -p "$HOME/.agents/skills"
git clone --branch v2.0.0 --depth 1 https://github.com/vahabnejati-sudo/excel-ai-skills.git "$HOME/.agents/skills/excel-professional-master"
```

For project-only installation, use `.agents/skills/excel-professional-master` within the target project. Do not overwrite an existing modified directory.

## Install from ZIP or other Agent Skills clients

1. Download the named skill ZIP from [Release v2.0.0](https://github.com/vahabnejati-sudo/excel-ai-skills/releases/tag/v2.0.0), or use Git.
2. Extract the entire `excel-professional-master` folder; `SKILL.md` must be directly inside it. Keep references, assets, scripts and tests.
3. For GitHub Copilot, Gemini CLI, Cursor or other clients that support [Agent Skills](https://agentskills.io/specification), use the client's documented skill import or discovery directory. Paths and support vary by version. Do not assume ChatGPT web automatically loads a repository as an installed skill.
4. Restart the session and verify the skill is discoverable. For a client that cannot load skills, use SKILL.md and relevant references as instructions; no automatic loading or local file execution is implied.

## Optional executable helpers

No dependencies are needed for reading instructions. For XLSX generators and date helpers, install Python 3.10+, Node 20+ with full ICU and Git. In a local environment you authorize, run from the skill directory:

```bash
python -m pip install -r requirements.txt
node --test tests/calendar.test.mjs
python -m unittest discover -s tests -v
python scripts/audit_project.py
python scripts/build_enterprise.py enterprise.xlsx --lang fa --calendar jalali --year 1405 --scope "My site" --currency IRR
```

Use a virtual environment if possible. Review files and permissions before running untrusted code. No keys, accounts or proprietary data are required. Review [architecture](references/enterprise-architecture.md) and [audit limitations](references/project-audit.md).

## Updates

Keep the installed folder name. For a Git checkout, inspect `git status` before switching to a newer release tag; do not discard changes. For a ZIP install, back up local changes and replace with a fresh verified package. Source archives contain code; template bundles contain blank XLSX files. Validate the provided SHA256SUMS file against trusted release assets. A checksum detects corruption, not trust in the publisher.
