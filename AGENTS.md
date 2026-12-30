# AGENTS.md

Instructions for agents installing, updating or maintaining this skill. The human-facing page is `README.md`.

- Skill name: `chinese-thesis-writing`
- Skill root in this repo: `skills/chinese-thesis-writing/` (entry point `SKILL.md`; `references/`, `assets/`, `scripts/` are loaded on demand)
- The rules govern Chinese prose, so everything inside the skill root is in Chinese. Talk to the user in Chinese.

## Install

Do every step yourself; the user should not have to run anything.

1. Fetch into a temp dir: `git clone --depth 1 https://github.com/Leooooooh/chinese-thesis-writing`. Without git, download `https://github.com/Leooooooh/chinese-thesis-writing/archive/refs/heads/main.zip`.
2. Copy the whole `skills/chinese-thesis-writing/` directory into one skills directory. Default to user scope; use workspace scope when the user asks for it.

   | Host | User scope | Workspace scope |
   | --- | --- | --- |
   | Codex | `~/.agents/skills/` | `<workspace>/.agents/skills/` |
   | Claude Code | `~/.claude/skills/` | `<workspace>/.claude/skills/` |
   | Claude Code, as plugin | `/plugin marketplace add Leooooooh/chinese-thesis-writing`, then `/plugin install chinese-thesis-writing@chinese-thesis-writing` | n/a |
   | Claude on the web | zip `skills/chinese-thesis-writing/` by itself; the user uploads it under Settings, Skills | n/a |
   | Other hosts | wherever the host discovers `SKILL.md` directories | same |

3. Verify: every file matches the source byte for byte (ignore line endings). The last line of the installed `SKILL.md` carries the version.
4. Hand over in the same turn. Read the installed `SKILL.md` from disk and send the greeting required by its section 1, then stop and wait. This applies to every scope, including workspace installs, and even if the host only lists new skills after a restart: keep following the file you just read. Do not report file counts, paths, hashes, invocation syntax or "available next turn".

## Update

1. Find the existing copy (check both scopes). Installed as a plugin: run `claude plugin marketplace update chinese-thesis-writing` and `claude plugin update chinese-thesis-writing@chinese-thesis-writing`; do not add a second copy.
2. Otherwise move the old directory out of the skills directory as a backup, then install fresh at the same scope. Never merge old and new files.
3. Leave `~/.chinese-thesis-writing/` alone: it holds the user's own logo and declaration text.
4. Tell the user, in one short sentence, which version is now installed.

## Runtime

- Python 3.8+. Core scripts are stdlib only. Optional: Pillow (`fit_image.py`, `shrink_docx.py`), Pillow and numpy (`check_figures.py`), numpy and matplotlib (`figstyle.py`), PyMuPDF (`check_pages.py`).
- `*.ps1` need Windows with desktop Word; `mathtype.ps1` also needs MathType.
- `scripts/gate.py` and `gate.ps1` lock the drawing and typesetting scripts until `过程/开工记录.md` holds the agreed plan and the user's own words of approval. A locked script exits with code 3. Go back and discuss; never edit the lock or invent the approval.
- Install packages only after the user agrees.

## Maintenance

- "Discuss first, write after approval" is stated once, at the top of `SKILL.md`. Do not restate it elsewhere.
- Rules state only what must or must not be done. Merge into an existing rule before adding a new one.
- `assets/*.docx` are generated: edit `scripts/make_template.py`, `scripts/make_report_template.py` or `scripts/wordkit.py` and regenerate.
- Bump the version in the last line of `SKILL.md`, in `README.md` and in `.claude-plugin/plugin.json` together.
- Never commit anything that identifies a person, a research group or an unpublished project, including Office metadata and examples.
