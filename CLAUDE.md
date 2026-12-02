# Claude Instructions

Claude Code reads this file automatically.
The shared agent instructions live in `AGENTS.md` and are imported here:

@AGENTS.md

## Project Skills

Use the project skills specified in `AGENTS.md`.

Prefer the corresponding skills under `.claude/skills/`.
If a required skill is unavailable there, fall back to
its counterpart under `.agents/skills/`, if available.

Never load both copies of the same skill simultaneously.
Resolve all references and scripts relative to the selected
skill directory.

If no copy of a required skill is accessible, explicitly
report this limitation. Never invent its instructions or
claim compliance with an unread skill.
