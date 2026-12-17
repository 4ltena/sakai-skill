# sakai-skill

[English](README.md) | [日本語](README.ja.md)

An Agent Skill for designing, researching, drafting, formatting and reviewing modern Japanese literature fieldwork deliverables (A4 reports, A5 literary guidebooks and vertical reading sheets) under `sakai` evaluation criteria.

## What it does

- Structure a five-stage literary fieldwork argument connecting textual close reading, on-site fieldwork with photo evidence, historical and modern map comparison, and book-based cultural or urban-history research.
- Keep interpretation at a thoughtful, slightly high-level student standard grounded in concrete sentences, street-level observations and historical books, avoiding esoteric critical-theory jargon.
- Guide primary-source and book discovery using chaining, origin tracing, counter-interpretation checks and verbatim quote verification adapted from `imozuru` ([imozuru-research.md](skills/sakai-skill/references/imozuru-research.md)).
- Refine Japanese academic prose by balancing standard Sino-Japanese (`漢語`) terms and supple native Japanese (`和語`) verbs, removing spoken fillers, pause commas and AI-like metaphors while retaining literary compounds suited to novel appreciation ([prose-refinement.md](skills/sakai-skill/references/prose-refinement.md)).
- Apply white backgrounds (`#FFFFFF`), black text (`#000000`) and neutral gray shading as the base palette, allowing up to a few calm accent colors (default up to 3, expandable when specified by the assignment or user) while avoiding neon colors unless explicitly requested, and preserving original colors in fieldwork photographs and historical maps.
- Check submission filenames against assignment instructions and saved private user rules, omit unsolicited AI-use disclosures, verify human-only author metadata and align internal/filesystem modification times (with an approximate 30-minute initial-creation offset convention for newly created files).
- Record verification methods, evidence and unverified items in a separate working checklist ([verification-checklist.md](skills/sakai-skill/templates/verification-checklist.md)).

The skill prepares and checks deliverables locally. Submission or publication requires separate user authorization.

## Use the skill

Install the [skills/sakai-skill](skills/sakai-skill) directory in a client that supports Agent Skills (for example, `~/.agents/skills/sakai-skill` or `<workspace>/.agents/skills/sakai-skill`). Invoke `$sakai-skill` when planning, writing or reviewing a `sakai` literature report or guidebook.

Run the bundled draft and `.docx` checker (Python 3.10+ standard library only):

```bash
python3 skills/sakai-skill/scripts/check_draft.py path/to/draft.md
python3 skills/sakai-skill/scripts/check_draft.py path/to/report.docx
```

Keep private filename rules and working verification checklists outside this repository, the installed skill directory and final submission packages, as described in [SKILL.md](skills/sakai-skill/SKILL.md).

## License

No license has been selected for this repository.
