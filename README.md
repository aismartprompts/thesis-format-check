# thesis-format-check: a free Claude skill

Checks a thesis or dissertation Word file (`.docx`) against your graduate school's formatting rules and tells you what fails. **Read-only: it never changes your file.**

What it checks:

- margins in **every section** (merged chapters often disagree)
- page size (Letter or A4)
- body font size, and more than one body font
- line spacing, including spacing set as exact points
- whether chapter and section titles use real **Heading styles**
- an **automatic table of contents**
- page numbers, and **roman numerals** in the front matter
- leftover **tracked changes** and **comments**
- runs of empty lines used for spacing

It comes with presets for 23 universities: Texas A&M, UT Austin, Ohio State, Florida, Purdue, Penn State, Arizona State, Michigan, Illinois, UW–Madison, Georgia Tech, NC State, Florida State, Michigan State, Texas Tech, Iowa State, Rutgers, Minnesota, Toronto, UBC, Loyola Chicago, Michigan Tech and Manchester. For any other school, you pass the numbers from your own manual.

Each preset links to the university's official page and to a plain-English summary. **Your official manual is always the authority.**

## Install

**Claude (claude.ai or the desktop app):** download [`thesis-format-check.zip`](thesis-format-check.zip) from this repository. In Claude, go to **Customize > Skills > + > Create skill > Upload a skill** and choose that zip. Step-by-step with pictures: [How to add a skill to Claude](https://aismartprompts.com/thesis-formatter/guides/how-to-add-a-skill-to-claude.html?src=github).

**Claude Code:** copy the `thesis-format-check` folder into `~/.claude/skills/`.

Then ask Claude: *"Check my thesis formatting against the University of Toronto rules"* and attach your `.docx`.

## Run it yourself

```bash
pip install python-docx
python thesis-format-check/scripts/check_thesis.py --list-presets
python thesis-format-check/scripts/check_thesis.py thesis.docx --preset ubc
python thesis-format-check/scripts/check_thesis.py thesis.docx --left 1.5 --top 1 --right 1 --bottom 1 --min-pt 12 --spacing 2 --size letter --roman
```

## Other free tools

- [Free thesis format checker in your browser](https://aismartprompts.com/thesis-formatter/free-thesis-format-checker.html?src=github): nothing is uploaded.
- [Free Word thesis template](https://aismartprompts.com/thesis-formatter/free-thesis-template-word.html?src=github)
- [Step-by-step guides for Word](https://aismartprompts.com/thesis-formatter/guides/?src=github): page numbers, the table of contents, margins, spacing, landscape pages and blank pages.

## Want it fixed, not just checked?

[Thesis Formatter](https://aismartprompts.com/thesis-formatter/?src=github) is a paid Claude skill that applies your manual's formatting to the whole document without changing one word of your text. It gives you a report that proves it.

## License

MIT. Not affiliated with or endorsed by any university.
