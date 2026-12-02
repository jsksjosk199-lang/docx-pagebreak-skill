# Word/WPS monthly-report page-break repair — Agent Skill

[简体中文](README.md) · [Skill instructions](docx-pagebreak/SKILL.md) · [Apache-2.0 license](LICENSE)

[![Regression checks](https://github.com/jsksjosk199-lang/docx-pagebreak-skill/actions/workflows/ci.yml/badge.svg?branch=main&event=push)](https://github.com/jsksjosk199-lang/docx-pagebreak-skill/actions/workflows/ci.yml) · Python 3.12 · Linux / Windows

Repair misplaced manual page breaks, overlapping table headings and unwanted blank-page candidates in Chinese Word/WPS monthly reports. Install the Skill manually in Codex and provide your own formatting rules, or run the included read/repair helper directly.

The helper is intentionally narrow: automatic repair supports uniquely identified, separate tables headed **本月完成工作 / 下月工作计划 / 问题复盘与总结** (completed work / next month's plan / retrospective). It refuses ambiguous boundaries or unsupported structures rather than guessing, and it writes a new file instead of overwriting the original.

## Quick synthetic demo (no personal documents)

```sh
git clone https://github.com/jsksjosk199-lang/docx-pagebreak-skill.git
cd docx-pagebreak-skill
python -m pip install -r requirements.txt
python examples/run_demo.py
python -m unittest discover -s tests -v
```

The demo creates disposable, invented monthly-report content, inspects a misplaced page break, applies both supported repairs, inspects the result and verifies the original document hash is unchanged. It deletes these temporary demo files on exit.

On 2026-12-02, the public helper's **5/5 regression tests passed** in Python 3.12.16 with python-docx 1.2.0 using only synthetic documents. This checks the DOCX structure; it is not a visual rendering test in Word/WPS.

## Use the Skill

Copy the `docx-pagebreak` folder (not the whole repository) into your own Codex skills directory; see [installation](README.md#安装到-codex). Then ask: “Use docx-pagebreak to fix the page breaks in my monthly report. Preserve every other format and the original document.”

For the standalone helper:

```sh
python docx-pagebreak/scripts/section_breaks.py inspect original.docx
python docx-pagebreak/scripts/section_breaks.py repair original.docx --out repaired.docx --boundaries both
```

Read the inspection result first, and do not use automatic repair for unsupported boundaries. Inspect the edited document in the target Word/WPS application. Never upload real monthly reports, student names, private Word documents or local credentials to a public repo.

If the workflow helps you, a GitHub Star is welcome. Please share only synthetic or redacted reproduction steps in [Issues](https://github.com/jsksjosk199-lang/docx-pagebreak-skill/issues).
