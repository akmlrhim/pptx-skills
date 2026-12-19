# Verification: pptx

Tested on Windows with Python 3.12, python-pptx 1.0.2, Pillow 13.0.0, and desktop PowerPoint 16.0. All nine tests passed with `python -m unittest discover -s tests -v`.

## Installation and output

| Check | Result | Evidence |
|---|---|---|
| Git staging | PASS | A `git add .` simulation in a temporary repository staged exactly 21 files: the installer, documentation, tests, the skill source, the command, and the four example decks and previews. It staged no local AI folders, virtual environments, caches, logs, credentials, generated output, or release ZIP. |
| Secret scan | PASS | `detect-secrets` ran 27 detectors over the staged files and the XML inside both example decks. It reported no findings. A separate text scan found no email addresses, credentials, local IPs, or absolute user paths. |
| Deck metadata | PASS | Both example decks previously carried the python-pptx template’s default editor name and 2013 dates. The builder now clears the editor, sets the author only from the brief, and dates the file at build time. A test checks that the template identity never returns. |
| Install from a Git URL | PASS | A shallow clone from a local `file://` URL supplied `install.py`. Running it with `--target . --setup` installed into a separate project with spaces in its path. After removal of the clone, the installed builder produced all four Waterline slides. |
| Python environment | PASS | Two setup runs validated the example. The dedicated environment passed `pip check`. The installer left the project’s existing `.venv` intact and refused to reuse an unrelated directory. |
| Local edits | PASS | The installer preserved a modified skill file and reported the conflict. An explicit `--force` restored the bundled copy. |
| OpenCode registration | PASS | In the destination project, OpenCode listed `pptx` from `.agents/skills/pptx/SKILL.md` and the `/pptx` command after installation. |
| Skills CLI | PASS | `npx skills add` with `--skill pptx --project` found one skill at a local Git URL. The installed builder produced the foldout menu deck using an existing Python environment. This route omitted the OpenCode command. |
| Documentation | PASS | All 17 relative links in the Markdown files resolved. The README includes a project installation prompt and explains which installer provides `/pptx`. |
| CLI and rendering | PASS | The builder produced two example decks. PowerPoint opened and exported all eight slides. The CLI also passed its validation, file protection and overwrite tests. |
| Editable output | PASS | The round-trip tests checked text boxes, grouped illustrations and notes. The workshop chart in the JSON reference retained its embedded `.xlsx` file and values of 3, 18, 7 and 2 minutes. |
| English content | PASS | The saved titles, slide copy, citations and speaker notes matched the English JSON. The command description, CLI help and validation messages use English. |
| Invalid inputs | PASS | Tests rejected missing chart sources, nonnumeric values, text overflow, low contrast, overlapping text boxes and image paths outside the input folder. |

## Visual review

The examples keep their original subjects and artwork. Each design uses a single accent and static slides for print and projection. Energy describes visual emphasis, rhythm describes layout variation, and motion 1 means static here.

| Deck | Result | Direction and evidence |
|---|---|---|
| [Waterline](examples/waterline.preview.jpg) | PASS | Energy 1, rhythm 3, motion 1. Serif titles and open space leave room to study the horizon. Teal water and a yellow sun stay recognizable across both sketches. |
| [A foldout menu for small tables](examples/foldout-menu.preview.jpg) | PASS | Energy 2, rhythm 3, motion 1. Bold category names sit inside connected panels. The dark outer covers distinguish the ends of the sheet from the green menu sections. |

| Review criterion | Result | Evidence |
|---|---|---|
| Readability | PASS | Both examples passed the builder’s text contrast and box checks. The exported previews were inspected for cropped titles, line breaks and artwork covering text. |
| Content and sources | PASS | The sketching schedule explicitly labels its times as examples. The two strokes are a drawing constraint. The menu describes a proposed test. No slide claims measured outcomes or quotes a fictional customer. |
| Composition | PASS | Waterline pairs sketches for direct comparison. The menu proposal unfolds into a panel diagram. Each deck ends with a specific task: share an observation or approve a test print. |

## Limits

The Git tests used local repositories. They did not cover a hosted URL, remote authentication, a model interpreting the installation prompt, other agents, macOS, or Linux. Automatic checks cannot verify sources or detect every chart-label collision or obstruction from artwork. Inspect new decks before presenting.
