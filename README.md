# pptx

Give a CLI agent a brief and get an editable 16:9 PowerPoint deck. The agent writes the content and designs the slides. A local Python script builds the presentation, including text boxes, grouped illustrations, native charts with embedded data, and speaker notes.

## Install from a Git URL

Open your project in a coding agent that can read Git repositories and run local commands. Replace `<repository-url>` with this repository’s clone URL and send:

```text
Install the pptx skill from <repository-url> in this project.
```

You need Git, Python 3.10 or later with `venv` and `pip`, and access to the repository and Python packages. Desktop PowerPoint is optional for previews.

### Instructions for the installing agent

For OpenCode, run both commands from the user’s project root. Use the URL from the request and a new temporary directory outside the project for `<checkout>`. Inspect [install.py](install.py) and the [requirements](skills/pptx/requirements.txt) before running the installer. Use `python3` if needed.

```sh
git clone --depth 1 -- "<repository-url>" "<checkout>"
python "<checkout>/install.py" --target . --setup
```

The installer copies [the skill](skills/pptx/) to `.agents/skills/pptx/` and [the `/pptx` command](commands/pptx.md) to `.opencode/commands/pptx.md`. It installs dependencies in `.agents/venvs/pptx/` and validates the four-slide Waterline example. It leaves the project’s `.venv` and global settings alone.

Confirm that validation passed and report the installation path. If a local file differs, stop and show the user the conflict. Only use `--force` with their approval. You can remove the temporary checkout after installation.

### Install just the skill

If you have `npx`, you can use the Skills CLI from the destination project. Choose your agent if prompted:

```sh
npx skills add "<repository-url>" --skill pptx --project
```

This route installs the `skills/pptx/` folder. The agent can set up Python dependencies on first use by following [SKILL.md](skills/pptx/SKILL.md). Use the Python installer above if you also want the OpenCode `/pptx` command. If your agent has its own skill installer, point it at `skills/pptx/` and include the entire folder.

## Create a deck with OpenCode

With a model configured in OpenCode, run:

```sh
opencode run "Use the pptx skill. Create six slides for new baristas on setting up a brew station. Draw a top-down diagram of the equipment and include trainer notes. Save the deck to output/brew-station.pptx."
```

In an interactive OpenCode session, use `/pptx`:

```text
/pptx Teach middle school students how to read a map in five slides. Draw a route from the school gate to the library. End with a navigation exercise.
```

Specify the language you want in the brief. The agent saves the `.pptx` and its `.json` source under `output/` by default. On Windows with desktop PowerPoint, it can also create a `.preview.jpg`. To request revisions, point the agent to the JSON. Manual edits in PowerPoint do not sync back to the JSON.

## Example decks

| Presentation | Design choice | Files |
|---|---|---|
| **Waterline** · 4 slides | Two shoreline sketches hold the beach in place and move the horizon to show how composition changes. | [PowerPoint](examples/waterline.pptx) · [Preview](examples/waterline.preview.jpg) · [JSON](skills/pptx/examples/waterline.json) |
| **A foldout menu for small tables** · 4 slides | The cover shows a folded sheet. The second slide opens it up to show which categories go where. | [PowerPoint](examples/foldout-menu.pptx) · [Preview](examples/foldout-menu.preview.jpg) · [JSON](skills/pptx/examples/foldout-menu.json) |

![Waterline: a shoreline, a two-stroke drawing exercise, two horizons, and a closing question](examples/waterline.preview.jpg)

## Build directly from JSON

The builder runs independently of the agent installation. Once the dependencies are installed, you can build from JSON and local images offline without Office or an AI account.

**Windows PowerShell**

```powershell
python -m venv .venv
$py = ".\.venv\Scripts\python.exe"
& $py -m pip install -r skills/pptx/requirements.txt
& $py skills/pptx/scripts/build.py skills/pptx/examples/waterline.json --check
& $py skills/pptx/scripts/build.py skills/pptx/examples/waterline.json -o output/waterline.pptx
```

**macOS or Linux**

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r skills/pptx/requirements.txt
.venv/bin/python skills/pptx/scripts/build.py skills/pptx/examples/waterline.json -o output/waterline.pptx
```

| Option | Effect |
|---|---|
| `-o deck.pptx` | Set the output path. By default the builder uses the input folder and filename stem. |
| `--check` | Validate the input and layout in memory without writing a deck. |
| `--preview` | Export a contact sheet through desktop PowerPoint on Windows. Use separately from `--check`. |
| `--force` | Replace existing output files. The default protects existing files. |

## Customize the slides

The [design guide](skills/pptx/references/design.md) explains how to turn subject matter into a visual, such as a route through a building or a comparison of two product screens. The [JSON reference](skills/pptx/references/format.md) covers eight layouts, including `canvas` for custom diagrams. Use `palette` for brand colors and `visual` for local PNG or JPEG images.

The examples use Impact, Georgia, and Arial on Windows. The builder looks for alternatives such as Liberation and DejaVu when those fonts are unavailable. Fonts are not embedded. Check the slides on the computer you plan to present from.

## Project files and Git

Edit `skills/pptx/` and `commands/pptx.md`. Only the 21 distribution files are committed: the installer, documentation, tests, skill source, command, and four example decks and previews. Git ignores the installed copies, local AI configuration, the `.codegraph/` index, virtual environments, caches, logs, credentials, generated output, and the release ZIP.

The builder clears the python-pptx template metadata. A deck carries only the title and the optional `author` from the JSON, dated at build time.

From a checkout or an extracted ZIP, run `python install.py --setup` to install in the current directory. Pass `--target "path/to/project"` to install in another existing directory. Omit `--setup` to copy only the skill and command. To update an installation, rerun the installer from the updated checkout with the same target. Review or back up local edits before adding `--force`.

## Tests

Run `python -m unittest discover -s tests -v` with the project environment active. See [verification results](VERIFICATION.md) for the tested platform, visual checks, and limits.
