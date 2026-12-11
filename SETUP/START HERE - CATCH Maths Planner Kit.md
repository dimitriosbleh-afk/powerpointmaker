# START HERE - CATCH Maths Planner Kit

Everything needed to make CATCH maths planners (deck + Resources PDFs) with Claude Code on
any Windows computer, under any Anthropic account. It makes the same planners as the original
computer: the example weeks were rebuilt from this folder and matched the originals exactly.

## 1. Copy the folder

Copy the whole `CATCH Maths Planner Kit` folder from the USB to the Desktop (not run from the
USB - it is slow and the builds write a lot of files). Keep the folder name and everything
inside it.

## 2. Install the tools (once per computer)

Everything is in the `SETUP` folder:

1. **Python 3.12** - run `SETUP\installers\python-3.12.10-amd64.exe`. On the first screen tick
   **"Add python.exe to PATH"**, then Install Now.
2. **Node.js** - run `SETUP\installers\node-v24.15.0-x64.msi` and accept the defaults.
3. **Python packages** - double-click `SETUP\INSTALL.bat`. It installs the exact package
   versions from the USB (no internet needed) and then checks the computer.
4. **LibreOffice** (used to turn slides into pictures so Claude can check them) - install from
   https://www.libreoffice.org/download/ into the default location.
5. **Claude Code** - install it and sign in with your own Anthropic account
   (https://claude.com/claude-code).

Then run `python SETUP\check_setup.py` from the kit folder. It should end with
"Everything is ready." If it lists something missing, it says how to fix it.

The Node packages are already inside the folder (`node_modules`), so there is nothing to install
for Node beyond step 2.

## 3. Make a planner

1. Open a terminal **in the kit folder** (in File Explorer, open `CATCH Maths Planner Kit`,
   right-click an empty space, "Open in Terminal") and type `claude`.
   Claude Code automatically reads `CLAUDE.md` in this folder, which tells it where everything
   is and what the school expects.
2. Open `IMPORTANT\CATCH MATH LESSON PROMPT.md` and scroll to the very bottom. Copy the short
   form under the `END OF CATCH PROMPT. SHIFT CLICK HERE.` line into your own document and
   replace each `XYZ` with your own words (leave `XYZ` on any line you have nothing for).
3. Copy the prompt from its very top down to that `END OF CATCH PROMPT` line, paste it into
   Claude Code, paste your filled-in form straight after it, and press Enter.
4. The finished deck and its `Resources` folder appear in `output\<week folder>\`.

## What is in the folder

| Folder | What it is |
|---|---|
| `IMPORTANT\` | The CATCH prompt, the fluency tracker log, the review panel, MEGA_PROMPT (referenced by the panel) |
| `templates\` | The school's CATCH template deck the planners are built into |
| `reference\` | VTLM 2.0 guides and the DCE Maths Instructional Model Overview |
| `builds\` | The build code: shared CATCH frames, the four model weeks, every 2026 unit's visuals |
| `scripts\` | Checks: deck gate, DCE audit, fluency tracker, slide rendering |
| `assets\` | CATCH icons, material pictures, map icons |
| `output\` | Finished model weeks, intro decks, fluency scope and sequences, and every 2026 CATCH week |
| `claude-notes\` | What Claude learned building these planners (school feedback, preferences, gotchas) |
| `SETUP\` | Installers, offline Python packages, `check_setup.py` |
| `node_modules\` | Node packages (already installed) |

## Good to know

- **Fluency tracker:** `IMPORTANT\CATCH Fluency Tracker.json` records which fluency rows each
  class has been taught. This copy is separate from the original computer's, so use a class code
  that only this computer tracks, and never edit the file by hand.
- **Fonts:** the worksheets use Arial and Calibri (already on Windows).
- Keep the folder on a local drive (Desktop or Documents). OneDrive-synced folders can lock files
  mid-build.
