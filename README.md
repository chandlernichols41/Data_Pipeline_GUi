# Data Pipeline GUI

A unified tkinter desktop application for running multiple behavioural data processing pipelines with optional REDCap database upload. Designed for longitudinal research studies where the same data workflow runs repeatedly across participants and time points.

## Features

- **Three integrated pipelines** in a single tabbed interface:
  - **Hamberger Naming Task (HNT)** — scores raw naming `.txt` files per participant, writes scored result files and a combined Excel summary
  - **Self-Paced Reading (SPR)** — cleans and processes raw reading time files, writes per-participant results and a merged summary
  - **PsyToolKit Executive Function** — parses Stroop, Flanker, Go/No-Go, and Pattern Comparison task data from a master CSV

- **REDCap integration** — each pipeline has an upload toggle; a global environment switcher with a colour-coded banner lets you target the test or production database, with a confirmation dialog required before any live write

- **Drag-and-drop support** — drop files or folders directly onto path fields (requires `tkinterdnd2`)

- **Threaded execution** — pipelines run in a background thread so the GUI stays responsive; live stdout/stderr is streamed to a colour-coded log panel

- **REDCap Compare tab** — fetches all records from both environments and diffs them field by field in a sortable, filterable table; mismatches are colour-coded and exportable to Excel or CSV

## Setup

### 1. Install dependencies

```bash
pip install -r requirements.txt
# Optional — enables drag-and-drop:
pip install tkinterdnd2
```

### 2. Configure REDCap credentials

Easiest way: launch the app and click **⚙ REDCap Settings** in the header (it
also opens automatically on first run if no credentials are configured yet).
Fill in the API URL and both tokens and click Save — this writes
`redcap_config.txt` for you and takes effect immediately, no restart needed.

You can also create the file by hand instead:

```bash
cp redcap_config.txt.example redcap_config.txt
```

Edit `redcap_config.txt`:

```
redcap_api_url=https://redcap.yourinstitution.edu/api/
test_token=YOUR_TEST_PROJECT_TOKEN
production_token=YOUR_PRODUCTION_PROJECT_TOKEN
```

**Never commit `redcap_config.txt`** — it is listed in `.gitignore`. The app
runs fine with no credentials configured; REDCap upload is simply unavailable
until you set them (the REDCap Target bar's Local Only mode reflects this).

### 3. Place companion pipeline scripts

The GUI dynamically loads the following pipeline scripts at runtime. They must exist at these paths relative to `pipeline_gui.py`:

| Pipeline | Expected path |
|---|---|
| Hamberger (HNT) | `ABCHamberger/Hamberger_code/Hamberger_raw_to_results_wAPI.py` |
| Self-Paced Reading | `ABCself_paced_reading/SPR_code/spr_pipeline_wAPI.py` |
| PsyToolKit | `ABC_Psytoolkit_March/Psytoolkit_code/updated_psytoolkitparser_chandler.py` |

### 4. Run

```bash
python pipeline_gui.py
```

## How it works

The GUI uses `importlib.util` to load each pipeline script as a module at runtime, injects the correct REDCap token and input/output paths, then calls the pipeline's `main()` or `run_pipeline()` entry point in a daemon thread. `sys.stdout` and `sys.stderr` are temporarily redirected to a `_Tee` object that forwards output to the GUI log widget via `tk.after()` for thread-safe UI updates.

The REDCap token is never stored in the source — it is read from `redcap_config.txt` at startup and passed to each pipeline module via `mod.REDCAP_API_TOKEN`. If REDCap upload is disabled, the module's `import_to_redcap` function is replaced with a no-op lambda so pipelines run identically with or without upload.
