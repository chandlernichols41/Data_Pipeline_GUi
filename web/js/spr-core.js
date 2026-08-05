/*
 * Pure-logic port of the SPR scoring algorithm from
 * ABCself_paced_reading/SPR_code/spr_pipeline_wAPI.py (analyze_subject +
 * preprocess_file). No REDCap code is ported — this file only computes
 * metrics from raw trial text, entirely in memory, entirely client-side.
 *
 * Kept as a separate, dependency-free module so it can be unit-checked
 * against the Python output independently of the page/UI wiring.
 */

const MERGED_COLUMNS = [
  "subjID", "date",
  "Overall Accuracy",
  "SR Accuracy", "OR Accuracy",
  "SR Subj RT", "SR RC RT", "SR MC RT", "SR MOD RT", "SR Q RT",
  "OR Subj RT", "OR RC RT", "OR MC RT", "OR MOD RT", "OR Q RT",
];

function nanmean(values) {
  return values.length ? values.reduce((a, b) => a + b, 0) / values.length : NaN;
}

// Python's round(x, 3) uses round-half-to-even, not round-half-away-from-zero
// (JS's Math.round default). This matters here: accuracy is a mean of 0/1
// trials, so exact ties like 13/16 = 0.8125 come up routinely with common
// trial counts (power-of-2 denominators) and must round the same way the
// desktop pipeline does, or the two tools disagree on real participant data.
function round3(v) {
  if (Number.isNaN(v)) return NaN;
  const scaled = v * 1000;
  const floor = Math.floor(scaled);
  const diff = scaled - floor;
  const rounded = Math.abs(diff - 0.5) < 1e-9
    ? (floor % 2 === 0 ? floor : floor + 1)  // exact tie -> round to even
    : Math.round(scaled);
  return rounded / 1000;
}

// Mirrors str(value) as used by write_merged()'s CSV fallback: lowercase
// "nan" for not-a-number, otherwise the plain numeric/string representation.
function fmtCsv(v) {
  if (typeof v === "number" && Number.isNaN(v)) return "nan";
  return v === undefined || v === null ? "" : String(v);
}

// pathlib.Path(name).stem — strip only the final extension.
function stemOf(filename) {
  const idx = filename.lastIndexOf(".");
  return idx > 0 ? filename.slice(0, idx) : filename;
}

function strictInt(s) {
  return /^-?\d+$/.test(s) ? parseInt(s, 10) : NaN;
}

function strictFloat(s) {
  return s !== "" && !Number.isNaN(Number(s)) ? Number(s) : NaN;
}

/**
 * Port of _parse_trial(): one tab-delimited trial line -> trial object, or
 * null if the line doesn't match the expected 13-field format.
 */
function parseTrialLine(line) {
  const fields = line.split("\t");
  if (fields.length !== 13) return null;

  const trialNum = strictInt(fields[0]);
  const subjRT   = strictFloat(fields[2]);
  const RC       = fields[3].trim();
  const RCRT     = strictFloat(fields[4]);
  const MCRT     = strictFloat(fields[6]);
  const MODRT    = strictFloat(fields[8]);
  const accuracy = strictInt(fields[11]);
  const QRT      = strictFloat(fields[12]);

  if ([trialNum, subjRT, RCRT, MCRT, MODRT, accuracy, QRT].some(Number.isNaN)) {
    return null;
  }

  const trial = {
    trialNum, subj: fields[1].trim(), subjRT,
    RC, RCRT,
    MC: fields[5].trim(), MCRT,
    MOD: fields[7].trim(), MODRT,
    Q: fields[9].trim(), QA: fields[10].trim(),
    accuracy, QRT,
  };

  // MATLAB logic (1-indexed): strfind(RCin(5:8), 'the ') == 1
  // Python/JS (0-indexed):     rc[4:8] == 'the '
  trial.structure = (RC.length >= 8 && RC.substring(4, 8) === "the ") ? "OR" : "SR";
  return trial;
}

/**
 * Port of preprocess_file() + analyze_subject() combined: strips header
 * lines/blanks from raw text, parses trials, and computes the same metrics
 * write_merged() expects. Returns null if no valid trials were found
 * (mirrors analyze_subject() returning None).
 */
function analyzeSubject(filename, rawText, headerLines) {
  const rawLines = rawText.split(/\r\n|\r|\n/).slice(headerLines);
  const processedLines = rawLines.map((l) => l.trim()).filter((l) => l.length > 0);

  const trials = [];
  for (const line of processedLines) {
    const trial = parseTrialLine(line);
    if (trial) trials.push(trial);
  }
  if (trials.length === 0) return null;

  const sr = trials.filter((t) => t.structure === "SR");
  const or_ = trials.filter((t) => t.structure === "OR");

  const mrt = (list, key) => nanmean(list.map((t) => t[key]));

  const accOverall = nanmean(trials.map((t) => t.accuracy));
  const accSr = nanmean(sr.map((t) => t.accuracy));
  const accOr = nanmean(or_.map((t) => t.accuracy));

  const subjRtSr = mrt(sr, "subjRT"), subjRtOr = mrt(or_, "subjRT");
  const rcRtSr = mrt(sr, "RCRT"), rcRtOr = mrt(or_, "RCRT");
  const mcRtSr = mrt(sr, "MCRT"), mcRtOr = mrt(or_, "MCRT");
  const modRtSr = mrt(sr, "MODRT"), modRtOr = mrt(or_, "MODRT");
  const qRtSr = mrt(sr, "QRT"), qRtOr = mrt(or_, "QRT");

  // Derive subject ID and date from filename (same regex logic as the
  // desktop pipeline's analyze_subject(), applied to the raw filename since
  // the "_cleaned" round-trip nets out to the original stem either way).
  const stem = stemOf(filename);
  const stemNorm = stem.replace(/(\d{4})[-\s]+(\d{2})[-\s]+(\d{2})/, "$1-$2-$3");
  const idMatch = stemNorm.match(/^ABC(\d+)(?:[_.-](5)(?!\d))?/);
  const dateMatch = stemNorm.match(/(\d{4}-\d{2}-\d{2})/);

  const subjIdStr = idMatch ? idMatch[1] + (idMatch[2] ? "_5" : "") : stem;
  const subjDate = dateMatch ? dateMatch[1] : "";
  const subjId = /^\d+$/.test(subjIdStr) ? parseInt(subjIdStr, 10) : subjIdStr;

  return {
    subjID: subjId,
    date: subjDate,
    "Overall Accuracy": round3(accOverall),
    "SR Accuracy": round3(accSr),
    "OR Accuracy": round3(accOr),
    "SR Subj RT": round3(subjRtSr),
    "SR RC RT": round3(rcRtSr),
    "SR MC RT": round3(mcRtSr),
    "SR MOD RT": round3(modRtSr),
    "SR Q RT": round3(qRtSr),
    "OR Subj RT": round3(subjRtOr),
    "OR RC RT": round3(rcRtOr),
    "OR MC RT": round3(mcRtOr),
    "OR MOD RT": round3(modRtOr),
    "OR Q RT": round3(qRtOr),
  };
}

/** Port of write_merged()'s CSV fallback format. */
function buildMergedCsv(rows) {
  const lines = [MERGED_COLUMNS.join(",")];
  for (const row of rows) {
    lines.push(MERGED_COLUMNS.map((col) => fmtCsv(row[col])).join(","));
  }
  return lines.join("\n") + "\n";
}
