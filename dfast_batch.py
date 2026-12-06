# /// script
# requires-python = ">=3.10"
# dependencies = ["boto3", "requests", "openpyxl"]
# ///
"""Batch runner for DFAST Core on the DFAST REST API.

Lists the genomes in an Excel workbook or a TSV file, uploads them, starts one DFAST Core run
per genome, records each run (run ID and state) in the workbook and a runs TSV file, and
downloads the results; also cancels, deletes, and checks the runs with ddbj-validator.

The workbook has these sheets:
  genomes : input, one row per genome. `file` is the FASTA path (relative to the workbook).
            organism / strain / locus_tag_prefix go to the DFAST parameters, every other
            column is DDBJ metadata (sent as `metadata`, empty cells skipped).
            Headers, coloured as in the DDBJ Excel files: `*` required (file, orange), `**`
            one of strain / isolate (green), `#` recommended (organism, locus_tag_prefix and
            what DDBJ needs; yellow), no mark optional (blue); the marks are not part of the
            column name. Rows above the header whose first cell starts with `#` (the legend)
            are not read. A column named after a DFAST Core parameter (e.g. fix_origin) sets
            it for that genome. Choose another sheet of genomes with --sheet.
  params  : DFAST Core parameters common to every run (parameter | value | type | ...).
  runs    : written by this script, one row per submitted run (file, title, batch_name,
            run_id, state, submitted_at, updated_at, output, record_id, validator, message).
  settings: DFAST_TOKEN = the token for scripts from the DFAST web site (optional;
            key | value | description).
  Instructions: what the sheets are and what the header colours and marks mean.

In place of the workbook, submit / run take a TSV file of the genomes (.tsv) with the columns of the
genomes sheet (`init genomes.tsv` makes one). Its parameters are the server's defaults, or the
wfParams of --request request.json; --param KEY=VALUE changes one (also over the params sheet).

The runs are also written to a TSV file, <workbook>.runs.tsv by default (--runs-tsv).
status / download / cancel / delete take the workbook, that TSV file, or run IDs
(--run-id), so they also work where there is no workbook.

Every command but `init` needs DFAST_TOKEN, the token for scripts from the DFAST web site.
It is taken from, in order: the --dfast-token option, the DFAST_TOKEN environment variable,
DFAST_TOKEN in the settings sheet. A token works only on the DFAST server whose web site
made it; the script uses that server, unless --server or DFAST_SERVER (production, beta or a
URL) says otherwise.

Commands:
  init      make the workbook from a genome directory and metadata files (parameters:
            the server's defaults, or the wfParams of --request request.json)
  submit    validate and submit the genomes that have no run in the batch yet
  one       validate and submit one FASTA file without a workbook
  status    refresh the state of the runs
  download  download the results of COMPLETE runs (--format zip, all, ddbj, gbk, ...)
  run       submit, poll until every run ends, then download
  cancel    cancel QUEUED / RUNNING runs
  delete    delete runs on the server (not QUEUED / RUNNING ones: cancel them first)
  validate  check the DDBJ submission files of COMPLETE runs with ddbj-validator

  uv run dfast_batch.py init --genomes data --metadata metadata batch.xlsx
  uv run dfast_batch.py run batch.xlsx --batch-name isolates-2026-11 --format ddbj,gbk
  uv run dfast_batch.py status batch.runs.tsv

Close the workbook in Excel before running a command on it.

Exit status: 0 if all went well; 1 if something the command did failed (a genome INVALID or
NOT_SUBMITTED, a download, a validator check, a cancel or a delete); 2 if a run is FAILED or
ddbj-validator found errors.
"""
import argparse, base64, csv, datetime as dt, fnmatch, gzip, json, os, re, sys, time, uuid, zipfile
from pathlib import Path
from urllib.parse import quote

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

# DFAST servers. A token for scripts works only on the server whose web site made it: its azp claim
# is the clientId of that server's service-info. The production site still runs the legacy DFAST
# until the new API is released there.
PRODUCTION = "https://dfast.ddbj.nig.ac.jp"
BETA = "https://dfast-beta.ddbj.nig.ac.jp"
TOKEN_CLIENTS = {"dfast-beta": BETA}  # azp -> server; any other azp: PRODUCTION
HOST, API = BETA, f"{BETA}/api"  # set by set_server()
FASTA_EXT = {".fna", ".fa", ".fasta", ".fas", ".fsa", ".fsn"}
FINAL = {"COMPLETE", "FAILED", "CANCELED", "DELETED"}
ACTIVE = {"QUEUED", "RUNNING"}
RETRY = {"FAILED", "CANCELED", "DELETED", "INVALID", "NOT_SUBMITTED"}  # submit makes a new run
PARAM_COLS = ["organism", "strain", "locus_tag_prefix"]  # sent as wfParams, not metadata
METADATA_KEYS = [
    "bioproject", "biosample", "sra", "submitter", "consrtm", "contact", "email", "url",
    "institute", "department", "country", "state", "city", "street", "zip", "reference",
    "author", "ref_consrtm", "status", "year", "journal", "volume", "start_page", "end_page",
    "hold_date", "comment", "keyword", "assembly_method", "sequencing_technology",
    "genome_coverage", "culture_collection", "collection_date", "geo_loc_name",
    "isolation_source", "host", "source_note"]
# columns for complete genomes and MAGs (metadata keys of DFAST Core, dfc/utils/config_util.py)
TYPE_COLS = ["project_type", "seq_names", "seq_types", "seq_topologies", "metagenome_source",
             "environmental_sample"]
GENOME_COLS = ["file", "project_type", "organism", "strain", "isolate", "locus_tag_prefix", "seq_names",
               "seq_types", "seq_topologies", "metagenome_source", "environmental_sample", *METADATA_KEYS]
# project_type in the sheet -> value sent to DFAST ("" = draft, the default of DFAST Core)
PROJECT_TYPES = {"": "", "wgs": "", "gnm": "gnm", "mag-wgs": "mag-wgs", "mag": "mag"}
COMPLETE_TYPES, MAG_TYPES = {"gnm", "mag"}, {"mag", "mag-wgs"}
SEQ_VALUES = {"seq_types": {"c", "p", "chromosome", "plasmid"},
              "seq_topologies": {"c", "l", "circular", "linear"}}
# keyword values that DFAST Core takes (1.6.4: separated by ";"; any other value stops the run).
# DFAST writes the keywords of the project_type itself; a grade replaces STANDARD_DRAFT of a draft.
GRADE_KEYWORDS = ["STANDARD_DRAFT", "HIGH_QUALITY_DRAFT", "IMPROVED_HIGH_QUALITY_DRAFT",
                  "NON_CONTIGUOUS_FINISHED", "ANNOTATION_GRADE"]
KEYWORDS = [*GRADE_KEYWORDS, "WGS", "ENV", "Metagenome Assembled Genome", "MAG"]
# not taken from the genomes sheet as parameters
NOT_GENOME_PARAMS = {"query_file", "metadata_file", "metadata"}
REQUIRED = {"file": "Required. FASTA file of the genome, as a path relative to the workbook."}
RECOMMENDED = {
    "organism": "Recommended. Organism name, such as Escherichia coli. DDBJ needs it.",
    "strain": "Recommended. Strain name. DDBJ needs a strain, or an isolate for a MAG "
              "(metagenome-assembled genome). Also names the submission files.",
    "isolate": "For a MAG (mag, mag-wgs) instead of strain: DDBJ needs it.",
    "locus_tag_prefix": "Recommended. Prefix of the locus tags (3-12 letters and digits, starting "
                        "with a letter); use the one registered for your BioSample. Empty: LOCUS.",
}
# metadata that DDBJ needs (mss_required in metadata_definition.tsv of DFAST Core); not needed to run DFAST
DDBJ_REQUIRED = ["bioproject", "biosample", "submitter", "contact", "email", "institute", "country",
                 "city", "street", "zip", "reference", "author", "status", "assembly_method",
                 "genome_coverage", "sequencing_technology"]
CONDITIONAL = {
    "project_type": "Kind of genome: wgs (draft genome; empty is the same), gnm (complete genome), "
                    "mag-wgs (draft MAG), mag (complete MAG).",
    "seq_names": "Required for gnm and mag: a name for each sequence, in the order of the FASTA file, "
                 "comma-separated, e.g. Chromosome,pABC1.",
    "seq_types": "Required for gnm and mag: c (chromosome) or p (plasmid) for each sequence, e.g. c,p.",
    "seq_topologies": "Required for gnm and mag: c (circular) or l (linear) for each sequence, e.g. c,c.",
    "metagenome_source": "For mag and mag-wgs: DDBJ needs it, e.g. soil metagenome.",
    "environmental_sample": "For mag and mag-wgs: TRUE (filled in when empty).",
}
MARKS = " *#+?"  # stripped from the headers of the genomes sheet (+ and ? are of older workbooks)
EITHER = {"strain", "isolate"}  # DDBJ needs one of them: strain, or isolate for a MAG
# input rules of the genomes sheet (patterns of metadata_definition.tsv of DFAST Core and of the API)
CHOICES = {  # dropdowns
    "project_type": ["wgs", "gnm", "mag-wgs", "mag"],
    "environmental_sample": ["TRUE", "FALSE"],
    "status": ["Unpublished", "In press", "Published"],
}


def only_chars(x, chars, n):
    """Excel formula: the first n characters of cell x are all in chars (case ignored)."""
    return f'SUMPRODUCT(--ISERROR(FIND(MID(UPPER({x}),ROW(INDIRECT("1:{n}")),1),"{chars}")))=0'


def multi_rule(x, values):
    """Data validation: cell x holds values from `values`, comma-separated."""
    words = sorted([*values, "all", "none"], key=len, reverse=True)  # longer first
    return DataValidation(type="custom", formula1=strip_words(x, words), allow_blank=True,
                          error="Comma-separated, from: " + ", ".join(values) + "; or all, none")


def strip_words(x, words):
    """Excel formula: cell x without words, separators and spaces is empty."""
    f = f"LOWER({x})"
    for w in [*words, ",", ";", " "]:
        f = f'SUBSTITUTE({f},"{w}","")'
    return f"LEN({f})=0"


ALNUM, DIGITS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789", "0123456789"
RULES = {  # column: (Excel formula for the cell x, message)
    "locus_tag_prefix": (lambda x: f'AND(LEN({x})>=3,LEN({x})<=12,CODE(UPPER(LEFT({x},1)))>=65,'
                                   f'CODE(UPPER(LEFT({x},1)))<=90,{only_chars(x, ALNUM, 12)})',
                         "3-12 letters and digits, starting with a letter."),
    "seq_types": (lambda x: strip_words(x, ["chromosome", "plasmid", "c", "p"]),
                  "c (chromosome) or p (plasmid) for each sequence, comma-separated, e.g. c,p."),
    "seq_topologies": (lambda x: strip_words(x, ["circular", "linear", "c", "l"]),
                       "c (circular) or l (linear) for each sequence, comma-separated, e.g. c,c."),
    "bioproject": (lambda x: f'AND(LEFT(UPPER({x}),3)="PRJ",{only_chars(x, ALNUM, 16)})',
                   "BioProject accession, e.g. PRJDB99999."),
    "biosample": (lambda x: f'AND(LEFT(UPPER({x}),3)="SAM",{only_chars(x, ALNUM, 16)})',
                  "BioSample accession, e.g. SAMD99999999."),
    "hold_date": (lambda x: f'AND(LEN({x})=8,{only_chars(x, DIGITS, 8)})', "YYYYMMDD, e.g. 20271231."),
    "genome_coverage": (lambda x: f'AND(LEN({x})>=2,UPPER(RIGHT({x},1))="X",'
                                  f'{only_chars(f"LEFT({x},LEN({x})-1)", DIGITS, 8)})',
                        "Number followed by x, e.g. 100x."),
}
# header colours and marks, as in the DDBJ Excel files (BioSample, DRA; ddbj/ddbj-apps); the marks
# are for readers who cannot tell the colours apart or print in black and white
REQ_FILL = PatternFill("solid", fgColor="F8A764")     # * required: orange
EITHER_FILL = PatternFill("solid", fgColor="08E218")  # ** one of strain / isolate: green
REC_FILL = PatternFill("solid", fgColor="FFE699")     # # recommended: yellow
OPT_FILL = PatternFill("solid", fgColor="9FD6FF")     # optional: blue
LEGEND = [  # (mark, fill, label, description for the Instructions sheet)
    ("*", REQ_FILL, "required", "Required to run DFAST: file."),
    ("**", EITHER_FILL, "strain / isolate", "One of the pair is needed for a DDBJ submission: strain, "
                                            "or isolate for a MAG (mag-wgs, mag)."),
    ("#", REC_FILL, "recommended", "Recommended: organism and locus_tag_prefix, and the metadata that DDBJ "
                                   "needs (not needed to run DFAST)."),
    ("", OPT_FILL, "optional", "Optional, or needed only for some kinds of genome (project_type): "
                               "empty cells that the kind needs turn red."),
]
MISSING_FILL = PatternFill("solid", fgColor="FFC7CE", bgColor="FFC7CE")  # conditional formatting
# summary of a COMPLETE run (statistics.txt and dqc_outputs/dqc_result.json)
SUMMARY_COLS = ["sequences", "total_length", "cds", "completeness", "contamination", "taxonomy", "qc_note"]
NUMBER_COLS = {"sequences", "total_length", "cds", "completeness", "contamination"}
RUN_COLS = ["file", "title", "batch_name", "run_id", "state", "submitted_at", "updated_at",
            *SUMMARY_COLS, "output", "record_id", "validator", "message"]
MAX_QUERY_BYTES = 26214400  # query_file: at most 25 MB, as given and after gzip is uncompressed
# status columns of the genomes sheet in workbooks made before the runs sheet
LEGACY_COLS = ["batch_name", "run_id", "run_state", "submitted_at", "updated_at", "output", "message"]
# Parameters that belong to each genome (genomes sheet) or that the script sets itself
NOT_COMMON = {*NOT_GENOME_PARAMS, *PARAM_COLS}
SETTINGS = [  # settings sheet: key, description
    ("notification_email", "Address to mail when runs end (COMPLETE or FAILED); runs that end close "
                           "together come in one mail. Overridden by --email. Empty: no mail."),
    ("DFAST_TOKEN", "token for scripts (DFAST web site > Batch Runs and API > Create Token; "
                    "valid for 7 days). Overridden by --dfast-token or the DFAST_TOKEN environment variable. "
                "Anyone who gets this workbook can use it: clear it before sharing the file."),
]
# download --format: name -> output paths (fnmatch patterns, as GET /runs/{id}/outputs lists them)
FORMATS = {
    "zip": None,        # outputs.zip as it is
    "all": None,        # outputs.zip, extracted
    "ddbj": ["ddbj/*"],  # DDBJ submission files (.ann, .fasta)
    "gbk": ["genome.gbk"], "embl": ["genome.embl"], "gff": ["genome.gff"],
    "fna": ["genome.fna"], "faa": ["protein.faa"], "cds": ["cds.fna"], "rna": ["rna.fna"],
    "stats": ["statistics.txt"], "pseudo": ["pseudogene_summary.tsv"],
    "amr": ["amr_summary.tsv"], "accessory": ["accessory_summary.tsv"],  # modules
    "record": ["ddbj_record.json"], "dqc": ["dqc_outputs/*"], "log": ["application.log"],
}

HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")
STATUS_FILL = PatternFill("solid", fgColor="E7E6E6")


# exit status: 1 when something this command did failed (a genome INVALID or NOT_SUBMITTED, a download,
# record, validator, cancel or delete request), else 2 when a run is FAILED or ddbj-validator found errors
OUTCOME = {"failed": False, "problems": False}


def failed():
    OUTCOME["failed"] = True


def problems():
    OUTCOME["problems"] = True


def now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def cell_text(v):
    """Excel cell value -> metadata string."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"  # DFAST Core takes yes/true for a boolean metadata key
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time() else v.isoformat(sep=" ")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def coerce(key, v, typ):
    if typ == "boolean":
        if isinstance(v, bool):
            return v
        s = cell_text(v).lower()
        if s in ("true", "t", "1", "yes"):
            return True
        if s in ("false", "f", "0", "no", ""):
            return False
    elif typ == "integer":
        try:
            x = float(v)
            if x.is_integer():
                return int(x)
        except (TypeError, ValueError):
            pass
    elif typ == "number":
        try:
            return float(v)
        except (TypeError, ValueError):
            pass
    elif typ == "array":
        return [x.strip() for x in re.split(r"[,;]", cell_text(v)) if x.strip()]
    elif typ == "string":
        if isinstance(v, (int, float)) and not isinstance(v, bool) and key.endswith("evalue"):
            # 1e-06 typed in Excel is a number: write it as DFAST does ("1e-6"), keeping every digit
            return re.sub(r"e([+-])0*(\d)", r"e\1\2", f"{v:.15g}").replace("e+", "e")
        return cell_text(v)
    raise ValueError(f"cannot read {key}={v!r} as {typ}")


def style_header(ws, widths):
    for i, w in enumerate(widths, 1):
        c = ws.cell(1, i)
        c.font, c.fill = Font(bold=True), HEAD_FILL
        ws.column_dimensions[c.column_letter].width = w


# ---------------------------------------------------------------- workbook
def check_closed(path: Path):
    lock = path.with_name("~$" + path.name)
    if lock.exists():
        sys.exit(f"{path} is open in Excel ({lock} exists). Close it and rerun.")


def add_runs_sheet(wb, index=None):
    wr = wb.create_sheet("runs", index=index)
    wr.append(RUN_COLS)
    style_header(wr, [40, 30, 22, 38, 11, 20, 20, 50, 60])
    for c in wr[1]:
        c.fill = STATUS_FILL
    wr.freeze_panes = "A2"


class Book:
    def __init__(self, path: Path, sheet: str | None = "genomes"):
        """sheet: the sheet of the genomes, or None when only the runs are needed
        (then the genomes sheet is read if there is one, for an older workbook)."""
        self.path, self.sheet = path, sheet
        check_closed(path)
        self.wb = load_workbook(path)
        if sheet is None:
            sheet = self.sheet = "genomes" if "genomes" in self.wb.sheetnames else None
            if sheet is None:
                self.ws, self.head, self.header, self.col = None, 1, [], {}
                if "runs" not in self.wb.sheetnames:
                    add_runs_sheet(self.wb)
                return
        if sheet not in self.wb.sheetnames:
            others = [n for n in self.wb.sheetnames if n not in ("runs", "params", "settings", "Instructions")]
            sys.exit(f"{path} has no sheet {sheet!r}; choose one with --sheet: {', '.join(others)}")
        self.ws = self.wb[sheet]
        self._read_header()
        if "file" not in self.header:
            sys.exit(f"{sheet} sheet lacks the file column")
        dup = sorted({h for h in self.header if h and self.header.count(h) > 1})
        if dup:
            sys.exit(f"{sheet} sheet has duplicate columns: {dup}")
        if "runs" not in self.wb.sheetnames:
            add_runs_sheet(self.wb, index=min(1, len(self.wb.sheetnames)))
        if "run_id" in self.header:
            self._migrate()

    def _read_header(self):
        self.head = legend_rows(self.ws) + 1  # the header row: below the legend, if any
        self.header = [str(c.value).strip(MARKS) or None if c.value is not None else None
                       for c in self.ws[self.head]]
        self.col = {h: i + 1 for i, h in enumerate(self.header) if h}

    def _migrate(self):
        """Move the status columns of an older workbook from the genomes sheet to the runs sheet."""
        old = self.runs()
        n = 0
        for r in self.rows():
            row = {h: cell_text(self.ws.cell(r, self.col[h]).value) for h in LEGACY_COLS if h in self.col}
            if row.get("run_id") or row.get("message"):
                f = self.get(r, "file")
                old.append({"file": f, "title": Path(f).stem, "batch_name": row.get("batch_name", ""),
                            "run_id": row.get("run_id", ""), "state": row.get("run_state", ""),
                            "submitted_at": row.get("submitted_at", ""),
                            "updated_at": row.get("updated_at", ""), "output": row.get("output", ""),
                            "message": row.get("message", "")})
                n += 1
        for h in sorted((h for h in LEGACY_COLS if h in self.col), key=self.col.get, reverse=True):
            self.ws.delete_cols(self.col[h])
        self._read_header()
        self.write_runs(old)
        print(f"moved {n} run(s) from the genomes sheet to the runs sheet")

    def rows(self):
        for r in range(self.head + 1, self.ws.max_row + 1):
            if self.get(r, "file"):
                yield r

    def get(self, r, name):
        return cell_text(self.raw(r, name))

    def raw(self, r, name):
        return self.ws.cell(r, self.col[name]).value if name in self.col else None

    def metadata(self, r, params=frozenset(PARAM_COLS)):
        """The non-empty cells of row r that are not `file` or a parameter (columns in params)."""
        return {h: v for h in self.header
                if h and h not in params and h != "file" and (v := self.get(r, h))}

    def params(self):
        ws = self.wb["params"]
        head = [c.value for c in ws[1]]
        ip, iv, it = head.index("parameter"), head.index("value"), head.index("type")
        out = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row[ip]:
                continue
            k, v, t = row[ip], row[iv], row[it]
            if k in NOT_COMMON:
                sys.exit(f"params sheet: {k} belongs to the genomes sheet")
            try:
                out[k] = coerce(k, v, t)
            except ValueError as e:
                sys.exit(f"params sheet: {e}")
        return out

    def settings(self):
        """settings sheet as {key: value}; {} when the sheet is absent (older workbooks)."""
        if "settings" not in self.wb.sheetnames:
            return {}
        ws = self.wb["settings"]
        head = [c.value for c in ws[1]]
        if "key" not in head or "value" not in head:
            sys.exit("settings sheet lacks the key / value columns")
        ik, iv = head.index("key"), head.index("value")
        return {str(row[ik]).strip(): cell_text(row[iv])
                for row in ws.iter_rows(min_row=2, values_only=True) if row[ik]}

    def runs(self):
        ws = self.wb["runs"]
        head = [c.value for c in ws[1]]
        out = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            d = {h: cell_text(v) for h, v in zip(head, row) if h}
            if any(d.values()):
                out.append(d)
        return out

    def write_runs(self, rows):
        """Rewrite the runs sheet; columns added by hand are kept."""
        ws = self.wb["runs"]
        head = [c.value for c in ws[1]]
        for h in [*RUN_COLS, *(k for r in rows for k in r)]:
            if h not in head:
                head.append(h)
                ws.cell(1, len(head)).value = h
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        for i, row in enumerate(rows, 2):
            for j, h in enumerate(head, 1):
                if h:
                    v = row.get(h, "")
                    if h in NUMBER_COLS and v not in ("", None):
                        try:
                            v = float(v) if "." in str(v) else int(v)
                        except ValueError:
                            pass
                    ws.cell(i, j).value = v

    def save(self):
        check_closed(self.path)
        tmp = self.path.with_suffix(".tmp.xlsx")
        self.wb.save(tmp)
        os.replace(tmp, self.path)


TSV_EXT = {".tsv", ".txt"}


class GenomeTable:
    """A TSV file of genomes in place of the genomes sheet: the same columns, one row per genome.
    The parameters are the server's defaults, or the wfParams of --request, changed by --param;
    there are no settings (give --email, and the token by --dfast-token or DFAST_TOKEN)."""

    def __init__(self, path: Path, request=None, param=()):
        self.path, self.sheet, self.request, self.param = path, path.name, request, param
        with open(path, newline="", encoding="utf-8-sig") as fh:
            table = [r for r in csv.reader(fh, delimiter="\t")]
        if not table:
            sys.exit(f"{path} is empty")
        self.header = [h.strip().strip(MARKS) or None for h in table[0]]
        if "run_id" in self.header:
            sys.exit(f"{path} is a runs TSV file: give the TSV file of the genomes")
        if "file" not in self.header:
            sys.exit(f"{path} lacks the file column")
        dup = sorted({h for h in self.header if h and self.header.count(h) > 1})
        if dup:
            sys.exit(f"{path} has duplicate columns: {dup}")
        self.col = {h: i + 1 for i, h in enumerate(self.header) if h}
        self.table = table  # row r (2-based, as in a sheet) is table[r - 1]

    def rows(self):
        for r in range(2, len(self.table) + 1):
            if self.get(r, "file"):
                yield r

    def raw(self, r, name):
        row = self.table[r - 1]
        i = self.col.get(name)
        return row[i - 1].strip() if i and i <= len(row) else None

    get = raw

    def metadata(self, r, params=frozenset(PARAM_COLS)):
        return {h: v for h in self.header
                if h and h not in params and h != "file" and (v := self.get(r, h))}

    def params(self):
        return common_params(self.request, self.param)

    def settings(self):
        return {}


def is_genome_tsv(path: Path):
    """A TSV file whose header has file but not run_id."""
    if path.suffix.lower() not in TSV_EXT or not path.exists():
        return False
    with open(path, newline="", encoding="utf-8-sig") as fh:
        head = [h.strip().strip(MARKS) for h in next(csv.reader(fh, delimiter="\t"), [])]
    return "file" in head and "run_id" not in head


def common_params(request=None, param=(), base=None):
    """Parameters for every run: base (the params sheet), else the wfParams of request.json, else
    the server's defaults; then each --param KEY=VALUE."""
    props = fetch_schema()
    if base is not None:
        wf = dict(base)
    elif request:
        wf = {k: v for k, v in json.loads(Path(request).read_text())["wfParams"].items() if k not in NOT_COMMON}
    else:
        wf = {k: p["default"] for k, p in props.items() if "default" in p and k not in NOT_COMMON}
    for kv in param or ():
        k, sep, v = kv.partition("=")
        if not sep or k not in props:
            sys.exit(f"--param {kv}: give KEY=VALUE with a DFAST Core parameter as KEY")
        if k in NOT_COMMON:
            sys.exit(f"--param {k}: not a parameter for every run (organism, strain and "
                     "locus_tag_prefix belong to each genome)")
        try:
            wf[k] = coerce(k, v, props[k]["type"])
        except ValueError as e:
            sys.exit(f"--param: {e}")
        try:
            wf[k] = expand_list(k, wf[k], props)
        except ValueError as e:
            sys.exit(f"--param: {e}")
    return wf


def expand_list(k, v, props):
    """A list parameter of fixed values (e.g. modules): all -> every value, none -> []; other
    values must be in the list."""
    enum = props[k]["enum"]
    if props[k]["type"] != "array" or not enum:
        return v
    if v == ["all"]:
        return list(enum)
    if v == ["none"]:
        return []
    bad = [x for x in v if x not in enum]
    if bad:
        raise ValueError(f"{k}: {', '.join(bad)} unknown; use {', '.join(map(str, enum))}, all or none")
    return v


# ---------------------------------------------------------------- run records
def merge_runs(book_rows, tsv_rows):
    """The runs of the workbook and of the TSV file together: a run in both (same run_id, or same
    file and batch without run_id) keeps the row updated last. The TSV file is written first, so it
    may hold runs that the workbook missed (e.g. the workbook could not be saved)."""
    def key(r):
        return r.get("run_id") or ("", r.get("file", ""), r.get("batch_name", ""))
    rows = list(book_rows)
    at = {key(r): i for i, r in enumerate(rows)}
    added = 0
    for r in tsv_rows:
        k = key(r)
        if k not in at:
            at[k] = len(rows)
            rows.append(r)
            added += 1
        elif r.get("updated_at", "") > rows[at[k]].get("updated_at", ""):
            rows[at[k]] = r
    if added:
        print(f"{added} run(s) taken from the runs TSV file into the workbook")
    return rows


class Runs:
    """The runs, kept in a TSV file and, when a workbook is given, in its runs sheet."""

    def __init__(self, tsv: Path | None, book: Book | None = None):
        self.tsv, self.book = tsv, book
        recorded = []
        if tsv and tsv.exists():
            with open(tsv, newline="", encoding="utf-8") as fh:
                recorded = [{k: v or "" for k, v in r.items() if k} for r in csv.DictReader(fh, delimiter="\t")]
            if recorded and "run_id" not in recorded[0]:
                sys.exit(f"{tsv} has no run_id column")
        self.rows = merge_runs(book.runs(), recorded) if book else recorded

    def add(self, **kw):
        row = {k: "" for k in RUN_COLS}
        row.update(kw)
        self.rows.append(row)
        return row

    def save(self):
        if self.tsv:
            head = list(dict.fromkeys([*RUN_COLS, *(k for r in self.rows for k in r)]))
            tmp = self.tsv.with_name(self.tsv.name + ".tmp")
            with open(tmp, "w", newline="", encoding="utf-8") as fh:
                w = csv.writer(fh, delimiter="\t", lineterminator="\n")
                w.writerow(head)
                for r in self.rows:
                    w.writerow([str(r.get(h, "")).replace("\t", " ").replace("\n", " ") for h in head])
            os.replace(tmp, self.tsv)
        if self.book:
            self.book.write_runs(self.rows)
            self.book.save()


def label(row):
    return row.get("title") or Path(row.get("file", "")).stem or row["run_id"]


def show(row):
    name = label(row)
    return (f"{row.get('state') or '-':<10} {row['run_id']}" + (f"  {name}" if name != row["run_id"] else "")
            + (f"  {row['taxonomy']}" if row.get("taxonomy") else "")
            + (f"  ({row['qc_note']})" if row.get("qc_note") else "")
            + (f"  [{row['message']}]" if row.get("message") else ""))


# ---------------------------------------------------------------- init
def fetch_schema():
    try:
        spec = requests.get(f"{API}/openapi.json", timeout=60).json()
        S = spec["components"]["schemas"]
        S["DfcParams"]
    except (requests.RequestException, ValueError, KeyError):
        sys.exit(f"{HOST} does not offer the DFAST API used by this script (legacy DFAST?): "
                 f"choose another server with --server, e.g. --server beta")
    props = {}
    for k, v in S["DfcParams"]["properties"].items():
        if "$ref" in v:
            v = {**S[v["$ref"].split("/")[-1]], **{x: y for x, y in v.items() if x != "$ref"}}
        items = v.get("items") or {}
        if "$ref" in items:
            items = S[items["$ref"].split("/")[-1]]
        props[k] = {"type": v.get("type", "string"), "enum": v.get("enum") or items.get("enum"),
                    "title": v.get("title", ""), "description": v.get("description", "")}
        if "default" in v:
            props[k]["default"] = v["default"]
    return props


def read_metadata_file(p: Path):
    d = {}
    for line in p.read_text(encoding="utf-8").splitlines():
        if line.strip() and not line.startswith("#"):
            k, _, v = line.partition("\t")
            d[k.strip()] = v.strip()
    return d


def header_kind(h):
    """The mark of column h: * required, ** one of strain / isolate, # recommended, "" optional."""
    return ("*" if h in REQUIRED else "**" if h in EITHER
            else "#" if h in RECOMMENDED or h in DDBJ_REQUIRED else "")


def header_label(h):
    return f"{h} {header_kind(h)}".strip()


def legend_rows(ws):
    """Rows of the legend above the header of a genomes sheet (their first cell starts with #)."""
    n = 0
    for (a, *_) in ws.iter_rows(max_col=1, values_only=True):
        if not (isinstance(a, str) and a.startswith("#")):
            break
        n += 1
    return n


def add_genomes_sheet(wb, title, rows, extra=(), columns=GENOME_COLS, props=None):
    """A genomes sheet with columns (+ extra columns, e.g. parameters) and one row per dict in rows,
    under a legend of the header colours and marks. props (fetch_schema) gives the choices of
    parameter columns."""
    ws = wb.create_sheet(title)
    header = [*columns, *extra]
    # legend: the first cell of each row starts with #, so that reading skips these rows
    ws.append(["# Header colours and marks:", *(f"{m} {t}".strip() for m, _, t, _ in LEGEND)])
    for i, (_, fill, *_) in enumerate(LEGEND, 2):
        ws.cell(1, i).fill = fill
    ws.append(["# Hover over a header for its description. A cell turns red when the project_type of "
               "its row needs it. See the Instructions sheet."])
    for r in (1, 2):
        ws.cell(r, 1).font = Font(bold=True, color="C00000")
    ws.append([header_label(h) for h in header])
    head = ws.max_row
    for row in rows:
        ws.append([row.get(h, "") for h in header])
    first, last = head + 1, max(ws.max_row, head + 200)
    fills = {m: fill for m, fill, *_ in LEGEND}
    for i, h in enumerate(header, 1):
        c = ws.cell(head, i)
        c.font, c.fill = Font(bold=True), fills[header_kind(h)]
        note = (REQUIRED.get(h) or RECOMMENDED.get(h) or CONDITIONAL.get(h)
                or ("Recommended. Needed for a DDBJ submission (not to run DFAST)." if h in DDBJ_REQUIRED else ""))
        if h in EITHER:
            note = "One of strain / isolate: DDBJ needs a strain, or an isolate for a MAG. " + note
        if note:
            c.comment = Comment(note, "dfast_helper", width=300, height=90)
        for r in range(first, last + 1):
            ws.cell(r, i).number_format = "@"  # keep dates, zip codes, IDs as text
        ws.column_dimensions[c.column_letter].width = 45 if h in ("file", "reference") else max(12, len(h) + 5)
    col = {h: ws.cell(head, i).column_letter for i, h in enumerate(header, 1)}
    # input rules: dropdowns for fixed values, formulas for patterns; other values are refused
    choices = dict(CHOICES)
    multi = {}  # arrays of fixed values, e.g. modules: comma-separated
    for h, p in (props or {}).items():  # parameter columns, e.g. fix_origin, modules
        if h not in col or h in choices:
            continue
        if p["type"] == "array" and p["enum"]:
            multi[h] = [str(x) for x in p["enum"]]
        elif p["enum"] or p["type"] == "boolean":
            choices[h] = [str(x) for x in p["enum"]] if p["enum"] else ["TRUE", "FALSE"]
    for h, c in col.items():
        if h in multi:
            dv = multi_rule(f"{c}{first}", multi[h])
        elif h in choices:
            dv = DataValidation(type="list", formula1='"' + ",".join(choices[h]) + '"', allow_blank=True,
                                error="Choose one of: " + ", ".join(choices[h]))
        elif h in RULES:
            formula, msg = RULES[h]
            dv = DataValidation(type="custom", formula1=formula(f"{c}{first}"), allow_blank=True, error=msg)
        else:
            continue
        dv.showErrorMessage, dv.errorTitle = True, h
        ws.add_data_validation(dv)
        dv.add(f"{c}{first}:{c}{last}")
    ws.freeze_panes = f"B{first}"
    # red cells: needed for the project_type of the row but empty
    if "project_type" not in col:
        return ws
    f, pt = col["file"], col["project_type"]
    is_type = lambda types: "OR(" + ",".join(f'LOWER(${pt}{first})="{t}"' for t in sorted(types)) + ")"
    for h, types in [("seq_names", COMPLETE_TYPES), ("seq_types", COMPLETE_TYPES),
                     ("seq_topologies", COMPLETE_TYPES), ("isolate", MAG_TYPES), ("metagenome_source", MAG_TYPES)]:
        if h not in col:
            continue
        c = col[h]
        ws.conditional_formatting.add(f"{c}{first}:{c}{last}", FormulaRule(
            formula=[f"AND(LEN(${f}{first})>0,{is_type(types)},LEN({c}{first})=0)"], fill=MISSING_FILL))
    return ws


def add_instructions_sheet(wb):
    """The Instructions sheet: what the sheets are and what the header colours and marks mean."""
    wi = wb.create_sheet("Instructions")
    wi.column_dimensions["A"].width, wi.column_dimensions["B"].width = 26, 110
    bold = Font(bold=True)
    lines = [
        ("dfast_helper workbook", "Batch runs of DFAST Core on the DFAST REST API (dfast_batch.py)."),
        None,
        ("Sheets", None),
        ("genomes", "Input: one row per genome. file is the FASTA file, as a path relative to the workbook. "
                    "Other sheets of genomes may be added (choose one with --sheet)."),
        ("runs", "Written by the script: one row per run."),
        ("params", "DFAST Core parameters for every run."),
        ("settings", "notification_email, DFAST_TOKEN (clear it before sharing the file)."),
        None,
        ("Header colours and marks", None),
        *((f"{m} {t}".strip(), d) for m, _, t, d in LEGEND),
        None,
        ("Notes", None),
        ("", "The marks are not part of the column names: 'file *' and 'file' are the same column."),
        ("", "Rows whose first cell starts with # above the header are a legend, and are not read."),
        ("", "A cell turns red when the project_type of its row needs it: seq_names, seq_types and "
             "seq_topologies for gnm and mag; isolate and metagenome_source for mag-wgs and mag."),
        ("", "Columns with a dropdown, and locus_tag_prefix, seq_types, seq_topologies, bioproject, biosample, "
             "hold_date and genome_coverage, refuse other values. Excel checks only typed values: pasted "
             "values are not checked; submit checks the genomes again."),
        ("", "Hover over a header for its description."),
    ]
    for line in lines:
        wi.append(list(line) if line else [])
        if line and line[1] is None:
            wi.cell(wi.max_row, 1).font = bold
    first = next(r for r in range(1, wi.max_row + 1) if wi.cell(r, 1).value == "Header colours and marks") + 1
    for r, (_, fill, *_) in enumerate(LEGEND, first):
        wi.cell(r, 1).fill, wi.cell(r, 1).font = fill, bold
    wi.cell(1, 1).font = Font(bold=True, size=14)
    return wi


def add_params_sheet(wb, props, req):
    wp = wb.create_sheet("params")
    wp.append(["parameter", "value", "type", "choices", "title", "description"])
    for k, v in req.items():
        if k in NOT_COMMON:
            continue
        p = props.get(k, {"type": "string", "enum": None, "title": "", "description": ""})
        if p["type"] == "array":
            v = ",".join(v)
        choices = ",".join(str(x) for x in p["enum"]) if p["enum"] else ("TRUE,FALSE" if p["type"] == "boolean" else "")
        wp.append([k, v, p["type"], choices, p["title"], p["description"].split("\n")[0]])
        r = wp.max_row
        if p["type"] == "string":
            wp.cell(r, 2).number_format = "@"
        if p["type"] == "array" and p["enum"]:
            dv = multi_rule(f"B{r}", [str(x) for x in p["enum"]])
            dv.showErrorMessage, dv.errorTitle = True, k
            wp.add_data_validation(dv)
            dv.add(wp.cell(r, 2))
        elif choices and p["type"] != "array":
            dv = DataValidation(type="list", formula1=f'"{choices}"', allow_blank=False,
                                showErrorMessage=True, errorTitle=k, error=f"Choose one of: {choices}")
            wp.add_data_validation(dv)
            dv.add(wp.cell(r, 2))
    style_header(wp, [32, 16, 10, 40, 34, 100])
    wp.freeze_panes = "B2"
    return wp


def add_settings_sheet(wb):
    wsx = wb.create_sheet("settings")
    wsx.append(["key", "value", "description"])
    for k, desc in SETTINGS:
        wsx.append([k, "", desc])
        wsx.cell(wsx.max_row, 2).number_format = "@"
    style_header(wsx, [12, 60, 100])


def new_workbook(request: Path | None, genome_sheets):
    """A workbook with the genome sheets ({title: (rows, extra columns[, columns])}), runs, params
    and settings. The params sheet takes the values of request.json, or the server's defaults."""
    props = fetch_schema()
    if request:
        req = json.loads(Path(request).read_text())["wfParams"]
    else:
        req = {k: p["default"] for k, p in props.items() if "default" in p}
    wb = Workbook()
    wb.remove(wb.active)
    for title, (rows, extra, *columns) in genome_sheets.items():
        add_genomes_sheet(wb, title, rows, extra, *(columns or [GENOME_COLS]), props=props)
    add_runs_sheet(wb)
    wp = add_params_sheet(wb, props, req)
    add_settings_sheet(wb)
    add_instructions_sheet(wb)
    return wb, wp.max_row - 1


def save_new(wb, xlsx: Path):
    check_closed(xlsx)
    tmp = xlsx.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    os.replace(tmp, xlsx)


def fasta_stem(p: Path):
    """The name of a FASTA file without its extensions (x.fna, x.fna.gz -> x), or None if it is not one."""
    name = p.name[:-3] if p.name.lower().endswith(".gz") else p.name
    return Path(name).stem if Path(name).suffix.lower() in FASTA_EXT else None


def run_title(f) -> str:
    """The title of the run of FASTA file f: its name without extensions (x.fna.gz -> x)."""
    f = Path(f)
    return fasta_stem(f) or Path(f.name[:-3] if f.name.lower().endswith(".gz") else f.name).stem


def cmd_init(a):
    xlsx = Path(a.workbook)
    to_tsv = xlsx.suffix.lower() in TSV_EXT
    if xlsx.exists() and not a.force:
        sys.exit(f"{xlsx} exists (use --force to overwrite)")
    if not to_tsv:
        check_closed(xlsx)
        set_server(a.server)
        announce_server()
    files = sorted(p for p in Path(a.genomes).iterdir() if fasta_stem(p)) if a.genomes else []
    rows = []
    for p in files:
        meta = {}
        if a.metadata:
            m = Path(a.metadata) / f"{fasta_stem(p)}.metadata.txt"
            if m.is_file():
                meta = read_metadata_file(m)
            else:
                print(f"warning: no metadata for {p.name}")
        rows.append({**meta, "file": os.path.relpath(p, xlsx.parent)})
    extra = list(dict.fromkeys(k for r in rows for k in r if k not in GENOME_COLS))  # e.g. complete
    if to_tsv:  # a TSV file of genomes for submit / run, without the marks of the sheet
        head = [*GENOME_COLS, *extra]
        tmp = xlsx.with_name(xlsx.name + ".tmp")
        with open(tmp, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh, delimiter="\t", lineterminator="\n")
            w.writerow(head)
            for r in rows:
                w.writerow([str(r.get(h, "")) for h in head])
        os.replace(tmp, xlsx)
        print(f"wrote {xlsx}: {len(files)} genomes")
        return
    wb, n_params = new_workbook(a.request, {a.sheet: (rows, extra)})
    save_new(wb, xlsx)
    print(f"wrote {xlsx}: {len(files)} genomes in sheet {a.sheet}, {n_params} parameters")


# ---------------------------------------------------------------- API
def dfast_token(option, book: Book | None = None):
    """--dfast-token option > DFAST_TOKEN environment variable > DFAST_TOKEN in the settings sheet."""
    sheet = book.settings().get("DFAST_TOKEN") if book else None
    for key in (option, os.environ.get("DFAST_TOKEN"), sheet):
        if key and key.strip():
            return key.strip()
    sys.exit("no DFAST_TOKEN: give --dfast-token, set the DFAST_TOKEN environment variable, "
             "or fill DFAST_TOKEN in the settings sheet")


def token_client(dfast_token):
    """The azp claim (client ID) of a token for scripts, or "" if it is not a JWT."""
    try:
        return json.loads(base64.urlsafe_b64decode(dfast_token.split(".")[1] + "===")).get("azp", "")
    except (IndexError, ValueError):
        return ""


def service_info(host):
    """GET <host>/api/service-info of the new DFAST API, or None (e.g. the legacy DFAST: 404)."""
    try:
        r = requests.get(f"{host}/api/service-info", timeout=30)
        info = r.json() if r.ok else None
    except (requests.RequestException, ValueError):
        return None
    return info if isinstance(info, dict) and "tokenUrl" in info else None


_announced = False


def announce_server():
    """Print the DFAST server once, at the start."""
    global _announced
    if not _announced:
        print(f"DFAST server: {HOST}")
        _announced = True


def set_server(server=None, dfast_token=None):
    """Choose the DFAST server: --server or DFAST_SERVER; else the server that made the token;
    else (init, no token) the production server once it offers the new API, then the beta server."""
    global HOST, API
    s = server or os.environ.get("DFAST_SERVER", "").strip()
    if s:
        host = {"production": PRODUCTION, "beta": BETA}.get(s, s).rstrip("/").removesuffix("/api")
        host = host if "://" in host else f"https://{host}"
    elif dfast_token:
        host = TOKEN_CLIENTS.get(token_client(dfast_token), PRODUCTION)
    else:
        host = PRODUCTION if service_info(PRODUCTION) else BETA
    HOST, API = host, f"{host}/api"
    return host


class Client:
    def __init__(self, dfast_token: str, server=None):
        self.dfast_token = dfast_token
        set_server(server, dfast_token)
        self.info = service_info(HOST)
        if not self.info:
            sys.exit(f"{HOST} does not offer the DFAST API used by this script (no {API}/service-info; "
                     f"{PRODUCTION} runs the legacy DFAST until the new one is released there). "
                     f"Use a token for scripts from {BETA}, or choose the server with --server or DFAST_SERVER.")
        azp = token_client(dfast_token)
        if azp and azp != self.info.get("clientId"):
            sys.exit(f"DFAST_TOKEN was made on another DFAST web site (client {azp}) than {HOST} "
                     f"(client {self.info.get('clientId')}): create a token for scripts on {HOST}, "
                     "or choose the server with --server or DFAST_SERVER.")
        announce_server()
        self._tok, self._exp, self._s3, self._s3_exp = None, 0.0, None, 0.0

    def token(self):
        if time.time() > self._exp - 60:
            r = requests.post(self.info["tokenUrl"], data={
                "grant_type": "refresh_token", "client_id": self.info["clientId"],
                "refresh_token": self.dfast_token}, timeout=60)
            if r.status_code in (400, 401):
                sys.exit(f"DFAST_TOKEN was rejected ({r.status_code}: {r.text[:200]}); "
                         "it may have expired (valid for 7 days): create a new one on the DFAST web site")
            r.raise_for_status()
            j = r.json()
            self._tok, self._exp = j["access_token"], time.time() + j["expires_in"]
        return self._tok

    def hdr(self):
        return {"Authorization": f"Bearer {self.token()}"}

    def upload(self, path: Path) -> str:
        """Upload a file to the object storage (kura) and return its presigned URL
        ("Input files" in the description of the API)."""
        import boto3
        from botocore.config import Config
        from botocore.exceptions import ClientError
        if self._s3 is None or time.time() > self._s3_exp:
            tok, ep = self.token(), self.info["s3EndpointUrl"]
            cr = boto3.client("sts", endpoint_url=ep, region_name="us-east-1").assume_role_with_web_identity(
                RoleArn="arn:aws:iam::role/KuraUserRole", RoleSessionName="dfast-helper",
                WebIdentityToken=tok, DurationSeconds=43200)["Credentials"]
            self._s3_exp = time.time() + 43200 - 3600  # new credentials an hour before these expire
            self._bucket = json.loads(base64.urlsafe_b64decode(tok.split(".")[1] + "==="))["sub"]
            self._s3 = boto3.client("s3", endpoint_url=ep, region_name="us-east-1",
                                    aws_access_key_id=cr["AccessKeyId"],
                                    aws_secret_access_key=cr["SecretAccessKey"],
                                    aws_session_token=cr["SessionToken"],
                                    config=Config(signature_version="s3v4"))
            try:  # the bucket is the user's own space in kura; make it on the first upload
                self._s3.head_bucket(Bucket=self._bucket)
            except ClientError as e:
                if e.response.get("Error", {}).get("Code") not in ("404", "NoSuchBucket", "NotFound"):
                    raise
                self._s3.create_bucket(Bucket=self._bucket)
        name = re.sub(r"[^A-Za-z0-9._-]", "_", path.name)
        key = f"dfast/{uuid.uuid4()}/{name}"
        self._s3.upload_file(str(path), self._bucket, key)
        return self._s3.generate_presigned_url(
            "get_object", Params={"Bucket": self._bucket, "Key": key}, ExpiresIn=43200)

    def post(self, path, body=None):
        return requests.post(f"{API}{path}", json=body, headers=self.hdr(), timeout=120)

    def get(self, path, **kw):
        return requests.get(f"{API}{path}", headers=self.hdr(), timeout=kw.pop("timeout", 60), **kw)


def problem(r):
    try:
        j = r.json()
        errs = j.get("validationErrors") or j.get("errors") or j.get("detail")
        if isinstance(errs, list):
            out = []
            for e in errs:
                where = ".".join(str(x) for x in e.get("loc", []) if x not in ("body", "wfParams"))
                out.append(f"{where}: {e.get('msg')}" if where else str(e.get("msg")))
            return "; ".join(out)
        return str(j.get("detail") or j.get("title") or j)
    except ValueError:
        return r.text[:500]


# ---------------------------------------------------------------- submit
def split_list(v):
    return [x.strip() for x in re.split(r"[,;]", v or "") if x.strip()]


def fasta_info(f: Path):
    """(number of sequences, size in bytes after gzip is uncompressed) of a FASTA file."""
    opener = gzip.open if f.suffix == ".gz" else open
    n = size = 0
    with opener(f, "rb") as fh:
        for line in fh:
            size += len(line)
            n += line.startswith(b">")
    return n, size


def count_sequences(f: Path):
    return fasta_info(f)[0]


def check_genome(f: Path, wf: dict, meta: dict):
    """Check a genome by its project_type before the upload, and fix meta in place
    (project_type as DFAST takes it, environmental_sample of a MAG). Returns (errors, warnings):
    an error would make the run fail, a warning is about the DDBJ submission files."""
    errors, warns = [], []
    n, size = fasta_info(f)
    if f.stat().st_size > MAX_QUERY_BYTES or size > MAX_QUERY_BYTES:
        errors.append(f"the FASTA file is {max(size, f.stat().st_size) / 2**20:.1f} MB; DFAST takes 25 MB at most")
    if n == 0:
        errors.append("no FASTA header ('>') in the file")
    given = meta.pop("project_type", "").strip().lower()
    if given not in PROJECT_TYPES:
        return [f"project_type {given!r}: use wgs (or empty), gnm, mag-wgs or mag"], warns
    pt = PROJECT_TYPES[given]
    if pt:
        meta["project_type"] = pt
    complete = pt in COMPLETE_TYPES or meta.get("complete", "").lower() in ("t", "true")
    mag = pt in MAG_TYPES
    seq_cols = ["seq_names", "seq_types", "seq_topologies"]
    if complete:
        for k in seq_cols:
            v = split_list(meta.get(k))
            if not v:
                errors.append(f"{k} is required for a complete genome ({n} sequence(s) in the FASTA file)")
                continue
            if len(v) != n:
                errors.append(f"{k} has {len(v)} value(s) for {n} sequence(s) in the FASTA file")
            bad = [x for x in v if k in SEQ_VALUES and x.lower() not in SEQ_VALUES[k]]
            if bad:
                errors.append(f"{k}: {', '.join(bad)} not allowed (use {'c or p' if k == 'seq_types' else 'c or l'})")
    else:
        for k in seq_cols:
            if meta.pop(k, ""):
                warns.append(f"{k} is used only for a complete genome (gnm, mag); not sent")
    if mag:
        for k in ("isolate", "metagenome_source"):
            if not meta.get(k):
                warns.append(f"no {k} (DDBJ needs it for a MAG)")
        meta["environmental_sample"] = meta.get("environmental_sample") or "TRUE"
        if wf.get("strain"):
            warns.append("strain is left out of the files of a MAG; use isolate")
    else:
        if not wf.get("strain") and not meta.get("isolate"):
            warns.append("no strain (recommended; DDBJ needs a strain)")
        for k in ("metagenome_source", "environmental_sample"):
            if meta.get(k):
                warns.append(f"{k} is meant for a MAG (mag, mag-wgs)")
    for k in ("organism", "locus_tag_prefix"):
        if not wf.get(k) and not meta.get(k):
            warns.append(f"no {k} (recommended)")
    keywords = [x.strip() for x in meta.get("keyword", "").split(";") if x.strip()]
    bad = [x for x in keywords if x not in KEYWORDS]
    if bad:
        errors.append(f"keyword: {', '.join(bad)} not allowed (use {', '.join(KEYWORDS)}, separated by ';')")
    elif complete and any(x in GRADE_KEYWORDS for x in keywords):
        warns.append("keyword: a grade (e.g. HIGH_QUALITY_DRAFT) is for a draft genome; DFAST leaves it out")
    return errors, warns


def pending_row(runs: Runs, file_label, batch_name):
    """The row of a genome without a run in the batch (an earlier failure), or a new row."""
    return next((r for r in runs.rows if r.get("file") == file_label and r.get("batch_name") == batch_name
                 and not r.get("run_id")), None) or runs.add(file=file_label, batch_name=batch_name)


def submit_genome(cl: Client, runs: Runs, f: Path, file_label: str, wf: dict, batch_name: str,
                  email: str = ""):
    """Validate wf, upload f and start a run. The outcome goes to a row of runs (one is
    reused when the same file has a row without run_id in the batch). Returns True if submitted."""
    row = pending_row(runs, file_label, batch_name)
    row.update(title=run_title(f), updated_at=now())

    def fail(state, msg):
        failed()
        row.update(state=state, message=msg)
        runs.save()
        print(f"{f.name}: {msg}")
        return False

    if not f.is_file():
        return fail("INVALID", f"file not found: {f}")
    wf = dict(wf)
    meta = dict(wf.pop("metadata", None) or {})
    errors, warns = check_genome(f, wf, meta)
    for w in warns:
        print(f"{f.name}: warning: {w}")
    if errors:
        return fail("INVALID", "; ".join(errors))
    if meta:
        wf["metadata"] = meta
    # check the parameters before the upload, with an example file as the query
    extra = {"notificationEmail": email} if email else {}
    v = cl.post("/workflows/dfc/validate",
                {"wfParams": {**wf, "query_file": f"{HOST}/examples/sample.ecoli.fna"}, **extra})
    if v.status_code != 200:
        return fail("INVALID", f"invalid: {problem(v)}")
    print(f"{f.name}: uploading")
    try:
        url = cl.upload(f)
    except Exception as e:  # boto3 / network errors: record them and go on with the next genome
        return fail("NOT_SUBMITTED", f"upload failed: {e}")
    body = {"wfParams": {**wf, "query_file": url}, "title": run_title(f), **extra}
    if batch_name:
        body["tags"] = {"batch_id": str(uuid.uuid5(uuid.NAMESPACE_URL, f"dfast-batch:{batch_name}")),
                        "batch_name": batch_name}
    res = cl.post("/workflows/dfc/runs", body)
    if res.status_code >= 400:
        return fail("NOT_SUBMITTED", f"submit failed {res.status_code}: {problem(res)}")
    j = res.json()
    row.update(run_id=j["runId"], state=j.get("state") or "QUEUED", submitted_at=now(), message="")
    runs.save()
    print(f"{f.name}: runId {j['runId']}")
    return True


def do_submit(book, runs: Runs, cl: Client, batch_name: str, email: str = "", param=()):
    """book: a Book (genomes sheet) or a GenomeTable (TSV file)."""
    common = book.params() if isinstance(book, GenomeTable) else common_params(base=book.params(), param=param)
    where = book.path.name if isinstance(book, GenomeTable) else f"the {book.sheet} sheet"
    props = fetch_schema()
    params = {k for k in props if k not in NOT_GENOME_PARAMS}  # columns that are parameters
    overridden = sorted(params & set(book.col) - set(PARAM_COLS))
    if overridden:
        print(f"parameters given for each genome in {where}: {', '.join(overridden)}")
    for col, why in [("file", "only the first is submitted"),
                     ("locus_tag_prefix", "each genome of a DDBJ submission needs its own")]:
        seen = {}
        for r in book.rows():
            if v := book.get(r, col):
                seen.setdefault(v, []).append(r)
        for v, rs in seen.items():
            if len(rs) > 1:
                print(f"warning: {col} {v} is in rows {', '.join(map(str, rs))} of {where} ({why})")
    n = skipped = 0
    for r in book.rows():
        file_label = book.get(r, "file")
        done = [x for x in runs.rows if x.get("file") == file_label and x.get("batch_name") == batch_name
                and x.get("run_id") and x.get("state") not in RETRY]
        if done:
            skipped += 1
            continue
        wf = dict(common)
        try:
            for k in params & set(book.col):
                if book.get(r, k):  # an empty cell keeps the value of the params sheet
                    wf[k] = expand_list(k, coerce(k, book.raw(r, k), props[k]["type"]), props)
        except ValueError as e:
            failed()
            pending_row(runs, file_label, batch_name).update(
                title=run_title(file_label), state="INVALID", updated_at=now(), message=str(e))
            runs.save()
            print(f"{file_label}: {e}")
            continue
        if meta := book.metadata(r, params):
            wf["metadata"] = meta
        n += submit_genome(cl, runs, book.path.parent / file_label, file_label, wf, batch_name, email)
    print(f"submitted {n} run(s) in batch {batch_name}"
          + (f"; {skipped} genome(s) already have a run in it" if skipped else ""))


def cmd_one(a):
    f = Path(a.fasta)
    cl = Client(dfast_token(a.dfast_token), a.server)  # chooses the server before its parameters are read
    wf = common_params(a.request, a.param) if (a.request or a.param) else {}
    meta = read_metadata_file(Path(a.metadata)) if a.metadata else {}
    for k in PARAM_COLS:
        v = getattr(a, k) or meta.pop(k, "")
        if v:
            wf[k] = v
    meta = {k: v for k, v in meta.items() if v}
    if meta:
        wf["metadata"] = meta
    runs = Runs(Path(a.runs_tsv))
    submit_genome(cl, runs, f, str(f), wf, a.batch_name or "", a.email or "")
    print(f"recorded in {a.runs_tsv}")


# ---------------------------------------------------------------- status / download / cancel / delete
def selected(runs: Runs, a):
    rows = [r for r in runs.rows if r.get("run_id")]
    if getattr(a, "batch_name", None):
        rows = [r for r in rows if r.get("batch_name") == a.batch_name]
    if a.run_id and (runs.tsv or runs.book):
        rows = [r for r in rows if r["run_id"] in a.run_id]
    return rows


def genus_species(name):
    words = [w for w in (name or "").replace("[", "").replace("]", "").split() if w != "Candidatus"]
    return " ".join(words[:2]).lower()


def summarize(cl: Client, row, detail):
    """Fill SUMMARY_COLS of a COMPLETE run from statistics.txt and dqc_outputs/dqc_result.json."""
    rid = row["run_id"]
    res = cl.get(f"/runs/{rid}/outputs/statistics.txt")
    if res.ok:
        st = dict(line.split("\t", 1) for line in res.text.splitlines() if "\t" in line)
        row.update(sequences=st.get("Number of Sequences", "").strip(),
                   total_length=st.get("Total Sequence Length (bp)", "").strip(),
                   cds=st.get("Number of CDSs", "").strip())
    res = cl.get(f"/runs/{rid}/outputs/dqc_outputs/dqc_result.json")
    if not res.ok:  # DFAST QC was not run
        return
    q = res.json()
    notes = []
    cc = q.get("cc_result") or {}
    if cc:
        row.update(completeness=str(cc.get("completeness", "")), contamination=str(cc.get("contamination", "")))
        if cc.get("genome_size_check") not in (None, "", "OK", "ok"):
            notes.append(cc["genome_size_check"])
    tc = q.get("tc_result")
    if tc:
        top = tc[0]
        row["taxonomy"] = f"{top.get('organism_name')} (ANI {top.get('ani')}%, {top.get('status')})"
        wf = detail.get("wfParams") or {}
        declared = wf.get("organism") or (wf.get("metadata") or {}).get("organism", "")
        if declared and genus_species(declared) != genus_species(top.get("organism_name")):
            notes.append(f"organism {declared} differs from DFAST QC")
    elif tc is not None and (detail.get("wfParams") or {}).get("perform_taxonomy_check", True):
        row["taxonomy"] = "no hit"
    row["qc_note"] = "; ".join(notes)


def refresh(cl: Client, row):
    res = cl.get(f"/runs/{row['run_id']}")
    if not res.ok:
        row.update(message=f"status {res.status_code}: {problem(res)}", updated_at=now())
        return
    j = res.json()
    row.update(state=j["state"], updated_at=now())
    if j["state"] == "COMPLETE" and not row.get("sequences"):
        try:
            summarize(cl, row, j)
        except (requests.RequestException, ValueError) as e:
            row["message"] = f"summary failed: {e}"
    if j["state"] == "FAILED":
        err = [x for x in (j.get("stderr") or "").splitlines() if x.strip()]
        row["message"] = "FAILED: " + (err[-1][:300] if err else "see the run on the web site")
    if not row.get("title") and j.get("title"):
        row["title"] = j["title"]


def do_status(runs: Runs, cl: Client, rows, quiet=False):
    """Refresh the runs that have not ended (and summarize COMPLETE runs once).
    Returns True when all of them have ended."""
    for r in rows:
        if r.get("state") not in FINAL or (r.get("state") == "COMPLETE" and not r.get("sequences")):
            refresh(cl, r)
    runs.save()
    latest = {}  # the last run of each genome in each batch: a FAILED run submitted again is not a problem
    for r in rows:
        latest[(r.get("file") or r.get("run_id"), r.get("batch_name", ""))] = r
    if any(r.get("state") == "FAILED" for r in latest.values()):
        problems()
    if quiet:
        return all(r.get("state") in FINAL for r in rows)
    for r in rows:
        print(show(r))
    counts = {}
    for r in rows:
        counts[r.get("state") or "-"] = counts.get(r.get("state") or "-", 0) + 1
    print(time.strftime("%H:%M:%S"), ", ".join(f"{k} {v}" for k, v in sorted(counts.items())), flush=True)
    return all(r.get("state") in FINAL for r in rows)


def fetch(cl: Client, path, dest: Path, params=None):
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_name(dest.name + ".part")
    with cl.get(path, params=params, stream=True, timeout=600) as res:
        if not res.ok:
            raise RuntimeError(f"{res.status_code}: {problem(res)}")
        with open(tmp, "wb") as fh:
            for chunk in res.iter_content(1 << 20):
                fh.write(chunk)
    os.replace(tmp, dest)


def extract(zpath: Path, dest: Path):
    """Extract outputs.zip into dest without its dfast_{run_id}_outputs/ folder."""
    root = dest.resolve()
    with zipfile.ZipFile(zpath) as z:
        for m in z.infolist():
            parts = Path(m.filename).parts[1:]
            if m.is_dir() or not parts:
                continue
            out = dest.joinpath(*parts)
            if root not in out.resolve().parents:
                raise RuntimeError(f"unsafe path in zip: {m.filename}")
            out.parent.mkdir(parents=True, exist_ok=True)
            with z.open(m) as src, open(out, "wb") as fh:
                fh.write(src.read())


def download_run(cl: Client, row, formats, outdir: Path, force: bool, rows=()):
    base, name = result_base(row, outdir, rows)
    rid = row["run_id"]
    stamp = base / f".{name}.run_id"  # which run the files of this name came from
    if stamp.exists() and stamp.read_text().strip() != rid:
        print(f"{name}: the files there are of run {stamp.read_text().strip()}; downloading again")
        force = True
    base.mkdir(parents=True, exist_ok=True)
    stamp.write_text(rid + "\n")
    got = []
    if "zip" in formats or "all" in formats:
        z = base / f"{name}.outputs.zip"
        if force or not z.exists():
            fetch(cl, f"/runs/{rid}/outputs.zip", z)
            print(f"{name}: {z}")
        if "all" in formats:
            extract(z, base / name)
            print(f"{name}: extracted into {base / name}")
            got.append(str(base / name))
            if "zip" not in formats:
                z.unlink()
        else:
            got.append(str(z))
    patterns = [p for f in formats for p in (FORMATS[f] or [])]
    if patterns:
        res = cl.get(f"/runs/{rid}/outputs")
        if not res.ok:
            raise RuntimeError(f"output list {res.status_code}: {problem(res)}")
        paths = [o["path"] for o in res.json()["outputs"] if any(fnmatch.fnmatch(o["path"], p) for p in patterns)]
        if not paths:
            raise RuntimeError(f"no output matches {','.join(formats)}")
        for p in paths:
            dest = base / name / p
            if force or not dest.exists():
                fetch(cl, f"/runs/{rid}/outputs/{quote(p, safe='/')}", dest)
                print(f"{name}: {dest}")
        got.append(str(base / name))
    return "; ".join(dict.fromkeys(got))


def do_download(runs: Runs, cl: Client, rows, formats, outdir: Path, force=False):
    do_status(runs, cl, rows, quiet=True)
    n = 0
    for r in rows:
        if r.get("state") != "COMPLETE":
            print(f"{label(r)}: skipped ({r.get('state') or 'no state'})")
            continue
        try:
            r["output"] = download_run(cl, r, formats, outdir, force, runs.rows)
            r["updated_at"] = now()
            n += 1
        except (RuntimeError, requests.RequestException, zipfile.BadZipFile) as e:
            failed()
            r["message"] = f"download failed: {e}"
            print(f"{label(r)}: download failed: {e}")
        runs.save()
    print(f"downloaded the results of {n} run(s) into {outdir}")


def result_base(row, outdir: Path, rows=()):
    """<outdir>/<batch_name> and the name of the run's results: the title of its FASTA file, followed
    by -<first 8 characters of the run ID> when another COMPLETE run of the batch has the same title
    (e.g. genomes/a.fna and other/a.fna)."""
    base = outdir / row["batch_name"] if row.get("batch_name") else outdir
    title = lambda r: run_title(r["file"]) if r.get("file") else label(r)
    name = title(row)
    if any(o.get("run_id") != row["run_id"] and o.get("batch_name", "") == row.get("batch_name", "")
           and o.get("state") == "COMPLETE" and title(o) == name for o in rows):
        name = f"{name}-{row['run_id'][:8]}"
    return base, name


def validate_run(cl: Client, row, outdir: Path, rows=()):
    """Make the record of a COMPLETE run (once) and check its MSS files with ddbj-validator.
    Writes the findings to <outdir>/<batch_name>/<name>.ddbj_validator.tsv; returns the summary."""
    rid = row["run_id"]
    rec = row.get("record_id")
    if not rec:
        res = cl.get(f"/runs/{rid}")
        if not res.ok:
            raise RuntimeError(f"run {res.status_code}: {problem(res)}")
        rec = res.json().get("recordId")
    if not rec:
        res = cl.post("/records", {"runId": rid})
        if res.status_code == 409:  # made in the meantime, e.g. on the web site
            rec = cl.get(f"/runs/{rid}").json().get("recordId")
        elif not res.ok:
            raise RuntimeError(f"record {res.status_code}: {problem(res)}")
        else:
            rec = res.json()["recordId"]
    if not rec:
        raise RuntimeError("the record of the run was not found")
    row["record_id"] = rec
    res = cl.post(f"/records/{rec}/ddbj-validator")
    if not res.ok:
        raise RuntimeError(f"ddbj-validator {res.status_code}: {problem(res)}")
    j = res.json()
    findings = j.get("findings") or []
    base, name = result_base(row, outdir, rows)
    base.mkdir(parents=True, exist_ok=True)
    report = base / f"{name}.ddbj_validator.tsv"
    with open(report, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, delimiter="\t", lineterminator="\n")
        w.writerow(["severity", "level", "code", "region", "message"])
        for f in findings:
            w.writerow([str(f.get(k, "")).replace("\t", " ").replace("\n", " ")
                        for k in ("severity", "level", "code", "region", "message")])
    codes = list(dict.fromkeys(f.get("code", "") for f in findings if f.get("severity") in ("error", "warning")))
    summary = f"error {j.get('errorCount', 0)}, warning {j.get('warningCount', 0)}" + (
        f" ({', '.join(codes[:10])}{', ...' if len(codes) > 10 else ''})" if codes else "")
    groups = {}  # one line for each code: the same finding is often given for every sequence
    for f in findings:
        if f.get("severity") in ("error", "warning"):
            groups.setdefault((f["severity"], f.get("code", "")), []).append(f)
    for (sev, code), fs in sorted(groups.items(), key=lambda x: x[0][0] != "error"):
        where = fs[0].get("region", "")[:50] + (f" and {len(fs) - 1} more" if len(fs) > 1 else "")
        print(f"  {sev:<7} {code} {fs[0].get('message', '')[:200]}" + (f" [{where}]" if where.strip() else ""))
    return summary, report


def do_validate(runs: Runs, cl: Client, rows, outdir: Path, force=False):
    do_status(runs, cl, rows, quiet=True)
    n = errors = 0
    for r in rows:
        if r.get("state") != "COMPLETE":
            print(f"{label(r)}: skipped ({r.get('state') or 'no state'})")
            continue
        if r.get("validator") and not force:
            print(f"{label(r)}: {r['validator']} (checked before; --force to check again)")
            continue
        print(f"{label(r)}: ddbj-validator")
        try:
            summary, report = validate_run(cl, r, outdir, runs.rows)
            r.update(validator=summary, updated_at=now())
            print(f"{label(r)}: {summary} -> {report}")
            n += 1
            if not summary.startswith("error 0,"):
                errors += 1
                problems()
        except (RuntimeError, requests.RequestException) as e:
            failed()
            r["message"] = f"validate failed: {e}"
            print(f"{label(r)}: validate failed: {e}")
        runs.save()
    print(f"checked {n} run(s) with ddbj-validator" + (f"; {errors} with errors" if errors else ""))


def confirm(what, rows, yes):
    if not rows:
        print(f"no run to {what}")
        return False
    for r in rows:
        print("  " + show(r))
    if yes:
        return True
    if not sys.stdin.isatty():
        sys.exit(f"give --yes to {what} {len(rows)} run(s) without a terminal")
    return input(f"{what} these {len(rows)} run(s)? [y/N] ").strip().lower() in ("y", "yes")


def do_cancel(runs: Runs, cl: Client, rows, yes):
    rows = [r for r in rows if r.get("state") not in FINAL]
    if not confirm("cancel", rows, yes):
        return
    for r in rows:
        res = cl.post(f"/runs/{r['run_id']}/cancel")
        if res.ok:
            r.update(state=res.json().get("state", r.get("state")), message="cancel requested")
        else:
            failed()
            r["message"] = f"cancel {res.status_code}: {problem(res)}"
        r["updated_at"] = now()
        print(f"{label(r)}: {r['message']}")
    runs.save()
    print("a canceled run becomes CANCELED once the server stops it: check with status")


def do_delete(runs: Runs, cl: Client, rows, yes):
    rows = [r for r in rows if r.get("state") != "DELETED"]
    if not confirm("delete", rows, yes):
        return
    for r in rows:
        res = cl.post(f"/runs/{r['run_id']}/delete")
        if res.ok:
            r.update(state=res.json().get("state", "DELETED"), message="deleted")
        elif res.status_code == 409:
            failed()
            r["message"] = "not deleted: the run is QUEUED or RUNNING; cancel it first"
        else:
            failed()
            r["message"] = f"delete {res.status_code}: {problem(res)}"
        r["updated_at"] = now()
        print(f"{label(r)}: {r['message']}")
    runs.save()


# ---------------------------------------------------------------- main
# shortcuts for parameters often changed: option -> (dest, help); each becomes a --param
SHORTCUTS = [
    ("--no-taxonomy-check", "no_taxonomy_check", "no taxonomy check by DFAST QC (perform_taxonomy_check=false)"),
    ("--no-completeness-check", "no_completeness_check",
     "no completeness check by CheckM (perform_completeness_check=false)"),
    ("--no-qc", "no_qc", "neither check (both of the above)"),
    ("--gtdb", "gtdb", "also assign the GTDB taxonomy (perform_gtdb_taxonomy_assignment=true)"),
    ("--fix-origin", "fix_origin", "start the chromosome at dnaA (fix_origin=true; for complete genomes)"),
    ("--cog", "cog", "search COG (enable_cdd=true)"),
    ("--hmm", "hmm", "search NCBIfam / TIGRFAM (enable_hmm=true)"),
]


def add_shortcuts(p):
    for opt, dest, h in SHORTCUTS:
        p.add_argument(opt, dest=dest, action="store_true", help=h)
    p.add_argument("--modules", help="accessory annotation modules, comma-separated, from amr, vf, plasmid, "
                   "mge, integron, defense; all for every module, none for no module (modules=...)")


def shortcut_params(a):
    """The --param KEY=VALUE of the shortcut options, followed by those of --param itself; a key given
    both ways stops the command."""
    out = []
    if a.no_taxonomy_check or a.no_qc:
        out.append("perform_taxonomy_check=false")
    if a.no_completeness_check or a.no_qc:
        out.append("perform_completeness_check=false")
    for dest, kv in [("gtdb", "perform_gtdb_taxonomy_assignment=true"), ("fix_origin", "fix_origin=true"),
                     ("cog", "enable_cdd=true"), ("hmm", "enable_hmm=true")]:
        if getattr(a, dest):
            out.append(kv)
    if a.modules is not None:
        out.append(f"modules={a.modules}")  # all / none: expanded by common_params from the server's list
    keys = {kv.split("=", 1)[0] for kv in out}
    both = sorted(keys & {kv.split("=", 1)[0] for kv in a.param or []})
    if both:
        sys.exit(f"{', '.join(both)} given both by --param and by an option: give it once")
    return out + list(a.param or [])



def parse_formats(s):
    fs = [x.strip() for x in s.split(",") if x.strip()]
    bad = [x for x in fs if x not in FORMATS]
    if bad or not fs:
        raise argparse.ArgumentTypeError(f"unknown format {bad}; choose from {','.join(FORMATS)}")
    return fs


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("init", help="make the workbook")
    p.add_argument("workbook")
    p.add_argument("--genomes", default="data", help="directory of FASTA files (default: data)")
    p.add_argument("--metadata", help="directory of <FASTA name without extension>.metadata.txt")
    p.add_argument("--request", help="request.json whose wfParams fill the params sheet "
                   "(default: the server's defaults)")
    p.add_argument("--sheet", default="genomes", help="name of the genomes sheet (default: genomes)")
    p.add_argument("--force", action="store_true", help="overwrite the workbook")
    p.add_argument("--server", help="DFAST server for the parameters: production, beta or a URL "
                   "(default: the DFAST_SERVER environment variable, else production once it offers "
                   "the new API, else beta)")

    p = sub.add_parser("one", help="submit one FASTA file without a workbook")
    p.add_argument("fasta")
    p.add_argument("--metadata", help="metadata file (key<TAB>value); organism, strain and "
                   "locus_tag_prefix in it go to the parameters")
    p.add_argument("--organism")
    p.add_argument("--strain")
    p.add_argument("--locus-tag-prefix", dest="locus_tag_prefix")
    p.add_argument("--request", help="request.json whose wfParams hold the other parameters "
                   "(default: the server's defaults)")
    p.add_argument("--param", action="append", metavar="KEY=VALUE", help="a parameter (repeatable)")
    add_shortcuts(p)
    p.add_argument("--batch-name", help="tag the run with this batch name")
    p.add_argument("--email", help="address to mail when the run ends")
    p.add_argument("--runs-tsv", default="runs.tsv", help="TSV file to record the run in (default: runs.tsv)")
    p.add_argument("--dfast-token", help="token for scripts (default: the DFAST_TOKEN environment variable)")
    p.add_argument("--server", help="DFAST server: production, beta or a URL (default: the DFAST_SERVER environment "
                   "variable, else the server whose web site made the token")

    for c, h in [("submit", "submit the genomes of the workbook"), ("run", "submit, wait, download"),
                 ("status", "refresh the state of the runs"), ("download", "download results"),
                 ("cancel", "cancel QUEUED / RUNNING runs"), ("delete", "delete runs on the server"),
                 ("validate", "check the DDBJ submission files with ddbj-validator")]:
        p = sub.add_parser(c, help=h)
        if c in ("submit", "run"):
            p.add_argument("workbook", help="the workbook (.xlsx), or a TSV file of the genomes (.tsv) "
                           "with the columns of the genomes sheet")
            p.add_argument("--sheet", default="genomes", help="the sheet of the genomes (default: genomes)")
            p.add_argument("--batch-name", help="default: the workbook name without .xlsx, "
                           "followed by -<sheet> for a sheet other than genomes; the TSV file name without .tsv")
            p.add_argument("--request", help="with a TSV file: request.json whose wfParams are the "
                           "parameters (default: the server's defaults)")
            add_shortcuts(p)
            p.add_argument("--param", action="append", metavar="KEY=VALUE",
                           help="a parameter for every run, in place of the params sheet or --request (repeatable)")
            p.add_argument("--email", help="address to mail when runs end "
                           "(default: notification_email in the settings sheet)")
        else:
            p.add_argument("source", nargs="?", help="the workbook (.xlsx) or a runs TSV file")
            p.add_argument("--run-id", nargs="+", default=[], help="these runs only, or these runs without a source")
            p.add_argument("--batch-name", help="the runs of this batch only")
        p.add_argument("--runs-tsv", help="TSV file of the runs (default: <workbook>.runs.tsv)")
        p.add_argument("--dfast-token", help="token for scripts (default: the DFAST_TOKEN "
                       "environment variable, then DFAST_TOKEN in the settings sheet)")
        p.add_argument("--server", help="DFAST server: production, beta or a URL (default: the DFAST_SERVER environment "
                   "variable, else the server whose web site made the token")
        if c in ("download", "run"):
            p.add_argument("--format", type=parse_formats, default=["zip"],
                           help=f"comma-separated, from {','.join(FORMATS)} (default: zip)")
            p.add_argument("--outdir", default="results", help="default: results (files go to "
                           "<outdir>/<batch_name>/)")
            p.add_argument("--force", action="store_true", help="download files that exist again")
        if c == "run":
            p.add_argument("--interval", type=int, default=60, help="seconds between status checks (default: 60)")
            p.add_argument("--validate", action="store_true", help="then check the runs with ddbj-validator")
        if c == "validate":
            p.add_argument("--outdir", default="results", help="default: results (reports go to "
                           "<outdir>/<batch_name>/<name>.ddbj_validator.tsv)")
            p.add_argument("--force", action="store_true", help="check runs that were checked before again")
        if c in ("cancel", "delete"):
            p.add_argument("--yes", action="store_true", help="do not ask for confirmation")
    a = ap.parse_args()

    if a.cmd in ("submit", "run", "one"):
        a.param = shortcut_params(a)
    if a.cmd == "init":
        return cmd_init(a)
    if a.cmd == "one":
        return cmd_one(a)

    src = getattr(a, "workbook", None) or a.source
    book = genomes = None
    if src and Path(src).suffix.lower() in (".xlsx", ".xlsm"):
        book = Book(Path(src), getattr(a, "sheet", None))
        genomes = book
        tsv = Path(a.runs_tsv) if a.runs_tsv else Path(src).with_suffix(".runs.tsv")
    elif a.cmd in ("submit", "run"):
        if Path(src).suffix.lower() not in TSV_EXT:
            sys.exit(f"{src}: give the workbook (.xlsx) or a TSV file of the genomes (.tsv)")
        genomes = GenomeTable(Path(src), a.request, a.param)
        tsv = Path(a.runs_tsv) if a.runs_tsv else Path(src).with_suffix(".runs.tsv")
    elif src and is_genome_tsv(Path(src)):  # status genomes.tsv: its runs TSV file
        tsv = Path(a.runs_tsv) if a.runs_tsv else Path(src).with_suffix(".runs.tsv")
        if not tsv.exists():
            sys.exit(f"{src} is a TSV file of genomes and {tsv} is not found")
    elif src:
        if a.runs_tsv:
            sys.exit("give either a runs TSV file or --runs-tsv, not both")
        tsv = Path(src)
        if not tsv.exists():
            sys.exit(f"{tsv} not found")
    elif a.run_id:
        tsv = Path(a.runs_tsv) if a.runs_tsv else None
    else:
        sys.exit("give the workbook, a runs TSV file, or --run-id")
    runs = Runs(tsv, book)
    cl = Client(dfast_token(a.dfast_token, book), a.server)

    if a.cmd in ("submit", "run"):
        if a.request and book:
            sys.exit("--request is for a TSV file of genomes; the workbook has the params sheet")
        if not a.batch_name:
            a.batch_name = Path(a.workbook).stem + ("" if not book or a.sheet == "genomes" else f"-{a.sheet}")
        do_submit(genomes, runs, cl, a.batch_name, a.email or genomes.settings().get("notification_email", ""),
                  a.param)
        a.run_id = []
    if not (tsv and tsv.exists()) and not book:  # --run-id without a record file
        runs.rows = [{**{k: "" for k in RUN_COLS}, "run_id": rid} for rid in a.run_id]
    rows = selected(runs, a)
    if a.cmd == "submit":
        return
    if not rows:
        sys.exit("no run found")
    if a.cmd == "status":
        do_status(runs, cl, rows)
    elif a.cmd == "run":
        while not do_status(runs, cl, rows):
            time.sleep(a.interval)
        do_download(runs, cl, rows, a.format, Path(a.outdir), a.force)
        if a.validate:
            do_validate(runs, cl, rows, Path(a.outdir))
    elif a.cmd == "download":
        do_download(runs, cl, rows, a.format, Path(a.outdir), a.force)
    elif a.cmd == "cancel":
        do_cancel(runs, cl, rows, a.yes)
    elif a.cmd == "delete":
        do_delete(runs, cl, rows, a.yes)
    elif a.cmd == "validate":
        do_validate(runs, cl, rows, Path(a.outdir), a.force)


if __name__ == "__main__":
    main()
    sys.exit(1 if OUTCOME["failed"] else 2 if OUTCOME["problems"] else 0)
