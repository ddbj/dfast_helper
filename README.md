# dfast_helper

English | [日本語](README_ja.md)

Batch submission helper for the [DFAST](https://dfast.ddbj.nig.ac.jp/) REST API.
The genomes and their DDBJ metadata are listed in an Excel workbook, which also
holds the DFAST Core parameters shared by every run, or in a TSV file (see
[Without Excel](#without-excel-a-tsv-file-of-genomes)). The script uploads the
genomes, starts one DFAST Core run per genome, keeps track of each run's state
(in the workbook and a TSV file), downloads the results, and can check the DDBJ
submission files with ddbj-validator.

## Requirements

- Python 3.10 or later, run in one of these ways:
  - [uv](https://docs.astral.sh/uv/): `uv run dfast_batch.py ...` installs the
    dependencies declared inline in the script.
  - [pipx](https://pipx.pypa.io/) 1.4 or later: `pipx run dfast_batch.py ...` does the same.
  - pip: install the dependencies once, then run the script with `python`:

    ```sh
    python3 -m venv .venv
    source .venv/bin/activate          # Windows: .venv\Scripts\activate
    pip install -r requirements.txt
    python dfast_batch.py ...
    ```

  The examples below use `uv run`; with pipx or pip, put `pipx run` or `python`
  in its place.
- A DDBJ Account and a DFAST **token for scripts**
  (DFAST web site → a workflow page → "Batch Runs and API" → "Create Token").
  It is valid for 7 days. Give it in one of these ways (the first one found is used):
  1. the `--dfast-token` option,
  2. the environment variable `DFAST_TOKEN`,
  3. the `DFAST_TOKEN` row of the workbook's `settings` sheet.

  To keep it in a file, copy `.env.example` to `.env`, fill in `DFAST_TOKEN=`,
  and run the script with `uv run --env-file .env dfast_batch.py ...`
  (`.env` is ignored by git). pipx and python do not read `.env`: set the
  environment variable (`export DFAST_TOKEN=...`; Windows: `set DFAST_TOKEN=...`)
  or use the settings sheet.

  A token written in the workbook travels with the file: clear it before sharing the workbook.

  A token works only on the DFAST server whose web site made it, and the script
  uses that server: a token from the beta site (`dfast-beta.ddbj.nig.ac.jp`) goes
  to the beta server, any other to `dfast.ddbj.nig.ac.jp`. Until the new DFAST is
  released there, `dfast.ddbj.nig.ac.jp` runs the legacy DFAST and the script
  stops with a message saying so. To choose the server yourself, give
  `--server production`, `--server beta` or a URL (or set `DFAST_SERVER`).
  `init` uses `dfast.ddbj.nig.ac.jp` once it offers the new DFAST, the beta server until then.

## Usage

```sh
# 1. Make a workbook from a directory of FASTA files (and optional metadata files)
uv run dfast_batch.py init batch.xlsx --genomes genomes/ --metadata metadata/
#    (the params sheet gets the server's defaults; --request request.json to start from other values)

# 2. Edit batch.xlsx in Excel, then close it

# 3. Submit, wait for every run, and download the results of each run
export DFAST_TOKEN=...   # or --dfast-token ..., or the settings sheet
uv run dfast_batch.py run batch.xlsx --batch-name isolates-2026-12 --format ddbj,gbk
```

[`examples/batch_example.xlsx`](examples/batch_example.xlsx) shows a filled-in
row for each kind of genome, one sheet each: `minimum` (only `file`,
`organism`, `strain` and `locus_tag_prefix`), `wgs` (draft genome), `gnm`
(complete genome), `mag-wgs` (draft MAG) and `mag` (complete MAG), each with only
the columns that its kind uses. They are typical submissions of unpublished
genomes: they have no `status` (DFAST fills in `Unpublished`, which needs no `year`),
consortium, journal or page columns. The `all` sheet has every column and a row of
each kind: start from it for a batch that mixes kinds, e.g. draft and complete
genomes. Choose a sheet with `--sheet`, e.g.
`run batch_example.xlsx --sheet gnm`. Its submitters and accessions are dummies,
and its FASTA files (`genomes/*.fna`) are not included: copy it and put your own
files in the `file` column. [`examples/make_example.py`](examples/make_example.py)
makes it.

Or step by step:

```sh
uv run dfast_batch.py submit   batch.xlsx --batch-name isolates-2026-12
uv run dfast_batch.py status   batch.xlsx
uv run dfast_batch.py download batch.xlsx --format zip --outdir results
```

| Command | What it does |
| --- | --- |
| `init` | make the workbook |
| `submit` | validate and submit each genome that has no run in the batch yet |
| `one` | validate and submit one FASTA file without a workbook (`--metadata`, `--organism`, `--strain`, `--locus-tag-prefix`, `--request`, `--param KEY=VALUE`); recorded in `runs.tsv` |
| `status` | refresh and show the state of the runs |
| `download` | download the results of `COMPLETE` runs |
| `run` | `submit`, poll every `--interval` seconds (60) until every run ends, then `download` (and `validate` with `--validate`) |
| `cancel` | cancel `QUEUED` / `RUNNING` runs (asks first; `--yes` to skip) |
| `delete` | delete runs on the server (asks first; `--yes`). Cancel active runs first |
| `validate` | check the DDBJ submission files (`.ann`, `.fasta`) of `COMPLETE` runs with ddbj-validator (see below) |

`status`, `download`, `cancel` and `delete` take the workbook, a runs TSV file,
or run IDs (`--run-id ID ...`), and `--batch-name` to choose the runs of one batch.

### Without Excel: a TSV file of genomes

`submit` and `run` also take a TSV file (`.tsv`) in place of the workbook. It
has the columns of the `genomes` sheet (a header row, then one row per genome;
`file` is relative to the TSV file), and `init` makes one when given a `.tsv` name.
[`examples/genomes_example.tsv`](examples/genomes_example.tsv) has the columns and
rows of the `all` sheet of the example workbook (a genome of each kind).

```sh
uv run dfast_batch.py init genomes.tsv --genomes genomes/ --metadata metadata/
uv run dfast_batch.py run genomes.tsv --param modules=amr,vf --email you@example.org --format ddbj
uv run dfast_batch.py status genomes.tsv      # reads genomes.runs.tsv
```

There are no `params` and `settings` sheets: the parameters are the server's
defaults, or the `wfParams` of `--request request.json`, and `--param KEY=VALUE`
(repeatable) changes one; give the mail address with `--email` and the token
with `--dfast-token` or `DFAST_TOKEN`. The runs are recorded in
`<name>.runs.tsv`, and the batch name is the file name without `.tsv`.
`--param` also works with a workbook, over the `params` sheet.

### Recorded runs

Every submitted run is recorded in two places, which hold the same columns
(`file`, `title`, `batch_name`, `run_id`, `state`, `submitted_at`, `updated_at`,
the summary columns below, `output`, `record_id`, `validator`, `message`):

- the `runs` sheet of the workbook,
- a TSV file next to it, `<workbook>.runs.tsv` (change it with `--runs-tsv`).

The TSV file is written first, so the run IDs are kept even if the workbook
cannot be saved. It can be used in place of the workbook, e.g. on a server
without Excel: `uv run dfast_batch.py status batch.runs.tsv`. A command given
the TSV file updates only the TSV file; the workbook catches up the next time
it is given: runs that are only in the TSV file are added to the `runs` sheet,
and a run in both keeps the row updated last.

`submit` skips a genome (`file`) that already has a run in the same batch,
unless that run is `FAILED`, `CANCELED` or `DELETED`. Genomes that failed the
check (`INVALID`) or the submission (`NOT_SUBMITTED`) get a row with the reason
in `message` and are tried again by the next `submit`. To run every genome
again, give a new `--batch-name`.

Before the upload, `submit` also stops a FASTA file larger than 25 MB (also
after gzip is uncompressed) or without a `>` header, and warns about a `file` or
a `locus_tag_prefix` that is in two rows of the sheet.

The uploaded FASTA file can be read for 12 hours. When the computers of DFAST
are busy, a run may wait longer than that before it starts, and then fails:
run `submit` (or `run`) again, which submits the `FAILED` genomes again.

`--email ADDRESS` (or `notification_email` in the `settings` sheet) has DFAST
mail the address when the runs end; runs that end close together come in one
mail.

#### Summary of each run

When a run is `COMPLETE`, `status` (and `run`, `download`, `validate`, which
check the state first) fills these columns from `statistics.txt` and the DFAST
QC result:

| Column | Value |
| --- | --- |
| `sequences`, `total_length`, `cds` | number of sequences, total length (bp), number of CDSs |
| `completeness`, `contamination` | CheckM completeness and contamination (%) |
| `taxonomy` | the closest type strain by ANI, e.g. `Levilactobacillus brevis (ANI 97.67%, conclusive)` |
| `qc_note` | what to check: the given `organism` differs from the taxonomy, or the genome size is out of the expected range |

### Download formats

`--format` takes one or more of these, comma-separated (default `zip`).
Files go to `<outdir>/<batch_name>/` (`--outdir`, default `results`), named
after the FASTA file (`<name>`: `a` for `a.fna` or `a.fna.gz`). When two
`COMPLETE` runs of a batch have FASTA files of the same name (e.g.
`genomes/a.fna` and `other/a.fna`), the first 8 characters of the run ID are
added: `a-407b696a`. Files that exist are not downloaded again unless `--force`
is given, or they came from another run.

| Format | Files |
| --- | --- |
| `zip` | `<name>.outputs.zip`, every output file |
| `all` | every output file, extracted into `<name>/` |
| `ddbj` | `ddbj/*.ann`, `ddbj/*.fasta` (files for DDBJ submission) |
| `gbk`, `embl`, `gff`, `fna` | `genome.gbk`, `genome.embl`, `genome.gff`, `genome.fna` |
| `faa`, `cds`, `rna` | `protein.faa`, `cds.fna`, `rna.fna` |
| `stats`, `pseudo`, `record`, `log` | `statistics.txt`, `pseudogene_summary.tsv`, `ddbj_record.json`, `application.log` |
| `dqc` | `dqc_outputs/*` (DFAST QC results) |
| `amr`, `accessory` | `amr_summary.tsv`, `accessory_summary.tsv` (hits of the `modules`, when there are any) |

### ddbj-validator

`validate` makes the DFAST record of each `COMPLETE` run (once; the record is
the editable annotation on the DFAST web site) and checks its MSS files with
[ddbj-validator](https://www.ddbj.nig.ac.jp/). It writes the record ID and a
summary such as `error 0, warning 1 (ANN0470)` to the `record_id` and
`validator` columns, prints the errors and warnings, and writes every finding to
`<outdir>/<batch_name>/<name>.ddbj_validator.tsv`. DDBJ asks for every error to
be fixed. Runs checked before are skipped unless `--force` is given (e.g. after
editing the record on the web site).

```sh
uv run dfast_batch.py validate batch.xlsx
uv run dfast_batch.py run batch.xlsx --format ddbj --validate
```

### Workbook

| Sheet | Contents |
| --- | --- |
| `genomes` | input, one row per genome: `file` (FASTA path relative to the workbook), `project_type`, `organism`, `strain`, `isolate`, `locus_tag_prefix`, the columns for complete genomes and MAGs, and DDBJ metadata columns. A workbook can have several sheets of genomes: choose one with `--sheet` (default `genomes`) |
| `runs` | written by the script, one row per run (see above) |
| `params` | DFAST Core parameters common to all runs (`parameter`, `value`, `type`, `choices`, ...) |
| `settings` | `key` / `value` / `description`; `DFAST_TOKEN` holds the token for scripts (optional, see above) |
| `Instructions` | what the sheets are and what the header colours and marks mean |

Headers of the `genomes` sheet are coloured as in the DDBJ Excel files
(BioSample, DRA) and also carry a mark, for readers who cannot tell the colours
apart and for black-and-white printing. The marks are not part of the column
name, so `file *` and `file` are the same column.

| Mark | Colour | Columns |
| --- | --- | --- |
| `*` required | orange | `file` |
| `**` one of the pair | green | `strain` / `isolate`: DDBJ needs a `strain`, or an `isolate` for a MAG |
| `#` recommended | yellow | `organism`, `locus_tag_prefix`, and what DDBJ needs (not needed to run DFAST): `bioproject`, `biosample`, `submitter`, `contact`, `email`, `institute`, `country`, `city`, `street`, `zip`, `reference`, `author`, `status`, `assembly_method`, `genome_coverage`, `sequencing_technology` |
| (none) optional | blue | the rest, including the columns needed only for some kinds of genome (below): `project_type`, `seq_names`, `seq_types`, `seq_topologies`, `metagenome_source`, `environmental_sample` |

The legend is in the rows above the header and in the `Instructions` sheet.
Rows above the header whose first cell starts with `#` are not read, so they
can be deleted; a workbook whose header is in row 1 also works.
A cell turns red when the `project_type` of its row needs it and it is empty.

Cells with fixed values have a dropdown (`project_type`, `status`,
`environmental_sample`, and parameter columns such as `fix_origin`), and these
cells refuse values in the wrong form: `locus_tag_prefix` (3-12 letters and
digits, starting with a letter), `seq_types`, `seq_topologies`, `bioproject`
(`PRJ...`), `biosample` (`SAM...`), `hold_date` (`YYYYMMDD`) and
`genome_coverage` (e.g. `100x`). Excel checks only what is typed: a value pasted
in or made by `init` is not checked until the cell is edited.

`submit` warns about a genome without a recommended value, but submits it.
DDBJ needs `organism`, and `strain` (or `isolate` for a MAG); without
`locus_tag_prefix` the locus tags start with `LOCUS`.

#### Kind of genome (`project_type`)

| `project_type` | Genome | Also needed |
| --- | --- | --- |
| `wgs` or empty | draft genome | `strain` |
| `gnm` | complete genome | `strain`, `seq_names`, `seq_types`, `seq_topologies` |
| `mag-wgs` | draft metagenome-assembled genome (MAG) | `isolate`, `metagenome_source` |
| `mag` | complete MAG | `isolate`, `metagenome_source`, `seq_names`, `seq_types`, `seq_topologies` |

For a complete genome give one value for each sequence, in the order of the
FASTA file, separated by commas: `seq_names` such as `Chromosome,pABC1`,
`seq_types` `c` (chromosome) or `p` (plasmid), `seq_topologies` `c` (circular)
or `l` (linear). Every sequence is kept as it is (`minimum_length` and
`sort_sequence` do not apply). For a MAG, `strain` is left out of the files and
`environmental_sample` is set to `TRUE` when it is empty.

`submit` checks each genome before the upload. It does not submit a genome that
would make the run fail (an unknown `project_type`; for a complete genome, a
missing `seq_*` column, a number of values that differs from the number of
sequences in the FASTA file, or a `seq_types` / `seq_topologies` value other than
`c`, `p` / `c`, `l`): it marks it `INVALID` with the reason in `message`. It
warns about what DDBJ needs (e.g. no `isolate` for a MAG), but submits the genome.

#### Options for common parameters

`submit`, `run` and `one` take these options for parameters often changed. They
apply to every genome of the command, over the `params` sheet (or the server's
defaults); a column of the genomes sheet still sets the genome of its row.

| Option | Parameter |
| --- | --- |
| `--no-taxonomy-check` | `perform_taxonomy_check=false` (DFAST QC) |
| `--no-completeness-check` | `perform_completeness_check=false` (CheckM) |
| `--no-qc` | both of the above |
| `--gtdb` | `perform_gtdb_taxonomy_assignment=true` |
| `--modules all`, `--modules amr,vf`, `--modules none` | `modules` (`all`: every accessory module of the server) |
| `--fix-origin` | `fix_origin=true` |
| `--cog`, `--hmm` | `enable_cdd=true`, `enable_hmm=true` |

Any other parameter: `--param KEY=VALUE` (repeatable), e.g.
`--param genetic_code=4`. A parameter given both by an option and by `--param`
stops the command.

```sh
uv run dfast_batch.py run batch.xlsx --no-qc --modules all --format ddbj
```

#### Parameters for one genome

A column named after a DFAST Core parameter (any key of the `params` sheet, such
as `fix_origin`) sets that parameter for the genome of its row; an empty cell
keeps the value of the `params` sheet. For example, add a `fix_origin` column and
set it to `TRUE` for the complete genomes of a batch only.

A parameter that takes several values, such as `modules` (accessory annotation:
`amr`, `vf`, `plasmid`, `mge`, `integron`, `defense`), is written comma-separated,
e.g. `amr,vf` (or `all`, `none`), in the `params` sheet or in a column of the genomes sheet.

Workbooks made by earlier versions kept the run columns in the `genomes`
sheet; the script moves them to the `runs` sheet the first time it saves such a workbook.

## Exit status

| Status | Meaning |
| --- | --- |
| 0 | everything went well |
| 1 | something the command did failed: a genome `INVALID` or `NOT_SUBMITTED`, a download, a ddbj-validator check, a cancel or a delete; or the command stopped with a message |
| 2 | nothing failed, but a run is `FAILED` (and not submitted again) or ddbj-validator found errors |

## License

Apache License 2.0 (see [LICENSE](LICENSE)), the same as
[ddbj-validator](https://github.com/ddbj/ddbj-validator).
