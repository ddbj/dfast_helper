# /// script
# requires-python = ">=3.10"
# dependencies = ["boto3", "requests", "openpyxl"]
# ///
"""Make examples/batch_example.xlsx (one genomes sheet for each kind of genome) and
examples/genomes_example.tsv (the rows of the all sheet, for submit / run without Excel).

  uv run examples/make_example.py [OUTPUT.xlsx]     (the TSV file goes next to it: OUTPUT.tsv)

Sheets: minimum (file, organism, strain and locus_tag_prefix only), wgs (draft genome),
gnm (complete genome), mag-wgs (draft MAG), mag (complete MAG), each with only the columns that
its kind uses, and all (every column, with a row of each kind) for a batch that mixes kinds.
Choose one with --sheet, e.g.
  uv run dfast_batch.py run examples/batch_example.xlsx --sheet gnm
The TSV file has the columns and rows of the all sheet:
  uv run dfast_batch.py run examples/genomes_example.tsv
The submitters, accessions and FASTA files are dummies.
"""
import csv
import importlib.util
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("dfast_batch", HERE.parent / "dfast_batch.py")
db = importlib.util.module_from_spec(spec)
spec.loader.exec_module(db)

# submitter, reference and assembly of examples/metadata (dummy values)
base = db.read_metadata_file(HERE / "metadata" / "GCA_000359625.1_L.brevis_mod.metadata.txt")
common = {k: base[k] for k in ["bioproject", "submitter", "contact", "email", "institute", "department",
                               "country", "state", "city", "street", "zip", "author", "status",
                               "hold_date", "geo_loc_name", "collection_date"]}

wgs = [{**base, "year": "", "project_type": "wgs", "file": "genomes/GCA_000359625.1_L.brevis_mod.fna"}]

minimum = [{"file": "genomes/strain_a.fna", "organism": "Escherichia coli", "strain": "DUMMY-EC1",
            "locus_tag_prefix": "ECDMYA"}]

gnm = [{**common, "file": "genomes/strain_b.fna", "project_type": "gnm",
        "organism": "Escherichia coli", "strain": "DUMMY-EC2", "locus_tag_prefix": "ECDMYB",
        "biosample": "SAMD99999911",
        "seq_names": "Chromosome,pDUMMY1,pDUMMY2", "seq_types": "c,p,p", "seq_topologies": "c,c,c",
        "reference": "Complete genome sequence of Escherichia coli strain DUMMY-EC2",
        "assembly_method": "Flye v. 2.9.5", "sequencing_technology": "Oxford Nanopore; Illumina MiSeq",
        "genome_coverage": "150x", "isolation_source": "feces", "host": "Homo sapiens",
        "fix_origin": "TRUE"}]

mag_common = {**common, "organism": "Candidatus Bacterium sp.", "metagenome_source": "soil metagenome",
              "environmental_sample": "TRUE", "isolation_source": "agricultural soil"}
mag_wgs = [{**mag_common, "file": "genomes/mag_001.fna", "project_type": "mag-wgs",
            "isolate": "MAG-001", "locus_tag_prefix": "MAGDMYA", "biosample": "SAMD99999921",
            "reference": "Metagenome-assembled genome MAG-001 from agricultural soil",
            "assembly_method": "metaSPAdes v. 3.15.5", "sequencing_technology": "Illumina NovaSeq 6000",
            "genome_coverage": "35x"}]
mag = [{**mag_common, "file": "genomes/mag_002.fna", "project_type": "mag",
        "isolate": "MAG-002", "locus_tag_prefix": "MAGDMYB", "biosample": "SAMD99999922",
        "seq_names": "Chromosome", "seq_types": "c", "seq_topologies": "c",
        "reference": "Complete metagenome-assembled genome MAG-002 from agricultural soil",
        "assembly_method": "metaFlye v. 2.9", "sequencing_technology": "Oxford Nanopore",
        "genome_coverage": "50x", "fix_origin": "TRUE"}]

# a sheet of one kind has only the columns it uses; the all sheet has every column, for a batch
# that mixes kinds (e.g. draft and complete genomes)
def without(*cols):
    return [c for c in db.GENOME_COLS if c not in cols]


SEQ = ("seq_names", "seq_types", "seq_topologies")
# the sheets of one kind follow a typical submission: an unpublished genome (status Unpublished,
# which DFAST fills in when there is no status, needs no year), no consortium, journal or pages
PUB = ("consrtm", "ref_consrtm", "status", "year", "journal", "volume", "start_page", "end_page")
# keyword: DFAST fills in the keywords of the project_type (e.g. WGS, STANDARD_DRAFT; ENV, MAG); only
# the all sheet has the column, as free text for other keywords
KW = ("keyword",)
MAG = ("metagenome_source", "environmental_sample")
sheets = {
    "minimum": (minimum, [], ["file", "organism", "strain", "locus_tag_prefix"]),
    "wgs": (wgs, [], without("isolate", *SEQ, *MAG, *PUB, *KW)),
    "gnm": (gnm, ["fix_origin"], without("isolate", *MAG, *PUB, *KW)),
    "mag-wgs": (mag_wgs, [], without("strain", *SEQ, *PUB, *KW)),
    "mag": (mag, ["fix_origin"], without("strain", *PUB, *KW)),
    "all": (wgs + gnm + mag_wgs + mag, ["fix_origin"], db.GENOME_COLS),
}
db.set_server()  # DFAST_SERVER, else production once it offers the new API, else beta
out = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "batch_example.xlsx"
wb, n_params = db.new_workbook(None, sheets)  # params: the server's defaults
db.save_new(wb, out)
print(f"wrote {out}: sheets {', '.join(sheets)}; {n_params} parameters")

# the same genomes as a TSV file: the columns of the all sheet, without the marks of its header
tsv = HERE / "genomes_example.tsv" if len(sys.argv) <= 1 else out.with_suffix(".tsv")
rows, extra, columns = sheets["all"]
head = [*columns, *extra]
with open(tsv, "w", newline="", encoding="utf-8") as fh:
    w = csv.writer(fh, delimiter="\t", lineterminator="\n")
    w.writerow(head)
    for r in rows:
        w.writerow([db.cell_text(r.get(h, "")) for h in head])
print(f"wrote {tsv}: {len(rows)} genomes")
