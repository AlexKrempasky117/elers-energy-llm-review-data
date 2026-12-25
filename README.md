# Data for "Large Language Models and Time-Series Foundation Models in Energy Commodity Trading: A Scoping Review, Evaluation-Rigour Audit, and Regulatory Research Agenda"

Alex Krempasky, Erik Kajáti, Peter Papcun
Institute of Artificial Intelligence, Technical University of Košice

## Contents

| Path | Content |
|---|---|
| `data/SUPPLEMENTARY_MATERIALS.xlsx` | Complete supplementary workbook, one sheet per artefact |
| `data/csv/` | The same sheets as UTF-8 CSV files, in workbook order |
| `scripts/verify.py` | Recomputes the headline counts and agreement percentages from the workbook |
| `scripts/elers_agreement.py` | The locked agreement script, unmodified (SHA-256 `b5353e728337ccd16d5ba1b45f8fcdafc299430bb136ef7355f8afb08f03a007`) |

The workbook holds the search provenance, PRISMA counts, screening registry, included studies, role and
commodity coding, E-LERS rubric, both ratings, consensus log, frozen analysis plan, lock log, agreement and
sensitivity results, PRISMA-ScR checklist and AI-use log. Its README sheet describes each one.

## Check the numbers

    pip install openpyxl
    python scripts/verify.py

## Notes

- Both E-LERS ratings were drafted with AI assistance and verified by an author. See the AI-use log.
- The evidence notes of the second rating are partly in Slovak.
- `elers_agreement.py` is published as a record of the method. It reads the original working files, whose
  layout differs from this repository, so it does not run here without adaptation.
- Full texts of the reviewed studies and raw database exports are not included because they are third-party
  material. The registry gives titles, DOIs and Web of Science identifiers.
- The raw export of the first OpenAlex probe was not archived.
