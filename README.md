# dictionary-to-contract

[![Licence: MIT](https://img.shields.io/badge/licence-MIT-blue.svg)](LICENSE)
[![ODCS v3.2.0](https://img.shields.io/badge/ODCS-v3.2.0-informational.svg)](https://bitol-io.github.io/open-data-contract-standard/v3.2.0/)
[![Data Contract CLI 1.2.11](https://img.shields.io/badge/Data%20Contract%20CLI-1.2.11-informational.svg)](https://cli.datacontract.com/)
[![Python 3.12](https://img.shields.io/badge/python-3.12-blue.svg)](https://www.python.org/)
[![Docs: tutorial](https://img.shields.io/badge/docs-tutorial-brightgreen.svg)](docs/tutorial.md)

A worked example: turn the demographic data dictionary of the [MS core dataset](https://pmc.ncbi.nlm.nih.gov/articles/PMC10935622/) into a
machine-checkable [Open Data Contract Standard](https://bitol-io.github.io/open-data-contract-standard/v3.2.0/)
(ODCS) data contract, and lint it on every push. The [tutorial](docs/tutorial.md) builds it step by step
from an empty repository. It is also described on the
[solutions library](https://jrverbiest.eu/solutions-library/data-contract.html).

## Quick start

You need [git](https://git-scm.com/) and [uv](https://docs.astral.sh/uv/). uv installs the pinned Python
version for you.

```bash
git clone https://github.com/JrVerbiest/dictionary-to-contract.git
cd dictionary-to-contract
uv sync --locked
uv run datacontract lint contracts/ms-core-demographics.odcs.yaml
```

A valid contract ends with `🟢 Data contract is valid.`

Two more commands:

```bash
# Edit the contract in a web form at http://localhost:4243 (saves to the YAML file)
uv run datacontract edit contracts/ms-core-demographics.odcs.yaml

# Export the contract back to an Excel data dictionary (replaces the workbook)
uv run datacontract export excel contracts/ms-core-demographics.odcs.yaml \
  --output dictionary/ms-core-demographics.xlsx
```

## What is in it

| Path | What it is |
| --- | --- |
| [`dictionary/ms-core-demographics.xlsx`](dictionary/ms-core-demographics.xlsx) | the data dictionary, in the ODCS Excel template |
| [`contracts/ms-core-demographics.odcs.yaml`](contracts/ms-core-demographics.odcs.yaml) | the data contract (ODCS v3.2.0, version 0.1.0, `draft`) |
| [`.github/workflows/data-contracts.yml`](.github/workflows/data-contracts.yml) | GitHub Actions: lints the contract on every push and pull request |
| [`scripts/fill_dictionary.py`](scripts/fill_dictionary.py) | optional: fills the Excel template by code |

The Excel and YAML files hold the same content and the Data Contract CLI converts each into the other.
The YAML is the source you edit, and CI checks it.

## Background

A **data dictionary** describes each column of a dataset (name, type, permitted values) for people to
read. A **data contract** holds the same agreement in a format software can check, so consumers are
warned before a change, such as a renamed column, breaks their work.

> "A data contract is an agreed interface between the generators of data and its consumers. It sets the
> expectations around that data, defines how it should be governed, and facilitates the explicit
> generation of quality data that meets the business requirements."
>
> Andrew Jones, [Driving Data Quality with Data Contracts](https://www.oreilly.com/library/view/driving-data-quality/9781837635009/) (Packt, 2023).

ODCS, maintained by [Bitol](https://bitol-io.github.io/open-data-contract-standard/v3.2.0/), gives every
contract the same shape, so tools such as the free, open-source
[Data Contract CLI](https://cli.datacontract.com/) can check it.

## Support

Questions and change requests: open an [issue](https://github.com/JrVerbiest/dictionary-to-contract/issues).

## Licence and attribution

The code and original text are under the [MIT licence](LICENSE).

The variables come from Table 1 of Parciak et al. (2024), licensed CC BY-NC 4.0: use with attribution,
not commercially. The Excel template is MIT-licensed, by Data Contract. See [NOTICE.md](NOTICE.md) for
the full attribution and changes.

Source: Parciak T, Geys L, Helme A, et al. Introducing a core dataset for real-world data in multiple
sclerosis registries and cohorts: recommendations from a global task force. *Multiple Sclerosis
Journal* 2024;30(3):396–418. [doi:10.1177/13524585231216004](https://doi.org/10.1177/13524585231216004)

> [!WARNING]
> `classification: restricted` in the contract is a label, not a protection. Health data of real
> persons is special-category personal data, and pseudonymised data remains personal data. This
> repository holds no data, only its description.
