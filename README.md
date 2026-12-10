# dictionary-to-contract

[![Licence: MIT](https://img.shields.io/badge/licence-MIT-blue.svg)](LICENSE)
[![ODCS v3.2.0](https://img.shields.io/badge/ODCS-v3.2.0-informational.svg)](https://bitol-io.github.io/open-data-contract-standard/v3.2.0/)
[![Python 3.12](https://img.shields.io/badge/python-3.12-blue.svg)](https://www.python.org/)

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
| [`dictionary/odcs-template-v3.2.xlsx`](dictionary/odcs-template-v3.2.xlsx) | the empty ODCS Excel template, the starting point of the dictionary |
| [`contracts/ms-core-demographics.odcs.yaml`](contracts/ms-core-demographics.odcs.yaml) | the data contract (ODCS v3.2.0, version 0.1.0, `draft`) |
| [`.github/workflows/data-contracts.yml`](.github/workflows/data-contracts.yml) | GitHub Actions: lints the contract on every push and pull request |
| [`scripts/fill_dictionary.py`](scripts/fill_dictionary.py) | optional: fills the Excel template by code |
| [`docs/tutorial.md`](docs/tutorial.md) | the tutorial: builds this repository step by step |

The Excel and YAML files hold the same content and the Data Contract CLI converts each into the other.
The YAML is the source you edit, and CI checks it.

## Background

A **data dictionary** describes each column of a dataset (name, type, permitted values) for people to
read. A data contract holds the same agreement in a format software can check.

### What is a data contract?

> "A data contract is an agreed interface between the generators of data and its consumers. It sets the
> expectations around that data, defines how it should be governed, and facilitates the explicit
> generation of quality data that meets the business requirements."
>
> Andrew Jones, [*Driving Data Quality with Data Contracts*](https://www.oreilly.com/library/view/driving-data-quality/9781837635009/) (Packt, 2023)

The data producer writes the data contract, because it knows the data best; the consumers read the same document and rely on it. Without a data contract, a small change, such as renaming a column, can break every consumer who uses that column, and nobody notices in time.

### What is ODCS?

> "ODCS is the open standard for data contracts, and Bitol maintains it."
> ([Entropy Explains: *The Open Data Contract Standard from Bitol*](https://www.entropy-data.com/learn/entropy-explains-odcs))

Without a standard, every team writes its data contracts in its own way: in a wiki, in a spreadsheet,
in its own YAML, and no tool can read all of them. The
[Open Data Contract Standard](https://bitol-io.github.io/open-data-contract-standard/) (ODCS) gives
every data contract the same shape, in one YAML file, so every tool reads the same file and needs to
learn only one format. A JSON Schema checks each file; that check is what *lint* does in [Step 6 of the tutorial](docs/tutorial.md#step-6-lint-the-contract).

This repository uses [**v3.2.0**](https://bitol-io.github.io/open-data-contract-standard/v3.2.0/).
Version 3.2 added, among others: `enum` for the allowed values of a property, which this contract uses;
the logical types `map` and `vector`; the `context` section; `semanticType` for measures and
dimensions; `synonyms`; a `deprecated` flag on elements; and `${VARIABLES}` in values, so that a host
name or port can differ per environment
([changelog](https://bitol-io.github.io/open-data-contract-standard/v3.2.0/changelog/)).

### What is the Data Contract CLI?

> "The `datacontract` CLI is an open-source command-line tool for working with data contracts."
> ([cli.datacontract.com](https://cli.datacontract.com/))

ODCS says what a data contract looks like; the Data Contract CLI is the tool that natively supports it.
It is written in Python, under the MIT licence, and free for commercial use. It runs as a command in a
terminal, as a step in a CI pipeline, or as a Python library.

## Support

Questions and change requests: open an [issue](https://github.com/JrVerbiest/dictionary-to-contract/issues).

## Licence and attribution

The code and original text are under the [MIT licence](LICENSE).

- The variables: Table 1 of Parciak et al. (2024), CC BY-NC 4.0: use with attribution, not commercially.
- The Excel template: MIT, by Data Contract.

See [NOTICE.md](NOTICE.md) for the full reference, attribution and changes.

> [!WARNING]
> `classification: restricted` in the contract is a label, not a protection. Health data of real
> persons is special-category personal data, and pseudonymised data remains personal data. This
> repository holds no data, only its description.
