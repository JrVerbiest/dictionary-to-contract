# From data dictionary to data contract

## The goal

In this tutorial, you take the demographic data of the MS core dataset, as defined in the data dictionary of a [paper](https://pmc.ncbi.nlm.nih.gov/articles/PMC10935622/). You write it down in Excel, and turn it into a data contract in the Open Data Contract Standard (ODCS) that passes lint.

## What you will produce

A GitHub repository with:

- an Excel data dictionary, `dictionary/ms-core-demographics.xlsx`, in the ODCS Excel template;
- the data contract, `contracts/ms-core-demographics.odcs.yaml`, in ODCS v3.2.0, that passes `datacontract lint`;
- a GitHub Actions workflow that lints the contract on every push.

## What you need

- A **GitHub** account, and **git** on your computer, so you can commit.
- **uv**, the Python package and project manager ([Step 1](#step-1-set-up-the-codebase-with-uv) installs it). uv also installs Python, so you don't need your own.
- **Excel** or **LibreOffice Calc**, to fill in the data dictionary. Or you can skip the spreadsheet and fill it with a script ([Step 3](#or-fill-it-by-script)).
- A web browser, for the Data Contract Editor.
- A **Unix shell**: the terminal on macOS or Linux, or Git Bash on Windows. All commands in this tutorial are written for it.

## Tested with

| Tool | Version |
| --- | --- |
| Data Contract CLI | 1.2.12 |
| Open Data Contract Standard | v3.2.0 |
| ODCS Excel template | v3.2 |
| Python | 3.12 |
| uv | 0.10 |

> This tutorial was written in December 2026. Newer versions of the CLI may print other text than shown here; `uv.lock` pins the versions above.

## The path

```mermaid
flowchart LR
    xlsx["Data dictionary<br/>ODCS Excel"]
    xlsx <--> yaml["ODCS YAML<br/>the contract"]
    yaml <--> editor["Data Contract Editor<br/>the contract as a form"]
    yaml --> lint["Lint<br/>with the CLI"]
```

| Stage | Tool | Step |
| --- | --- | --- |
| The paper | Table 1 of the [MSDA core dataset paper](https://pmc.ncbi.nlm.nih.gov/articles/PMC10935622/) | [2](#step-2-read-the-source-the-ms-core-dataset) |
| Data dictionary | the [ODCS Excel template](https://github.com/datacontract/open-data-contract-standard-excel-template) (MIT), in Excel | [3](#step-3-write-the-data-dictionary-in-excel) |
| ODCS YAML | `datacontract import excel`, and back with `datacontract export excel` | [4](#step-4-from-excel-to-odcs-yaml), [5](#step-5-check-and-improve-it-in-the-data-contract-editor) |
| Data Contract Editor | the [Data Contract Editor](https://github.com/datacontract/datacontract-editor) (MIT), started with `datacontract edit` | [5](#step-5-check-and-improve-it-in-the-data-contract-editor) |
| Lint | `datacontract lint`, locally and in GitHub Actions | [6](#step-6-lint-the-contract), [7](#step-7-lint-on-every-push) |

> [!NOTE]
> The Excel file and the YAML file hold the same content. You can edit either one and convert it into
> the other, as the two-way arrows show.

## The finished repository

At the end, the repository looks like this:

```text
dictionary-to-contract/
├── .github/workflows/data-contracts.yml   CI: lint on every push and pull request
├── .gitignore                             what git leaves out: .venv/, Excel lock files
├── .python-version                        the Python version uv uses
├── pyproject.toml                         the project and its one dependency
├── uv.lock                                the exact versions, for CI
├── contracts/
│   └── ms-core-demographics.odcs.yaml     the data contract (ODCS YAML)
├── dictionary/
│   ├── odcs-template-v3.2.xlsx            the empty ODCS Excel template
│   └── ms-core-demographics.xlsx          the data dictionary
└── scripts/
    └── fill_dictionary.py                 optional: fills the dictionary by code
```

## Background

What a data contract, ODCS and the Data Contract CLI are: see [Background](../README.md#background) in the README.

## Step 0. Create an empty repository

**Goal.** A repository on GitHub, cloned to your computer, with nothing in it yet.

On GitHub, create a new repository named `dictionary-to-contract`. Leave it empty: no README, no `.gitignore`, no licence. Then clone it:

```bash
git clone https://github.com/<your-user>/dictionary-to-contract.git
cd dictionary-to-contract
```

Replace `<your-user>` with your GitHub username, here and further on. Git warns *You appear to have
cloned an empty repository*; that is expected.

With the [GitHub CLI](https://cli.github.com/), one command does both (after a one-time
`gh auth login`):

```bash
gh repo create dictionary-to-contract --public --clone
cd dictionary-to-contract
```

Every command from here on runs in this folder, the repository's root.

## Step 1. Set up the codebase with uv

**Goal.** A Python project that has the Data Contract CLI, with the same versions on every machine and
in CI.

### Install uv

```bash
# macOS and Linux
curl -LsSf https://astral.sh/uv/install.sh | sh

# or with Homebrew
brew install uv

# Windows (PowerShell)
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
```

Check it with `uv --version`.

### Create the project

```bash
uv init --bare --name dictionary-to-contract --python 3.12
uv python pin 3.12
```

`uv init --bare` writes only a `pyproject.toml`: no sample code. `uv python pin` writes `.python-version`, so everyone who clones the repository, and CI, uses the same Python. If Python 3.12 is not on your computer, uv downloads it at the next step.

### Add the Data Contract CLI

```bash
uv add "datacontract-cli[api,excel]==1.2.12"
```

The [Data Contract CLI](https://cli.datacontract.com/) core is small; the extras in brackets add what
this tutorial needs:

| Extra | Needed for |
| --- | --- |
| `excel` | `datacontract import excel` and `export excel` ([Steps 4 and 5](#step-4-from-excel-to-odcs-yaml)) |
| `api` | `datacontract edit`, the Data Contract Editor ([Step 5](#step-5-check-and-improve-it-in-the-data-contract-editor)) |

Without the `excel` extra, the import stops with: *The 'excel' importer could not be loaded, an
optional dependency is probably missing.*

`uv add` creates the virtual environment in `.venv/`, records the dependency in `pyproject.toml` and pins every version in `uv.lock`. Your `pyproject.toml` now reads:

**`pyproject.toml`**

```toml
[project]
name = "dictionary-to-contract"
version = "0.1.0"
requires-python = ">=3.12"
dependencies = [
    "datacontract-cli[api,excel]==1.2.12",
]
```

### Ignore what should not be committed

Create `.gitignore` in the root of the repository:

**`.gitignore`**

```text
.venv/
__pycache__/
~$*.xlsx
.DS_Store
```

`~$*.xlsx` ignores the lock files Excel writes next to an open workbook, and `.DS_Store` the folder
files of macOS.

### Check

`uv run` runs a command inside the project's environment, so there is nothing to activate:

```bash
uv run datacontract --version
# 1.2.12
```

## Step 2. Read the source: the MS core dataset

**Goal.** Know what the source says, and which decisions you must add to turn it into a contract. You
write no files in this step.

> Parciak T, Geys L, Helme A, et al. Introducing a core dataset for real-world data in multiple
> sclerosis registries and cohorts: recommendations from a global task force. *Multiple Sclerosis
> Journal* 2024;30(3):396–418.
> [doi:10.1177/13524585231216004](https://doi.org/10.1177/13524585231216004).
> Open access ([PMC10935622](https://pmc.ncbi.nlm.nih.gov/articles/PMC10935622/))

Table 1 of the paper, the *Core Dataset
data dictionary*, gives each variable a name, when it is collected (at the first visit only, or at
every visit), a data format, its allowed values and a SNOMED CT code. SNOMED CT is the international
clinical terminology: every concept has a numeric code, and `http://snomed.info/id/<code>` is its
address. This tutorial takes the first category, **demographic data**: eight variables, plus
`smoking_count`, a follow-up question to `smoking`.

| Variable | Name | Collection time | Format | Values | SNOMED CT |
| --- | --- | --- | --- | --- | --- |
| `date_birth` | Date of birth | first visit | YYYY-MM-DD | if DD or MM is not allowed, 15 is used | 184099003 |
| `sex` | (Biological) sex | first visit | radio/select | `female`, `male` | 734000001 |
| `residence` | Country of residence | every visit | list | `residence_xx`, xx = ISO 3166-1 alpha-2 | 416647007 |
| `race_ethnicity` | Race/ethnicity | first visit | list | no global values; local lists encouraged | 103579009 |
| `education` | Educational level | first visit | list | `isced_0` to `isced_8` (ISCED levels) | 105421008 |
| `employment` | Employment status | every visit | list | `employed`, `ft_employed`, `pt_employed`, `student`, `retired`, `med_retired_ms`, `med_retired_other`, `unemployed`, `parental_leave`, `homemaker` | 224362002 |
| `smoking` | Smoking status | every visit | radio/select | `never_smoked`, `current_smoker`, `former_smoker`, `smoking_unknown` | (per value) |
| `smoking_count` | Cigarettes per day, if `current_smoker` | every visit | number | | 230056004 |
| `ms_family` | Family history of MS | first visit | boolean | `yes`, `no`, `not_sure` | 160337009 |

*Demographic data of the MS core dataset, after Table 1 of Parciak et al. (2024), CC BY-NC 4.0.*

A dictionary for people is not yet a contract. Four decisions turn it into one; they are ours, not the
paper's:

1. **One table, one row per person.** The paper collects some variables at every visit (`residence`,
   `employment`, `smoking`). Here we keep the value at the first visit. Values over time belong in a
   visit table, in a later solution.
2. **A key.** The paper has no patient identifier, because it describes variables, not tables. Here we
   add `patient_id`, required and unique.
3. **What is required.** The paper does not mark variables as mandatory. Here we make `patient_id`,
   `date_birth` and `sex` required, and leave the rest optional.
4. **Types.** The paper's formats are for data entry. The contract needs ODCS types; we map them as
   follows:

   | Format in the paper | Logical type in ODCS | Allowed values |
   | --- | --- | --- |
   | YYYY-MM-DD | `date` | |
   | radio/select, list | `string` | listed as an enum, where the paper gives a list |
   | number | `integer` | |
   | boolean (`ms_family`) | `string` | `yes`, `no`, `not_sure`: a third value, so not a true boolean |

## Step 3. Write the data dictionary in Excel

**Goal.** An Excel workbook in the ODCS template that holds the dictionary of Step 2: the
fundamentals, the table with its ten properties, and the allowed values.

### Get the ODCS Excel template

The [ODCS Excel template](https://github.com/datacontract/open-data-contract-standard-excel-template)
(MIT) has one sheet per contract section. The CLI reads it by sheet name and by named cells, so
**do not rename columns or delete sheets**: what the importer cannot find, it skips without an error.

```bash
mkdir -p dictionary
curl -fL -o dictionary/odcs-template-v3.2.xlsx \
  https://github.com/datacontract/open-data-contract-standard-excel-template/raw/refs/heads/main/odcs-template-v3.2.xlsx
cp dictionary/odcs-template-v3.2.xlsx dictionary/ms-core-demographics.xlsx
```

The first file stays empty, as the template; you fill in the copy. Open
`dictionary/ms-core-demographics.xlsx`. The first sheet, `Instructions`, explains the workbook. You
fill three sheets (`Fundamentals`, `Schema demographic_data` and `Enums`); leave the others empty.

> [!WARNING]
> **Excel changes what you type.** It turns `1985-03-15` into a date, and the contract then says
> `'1985-03-15 00:00:00'`. Lint does not catch this. Type a leading apostrophe, `'1985-03-15'`, to
> keep it as text. The same goes for anything Excel might read as a number or a date.

### Sheet `Fundamentals`

Type the values in column C, next to their labels.

| Label | Value |
| --- | --- |
| ID | `ms-core-demographics` |
| Name | `MS core dataset: demographic data` |
| Version | `0.1.0` |
| Status | `draft` |
| Owner | `ms-core-team` |
| Domain | `multiple-sclerosis` |
| Description · Purpose | `Demographic data of people with MS, one row per person, as defined in Table 1 of the MS core dataset (Parciak et al., 2024).` |

- **ID** identifies the contract and never changes, even when its name does. ODCS allows any
  characters except whitespace and `. # / \ @ ! % & ^`, because ids are used in references; a slug
  such as this one, or a UUID, is safe.
- **Version** is the version of the contract. We use semantic versioning: raise the first number when
  a change breaks consumers (a column removed or renamed), the second for an addition (a new column),
  the third for a fix (a typo, a new property). Below 1.0.0, as here, the contract is still taking shape.
- **Status** is free text. ODCS gives `proposed`, `draft`, `active`, `deprecated` and `retired` as
  examples, the life of a contract from first idea to end; a contract that is still being written is a
  `draft`.
- **Owner** is not an ODCS field. The template stores it as a custom property
  ([Step 4](#step-4-from-excel-to-odcs-yaml)). ODCS's own place for ownership is the `team` section,
  with a team name and its members.
- **Leave Data Product empty.** The field `dataProduct` has been deprecated since ODCS v3.1.0: the
  data product refers to its contracts, not the other way round.
- **Purpose** is the row labelled *Purpose*, under *Description*, in column C.
- `Kind` and `apiVersion` are already filled in: `DataContract` and `v3.2.0`. Leave them.

### Sheet `Schema <table_name>`

**Rename the tab** to `Schema demographic_data`. The importer reads every sheet whose name starts with
`Schema `, except the template's own `Schema <table_name>`. Renaming in Excel also updates the named cells the importer uses. For a second table, copy the sheet instead (right-click the tab, *Move or
Copy*, *Create a copy*).

At the top of the sheet:

| Label | Value |
| --- | --- |
| Name | `demographic_data` |
| Type | `table` (already filled in) |
| Description | `One row per person with MS, recorded at the first visit.` |

Then, one row per property, starting at row 18, under the header in row 17. Set **Classification** to
`restricted` on every row. The columns:

- **Logical Type** is the ODCS type: one of `string`, `date`, `timestamp`, `time`, `number`,
  `integer`, `object`, `array`, `boolean`, `map`, `vector`. Lint rejects anything else. It says what
  the value is whatever the database is: the same contract fits Postgres, Parquet, or a CSV file.
- **Physical Type** is the type in the database that will hold the data, here `varchar`, `date` and
  `integer`. ODCS does not check it.
- **Required**, **Unique** and **Primary Key** take `TRUE` or `FALSE`.
- **Classification** is how sensitive the column is. The value is free text; ODCS gives `public`,
  `restricted` and `confidential` as examples.

| Property | Business Name | Logical Type | Physical Type | Example(s) | Required | Unique | Primary Key |
| --- | --- | --- | --- | --- | --- | --- | --- |
| `patient_id` | Patient identifier | string | varchar | P000123 | TRUE | TRUE | TRUE |
| `date_birth` | Date of birth | date | date | 1985-03-15 | TRUE | FALSE | FALSE |
| `sex` | (Biological) sex | string | varchar | female | TRUE | FALSE | FALSE |
| `residence` | Country of residence | string | varchar | residence_BE | FALSE | FALSE | FALSE |
| `race_ethnicity` | Race/ethnicity | string | varchar | | FALSE | FALSE | FALSE |
| `education` | Educational level | string | varchar | isced_6 | FALSE | FALSE | FALSE |
| `employment` | Employment status | string | varchar | ft_employed | FALSE | FALSE | FALSE |
| `smoking` | Smoking status | string | varchar | never_smoked | FALSE | FALSE | FALSE |
| `smoking_count` | Number of cigarettes (daily) | integer | integer | 10 | FALSE | FALSE | FALSE |
| `ms_family` | Family history of MS | string | varchar | no | FALSE | FALSE | FALSE |

In the same rows, fill in **Description** and the SNOMED CT concept as an **Authoritative Definition**. Set **Authoritative Definition Type** to `snomedCT` wherever there is a URL.

The description says in words what a column means; the authoritative definition points to a definition that others share. Two registries that link `sex` to the same SNOMED CT concept mean the same thing,
whatever they call the column. Write descriptions with care: people read them, and so do AI agents that query the data.

| Property | Description | Authoritative Definition URL |
| --- | --- | --- |
| `patient_id` | Pseudonymous identifier of the person. | |
| `date_birth` | YYYY-MM-DD. If DD or MM is not allowed, 15 is used for DD or MM. | `http://snomed.info/id/184099003` |
| `sex` | Biological sex. | `http://snomed.info/id/734000001` |
| `residence` | residence_xx, where xx is the ISO 3166-1 alpha-2 country code. | `http://snomed.info/id/416647007` |
| `race_ethnicity` | Local value list; the core dataset gives no global values. | `http://snomed.info/id/103579009` |
| `education` | ISCED level, isced_0 to isced_8. | `http://snomed.info/id/105421008` |
| `employment` | Employment status. | `http://snomed.info/id/224362002` |
| `smoking` | Smoking status. | |
| `smoking_count` | Only if smoking is current_smoker. | `http://snomed.info/id/230056004` |
| `ms_family` | Family history of multiple sclerosis. | `http://snomed.info/id/160337009` |

> [!WARNING]
> **Why `snomedCT` and not `businessDefinition`.** `datacontract lint` fetches every authoritative
> definition of type `businessDefinition`, `definition` or `semantics`, to inline its content. The
> SNOMED server refuses those requests, so lint fails with *Could not resolve business definition*.
> ODCS recommends types such as `businessDefinition`, `glossary`, `ontology` and `taxonomy`, but
> allows types of your own. A type of your own, such as `snomedCT`, keeps the link and is not fetched.

### Sheet `Enums`

One row per allowed value, from row 5: **Schema** `demographic_data`, then **Property** and **Value**.

| Property | Values (one row each) |
| --- | --- |
| `sex` | `female`, `male` |
| `education` | `isced_0`, `isced_1`, `isced_2`, `isced_3`, `isced_4`, `isced_5`, `isced_6`, `isced_7`, `isced_8` |
| `employment` | `employed`, `ft_employed`, `pt_employed`, `student`, `retired`, `med_retired_ms`, `med_retired_other`, `unemployed`, `parental_leave`, `homemaker` |
| `smoking` | `never_smoked`, `current_smoker`, `former_smoker`, `smoking_unknown` |
| `ms_family` | `yes`, `no`, `not_sure` |

That is 28 rows. The **Schema** and **Property** must match the schema sheet exactly: the importer drops an enum row whose property it cannot find, with only a warning.

Save the workbook, still as `.xlsx`.

### Or fill it by script

Instead of typing, you can let a [script](https://github.com/JrVerbiest/dictionary-to-contract/blob/main/scripts/fill_dictionary.py) fill the workbook. It does by code what the sections above do by hand. Download it first, and read it before you run it, as you would any script from the internet; it is about 150 lines, with comments.

```bash
mkdir -p scripts
curl -fL -o scripts/fill_dictionary.py \
  https://raw.githubusercontent.com/JrVerbiest/dictionary-to-contract/main/scripts/fill_dictionary.py
```

Run it from the root of the repository. It reads the empty template and writes the filled dictionary, replacing the copy you made above:

```bash
uv run scripts/fill_dictionary.py dictionary/odcs-template-v3.2.xlsx dictionary/ms-core-demographics.xlsx
# Written dictionary/ms-core-demographics.xlsx
```

## Step 4. From Excel to ODCS YAML

**Goal.** The first version of the contract, `contracts/ms-core-demographics.odcs.yaml`, generated from
the workbook.

One command turns the workbook into a contract:

```bash
mkdir -p contracts
uv run datacontract import excel \
  --source dictionary/ms-core-demographics.xlsx \
  --output contracts/ms-core-demographics.odcs.yaml
# Written result to contracts/ms-core-demographics.odcs.yaml
```

Close the workbook in Excel first if the import cannot read it. The `.odcs.yaml` ending is a
convention that says which standard the file follows.

The other direction, from YAML to Excel, is a single command: `datacontract export excel`. It comes in
[Step 5](#keep-the-excel-in-step), once the contract has changes that the workbook does not have yet.

## Step 5. Check and improve it in the Data Contract Editor

**Goal.** A contract that you have checked against the paper, and that also says how to use the data.

The [Data Contract Editor](https://github.com/datacontract/datacontract-editor) (MIT) shows an ODCS
contract as a form, a diagram, and YAML, with a live preview and validation. It is bundled with
the CLI (the `api` extra), so it runs offline:

```bash
uv run datacontract edit contracts/ms-core-demographics.odcs.yaml
# Editing: .../contracts/ms-core-demographics.odcs.yaml
# Data Contract Editor running at http://localhost:4243
# Press Ctrl+C to stop
```

Your browser opens at <http://localhost:4243> by itself. **Saving in the editor writes straight back to
the YAML file.** Stop the editor with `Ctrl+C` in the terminal. If port 4243 is taken, add
`--port 4244`; with `--no-open` the browser stays closed, and you open the address yourself.

### Verify

Go through the contract as a form, and check it against the paper's table in
[Step 2](#step-2-read-the-source-the-ms-core-dataset):

- **Schema:** ten properties, with the right types; `patient_id` is the primary key; `patient_id`,
  `date_birth` and `sex` are required.
- **Allowed values:** `sex`, `education`, `employment`, `smoking` and `ms_family` each list their
  values. A property without its list means an enum row was dropped in Step 4: check the spelling in
  the `Enums` sheet.
- **Validation:** the editor reports nothing.

### Improve: say how to use it

The dictionary says what the data is, not what it is for. Add that in the form.

| Section | Field | Value |
| --- | --- | --- |
| Terms of Use | Limitations | `Values at the first visit only; values over time are not covered.` |
| Terms of Use | Usage | `Research on real-world data in multiple sclerosis.` |

**Limitations** tell a consumer what the data cannot answer, before they find out the hard way.

Save. The YAML now has:

**`contracts/ms-core-demographics.odcs.yaml` (changes)**

```yaml
description:
  purpose: Demographic data of people with MS, one row per person, as defined in Table
    1 of the MS core dataset (Parciak et al., 2024).
  limitations: Values at the first visit only; values over time are not covered.
  usage: Research on real-world data in multiple sclerosis.
```

You can also type these lines in the editor's YAML view, or in any text editor. The editor may write the fields in a different order or wrap lines differently; `git diff` shows what changed. Lint it
([Step 6](#step-6-lint-the-contract)).

### Keep the Excel in step

Changes made in the editor live in the YAML. To bring them back to the dictionary, export the contract to Excel:

```bash
uv run datacontract export excel contracts/ms-core-demographics.odcs.yaml \
  --output dictionary/ms-core-demographics.xlsx
# Written result to dictionary/ms-core-demographics.xlsx
```

The round trip loses nothing: importing the exported workbook gives the same contract again. Only the
formatting changes: the order of some keys, the quotes and the indentation.

The export writes a new workbook from the CLI's own copy of the template, over the old file. Anything
you added outside the template's cells, such as notes or colours, is gone.

## Step 6. Lint the contract

**Goal.** A check, from the command line, that the contract follows the standard.

Linting checks the contract itself against the JSON Schema of ODCS: the version named in `apiVersion`,
here v3.2.0. It finds missing required fields, unknown fields and wrong values, such as a logical type
that does not exist. It needs no data, so it works from the very first commit. It does not check
whether the content is right: that `sex` has the paper's values is for you to verify, as in
[Step 5](#verify).

```bash
uv run datacontract lint contracts/ms-core-demographics.odcs.yaml
```

```text
╭────────┬────────────────────────────────────────────┬───────┬─────────╮
│ Result │ Check                                      │ Field │ Details │
├────────┼────────────────────────────────────────────┼───────┼─────────┤
│ passed │ Data contract is valid against ODCS v3.2.0 │       │         │
╰────────┴────────────────────────────────────────────┴───────┴─────────╯
🟢 Data contract is valid. Ran 1 checks. Took 0.015549 seconds.
```

### See it fail

Change `logicalType: integer` of `smoking_count` to `int` and lint again. `--all-errors` reports every
error instead of only the first:

```bash
uv run datacontract lint contracts/ms-core-demographics.odcs.yaml --all-errors
```

After a table with the result, the output ends with:

```text
🔴 Data contract is invalid, found the following errors:
1) Check that data contract is valid against ODCS v3.2.0:
data.schema.demographic_data.properties.smoking_count.logicalType: 'int' is not
one of ['string', 'date', 'timestamp', 'time', 'number', 'integer', 'object',
'array', 'boolean', 'map', 'vector']
```

A failed lint exits with code `1`, which is all CI needs to stop a build. `echo $?` right after the
command prints that code. Undo the change.

Lint also fetches every authoritative definition of type `businessDefinition`, `definition`, or
`semantics` (see the warning in [Step 3](#sheet-schema-table_name)). If you must keep such a type for a
site that refuses the request, `--no-inline-references` skips the fetch.

## Step 7. Lint on every push

**Goal.** GitHub lints the contract for you on every push and pull request, so a contract that breaks
the standard turns the commit red.

GitHub runs every file in `.github/workflows/`; create the folder and save this file in it:

```bash
mkdir -p .github/workflows
```

**`.github/workflows/data-contracts.yml`**

```yaml
name: Data contracts

on:
  push:
  pull_request:

permissions:
  contents: read

jobs:
  check:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - uses: astral-sh/setup-uv@v6
      - name: Install the locked environment
        run: uv sync --locked
      - name: Lint the contract
        run: uv run datacontract lint contracts/ms-core-demographics.odcs.yaml
```

`uv sync --locked` installs exactly the versions in `uv.lock`, and fails if `pyproject.toml` and the
lock file disagree. uv reads the Python version from `.python-version`. `permissions: contents: read`
lets the workflow read the code and nothing else: a lint needs no more.

### Commit and push

You have not committed anything yet; so far you only made files.

```bash
git add .
git commit -m "Add the data dictionary, the data contract and the lint workflow"
git push -u origin HEAD
```

`git push -u origin HEAD` pushes the branch you are on and creates it on GitHub, which has no branch yet. From now on, `git push` is enough. The *Actions* tab of the repository shows the first run: a green tick when lint passes.

## What you have now

You now have a data dictionary and a data contract that stay in step, and a check that guards the
contract.
