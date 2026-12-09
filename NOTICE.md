# Notices

The code and the original text in this repository are licensed under the MIT licence
([LICENSE](LICENSE)). The material below comes from others and keeps its own terms.

## The data dictionary: Table 1 of Parciak et al. (2024)

The variables, their names, formats, allowed values and SNOMED CT codes in
[`dictionary/ms-core-demographics.xlsx`](dictionary/ms-core-demographics.xlsx),
[`contracts/ms-core-demographics.odcs.yaml`](contracts/ms-core-demographics.odcs.yaml) and
[`scripts/fill_dictionary.py`](scripts/fill_dictionary.py), and the tables that repeat them in
[`docs/tutorial.md`](docs/tutorial.md), are taken from Table 1, the *Core Dataset data dictionary*, of:

> Parciak T, Geys L, Helme A, et al. Introducing a core dataset for real-world data in multiple
> sclerosis registries and cohorts: recommendations from a global task force. *Multiple Sclerosis
> Journal* 2024;30(3):396–418.
> [doi:10.1177/13524585231216004](https://doi.org/10.1177/13524585231216004)

The article is open access under the
[Creative Commons Attribution-NonCommercial 4.0 International licence](https://creativecommons.org/licenses/by-nc/4.0/)
(CC BY-NC 4.0). The material taken from it keeps those terms: give attribution, and do not use it
commercially. The MIT licence of this repository does not widen them.

Changes made here, which are ours and not the task force's:

- only the first category, the demographic data, is taken;
- a patient identifier, `patient_id`, is added;
- the variables are collected in one table, with one row per person, at the first visit;
- which variables are required, and the ODCS logical and physical types, are chosen here;
- the SNOMED CT codes are written as links.

The authors of the paper have not endorsed this adaptation.

## The ODCS Excel template

[`dictionary/odcs-template-v3.2.xlsx`](dictionary/odcs-template-v3.2.xlsx), and the workbook
`dictionary/ms-core-demographics.xlsx` made from it, are based on the
[ODCS Excel template](https://github.com/datacontract/open-data-contract-standard-excel-template),
which is licensed under the MIT licence:

> Copyright (c) 2025 Data Contract

The permission notice of that licence is the one in [LICENSE](LICENSE).
