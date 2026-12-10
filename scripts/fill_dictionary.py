"""Fill the ODCS Excel template with the data dictionary of Step 3 of the tutorial.

Usage: uv run scripts/fill_dictionary.py TEMPLATE OUTPUT
  e.g. uv run scripts/fill_dictionary.py dictionary/odcs-template-v3.2.xlsx dictionary/ms-core-demographics.xlsx

It does by code what Step 3 does by hand: it fills the sheets Fundamentals, Schema demographic_data
and Enums, and leaves the others empty. The template itself is not changed.
"""

import sys

import openpyxl

# Sheet Fundamentals: one value per named cell. The name is the one the template gives the cell.
FUNDAMENTALS = {
    "id": "ms-core-demographics",
    "name": "MS core dataset: demographic data",
    "version": "0.1.0",
    "status": "draft",
    "owner": "ms-core-team",
    "domain": "multiple-sclerosis",
    "description.purpose": (
        "Demographic data of people with MS, one row per person, as defined in Table 1 of the MS "
        "core dataset (Parciak et al., 2024)."
    ),
}

TABLE = "demographic_data"
TABLE_DESCRIPTION = "One row per person with MS, recorded at the first visit."

SNOMED = "http://snomed.info/id/"

# Sheet Schema demographic_data: one row per property, from row 18.
# Each tuple: property, business name, logical type, physical type, example, required, unique,
# primary key, description, SNOMED CT code (None where the dictionary has none).
PROPERTIES = [
    ("patient_id", "Patient identifier", "string", "varchar", "P000123", True, True, True,
     "Pseudonymous identifier of the person.", None),
    ("date_birth", "Date of birth", "date", "date", "1985-03-15", True, False, False,
     "YYYY-MM-DD. If DD or MM is not allowed, 15 is used for DD or MM.", "184099003"),
    ("sex", "(Biological) sex", "string", "varchar", "female", True, False, False,
     "Biological sex.", "734000001"),
    ("residence", "Country of residence", "string", "varchar", "residence_BE", False, False, False,
     "residence_xx, where xx is the ISO 3166-1 alpha-2 country code.", "416647007"),
    ("race_ethnicity", "Race/ethnicity", "string", "varchar", None, False, False, False,
     "Local value list; the core dataset gives no global values.", "103579009"),
    ("education", "Educational level", "string", "varchar", "isced_6", False, False, False,
     "ISCED level, isced_0 to isced_8.", "105421008"),
    ("employment", "Employment status", "string", "varchar", "ft_employed", False, False, False,
     "Employment status.", "224362002"),
    ("smoking", "Smoking status", "string", "varchar", "never_smoked", False, False, False,
     "Smoking status.", None),
    ("smoking_count", "Number of cigarettes (daily)", "integer", "integer", 10, False, False, False,
     "Only if smoking is current_smoker.", "230056004"),
    ("ms_family", "Family history of MS", "string", "varchar", "no", False, False, False,
     "Family history of multiple sclerosis.", "160337009"),
]

# Sheet Enums: the allowed values of each property, one row per value, from row 5.
ENUMS = {
    "sex": ["female", "male"],
    "education": [f"isced_{level}" for level in range(9)],
    "employment": ["employed", "ft_employed", "pt_employed", "student", "retired",
                   "med_retired_ms", "med_retired_other", "unemployed", "parental_leave", "homemaker"],
    "smoking": ["never_smoked", "current_smoker", "former_smoker", "smoking_unknown"],
    "ms_family": ["yes", "no", "not_sure"],
}


def named_cell(workbook, name, sheet=None):
    """The cell that a name of the template points to: a name of the workbook, or of one sheet."""
    names = sheet.defined_names if sheet is not None else workbook.defined_names
    (title, coordinate), = names[name].destinations
    return workbook[title][coordinate.replace("$", "")]


def rename_schema_sheet(workbook):
    """Rename the sheet 'Schema <table_name>' to 'Schema demographic_data'.

    Excel also updates the named cells of the sheet when you rename it; openpyxl does not. So
    point each named cell to the new name too, or the importer cannot find them.
    """
    old, new = "Schema <table_name>", f"Schema {TABLE}"
    sheet = workbook[old]
    sheet.title = new
    for defined_name in sheet.defined_names.values():
        defined_name.attr_text = defined_name.attr_text.replace(f"'{old}'!", f"'{new}'!")
    return sheet


def fill_fundamentals(workbook):
    for name, value in FUNDAMENTALS.items():
        named_cell(workbook, name).value = value


def fill_schema(workbook):
    sheet = rename_schema_sheet(workbook)
    named_cell(workbook, "schema.name", sheet).value = TABLE
    named_cell(workbook, "schema.description", sheet).value = TABLE_DESCRIPTION

    # Find each column by its header in row 17, so that the order of the columns does not matter.
    column = {cell.value.strip(): cell.column for cell in sheet[17] if cell.value}

    for row, (name, business_name, logical_type, physical_type, example, required, unique,
              primary_key, description, snomed) in enumerate(PROPERTIES, start=18):
        values = {
            "Property": name,
            "Business Name": business_name,
            "Logical Type": logical_type,
            "Physical Type": physical_type,
            "Example(s)": example,
            "Description": description,
            "Required": required,
            "Unique": unique,
            "Primary Key": primary_key,
            "Classification": "restricted",
        }
        if snomed:
            # The type snomedCT, not businessDefinition: lint would fetch that, and fail.
            values["Authoritative Definition URL"] = SNOMED + snomed
            values["Authoritative Definition Type"] = "snomedCT"
        for header, value in values.items():
            # A value written by code stays text: '1985-03-15' does not become a date, as in Excel.
            sheet.cell(row=row, column=column[header], value=value)


def fill_enums(workbook):
    sheet = workbook["Enums"]
    row = 5  # under the header in row 4
    for name, values in ENUMS.items():
        for value in values:
            sheet.cell(row=row, column=1, value=TABLE)  # Schema
            sheet.cell(row=row, column=2, value=name)  # Property
            sheet.cell(row=row, column=3, value=value)  # Value
            row += 1


def main(template, output):
    workbook = openpyxl.load_workbook(template)
    fill_fundamentals(workbook)
    fill_schema(workbook)
    fill_enums(workbook)
    workbook.save(output)
    print(f"Written {output}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
