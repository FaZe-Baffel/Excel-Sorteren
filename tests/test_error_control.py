import pandas as pd
import pytest

from main import (
    ERROR_CONTROL_COLUMNS,
    TABLE_SCHEMAS,
    WORKSHEET_ORDER,
    build_dynamic_workbook,
    build_error_control_table,
    build_workbook,
    preview_workbook,
)


def empty_tables():
    return {
        key: pd.DataFrame(columns=schema["input_columns"])
        for key, schema in TABLE_SCHEMAS.items()
    }


def clean_tables():
    tables = empty_tables()
    tables["Bedrijven"] = pd.DataFrame(
        [
            {
                "Klantnummer": 10001,
                "Bedrijfsnaam": "Acme",
                "Rechtsvorm": "B.V.",
                "Type": "Teler",
                "Hoofdgewas": "Aardbei",
                "Status": "Actief",
                "Postcode": "1234 AB",
                "KvK-nummer": "12345678",
                "E-mail algemeen": "info@acme.test",
            }
        ],
        columns=TABLE_SCHEMAS["Bedrijven"]["input_columns"],
    )
    tables["Contactpersonen"] = pd.DataFrame(
        [
            {
                "Klantnummer": 10001,
                "Hoofdcontact": "Ja",
                "Aanhef": "Dhr.",
                "Achternaam": "Lovelace",
                "E-mail": "ada@acme.test",
                "Nieuwsbrief (toestemming)": "Nee",
                "Status": "Actief",
            }
        ],
        columns=TABLE_SCHEMAS["Contactpersonen"]["input_columns"],
    )
    tables["Contactmomenten"] = pd.DataFrame(
        [
            {
                "Datum": "2026-11-17",
                "Klantnummer": 10001,
                "Soort": "E-mail",
                "Medewerker": "RH",
                "Afgerond": "Nee",
            }
        ],
        columns=TABLE_SCHEMAS["Contactmomenten"]["input_columns"],
    )
    return tables


def messy_tables():
    tables = clean_tables()
    tables["Bedrijven"] = pd.DataFrame(
        [
            {
                "Klantnummer": 10001,
                "Bedrijfsnaam": "Acme",
                "Status": "Bogus",
                "Postcode": "123",
                "KvK-nummer": "123",
                "E-mail algemeen": "geen-email",
            },
            {"Klantnummer": 10001, "Bedrijfsnaam": ""},  # dubbel + lege naam
            {"Klantnummer": None, "Bedrijfsnaam": "Spook BV"},  # ontbrekend klantnummer
        ],
        columns=TABLE_SCHEMAS["Bedrijven"]["input_columns"],
    )
    tables["Contactpersonen"] = pd.DataFrame(
        [
            {"Klantnummer": 99999, "Achternaam": "", "E-mail": "slecht"},
            {"Klantnummer": 10001, "Achternaam": "Lovelace", "E-mail": "ada@acme.test"},
            {"Klantnummer": 10001, "Achternaam": "Lovelace", "E-mail": "ADA@ACME.TEST"},
        ],
        columns=TABLE_SCHEMAS["Contactpersonen"]["input_columns"],
    )
    tables["Contactmomenten"] = pd.DataFrame(
        [{"Datum": "geen datum", "Klantnummer": 10001}],
        columns=TABLE_SCHEMAS["Contactmomenten"]["input_columns"],
    )
    return tables


def test_foutcontrole_sheet_is_added_in_recommended_mode():
    workbook = build_workbook(clean_tables())

    assert "Foutcontrole" in workbook.sheetnames
    assert workbook.sheetnames == list(WORKSHEET_ORDER)
    sheet = workbook["Foutcontrole"]
    assert [cell.value for cell in sheet[1]] == list(ERROR_CONTROL_COLUMNS)
    assert sheet.freeze_panes == "A2"
    # Foutloos bestand -> één OK-regel met nette melding.
    assert sheet.max_row == 2
    assert sheet["F2"].value == "OK"
    assert sheet["G2"].value == "Geen fouten of afwijkingen aangetroffen."
    assert sheet["H2"].value == "Het bestand is klaar voor import of gebruik."
    assert sheet["A2"].fill.fgColor.rgb == "FFC6EFCE"
    # Zichtbaar in de UI-samenvatting (tabbladlijst van de preview).
    assert "Foutcontrole" in preview_workbook(workbook)


def test_build_error_control_table_detects_errors_with_advice():
    table = build_error_control_table(messy_tables())

    assert list(table.columns) == list(ERROR_CONTROL_COLUMNS)
    assert len(table) > 0

    def find(tabblad, kolom):
        matches = table[
            (table["Tabblad"] == tabblad) & (table["Kolom"] == kolom)
        ]
        assert not matches.empty, f"geen fout gevonden voor {tabblad}/{kolom}"
        return matches.iloc[0]

    # Ontbrekend Klantnummer in Bedrijven (rij 4 in Excel) -> Fout met advies.
    missing = table[
        (table["Tabblad"] == "Bedrijven")
        & (table["Omschrijving fout"].str.contains("Ontbrekend Klantnummer"))
    ].iloc[0]
    assert missing["Rijnummer"] == 4
    assert missing["Ernst"] == "Fout"
    assert missing["Klantnummer"] == "Onbekend"
    assert "uniek klantnummer" in missing["Advies oplossing"]

    # Dubbel Klantnummer -> Fout; lege Bedrijfsnaam -> Fout.
    assert (table["Omschrijving fout"].str.contains("Dubbel Klantnummer")).any()
    assert (table["Omschrijving fout"].str.contains("Ontbrekende Bedrijfsnaam")).any()

    # Weesrecord in Contactpersonen -> Fout met concreet advies.
    orphan = table[
        (table["Tabblad"] == "Contactpersonen")
        & (table["Klantnummer"] == "99999")
        & (table["Kolom"] == "Klantnummer")
    ].iloc[0]
    assert orphan["Ernst"] == "Fout"
    assert "Voeg dit klantnummer eerst toe aan het tabblad Bedrijven" in orphan["Advies oplossing"]

    # Ongeldig e-mailadres -> Waarschuwing met formaatadvies.
    email = find("Contactpersonen", "E-mail")
    assert email["Ernst"] == "Waarschuwing"
    assert "naam@domein.nl" in email["Advies oplossing"]

    # Dubbel e-mailadres (zelfde adres, andere hoofdletters) -> Waarschuwing.
    assert (table["Omschrijving fout"].str.contains("Dubbel e-mailadres")).any()

    # Ongeldige postcode / KvK / dropdown / datum -> Waarschuwing met advies.
    postcode = find("Bedrijven", "Postcode")
    assert "1234 AB" in postcode["Advies oplossing"]
    kvk = find("Bedrijven", "KvK-nummer")
    assert "8 cijfers" in kvk["Advies oplossing"]
    status = find("Bedrijven", "Status")
    assert status["Huidige waarde"] == "Bogus"
    assert "dropdownlijst" in status["Advies oplossing"]
    datum = find("Contactmomenten", "Datum")
    assert datum["Huidige waarde"] == "geen datum"
    assert "dd-mm-jjjj" in datum["Advies oplossing"]

    # Elke rij heeft een Ernst en een niet-leeg advies.
    assert set(table["Ernst"]) <= {"Fout", "Waarschuwing", "OK"}
    assert (table["Advies oplossing"].str.len() > 0).all()


def test_error_control_sheet_colors_rows_by_severity():
    workbook = build_workbook(messy_tables())
    sheet = workbook["Foutcontrole"]

    ernst_values = [sheet.cell(row=r, column=6).value for r in range(2, sheet.max_row + 1)]
    assert "Fout" in ernst_values and "Waarschuwing" in ernst_values
    for r in range(2, sheet.max_row + 1):
        ernst = sheet.cell(row=r, column=6).value
        expected = {"Fout": "FFFFC7CE", "Waarschuwing": "FFFFE699", "OK": "FFC6EFCE"}[ernst]
        assert sheet.cell(row=r, column=1).fill.fgColor.rgb == expected
    # wrap_text op Omschrijving fout en Advies oplossing
    assert sheet.cell(row=2, column=7).alignment.wrap_text is True
    assert sheet.cell(row=2, column=8).alignment.wrap_text is True


def test_custom_only_mode_has_no_foutcontrole_sheet():
    tables = {"Overzicht": pd.DataFrame({"Plaats": ["Enkhuizen"], "Aantal": [3]})}
    workbook = build_dynamic_workbook(tables)

    assert workbook.sheetnames == ["Overzicht"]
    assert "Foutcontrole" not in workbook.sheetnames


def test_empty_tables_produce_ok_confirmation_row():
    table = build_error_control_table(empty_tables())

    assert len(table) == 1
    assert table.iloc[0]["Ernst"] == "OK"
    assert table.iloc[0]["Omschrijving fout"] == "Geen fouten of afwijkingen aangetroffen."
