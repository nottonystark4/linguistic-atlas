"""Audit the generated atlas and exports against the government workbooks."""

import csv
import json
import re
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parent
INPUT = ROOT / "input"
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RESIDENCE = ("total", "rural", "urban")
C16 = "https://censusindia.gov.in/nada/index.php/catalog/"


def workbook_rows(path, columns):
    """Read values by exact Excel column address, independently of the build."""
    with ZipFile(path) as archive:
        strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
        strings = ["".join(part.text or "" for part in item.iter(NS + "t")) for item in strings]
        sheet = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
        for row in sheet.find(NS + "sheetData"):
            cells = {cell.attrib["r"]: cell for cell in row}
            result = []
            for column in columns:
                cell = cells.get(column + row.attrib["r"])
                value = "" if cell is None else cell.findtext(NS + "v", "")
                result.append(strings[int(value)] if value and cell.get("t") == "s" else value)
            yield result


def csv_rows(name):
    with (ROOT / name).open(encoding="utf-8-sig", newline="") as stream:
        yield from csv.DictReader(stream)


def audit():
    expected, totals = {}, defaultdict(Counter)
    expected_states = {}
    for catalog in range(10192, 10227):
        for state, district, subdistrict, code, total, rural, urban in workbook_rows(
            INPUT / f"{catalog}.xlsx", "B C D F H K N".split()
        ):
            if not state.isdigit() or not district.isdigit() or subdistrict != "00000":
                continue
            values = tuple(map(int, (total, rural, urban)))
            if int(district) == 0:
                key = (state.zfill(2), code.zfill(6))
                assert key not in expected_states, ("Duplicate state row", catalog, key)
                expected_states[key] = (values, C16 + str(catalog))
                continue
            key = (district.zfill(3), code.zfill(6))
            assert key not in expected, ("Duplicate source row", catalog, key)
            assert values[0] == values[1] + values[2], ("Residence mismatch", catalog, key)
            expected[key] = (values, C16 + str(catalog))
            for i, count in enumerate(values):
                totals[key[1]][i] += count

    for state, subdistrict, code, total, rural, urban in workbook_rows(
        INPUT / "10191.xlsx", "B D F H K N".split()
    ):
        if state == "00" and subdistrict == "00000":
            national = totals.pop(code)
            assert tuple(national[i] for i in range(3)) == tuple(map(int, (total, rural, urban))), (
                "National census mismatch", code
            )
    assert not totals, ("Unexpected national categories", sorted(totals))

    page = (ROOT / "index.html").read_text(encoding="utf-8")
    match = re.search(r"^const data = (.*);$", page, re.MULTILINE)
    dashboard = json.loads(match.group(1))
    districts = dashboard["districts"]
    states = dashboard["states"]
    assert len(districts) == len(dashboard["hotspots"]) == 640
    assert len(states) == 35 and states.keys() == dashboard["stateHotspots"].keys()
    embedded = {(district, code): (tuple(values), record["source"])
                for district, record in districts.items() for code, values in record["counts"].items()}
    assert embedded == expected, "Dashboard and state C-16 workbook values differ"
    embedded_states = {(state, code): (tuple(values), record["source"])
                       for state, record in states.items() for code, values in record["counts"].items()}
    assert embedded_states == expected_states, "State profiles and published C-16 state rows differ"

    exports = {}
    for row in csv_rows("district-language-counts.csv"):
        key = (row["district_code"], row["census_category_code"])
        assert key not in exports, ("Duplicate CSV row", key)
        exports[key] = (tuple(int(row[area]) for area in RESIDENCE), row["source"])
        denominator = tuple(int(row["district_" + area]) for area in RESIDENCE)
        assert denominator == tuple(districts[key[0]]["denominator"]), ("Export denominator mismatch", key)
    assert exports == expected, "District CSV and state C-16 workbook values differ"

    pca, state_pca = {}, {}
    for region, state, district, residence, population in workbook_rows(
        INPUT / "6191-pca.xlsx", "G A B I K".split()
    ):
        if region.strip().lower() == "district" and district.isdigit():
            key = (district.zfill(3), residence.strip().lower())
            assert key not in pca, ("Duplicate PCA row", key)
            pca[key] = int(population)
        if region.strip().lower() == "state" and state.isdigit():
            key = (state.zfill(2), residence.strip().lower())
            assert key not in state_pca, ("Duplicate state PCA row", key)
            state_pca[key] = int(population)
    recorded = {(district, area): record["denominator"][i]
                for district, record in districts.items() for i, area in enumerate(RESIDENCE)}
    differences = [(key, pca.get(key), recorded.get(key)) for key in sorted(pca.keys() | recorded.keys())
                   if pca.get(key) != recorded.get(key)]
    assert not differences, ("PCA / dashboard denominator differences", len(differences), differences[:15])
    assert state_pca == {
        (state, area): record["denominator"][i]
        for state, record in states.items() for i, area in enumerate(RESIDENCE)
    }, "State denominators differ from the Primary Census Abstract"

    associations = json.loads((ROOT / "script-associations.json").read_text(encoding="utf-8"))
    assert dashboard["scriptAssociations"] == associations
    script_expected = {
        (district, script, code): (counts, source, associations["sources"][entry["source"]][1])
        for (district, code), (counts, source) in expected.items()
        if (entry := associations["entries"].get(code))
        for script in entry["scripts"]
    }
    exported_scripts = {}
    for row in csv_rows("district-script-associations.csv"):
        key = (row["district_code"], row["associated_script"], row["named_mother_tongue_code"])
        assert key not in exported_scripts, ("Duplicate script CSV row", key)
        assert not key[2].endswith(("000", "999")), ("Aggregate in script CSV", key)
        exported_scripts[key] = (
            tuple(int(row["associated_returns_" + area]) for area in RESIDENCE),
            row["census_source"], row["script_association_source"]
        )
    assert script_expected == exported_scripts, "Script CSV and source associations differ"
    script_sums = defaultdict(Counter)
    for (district, script, _), (counts, _, _) in exported_scripts.items():
        for area, count in zip(RESIDENCE, counts):
            script_sums[district, script][area] += count
    for (district, script), counts in script_sums.items():
        assert all(0 <= count <= pca[district, area] for area, count in counts.items()), (
            "Script denominator out of range", district, script
        )
    print(f"{len(expected):,} district/category records and {len(expected)*3:,} counts verified against 35 workbooks.")
    print(f"{len(expected_states):,} state/category records and {len(state_pca):,} state population denominators verified.")
    print(f"{len(pca):,} population denominators verified independently against PCA.")
    print(f"{len(script_expected):,} script association rows verified against the source-count and script join.")


if __name__ == "__main__":
    audit()
