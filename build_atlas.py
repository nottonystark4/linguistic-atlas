"""Build a self-contained atlas and an auditable district-level CSV."""

import csv
import io
import json
import re
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parent
INPUT = ROOT / "input"


def worksheet(path):
    with ZipFile(path) as book:
        strings = ["".join(node.itertext()) for node in ET.fromstring(book.read("xl/sharedStrings.xml"))]
        with book.open("xl/worksheets/sheet1.xml") as sheet:
            for _, row in ET.iterparse(sheet, events=("end",)):
                if not row.tag.endswith("}row"):
                    continue
                cells = {}
                for cell in row:
                    value = cell.find("{*}v")
                    if value is not None:
                        text = value.text
                        cells[cell.get("r").rstrip("0123456789")] = (
                            strings[int(text)] if cell.get("t") == "s" else text
                        )
                yield cells
                row.clear()


def census_data():
    labels, districts, states = {}, {}, {}
    rows_by_state = defaultdict(lambda: defaultdict(lambda: [0, 0, 0]))
    for catalog in range(10192, 10227):
        source = f"https://censusindia.gov.in/nada/index.php/catalog/{catalog}"
        for row in worksheet(INPUT / f"{catalog}.xlsx"):
            if not row.get("B", "").isdigit() or row.get("D") != "00000":
                continue
            state, district, code = row["B"].zfill(2), row["C"].zfill(3), row["F"].zfill(6)
            name = row["E"].strip()
            counts = [int(row.get(column) or 0) for column in ("H", "K", "N")]
            if counts[0] != counts[1] + counts[2]:
                raise ValueError(f"Rural/urban imbalance in {catalog}, {district}, {code}")
            label = re.sub(r"^\d+\s+", "", row["G"].strip())
            labels.setdefault(code, label.title() if code.endswith("000") else label)
            if district == "000":
                item = states.setdefault(state, {"name": name.title(), "source": source, "counts": {}})
                if code in item["counts"]:
                    raise ValueError(f"Duplicate state/category: {state}, {code}")
                item["counts"][code] = counts
                continue
            item = districts.setdefault(district, {
                "name": name.title(), "state": state, "source": source, "counts": {}
            })
            if item["state"] != state or code in item["counts"]:
                raise ValueError(f"Duplicate district/category: {district}, {code}")
            item["counts"][code] = counts
            for index, count in enumerate(counts):
                rows_by_state[state][code][index] += count
    for state, item in states.items():
        if item["counts"] != rows_by_state[state]:
            raise ValueError(f"District counts do not reconcile with state totals: {state}")
        item["state"] = item["name"]
    for item in districts.values():
        item["state_code"] = item["state"]
        item["state"] = states[item["state_code"]]["name"]
    for item in [*districts.values(), *states.values()]:
        item["denominator"] = [
            sum(values[index] for code, values in item["counts"].items() if code.endswith("000"))
            for index in range(3)
        ]
    return labels, districts, states


def state_marker_positions(districts, hotspots):
    by_state = defaultdict(list)
    for code, item in districts.items():
        by_state[item["state_code"]].append(hotspots[code])
    positions = {}
    for state, points in by_state.items():
        center_x = sum(x for x, _ in points) / len(points)
        center_y = sum(y for _, y in points) / len(points)
        positions[state] = min(points, key=lambda point: (point[0]-center_x)**2 + (point[1]-center_y)**2)
    return positions


def verify_national_totals(districts):
    expected = {
        row["F"]: [int(row[column] or 0) for column in ("H", "K", "N")]
        for row in worksheet(INPUT / "10191.xlsx")
        if row.get("B") == "00" and row.get("D") == "00000"
    }
    actual = defaultdict(lambda: [0, 0, 0])
    for item in districts.values():
        for code, counts in item["counts"].items():
            for index, count in enumerate(counts):
                actual[code][index] += count
    if actual != expected:
        different = sorted(code for code in expected.keys() | actual.keys()
                           if expected.get(code) != actual.get(code))
        raise ValueError(f"District counts disagree with the national workbook: {different}")


def script_associations(labels):
    associations = json.loads((ROOT / "script-associations.json").read_text(encoding="utf-8"))
    for code, entry in associations["entries"].items():
        scripts = entry["scripts"]
        if code not in labels or code.endswith(("000", "999")):
            raise ValueError(f"Script association must use a named mother tongue: {code}")
        if not scripts or len(scripts) != len(set(scripts)) or entry["source"] not in associations["sources"]:
            raise ValueError(f"Invalid script association: {code}")
    return associations


def write_csv(path, data):
    encoded = data.encode("utf-8-sig")
    if not path.exists() or path.read_bytes() != encoded:
        path.write_bytes(encoded)


def main():
    labels, districts, states = census_data()
    verify_national_totals(districts)
    if len(districts) != 640:
        raise ValueError("Expected all 640 Census 2011 districts")
    if not (ROOT / "census-map-1.svg").is_file():
        raise FileNotFoundError("Supply the official Census Language Atlas Map 1 SVG")
    hotspots = json.loads((ROOT / "map-1-district-hotspots.json").read_text(encoding="utf-8"))
    if hotspots.keys() != districts.keys():
        raise ValueError("Map 1 label positions must cover exactly the census district codes")
    if len(states) != 35:
        raise ValueError("Expected all 35 Census 2011 states and union territories")
    state_hotspots = state_marker_positions(districts, hotspots)
    associations = script_associations(labels)
    print(f"{len(districts)} districts, {len(labels)} census categories, "
          f"{sum(len(d['counts']) for d in districts.values())} rows")
    print("Population denominators:", [sum(d["denominator"][i] for d in districts.values()) for i in range(3)])
    print("Category breakdown:", Counter(
        "aggregate" if c.endswith("000") else "residual" if c.endswith("999") else "named"
        for c in labels
    ))
    with io.StringIO(newline="") as output:
        writer = csv.writer(output)
        writer.writerow(["district_code", "district_2011", "state_2011", "census_category_code",
                         "census_category", "parent_language_code", "category_type", "total",
                         "rural", "urban", "district_total", "district_rural", "district_urban", "source"])
        for district, item in sorted(districts.items()):
            for code, counts in sorted(item["counts"].items()):
                kind = "aggregate" if code.endswith("000") else "residual" if code.endswith("999") else "named"
                writer.writerow([district, item["name"], item["state"], code, labels[code],
                                 code[:3] + "000", kind, *counts, *item["denominator"], item["source"]])
        write_csv(ROOT / "district-language-counts.csv", output.getvalue())

    with io.StringIO(newline="") as output:
        writer = csv.writer(output)
        writer.writerow(["district_code", "district_2011", "state_2011", "associated_script",
                         "named_mother_tongue_code", "mother_tongue", "associated_returns_total",
                         "associated_returns_rural", "associated_returns_urban", "census_source",
                         "script_association_source"])
        for district, item in sorted(districts.items()):
            for code, entry in sorted(associations["entries"].items()):
                if code not in item["counts"]:
                    continue
                for script in entry["scripts"]:
                    writer.writerow([district, item["name"], item["state"], script, code, labels[code],
                                     *item["counts"][code], item["source"],
                                     associations["sources"][entry["source"]][1]])
        write_csv(ROOT / "district-script-associations.csv", output.getvalue())

    data = {"labels": labels, "districts": districts, "hotspots": hotspots,
            "states": states, "stateHotspots": state_hotspots,
            "scriptAssociations": associations}
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    template = (ROOT / "atlas-template.html").read_text(encoding="utf-8")
    (ROOT / "index.html").write_text(template.replace("/* ATLAS_DATA */ null", payload), encoding="utf-8")


if __name__ == "__main__":
    main()
