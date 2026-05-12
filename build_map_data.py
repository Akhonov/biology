from __future__ import annotations

import json
import re
import zipfile
from collections import defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET


ROOT = Path(__file__).resolve().parent
DOCX_PATH = next(ROOT.glob("*.docx"))
OUTPUT_PATH = ROOT / "plants-data.json"
JS_OUTPUT_PATH = ROOT / "plants-data.js"

EM_DASH = "\u2014"

POINTS = {
    "Река Тогузак": {"x": 16, "y": 20, "type": "river", "district": "Карабалыкский район"},
    "Река Тобол": {"x": 35, "y": 31, "type": "river", "district": "Костанай / Лисаковск"},
    "Река Шортанды": {"x": 20, "y": 41, "type": "river", "district": "Житикаринский район"},
    "Река Желкуар": {"x": 9, "y": 48, "type": "river", "district": "Житикаринский район"},
    "Река Кабырга": {"x": 56, "y": 73, "type": "river", "district": "Джангельдинский район"},
    "Река Улы-Жыланшык": {"x": 74, "y": 85, "type": "river", "district": "Амангельдинский район"},
    "Река Шолак-Дамды": {"x": 44, "y": 58, "type": "river", "district": "Наурзумский район"},
    "Река Карамырза": {"x": 62, "y": 46, "type": "river", "district": "Карасуский район"},
    "Река Кундызды": {"x": 68, "y": 48, "type": "river", "district": "Карасуский район"},
    "Река Аят": {"x": 27, "y": 26, "type": "river", "district": "Тарановский район"},
    "Река Убаган": {"x": 61, "y": 33, "type": "river", "district": "Аулиекольский район"},
    "Озеро Кушмурун": {"x": 72, "y": 39, "type": "lake", "district": "Карасуский район"},
    "Озеро Б. Аксуат": {"x": 48, "y": 68, "type": "lake", "district": "Наурзумский район"},
    "Озеро Лебединое": {"x": 35, "y": 25, "type": "lake", "district": "Костанайский район"},
    "Озеро у Диевки": {"x": 50, "y": 45, "type": "lake", "district": "Аулиекольский район"},
    "Система озер Сары-Копа": {"x": 63, "y": 79, "type": "lake", "district": "Джангельдинский район"},
}

UNKNOWN_LOCATION_LABEL = "Неуточненные локации"

RECORD_RE = re.compile(r"^\d+[\s.]")
RIVER_RE = re.compile(r"(?:\u0440\u0435\u043a\u0430|\u0440\.)\s+([\u0410-\u042f\u0401A-Z][\u0410-\u042f\u0401\u0430-\u044fA-Za-z.\-]+)")
RIVERS_RE = re.compile(r"\u0440\u0435\u043a\u0438\s+([^.;:()]+)")
LAKE_RE = re.compile(r"(?:\u043e\u0437\u0435\u0440\u043e|\u043e\u0437\.)\s+([\u0410-\u042f\u0401A-Z][\u0410-\u042f\u0401\u0430-\u044fA-Za-z.\-\s]+)")
LAKE_SYSTEM_RE = re.compile(r"\u0441\u0438\u0441\u0442\u0435\u043c\u0430\s+\u043e\u0437\u0435\u0440\s+([\u0410-\u042f\u0401A-Z][\u0410-\u042f\u0401\u0430-\u044fA-Za-z.\-\s]+)")


def clean_text(value: str) -> str:
    value = re.sub(r"\s+", " ", value)
    return value.strip(" .;,")


def load_paragraphs() -> list[str]:
    with zipfile.ZipFile(DOCX_PATH) as archive:
        xml = archive.read("word/document.xml")

    root = ET.fromstring(xml)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    paragraphs: list[str] = []
    for paragraph in root.findall(".//w:p", ns):
        texts = [node.text or "" for node in paragraph.findall(".//w:t", ns)]
        line = "".join(texts).strip()
        if line:
            paragraphs.append(line)
    return paragraphs


def parse_plant_name(entry: str) -> tuple[str, str]:
    if EM_DASH not in entry:
        return entry, entry

    left, right = entry.split(EM_DASH, 1)
    latin = re.sub(r"^\d+[\s.]*", "", left).strip()
    russian = clean_text(right.split(".", 1)[0])
    return latin, russian


def normalize_lake_name(raw_name: str) -> str:
    raw_name = clean_text(raw_name)
    raw_name = raw_name.split("(", 1)[0].strip()
    if raw_name.startswith("в "):
        return ""
    if raw_name == "Б":
        return "Б. Аксуат"
    return raw_name


def extract_water_names(entry: str) -> list[str]:
    distribution = entry.split("\u0420\u0430\u0441\u043f\u0440\u043e\u0441\u0442\u0440\u0430\u043d\u0435\u043d\u0438\u0435:", 1)
    scope = distribution[1] if len(distribution) == 2 else entry

    waters: list[str] = []
    seen: set[str] = set()

    for name in RIVER_RE.findall(scope):
        clean_name = clean_text(name)
        if clean_name and clean_name != "\u0420\u0430\u0441\u043f\u0440\u043e\u0441\u0442\u0440\u0430\u043d\u0435\u043d\u0438\u0435":
            label = f"\u0420\u0435\u043a\u0430 {clean_name}"
            if label not in seen:
                waters.append(label)
                seen.add(label)

    for group in RIVERS_RE.findall(scope):
        cleaned_group = group.split("(", 1)[0]
        parts = [clean_text(part) for part in re.split(r",|\s+\u0438\s+", cleaned_group)]
        for name in parts:
            if name:
                label = f"\u0420\u0435\u043a\u0430 {name}"
                if label not in seen:
                    waters.append(label)
                    seen.add(label)

    for name in LAKE_RE.findall(scope):
        clean_name = normalize_lake_name(name)
        if clean_name:
            label = f"\u041e\u0437\u0435\u0440\u043e {clean_name}"
            if label not in seen:
                waters.append(label)
                seen.add(label)

    for name in LAKE_SYSTEM_RE.findall(scope):
        clean_name = clean_text(name)
        label = f"\u0421\u0438\u0441\u0442\u0435\u043c\u0430 \u043e\u0437\u0435\u0440 {clean_name}"
        if clean_name and label not in seen:
            waters.append(label)
            seen.add(label)

    if "\u043e\u0437\u0435\u0440\u043e \u0432 \u043e\u043a\u0440. \u043f\u043e\u0441. \u0414\u0438\u0435\u0432\u043a\u0430" in scope:
        label = "\u041e\u0437\u0435\u0440\u043e \u0443 \u0414\u0438\u0435\u0432\u043a\u0438"
        if label not in seen:
            waters.append(label)
            seen.add(label)

    return waters


def build_dataset() -> dict:
    paragraphs = load_paragraphs()
    water_plants: dict[str, list[dict[str, str]]] = defaultdict(list)
    unknown_records: list[dict[str, str]] = []

    for index, entry in enumerate(paragraphs, start=1):
        if not RECORD_RE.match(entry):
            continue

        latin, russian = parse_plant_name(entry)
        waters = extract_water_names(entry)
        location_text = ""
        if "\u0420\u0430\u0441\u043f\u0440\u043e\u0441\u0442\u0440\u0430\u043d\u0435\u043d\u0438\u0435:" in entry:
            location_text = clean_text(entry.split("\u0420\u0430\u0441\u043f\u0440\u043e\u0441\u0442\u0440\u0430\u043d\u0435\u043d\u0438\u0435:", 1)[1])

        record = {
            "latin": latin,
            "russian": russian,
            "line": index,
            "locationText": location_text,
        }

        if waters:
            for water in waters:
                water_plants[water].append(record)
        elif location_text and (
            "\u0440\u0435\u043a" in location_text
            or "\u043e\u0437" in location_text
            or "\u0432\u043e\u0434\u043e\u0435\u043c" in location_text
            or "\u0431\u0435\u0440\u0435\u0433" in location_text
        ):
            unknown_records.append(record)

    waters_payload = []
    for index, (water_name, plants) in enumerate(sorted(water_plants.items()), start=1):
        point = POINTS.get(water_name, {})
        water_id = f"water-{index:02d}"
        plants_sorted = sorted(plants, key=lambda item: item["russian"])
        waters_payload.append(
            {
                "id": water_id,
                "name": water_name,
                "type": point.get("type", "unknown"),
                "district": point.get("district", "\u041b\u043e\u043a\u0430\u0446\u0438\u044f \u0432 \u0434\u043e\u043a\u0443\u043c\u0435\u043d\u0442\u0435"),
                "x": point.get("x"),
                "y": point.get("y"),
                "plantCount": len(plants_sorted),
                "plants": plants_sorted,
            }
        )

    return {
        "title": "\u041a\u0430\u0440\u0442\u0430 \u0432\u043e\u0434\u043d\u044b\u0445 \u0440\u0430\u0441\u0442\u0435\u043d\u0438\u0439",
        "sourceFile": DOCX_PATH.name,
        "waters": waters_payload,
        "unknownRecords": sorted(unknown_records, key=lambda item: item["russian"]),
        "stats": {
            "waterCount": len(waters_payload),
            "mappedPlantRecords": sum(len(item["plants"]) for item in waters_payload),
            "unknownLocationRecords": len(unknown_records),
        },
    }


def main() -> None:
    dataset = build_dataset()
    OUTPUT_PATH.write_text(json.dumps(dataset, ensure_ascii=False, indent=2), encoding="utf-8")
    JS_OUTPUT_PATH.write_text(
        "window.PLANTS_DATA = " + json.dumps(dataset, ensure_ascii=False, indent=2) + ";\n",
        encoding="utf-8",
    )
    print(f"Saved {OUTPUT_PATH.name}")
    print(f"Saved {JS_OUTPUT_PATH.name}")
    print(f"Waters: {dataset['stats']['waterCount']}")
    print(f"Mapped records: {dataset['stats']['mappedPlantRecords']}")
    print(f"Unknown records: {dataset['stats']['unknownLocationRecords']}")


if __name__ == "__main__":
    main()
