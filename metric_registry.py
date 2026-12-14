"""Shared metric metadata for workbook recognition and rule extraction."""

import json
from pathlib import Path


REGISTRY_FILE = Path(__file__).with_name("metrics.json")
REGISTRY = json.loads(REGISTRY_FILE.read_text(encoding="utf-8-sig"))
DEFINITIONS = REGISTRY["metrics"]
REPORTS = {}
for definition in DEFINITIONS.values():
    REPORTS.setdefault(definition["report"], [definition["grain"]]).append(definition["column"])
