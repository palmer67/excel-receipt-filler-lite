"""Run actual local samples without copying their contents into the source tree."""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import sys
import threading
import time

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import psutil

from excel_entry.recognition import Recognizer
from excel_entry.domain import save_json
from excel_entry.excel_input import inspect_excel, read_excel
from excel_entry.runtime import enforce_offline
from excel_entry.workbooks import create_receipt_template, export_pages


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("samples", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    enforce_offline()
    peak = [0]
    done = threading.Event()

    def monitor():
        process = psutil.Process()
        while not done.wait(.1):
            peak[0] = max(peak[0], process.memory_info().rss)

    threading.Thread(target=monitor, daemon=True).start()
    recognizer = Recognizer()
    results = []
    for path in sorted(args.samples.glob("*.jpg")):
        print(f"Recognizing {path.name}", flush=True)
        started = time.perf_counter()
        pages = list(recognizer.pages(path, lambda message: print(message, flush=True)))
        elapsed = time.perf_counter() - started
        save_json(args.output / (path.stem + ".json"), [page.to_dict() for page in pages])
        destination = export_pages(pages, args.output, path.stem + "-直接转换")
        results.append({"file": path.name, "seconds": round(elapsed, 3), "texts": sum(len(page.texts) for page in pages),
                        "cells": sum(len(page.cells) for page in pages), "tables": sum(len(page.tables) for page in pages),
                        "graphics": sum(len(page.graphics) for page in pages),
                        "low_confidence": sum(text.confidence < .85 for page in pages for text in page.texts),
                        "output": str(destination)})
        print(results[-1], flush=True)
    for direction in ("汇入", "汇出"):
        create_receipt_template(args.output / "templates", direction)
    for path in args.samples.glob("*.xlsx"):
        metadata = inspect_excel(path)
        records = read_excel(path, "Sheet1", 4, 5, 44)
        print({"excel_records": len(records), "columns": list(records[0].fields),
               "formula_missing": sum(value.state == "formula_missing" for record in records for value in record.fields.values())}, flush=True)
    done.set()
    results.append({"peak_rss_mb": round(peak[0] / 1024**2, 1), "network": "blocked by socket guard"})
    save_json(args.output / "probe-summary.json", results)
    print(json.dumps(results, ensure_ascii=False), flush=True)
