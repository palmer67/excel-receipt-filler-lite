"""Build-time only: fetch public Paddle models, never user documents."""
from __future__ import annotations

import hashlib
import json
from pathlib import Path
import shutil
import tarfile
import tempfile
import urllib.request
from concurrent.futures import ThreadPoolExecutor

ROOT = Path(__file__).resolve().parents[1]
MODELS = {
    "text_detection": "PP-OCRv5_mobile_det",
    "text_recognition": "PP-OCRv5_mobile_rec",
}


def prepare(item):
    role, name = item
    folder = ROOT / "models" / name
    url = f"https://paddle-model-ecology.bj.bcebos.com/paddlex/official_inference_model/paddle3.0.0/{name}_infer.tar"
    if not (folder / "inference.json").is_file():
        print(f"Downloading {name}", flush=True)
        with tempfile.TemporaryDirectory(prefix="excel-model-") as temp:
            archive = Path(temp) / "model.tar"
            urllib.request.urlretrieve(url, archive)
            with tarfile.open(archive) as tar:
                tar.extractall(Path(temp) / "unpacked", filter="data")
            candidates = list((Path(temp) / "unpacked").rglob("inference.json"))
            if len(candidates) != 1:
                raise RuntimeError(f"Invalid model archive: {name}")
            if folder.exists():
                raise RuntimeError(f"Incomplete model directory, inspect before replacing: {folder}")
            shutil.copytree(candidates[0].parent, folder)
    files = {str(p.relative_to(folder)): hashlib.sha256(p.read_bytes()).hexdigest()
             for p in folder.rglob("*") if p.is_file()}
    print(f"Ready {name}", flush=True)
    return role, {"name": name, "path": name, "source": url, "license": "Apache-2.0",
                  "license_source": "https://github.com/PaddlePaddle/PaddleOCR/blob/release/3.3/LICENSE",
                  "sha256": files}


if __name__ == "__main__":
    (ROOT / "models").mkdir(exist_ok=True)
    with ThreadPoolExecutor(max_workers=3) as executor:
        result = dict(executor.map(prepare, MODELS.items()))
    (ROOT / "models" / "manifest.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print("All models prepared.")
