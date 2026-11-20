from __future__ import annotations

from dataclasses import asdict, dataclass, field
from pathlib import Path

import numpy as np
from PIL import Image, ImageOps
import pypdfium2 as pdfium

from .domain import Record, Value
from .runtime import enforce_offline, model_options, ocr_available


@dataclass
class TextBox:
    text: str
    bbox: list[float]
    confidence: float = 1.0
    original: str = ""
    excluded: bool = False


@dataclass
class Page:
    source: str
    number: int
    width: int
    height: int
    texts: list[TextBox] = field(default_factory=list)
    cells: list[list[float]] = field(default_factory=list)
    graphics: list[list[float]] = field(default_factory=list)
    tables: list[dict] = field(default_factory=list)
    crop: list[int] | None = None

    def to_dict(self):
        return asdict(self)

    @classmethod
    def from_dict(cls, data):
        data = dict(data)
        data["texts"] = [TextBox(**text) for text in data["texts"]]
        return cls(**data)


def load_page_image(page: Page) -> Image.Image:
    path = Path(page.source)
    if path.suffix.lower() == ".pdf":
        with pdfium.PdfDocument(path) as document:
            pdf_page = document[page.number - 1]
            try:
                bitmap = pdf_page.render(scale=2)
                try:
                    image = bitmap.to_pil().convert("RGB")
                finally:
                    bitmap.close()
            finally:
                pdf_page.close()
    else:
        with Image.open(path) as source:
            image = ImageOps.exif_transpose(source).convert("RGB")
    if page.crop:
        image = image.crop(tuple(page.crop))
    return image


class Recognizer:
    def __init__(self):
        self._engine = None

    def engine(self):
        if self._engine is None:
            if not ocr_available():
                raise RuntimeError("当前为精简版，未包含 OCR 识别模型；图片与扫描件请改用完整版程序")
            options = model_options()  # Validate before importing anything that could download.
            enforce_offline()
            from paddleocr import PaddleOCR
            from paddlex.inference.utils.official_models import official_models

            def no_model_lookup(manager, model_name):
                raise RuntimeError(f"禁止自动下载模型：{model_name}；请修复本地模型配置")

            type(official_models)._get_model_local_path = no_model_lookup
            self._engine = PaddleOCR(
                **options, device="cpu", cpu_threads=4, enable_mkldnn=False,
                use_doc_orientation_classify=False, use_doc_unwarping=False,
                use_textline_orientation=False,
            )
        return self._engine

    def recognize_image(self, image: Image.Image, source: str, number: int = 1,
                        crop: list[int] | None = None) -> Page:
        result = next(self.engine().predict_iter(np.asarray(image)[:, :, ::-1]))
        ocr = result.get("overall_ocr_res", result)
        polygons = ocr.get("rec_polys", ocr.get("dt_polys", []))
        texts = []
        for text, score, polygon in zip(ocr.get("rec_texts", []), ocr.get("rec_scores", []), polygons):
            polygon = np.asarray(polygon)
            bbox = [float(polygon[:, 0].min()), float(polygon[:, 1].min()),
                    float(polygon[:, 0].max()), float(polygon[:, 1].max())]
            texts.append(TextBox(str(text), bbox, float(score), str(text)))
        layout = result.get("layout_det_res", {})
        graphics = [list(map(float, box["coordinate"])) for box in layout.get("boxes", [])
                    if box.get("label") in ("image", "seal", "chart", "figure")]
        tables = []
        for table in result.get("table_res_list", []):
            tables.append({"bbox": list(map(float, table.get("table_bbox", []))),
                           "html": table.get("pred_html", "")})
        return Page(source, number, *image.size, texts, crop=crop)

    def pages(self, path: Path, progress=lambda message: None):
        path = path.resolve()
        if path.suffix.lower() != ".pdf":
            with Image.open(path) as source:
                image = ImageOps.exif_transpose(source).convert("RGB")
            progress(f"识别 {path.name}")
            yield self.recognize_image(image, str(path))
            return
        with pdfium.PdfDocument(path) as document:
            for index in range(len(document)):
                progress(f"{path.name} 第 {index + 1}/{len(document)} 页")
                pdf_page = document[index]
                try:
                    bitmap = pdf_page.render(scale=2)
                    try:
                        image = bitmap.to_pil().convert("RGB")
                    finally:
                        bitmap.close()
                    text_page = pdf_page.get_textpage()
                    try:
                        count = text_page.count_chars()
                        boxes = []
                        # Native PDF text bypasses OCR; preserve coordinates and glyphs.
                        for start in range(count):
                            text = text_page.get_text_range(start, 1)
                            if not text.strip():
                                continue
                            left, bottom, right, top = text_page.get_charbox(start)
                            boxes.append(TextBox(text, [left * 2, (pdf_page.get_height() - top) * 2,
                                                       right * 2, (pdf_page.get_height() - bottom) * 2], 1, text))
                    finally:
                        text_page.close()
                    if len(boxes) >= 15:
                        yield Page(str(path), index + 1, *image.size, group_pdf_text(boxes))
                    else:
                        yield self.recognize_image(image, str(path), index + 1)
                finally:
                    pdf_page.close()


def group_pdf_text(chars: list[TextBox]):
    result = []
    for char in chars:
        if result:
            previous = result[-1]
            a, b = previous.bbox, char.bbox
            height = max(1, b[3] - b[1])
            if abs(a[1] - b[1]) < height * .4 and -.5 * height < b[0] - a[2] < height * .8:
                previous.text += char.text
                previous.original = previous.text
                previous.bbox = [min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])]
                continue
        result.append(char)
    return result


def page_record(page: Page, region: list[float] | None = None) -> Record:
    fields = {}
    for index, text in enumerate(page.texts, 1):
        if text.excluded:
            continue
        x1, y1, x2, y2 = text.bbox
        if region and not (region[0] <= (x1 + x2) / 2 <= region[2] and region[1] <= (y1 + y2) / 2 <= region[3]):
            continue
        source = f"{page.source} | 第{page.number}页 | 区域 {','.join(str(round(v)) for v in text.bbox)}"
        fields[f"文字{index:03d}"] = Value(text.original or text.text, source,
                                          "uncertain" if text.confidence < .85 else "ok",
                                          text.confidence, text.bbox)
    record = Record(fields)
    for index, text in enumerate(page.texts, 1):
        key = f"文字{index:03d}"
        if key in fields and text.text != text.original:
            record.edits[key] = text.text
    return record
