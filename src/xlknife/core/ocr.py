"""Optional OCR for scanned PDF pages, behind a small interface.

RapidOCR (PaddleOCR models on ONNX Runtime) is an optional extra:
``pip install xlknife[ocr]``. Everything else in xlknife works without it, so
the import is deferred until a scanned page is actually met.
"""

from __future__ import annotations

from dataclasses import dataclass
from enum import Enum
from importlib.util import find_spec
from pathlib import Path
from typing import Any

import numpy as np

from xlknife.core.io import XlknifeError

_MODELS = Path(__file__).parent / "models"


class OcrLanguage(str, Enum):
    LATIN = "English and other Latin-script languages"
    GREEK = "Greek and English"


@dataclass(frozen=True)
class Word:
    """A piece of text with its position on the page, in PDF points."""

    x0: float
    x1: float
    top: float
    bottom: float
    text: str
    confidence: float | None = None  # None means it came from a real text layer


def ocr_available() -> bool:
    return find_spec("rapidocr") is not None and find_spec("onnxruntime") is not None


class OcrEngine:
    """Reads words from page images. Create once per run: loading takes a moment."""

    def __init__(self, language: OcrLanguage = OcrLanguage.LATIN) -> None:
        if not ocr_available():
            raise XlknifeError(
                "This PDF has scanned pages, which need OCR. Install it with: "
                "pip install xlknife[ocr]"
            )
        from rapidocr import LangRec, ModelType, OCRVersion, RapidOCR

        params: dict[str, Any] = {}
        if language is OcrLanguage.GREEK:
            # Bundled so Greek works offline; RapidOCR would download it on first use.
            params = {
                "Rec.lang_type": LangRec.EL,
                "Rec.ocr_version": OCRVersion.PPOCRV5,
                "Rec.model_type": ModelType.MOBILE,
                "Rec.model_path": str(_MODELS / "el_PP-OCRv5_rec_mobile.onnx"),
            }
        self._engine = RapidOCR(params=params)

    def read(self, image: np.ndarray, scale: float) -> list[Word]:
        """OCR an RGB image rendered at ``scale`` pixels per PDF point."""
        result: Any = self._engine(image)  # the full pipeline returns RapidOCROutput
        if result.boxes is None:
            return []
        return [
            Word(
                x0=float(box[:, 0].min()) / scale,
                x1=float(box[:, 0].max()) / scale,
                top=float(box[:, 1].min()) / scale,
                bottom=float(box[:, 1].max()) / scale,
                text=str(text),
                confidence=float(score),
            )
            for box, text, score in zip(result.boxes, result.txts, result.scores, strict=True)
        ]
