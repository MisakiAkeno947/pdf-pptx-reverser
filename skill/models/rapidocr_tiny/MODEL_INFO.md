# RapidOCR PP-OCRv6 tiny ONNX models

Bundled for the **optional, explicit-only** `--ocr` branch (`skill/scripts/ocr_tiny.py`). Default preflight/audit/conversion do not use OCR.

| File | Source (immutable RapidOCR ModelScope tag v3.10.0) | Bytes | SHA-256 |
|---|---|---:|---|
| `PP-OCRv6_det_tiny.onnx` | `.../onnx/PP-OCRv6/det/PP-OCRv6_det_tiny.onnx` | 1,829,618 | `F42C0FBD294D95EAC1A550E131B277DAC97462C8025FA4B6C3CEC1B7894BD3D5` |
| `PP-OCRv6_rec_tiny.onnx` | `.../onnx/PP-OCRv6/rec/PP-OCRv6_rec_tiny.onnx` | 4,489,813 | `E16E242DE5937AD92609223F19BC2AFF3727EE40B095F996907C24749BAD251B` |

Source base: `https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/v3.10.0/onnx/PP-OCRv6/`  
Runtime: RapidOCR `3.10.1` (Apache-2.0; upstream models are Apache-2.0 from PaddleOCR/Baidu per RapidOCR's `MODEL_LICENSES.md`). No classification model is bundled; `Global.use_cls=False`.

These files are **not** the default small models bundled in the RapidOCR wheel. Total here: **~6.3 MB** (6,318,431 bytes), vs ~30.3 MB for the wheel's default small bundle. Tiny accuracy was spot-checked on a synthetic Chinese scan only — not a general accuracy guarantee.
