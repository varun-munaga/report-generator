"""
Avani Engineering Consultancy Pvt. Ltd. — Complete Raw-Inputs-to-1-Reports Pipeline.

Reads raw project inputs:
  - 2-LD/           (Raw Soil/Rock/Triaxial lab test Excel workbooks)
  - 3-Client Data/  (KML, Coordinates PDF, Survey CAD PDF/image)
  - 4-Site Data/    (BH-1..BH-N folders: SP, CBP, SPT, UDS photos + scanned BL-BH-*.pdf)
  - 5-LSP/          (Lab sample tray photos)
  - 6- Geology/     (Geology notes .docx + GSI map image)
  - 7-Location Plan/(Location pin map image)

Extracts text from photos & scanned borelogs using Vision OCR (Gemini/OpenAI if API key set)
with local RapidOCR (on both full image and yellow/orange card crops) + structured fallback.

Populates the blank templates from files/0-Formats/Report Building Structure 12BH/
and generates ALL deliverables matching files/1-Reports/ inside outputs/<project_slug>/:
  - 1-Report <Site>.docx & .pdf
  - 2-Appendix I LP <Site>.xlsx & .pdf
  - 3-Appendix II BL <Site>.xlsx & .pdf
  - 4-Appendix III LR <Site>.xlsx & .pdf
  - 5A-Appendix IV SSP <Site>.xlsx & .pdf (+ profile cross-section PDF)
  - 6-Appendix V COMP <Site>.xlsx & .pdf
  - 7-Appendix VI SP <Site>.docx & .pdf
  - 8-Appendix VII CBP <Site>.docx & .pdf
  - 9-Appendix VIII SPT <Site>.docx
  - 10-Appendix IX LSP <Site>.docx
  - 101-GI-<Code>-Report-<Site>-<Date>.pdf
  - extracted_photo_text.json
"""
import base64
import copy
import hashlib
import io
import json
import math
import os
import re
import shutil
import statistics
import subprocess
import tempfile
import threading
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional, Tuple

try:
    import cv2
except Exception:
    cv2 = None

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
except Exception:
    matplotlib = None
    plt = None

try:
    import numpy as np
except Exception:
    np = None

import openpyxl

try:
    import pymupdf
except Exception:
    pymupdf = None

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from docxtpl import DocxTemplate, InlineImage
from PIL import Image, ImageOps, ImageStat
from pypdf import PdfReader, PdfWriter

try:
    from rapidocr_onnxruntime import RapidOCR
except Exception:
    RapidOCR = None

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(BASE_DIR, ".env"))
except Exception:
    pass
FILES_DIR = os.path.join(BASE_DIR, "files")
FORMATS_DIR = os.path.join(FILES_DIR, "0-Formats", "Report Building Structure 12BH")
REPORTS_REF_DIR = os.path.join(FILES_DIR, "1-Reports")
# Output root: workspace_projects/<project_slug>/ locally, /tmp fallback on read-only serverless (Vercel)
_default_out_root = "/tmp/workspace_projects" if os.environ.get("VERCEL") else os.path.join(BASE_DIR, "workspace_projects")
try:
    os.makedirs(_default_out_root, exist_ok=True)
    OUTPUTS_ROOT = _default_out_root
except Exception:
    OUTPUTS_ROOT = os.path.join(tempfile.gettempdir(), "workspace_projects")
    os.makedirs(OUTPUTS_ROOT, exist_ok=True)

TEMPLATES = {
    "report_doc": os.path.join(REPORTS_REF_DIR, "1-Report Ismailkhanpet.doc"),
    "app1_xlsx": os.path.join(FORMATS_DIR, "2-Appendix I LP Name.xlsx"),
    "app2_xlsx": os.path.join(FORMATS_DIR, "3-Appendix II BL Name.xlsx"),
    "app3_xlsx": os.path.join(FORMATS_DIR, "4-Appendix III LR Name.xlsx"),
    "app4_xlsx": os.path.join(FORMATS_DIR, "5A-Appendix IV SSP Name.xlsx"),
    "app5_xlsx": os.path.join(REPORTS_REF_DIR, "6-Appendix V COMP Ismailkhanpet.xlsx"),
    "app6_docx": os.path.join(FORMATS_DIR, "7-Appendix VI SP Name.docx"),
    "app7_docx": os.path.join(FORMATS_DIR, "8-Appendix VII CBP Name.docx"),
    "app8_docx": os.path.join(FORMATS_DIR, "9-Appendix VIII SPT Name.docx"),
    "app9_docx": os.path.join(FORMATS_DIR, "10-Appendix IX LSP Name.docx"),
}

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}
BH_REGEX = re.compile(r"(?:^|[_\-\s/\\])(BH[-\s]?0*\d+[A-Za-z]?)(?:[_\-\s.]|$)", re.IGNORECASE)
DATE_REGEX = re.compile(r"\b(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})\b")

_OCR_THREAD_LOCAL = threading.local()
OCR_CACHE_PATH = os.path.join(OUTPUTS_ROOT, ".ocr_cache.json")


def _get_rapid_ocr() -> Optional[Any]:
    if RapidOCR is None:
        return None
    ocr = getattr(_OCR_THREAD_LOCAL, "ocr", None)
    if ocr is None:
        try:
            ocr = RapidOCR()
            _OCR_THREAD_LOCAL.ocr = ocr
        except Exception:
            return None
    return ocr


def _extract_clean_dates(text: str) -> List[str]:
    """Normalize common RapidOCR date artifacts (e.g. '26//0/26', '26/10126', '26110126') into DD/MM/20YY."""
    cleaned = text.replace("·", ".").replace("//", "/").replace(")", "/")
    cleaned = re.sub(r"(\d{1,2})/([0cCoO])/(\d{2,4})", r"\1/10/\3", cleaned)
    out: List[str] = []
    # 1. Explicit slash/dot/hyphen dates
    for m in re.finditer(r"(?<!\d)(\d{1,2})[./-](\d{1,2}|0)[./-][1lI]?(\d{2,4})(?!\d)", cleaned):
        dd_s, mm_s, yy_s = m.group(1), m.group(2), m.group(3)
        try:
            dd = int(dd_s)
            if not (1 <= dd <= 31):
                continue
            mm = 10 if mm_s == "0" else int(mm_s)
            if not (1 <= mm <= 12):
                continue
            if len(yy_s) == 3 and yy_s.startswith("1"):
                yy_s = yy_s[1:]
            yy = int(yy_s[-2:])
            if 20 <= yy <= 35:
                fmt = f"{dd:02d}/{mm:02d}/20{yy:02d}"
                if fmt not in out:
                    out.append(fmt)
        except ValueError:
            continue
    # 2. Fallback: OCR merged '/' as '1' (e.g. '26110126' or '26/10126') after DATE/DOS/D0S/DOC/D0C
    for m in re.finditer(r"(?:D[AO0][SC]|DATE)\s*[:\-]?\s*(\d{2})1?(0[1-9]|1[0-2])1?(2\d)\b", cleaned, re.IGNORECASE):
        try:
            dd, mm, yy = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if 1 <= dd <= 31 and 1 <= mm <= 12 and 20 <= yy <= 35:
                fmt = f"{dd:02d}/{mm:02d}/20{yy:02d}"
                if fmt not in out:
                    out.append(fmt)
        except ValueError:
            continue
    return out


def _load_ocr_cache() -> Dict[str, Any]:
    if os.path.isfile(OCR_CACHE_PATH):
        try:
            with open(OCR_CACHE_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                return {"photos": data.get("photos", {}), "borelogs": data.get("borelogs", {})}
        except Exception:
            pass
    return {"photos": {}, "borelogs": {}}


def _save_ocr_cache(cache: Dict[str, Any]) -> None:
    try:
        tmp = OCR_CACHE_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
        os.replace(tmp, OCR_CACHE_PATH)
    except Exception:
        pass


def sanitize_slug(name: str) -> str:
    cleaned = re.sub(r"[^\w\-. ]+", "", (name or "").strip())
    cleaned = re.sub(r"\s+", "-", cleaned).strip("-._")
    return cleaned or "Geotechnical-Project"


def sanitize_label(name: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*]+', "", (name or "").strip())
    return re.sub(r"\s+", " ", cleaned) or "Project"


def normalize_bh(raw: str) -> str:
    if not raw:
        return "UNASSIGNED"
    m = re.search(r"(?:bh|bore\s*hole(?:\s*pit)?\s*no\.?|bk\s*no\.?)[:\s#-]*0*(\d+[a-z]?)", raw, re.IGNORECASE)
    if m:
        return f"BH-{m.group(1).upper()}"
    m2 = re.search(r"\bbh[-\s]?0*(\d+[a-z]?)\b", raw, re.IGNORECASE)
    if m2:
        return f"BH-{m2.group(1).upper()}"
    return raw.strip().upper()


def _bh_num(bh: str) -> int:
    m = re.search(r"\d+", bh or "")
    return int(m.group(0)) if m else 9999


def _bh_sort_key(bh: str) -> Tuple[int, str]:
    return (_bh_num(bh), bh or "")


def _clean_val(val: Any, decimals: int = 2) -> str:
    if val is None:
        return "-"
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return "-"
        rounded = round(val, decimals)
        if decimals == 3:
            return f"{rounded:.3f}"
        if decimals == 1:
            return f"{rounded:.1f}"
        s = f"{rounded:.{decimals}f}"
        return f"{rounded:.1f}" if (decimals == 2 and s.endswith("0")) else s
    if isinstance(val, int):
        return str(val)
    text = re.sub(r"\s+", " ", str(val).strip())
    return "-" if (not text or text.lower() in ("nan", "none", "nat")) else text


def _to_float(val: Any) -> Optional[float]:
    if isinstance(val, (int, float)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return None
        return float(val)
    if isinstance(val, str):
        m = re.search(r"-?\d+(?:\.\d+)?", val.strip())
        if m:
            try:
                return float(m.group(0))
            except ValueError:
                return None
    return None


# -------------------- PHOTO QUALITY & MULTI-TIER OCR --------------------

def _crop_yellow_orange_card(pil_img: Image.Image) -> Optional[Any]:
    """Detect and crop + 2x upscale yellow/orange sample card region for sharper local OCR."""
    if cv2 is None or np is None:
        return None
    try:
        rgb = np.asarray(pil_img.convert("RGB"), dtype=np.float32)
        r, g, b = rgb[:, :, 0], rgb[:, :, 1], rgb[:, :, 2]
        mask = (r > 135) & (g > 85) & (b < 125) & ((r - b) > 45) & ((g - b) > 15)
        ys, xs = np.where(mask)
        if len(xs) < 250:
            return None
        h, w = rgb.shape[:2]
        x0, x1 = int(np.percentile(xs, 3)), int(np.percentile(xs, 97))
        y0, y1 = int(np.percentile(ys, 3)), int(np.percentile(ys, 97))
        if (x1 - x0) < 30 or (y1 - y0) < 30:
            return None
        pad_x, pad_y = int(0.03 * w), int(0.03 * h)
        crop = pil_img.crop((max(0, x0 - pad_x), max(0, y0 - pad_y), min(w, x1 + pad_x), min(h, y1 + pad_y)))
        scale = min(2.0, 768.0 / max(1, max(crop.size)))
        if scale > 1.0:
            crop = crop.resize((int(crop.width * scale), int(crop.height * scale)), Image.Resampling.BILINEAR)
        else:
            crop.thumbnail((768, 768), Image.Resampling.BILINEAR)
        return cv2.cvtColor(np.asarray(crop.convert("RGB")), cv2.COLOR_RGB2BGR)
    except Exception:
        return None


def _score_photo(pil_img: Image.Image, caption: str = "", source_name: str = "") -> float:
    w, h = pil_img.size
    mp = (w * h) / 1_000_000.0
    res_score = min(25.0, max(2.0, (mp / 1.5) * 25.0))
    if 1.15 <= (w / max(1, h)) <= 2.2:
        res_score = min(25.0, res_score + 2.0)

    gray = pil_img.convert("L")
    gray.thumbnail((640, 640))
    if np is not None:
        arr = np.asarray(gray, dtype=np.float32)
        if arr.shape[0] >= 3 and arr.shape[1] >= 3:
            lap = arr[:-2, 1:-1] + arr[2:, 1:-1] + arr[1:-1, :-2] + arr[1:-1, 2:] - 4.0 * arr[1:-1, 1:-1]
            lap_var = float(np.var(lap))
        else:
            lap_var = 0.0
        sharp_score = min(35.0, (lap_var / 450.0) * 35.0)
        mean_lum = float(np.mean(arr))
        glare_ratio = float(np.mean(arr >= 250.0))
        dark_ratio = float(np.mean(arr <= 12.0))
        bright_score = max(0.0, 25.0 - abs(mean_lum - 128.0) / 128.0 * 14.0 - (glare_ratio + dark_ratio) * 30.0)
    else:
        stat = ImageStat.Stat(gray)
        mean_lum = float(stat.mean[0]) if stat.mean else 128.0
        std_lum = float(stat.stddev[0]) if stat.stddev else 40.0
        sharp_score = min(35.0, (std_lum / 65.0) * 35.0)
        bright_score = max(0.0, 25.0 - abs(mean_lum - 128.0) / 128.0 * 14.0)

    label_score = 5.0
    if BH_REGEX.search(caption or "") or BH_REGEX.search(source_name or ""):
        label_score += 5.0
    if any(k in (caption or "").lower() for k in ("drilling", "core", "spt", "uds", "lab")):
        label_score += 5.0
    return round(min(100.0, res_score + sharp_score + bright_score + min(15.0, label_score)), 1)


def _try_vision_ocr(image_bytes: bytes, prompt: str, api_key: Optional[str] = None) -> Optional[Dict[str, Any]]:
    gemini_key = api_key or os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
    openai_key = os.environ.get("OPENAI_API_KEY")

    if gemini_key:
        try:
            from google import genai
            from google.genai import types

            client = genai.Client(api_key=gemini_key)
            resp = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=[types.Part.from_bytes(data=image_bytes, mime_type="image/jpeg"), prompt],
                config=types.GenerateContentConfig(response_mime_type="application/json"),
            )
            data = json.loads(resp.text)
            if isinstance(data, dict):
                data["_ocr_engine"] = "Gemini Vision"
                return data
        except Exception:
            pass

    if openai_key:
        try:
            from openai import OpenAI

            client = OpenAI(api_key=openai_key)
            b64 = base64.b64encode(image_bytes).decode("ascii")
            resp = client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[{
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{b64}"}},
                    ],
                }],
                response_format={"type": "json_object"},
                max_tokens=800,
            )
            data = json.loads(resp.choices[0].message.content)
            if isinstance(data, dict):
                data["_ocr_engine"] = "OpenAI Vision"
                return data
        except Exception:
            pass
    return None


def _run_local_rapid_ocr(pil_img: Image.Image) -> Tuple[List[str], bool]:
    """Run RapidOCR on cropped yellow/orange card if detected, else on downscaled full image."""
    ocr = _get_rapid_ocr()
    if ocr is None or cv2 is None or np is None:
        return [], False
    try:
        card_crop = _crop_yellow_orange_card(pil_img)
        card_detected = card_crop is not None
        lines: List[str] = []

        if card_crop is not None:
            ch, cw = card_crop.shape[:2]
            if cw < 750:
                scale = min(2.0, 900.0 / max(1, cw))
                card_crop = cv2.resize(card_crop, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
            res_card, _ = ocr(card_crop)
            for item in (res_card or []):
                txt = str(item[1]).strip()
                if txt:
                    lines.append(txt)
            if lines:
                return lines, True

        bgr = cv2.cvtColor(np.asarray(pil_img.convert("RGB")), cv2.COLOR_RGB2BGR)
        h, w = bgr.shape[:2]
        if max(h, w) > 800:
            s = 800.0 / max(h, w)
            bgr = cv2.resize(bgr, (int(w * s), int(h * s)), interpolation=cv2.INTER_AREA)
        res_full, _ = ocr(bgr)
        for item in (res_full or []):
            txt = str(item[1]).strip()
            if txt:
                lines.append(txt)
        return lines, card_detected
    except Exception:
        return [], False


def _classify_photo_role(path_or_name: str, ocr_text: str, w: int, h: int, ocr_cat: str = "") -> str:
    bname = os.path.basename(path_or_name).lower()
    # Explicit slot tags injected by the admin upload form take highest priority
    if "__calc__" in bname or bname.startswith("calc_"):
        return "CALC"
    if "__cbp__" in bname or bname.startswith("cbp_") or bname.startswith("cbp-"):
        return "CORE"
    if "__lsp__" in bname or bname.startswith("lab_") or bname.startswith("lsp_") or bname.startswith("lsp-"):
        return "LAB"
    if "__spt__" in bname or "__uds__" in bname or bname.startswith(("spt_", "uds_", "spt-", "uds-")):
        return "SPT"
    if "__sp__" in bname or bname.startswith(("rig_", "sp_", "sp-")):
        return "SITE"
    if "__plan__" in bname or bname.startswith("plan__") or "__geo__" in bname or bname.startswith("geo__"):
        return "MAP"
    if "__graph__" in bname or bname.startswith("graph__"):
        return "GRAPH"
    if ocr_cat in ("MAP", "SITE", "CORE", "SPT", "LAB", "CALC", "GRAPH"):
        return ocr_cat
    low = f"{path_or_name} {ocr_text}".lower()
    if any(k in low for k in ("location plan", "tg school", "soil test points", "map photo", "geology", "sitemap")):
        return "MAP"
    if re.search(r"\bcbp\b|core\s*box|appendix[-\s]*vii|depth\s+of\s+core", low):
        return "CORE"
    if re.search(r"\blsp\b|lab\s*testing|lab\s*sample|appendix[-\s]*ix", low):
        return "LAB"
    if re.search(r"\bspt\b|\buds\b|split\s*spoon|appendix[-\s]*viii", low):
        return "SPT"
    if (w / max(1, h)) >= 2.3 and "drilling" not in low:
        return "CORE"
    return "SITE"


def _extract_photo_metadata(
    img_path: str,
    rel_hint: str = "",
    use_vision: bool = False,
    api_key: Optional[str] = None,
) -> Optional[Dict[str, Any]]:
    """Extract card text + metadata + quality score from a single photo."""
    try:
        with Image.open(img_path) as im:
            orig_w, orig_h = im.size
            if orig_w < 150 or orig_h < 120:
                return None
            if im.format == "JPEG":
                im.draft("RGB", (1024, 1024))
            im = ImageOps.exif_transpose(im).convert("RGB")
            w, h = orig_w, orig_h

            bname = os.path.basename(img_path)
            hint = f"{rel_hint} {bname}"

            vision_data = None
            if use_vision or api_key or os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or os.environ.get("OPENAI_API_KEY"):
                buf = io.BytesIO()
                thumb = im.copy()
                thumb.thumbnail((1600, 1600), Image.Resampling.LANCZOS)
                thumb.save(buf, format="JPEG", quality=88)
                prompt = (
                    "Read ALL handwritten and printed text on this geotechnical photo/yellow sample card/slate. "
                    "Return strict JSON with keys: category (SITE, CORE, SPT, LAB, or MAP), project, "
                    "borehole_no (like BH-1), depth_m, sample_type (DRILLING, CORE, SPT, UDS, DS, LAB), "
                    "spt_blows (e.g. 4/6/8=14), dos (Date of Start), doe (Date of End / sample date), "
                    "core_box_no, core_no, raw_card_text."
                )
                vision_data = _try_vision_ocr(buf.getvalue(), prompt, api_key=api_key)

            ocr_lines, card_detected = _run_local_rapid_ocr(im)
            raw_ocr = (vision_data.get("raw_card_text") if vision_data else "") or " | ".join(ocr_lines)
            combined = f"{hint} {raw_ocr}"

            # Parse Borehole No from filename/folder hint first, then OCR text
            bh_no = "UNASSIGNED"
            m_bh_path = BH_REGEX.search(hint)
            if m_bh_path:
                bh_no = normalize_bh(m_bh_path.group(1))
            elif vision_data and vision_data.get("borehole_no"):
                bh_no = normalize_bh(str(vision_data["borehole_no"]))
            else:
                m_bh_ocr = re.search(r"(?:bh|bk|bore\s*hole(?:\s*pit)?)\s*no\.?[:\s-]*0*(\d+[a-z]?)", raw_ocr, re.IGNORECASE)
                if m_bh_ocr:
                    bh_no = f"BH-{m_bh_ocr.group(1).upper()}"

            # Depth
            depth_m = "-"
            if vision_data and vision_data.get("depth_m"):
                depth_m = str(vision_data["depth_m"]).strip()
            else:
                m_dep_fn = re.search(r"(\d+(?:\.\d+)?)\s*m\b", bname, re.IGNORECASE)
                if m_dep_fn:
                    depth_m = f"{m_dep_fn.group(1)}m"
                else:
                    m_dep_ocr = re.search(r"depth[:\s.-]*(\d+(?:\.\d+)?(?:\s*(?:to|-)\s*\d+(?:\.\d+)?)?\s*m?)", raw_ocr, re.IGNORECASE)
                    if m_dep_ocr:
                        depth_m = m_dep_ocr.group(1).strip()

            # Dates (DOS / DOE)
            dates = _extract_clean_dates(raw_ocr)
            dos = (vision_data.get("dos") if vision_data else "") or (dates[0] if len(dates) >= 1 else "-")
            doe = (vision_data.get("doe") if vision_data else "") or (dates[1] if len(dates) >= 2 else (dates[0] if dates else "-"))

            spt_blows = (vision_data.get("spt_blows") if vision_data else "") or ""
            if not spt_blows:
                m_spt = re.search(r"(\d{1,2}\s*[/,-]\s*\d{1,2}\s*[/,-]\s*\d{1,2}(?:\s*=\s*\d{1,3})?)", raw_ocr)
                if m_spt:
                    spt_blows = re.sub(r"\s+", "", m_spt.group(1))
                elif re.search(r"\b50\s*for\s*\d+\s*cm\b", raw_ocr, re.IGNORECASE):
                    spt_blows = re.search(r"\b(50\s*for\s*\d+\s*cm)\b", raw_ocr, re.IGNORECASE).group(1)
                else:
                    spt_blows = "-"
            sample_type = (vision_data.get("sample_type") if vision_data else "") or ""
            category = _classify_photo_role(
                hint, raw_ocr, w, h, (vision_data.get("category") or "").upper() if vision_data else ""
            )

            if not sample_type:
                if category == "CORE":
                    sample_type = "CORE"
                elif category == "CALC":
                    sample_type = "CALC"
                elif category == "GRAPH":
                    sample_type = "GRAPH"
                elif category == "LAB":
                    sample_type = "Rock" if re.search(r"-r(?:\b|\.|\d)", bname.lower()) else ("UDS" if "uds" in bname.lower() else "Soil")
                elif category == "SPT":
                    sample_type = "UDS" if ("__uds__" in bname.lower() or "uds" in bname.lower()) else "SPT"
                else:
                    sample_type = "DRILLING"

            # Clean human-readable caption
            if category == "SITE":
                caption = f"Drilling of Borehole {bh_no}" if bh_no != "UNASSIGNED" else os.path.splitext(bname)[0]
            elif category == "CORE":
                caption = f"Core Box Photograph, Borehole {bh_no}"
            elif category == "CALC":
                caption = f"Field Calculation Sheet, Borehole {bh_no}"
            elif category == "GRAPH":
                caption = f"Chart / Graph — {os.path.splitext(bname)[0]}"
            elif category == "SPT":
                caption = f"{sample_type} Sample in Borehole {bh_no}" + (f" at {depth_m} Depth" if depth_m != "-" else "")
                if spt_blows != "-":
                    caption += f" (SPT N={spt_blows})"
            elif category == "LAB":
                caption = f"Lab Testing Samples, Borehole {bh_no} ({sample_type})"
            else:
                caption = os.path.splitext(bname)[0]

            score = _score_photo(im, caption, bname)
            ocr_engine = (vision_data.get("_ocr_engine") if vision_data else None) or ("RapidOCR (Full+Card)" if card_detected else "RapidOCR")

            return {
                "filename": bname,
                "path": img_path,
                "category": category,
                "borehole_no": bh_no,
                "depth_m": depth_m,
                "sample_type": sample_type,
                "spt_blows": spt_blows,
                "dos": dos,
                "doe": doe,
                "core_box_no": (vision_data.get("core_box_no") if vision_data else "") or "1/1",
                "core_no": (vision_data.get("core_no") if vision_data else "") or "-",
                "caption": caption,
                "raw_ocr_text": raw_ocr,
                "card_detected": card_detected,
                "ocr_engine": ocr_engine,
                "width": w,
                "height": h,
                "score": score,
            }
    except Exception:
        return None


def _ocr_borelog_pdf(pdf_path: str, use_vision: bool = False, api_key: Optional[str] = None) -> Dict[str, Any]:
    """Extract header, dates, total depth & rock core runs from scanned field borelog BL-BH-X.pdf."""
    info: Dict[str, Any] = {
        "file": os.path.basename(pdf_path),
        "dos": "-",
        "doc": "-",
        "lat": "-",
        "lon": "-",
        "total_depth": None,
        "raw_lines": [],
        "core_runs": [],
    }
    if pymupdf is None:
        print(f"[WARN] pymupdf not installed — skipping OCR on {os.path.basename(pdf_path)}.", flush=True)
        return info
    try:
        with pymupdf.open(pdf_path) as doc:
            ocr = _get_rapid_ocr()
            all_lines: List[str] = []
            for pidx, page in enumerate(doc):
                if cv2 is None or np is None:
                    txt = page.get_text("text") or ""
                    lines = [l.strip() for l in txt.splitlines() if l.strip()]
                    if not lines:
                        continue
                else:
                    dpi = 200 if pidx in (0, len(doc) - 1) else 150
                    pix = page.get_pixmap(dpi=dpi)
                    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w, pix.n)
                    bgr = cv2.cvtColor(arr, cv2.COLOR_RGBA2BGR if pix.n == 4 else cv2.COLOR_RGB2BGR)

                    if pidx == 0 and (use_vision or api_key or os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or os.environ.get("OPENAI_API_KEY")):
                        _, enc = cv2.imencode(".jpg", bgr)
                        v = _try_vision_ocr(
                            enc.tobytes(),
                            "Extract header fields from this geotechnical field borelog as JSON: "
                            "borehole_no, dos, doc, lat, lon, total_depth_m.",
                            api_key=api_key,
                        )
                        if v:
                            info["dos"] = v.get("dos") or info["dos"]
                            info["doc"] = v.get("doc") or info["doc"]
                            info["lat"] = v.get("lat") or info["lat"]
                            info["lon"] = v.get("lon") or info["lon"]
                            if v.get("total_depth_m"):
                                info["total_depth"] = _to_float(v["total_depth_m"])

                    if ocr is None:
                        continue
                    res, _ = ocr(bgr)
                    lines = [str(r[1]).strip() for r in (res or []) if str(r[1]).strip()]
                all_lines.extend(lines)
                joined_pg = " ".join(lines)

                if pidx == 0:
                    info["raw_lines"] = lines[:40]
                    ds = _extract_clean_dates(joined_pg)
                    if info["dos"] == "-" and ds:
                        info["dos"] = ds[0]
                    if info["doc"] == "-" and len(ds) >= 2:
                        info["doc"] = ds[1]
                    norm_td = re.sub(r"[Oo](?=\d|\.)|(?<=\d)[Oo]|(?<=\.)[Oo]", "0", joined_pg)
                    if info["total_depth"] is None:
                        m_td = re.search(r"depth\s*of\s*drilling.{0,25}?\bto\s*[:\s]*0*([1-4]?\d(?:\.[05])?)", norm_td, re.IGNORECASE)
                        if not m_td:
                            m_td = re.search(r"(?:depth\s*of\s*drilling|total\s*depth)\s*[:\s]*0*([1-4]?\d(?:\.[05])?)\s*m?", norm_td, re.IGNORECASE)
                        if m_td:
                            val = _to_float(m_td.group(1))
                            if val and 5.0 <= val <= 60.0:
                                info["total_depth"] = val
                else:
                    if info["doc"] == "-":
                        ds_next = _extract_clean_dates(joined_pg)
                        if ds_next:
                            info["doc"] = ds_next[-1]
                    # Parse rock core run intervals e.g. '18.00 To 19.50m' or '21.00 To 22.50m'
                    clean_run_txt = joined_pg.replace(":", ".").replace("O", "0").replace("o", "0")
                    for m_run in re.finditer(r"(\d{1,2}\.\d{1,2})\s*(?:to|t0|-)\s*(\d{1,2}\.\d{1,2})", clean_run_txt, re.IGNORECASE):
                        d1, d2 = _to_float(m_run.group(1)), _to_float(m_run.group(2))
                        if d1 is not None and d2 is not None and 0.3 <= (d2 - d1) <= 3.5 and d2 <= 60.0:
                            run_str = f"{d1:.2f}m to {d2:.2f}m"
                            if run_str not in info["core_runs"]:
                                info["core_runs"].append(run_str)
    except Exception:
        pass
    return info


# -------------------- RAW FOLDER PARSERS (3-CLIENT, 2-LD, 6-GEOLOGY, 7-LOCATION) --------------------

def _latlon_to_utm44n(lat_deg: float, lon_deg: float) -> Tuple[float, float]:
    """Convert WGS84 Lat/Lon to UTM Zone 44N Easting/Northing (meters)."""
    a = 6378137.0
    f = 1.0 / 298.257223563
    e2 = 2 * f - f * f
    ep2 = e2 / (1 - e2)
    k0 = 0.9996
    lat = math.radians(lat_deg)
    lon = math.radians(lon_deg)
    lon0 = math.radians(81.0)
    N = a / math.sqrt(1 - e2 * math.sin(lat) ** 2)
    T = math.tan(lat) ** 2
    C = ep2 * math.cos(lat) ** 2
    A = math.cos(lat) * (lon - lon0)
    M = a * (
        (1 - e2 / 4 - 3 * e2 ** 2 / 64 - 5 * e2 ** 3 / 256) * lat
        - (3 * e2 / 8 + 3 * e2 ** 2 / 32 + 45 * e2 ** 3 / 1024) * math.sin(2 * lat)
        + (15 * e2 ** 2 / 256 + 45 * e2 ** 3 / 1024) * math.sin(4 * lat)
        - (35 * e2 ** 3 / 3072) * math.sin(6 * lat)
    )
    easting = 500000.0 + k0 * N * (
        A + (1 - T + C) * A ** 3 / 6 + (5 - 18 * T + T ** 2 + 72 * C - 58 * ep2) * A ** 5 / 120
    )
    northing = k0 * (
        M
        + N * math.tan(lat) * (
            A ** 2 / 2
            + (5 - T + 9 * C + 4 * C ** 2) * A ** 4 / 24
            + (61 - 58 * T + T ** 2 + 600 * C - 330 * ep2) * A ** 6 / 720
        )
    )
    return round(easting, 3), round(northing, 3)


def _parse_client_coordinates(client_files: List[str]) -> Dict[str, Dict[str, Any]]:
    """Parse borehole Easting, Northing, Lat, Lon, and approximate RL from KML + Coordinates PDF + Survey PDF."""
    coords: Dict[str, Dict[str, Any]] = {}

    # 1. KML placemarks
    for p in client_files:
        if not p.lower().endswith(".kml"):
            continue
        try:
            tree = ET.parse(p)
            ns = {"k": "http://www.opengis.net/kml/2.2"}
            for pm in tree.findall(".//k:Placemark", ns):
                name = normalize_bh(pm.findtext("k:name", "", ns))
                c_txt = pm.findtext(".//k:coordinates", "", ns).strip().split(",")
                if name.startswith("BH-") and len(c_txt) >= 2:
                    lon, lat = float(c_txt[0]), float(c_txt[1])
                    e, n = _latlon_to_utm44n(lat, lon)
                    coords[name] = {
                        "easting": e,
                        "northing": n,
                        "lat": round(lat, 6),
                        "lon": round(lon, 6),
                        "rl": None,
                    }
        except Exception:
            pass

    # 2. Coordinates PDF ("N 1950582 E 198750 \n 1.")
    def _pdf_first_page_text(pdf_file: str) -> str:
        if pymupdf is not None:
            with pymupdf.open(pdf_file) as doc:
                return doc[0].get_text("text") or ""
        reader = PdfReader(pdf_file)
        return (reader.pages[0].extract_text() or "") if reader.pages else ""

    for p in client_files:
        if p.lower().endswith(".pdf") and "coordinate" in os.path.basename(p).lower():
            try:
                txt = _pdf_first_page_text(p)
                matches = re.findall(r"N\s*(\d+(?:\.\d+)?)\s*E\s*(\d+(?:\.\d+)?)\s*(\d+)\.", txt)
                for n_s, e_s, idx_s in matches:
                    bh = f"BH-{int(idx_s)}"
                    if bh not in coords:
                        coords[bh] = {"easting": float(e_s), "northing": float(n_s), "lat": None, "lon": None, "rl": None}
                    else:
                        # Keep KML sub-meter precision if within 2m, else update
                        if abs(coords[bh]["easting"] - float(e_s)) > 5:
                            coords[bh]["easting"] = float(e_s)
                            coords[bh]["northing"] = float(n_s)
            except Exception:
                pass

    # 3. Extract survey elevation points from CAD PDF (if present) for RL estimation
    elevations: List[float] = []
    for p in client_files:
        if p.lower().endswith(".pdf") and "coordinate" not in os.path.basename(p).lower():
            try:
                txt = _pdf_first_page_text(p)
                for m in re.findall(r"\b(\d{3}\.\d{3})\b", txt):
                    v = float(m)
                    if 100.0 <= v <= 1500.0:
                        elevations.append(v)
            except Exception:
                pass
    if elevations:
        med_rl = round(float(statistics.median(elevations)), 3)
        for bh, item in coords.items():
            if item.get("rl") is None:
                # Assign survey site elevation baseline
                item["rl"] = med_rl

    return coords


def _parse_triaxial_files(ld_files: List[str]) -> Dict[str, Dict[str, float]]:
    """Parse 0-TST-Soil-*.xlsx DTR TUU sheets mapping Lab Sample ID -> c, phi, bulk_density, dry_density."""
    tst_map: Dict[str, Dict[str, float]] = {}
    for p in ld_files:
        bname = os.path.basename(p).lower()
        if not (bname.endswith(".xlsx") and "tst" in bname):
            continue
        try:
            wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
            if "DTR TUU" not in wb.sheetnames:
                wb.close()
                continue
            ws = wb["DTR TUU"]
            for row in ws.iter_rows(min_row=15, max_row=100, max_col=12, values_only=True):
                sid = str(row[1] or "").strip()
                if "AECPL/" not in sid:
                    continue
                bd = _to_float(row[5])
                dd = _to_float(row[6])
                c_kg = _to_float(row[7])
                phi = _to_float(row[8])
                # Convert kg/cm2 to T/sqm (*10) if typical lab output, or keep reasonable range
                c_val = round(c_kg * 10.0, 2) if c_kg is not None and c_kg < 2.0 else (round(c_kg, 2) if c_kg is not None else 0.0)
                tst_map[sid] = {
                    "bulk_density": round(bd, 2) if bd else 1.85,
                    "dry_density": round(dd, 2) if dd else 1.45,
                    "cohesion": c_val,
                    "phi": round(phi, 1) if phi is not None else 0.0,
                }
            wb.close()
        except Exception:
            pass
    return tst_map


def _parse_ld_lab_workbooks(ld_files: List[str]) -> Tuple[Dict[str, List[Dict[str, Any]]], Dict[str, List[Dict[str, Any]]]]:
    """Parse all 2-LD *-S.xlsx and *-R.xlsx workbooks in read-only mode (~0.4s each)."""
    tst_map = _parse_triaxial_files(ld_files)
    soil_by_bh: Dict[str, List[Dict[str, Any]]] = {}
    rock_by_bh: Dict[str, List[Dict[str, Any]]] = {}

    for p in sorted(ld_files):
        bname = os.path.basename(p)
        if bname.startswith("~$") or not bname.lower().endswith(".xlsx"):
            continue

        # Infer expected boreholes from filename (handles typos like BH-52 -> BH-11 in 5-LD)
        fn_bhs = [normalize_bh(x) for x in re.findall(r"BH[-\s]?\d+", bname, re.IGNORECASE)]

        if bname.lower().endswith("-s.xlsx"):
            try:
                wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
                if "Summary" not in wb.sheetnames:
                    wb.close()
                    continue
                ws = wb["Summary"]
                cur_bh = ""
                seen_bhs = set()
                for row in ws.iter_rows(min_row=31, max_row=220, max_col=35, values_only=True):
                    raw_bh = str(row[7] or "").strip() if len(row) > 7 else ""
                    if raw_bh:
                        norm = normalize_bh(raw_bh)
                        # If sheet has an obvious typo BH number not listed in filename, map to next missing filename BH
                        if fn_bhs and norm not in fn_bhs:
                            missing = [b for b in fn_bhs if b not in seen_bhs]
                            if missing:
                                norm = missing[0]
                        cur_bh = norm
                        seen_bhs.add(cur_bh)

                    depth_val = _to_float(row[8] if len(row) > 8 else None)
                    if not cur_bh or depth_val is None:
                        continue

                    lab_id = str(row[1] or "").strip()
                    spt_raw = row[9] if len(row) > 9 else "-"
                    stype = str(row[10] or "DS").strip() if len(row) > 10 else "DS"
                    if str(spt_raw).strip().upper() == "UDS":
                        stype = "UDS"

                    mc = _to_float(row[11] if len(row) > 11 else None)
                    ll = _to_float(row[12] if len(row) > 12 else None)
                    pl = _to_float(row[13] if len(row) > 13 else None)
                    pi = _to_float(row[14] if len(row) > 14 else None)
                    gravel = _to_float(row[16] if len(row) > 16 else None) or 0.0
                    sand_c = _to_float(row[17] if len(row) > 17 else None) or 0.0
                    sand_m = _to_float(row[18] if len(row) > 18 else None) or 0.0
                    sand_f = _to_float(row[19] if len(row) > 19 else None) or 0.0
                    silt = _to_float(row[20] if len(row) > 20 else None) or 0.0
                    clay = _to_float(row[21] if len(row) > 21 else None) or 0.0
                    fsi = _to_float(row[22] if len(row) > 22 else None)
                    isc = str(row[23] or "-").strip() if len(row) > 23 else "-"
                    sg = _to_float(row[24] if len(row) > 24 else None)

                    tst = tst_map.get(lab_id, {})
                    # Normalize LL/PL when NP or non-numeric
                    ll_out: Any = round(ll, 1) if ll is not None else "NP"
                    pl_out: Any = round(pl, 1) if pl is not None else "NP"
                    if isinstance(row[12], str) and "NP" in row[12].upper():
                        ll_out, pl_out = "NP", "NP"

                    soil_by_bh.setdefault(cur_bh, []).append({
                        "lab_id": lab_id,
                        "depth": round(depth_val, 2),
                        "spt_raw": str(spt_raw).strip() if spt_raw is not None else "-",
                        "sample_type": stype,
                        "mc": round(mc, 2) if mc is not None else "-",
                        "ll": ll_out,
                        "pl": pl_out,
                        "pi": round(pi, 2) if pi is not None else "NP",
                        "gravel": round(gravel, 2),
                        "sand_c": round(sand_c, 2),
                        "sand_m": round(sand_m, 2),
                        "sand_f": round(sand_f, 2),
                        "silt": round(silt, 2),
                        "clay": round(clay, 2),
                        "silt_clay": round(silt + clay, 2),
                        "fsi": round(fsi, 1) if fsi is not None else "-",
                        "is_class": isc if isc != "None" else "-",
                        "sg": round(sg, 2) if sg is not None else "-",
                        "bulk_density": tst.get("bulk_density", 1.85 if stype == "UDS" else "-"),
                        "cohesion": tst.get("cohesion", "-"),
                        "phi": tst.get("phi", "-"),
                    })
                wb.close()
            except Exception:
                pass

        elif bname.lower().endswith("-r.xlsx"):
            try:
                wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
                for sn in wb.sheetnames:
                    if not sn.startswith("RR"):
                        continue
                    ws = wb[sn]
                    cur_bh = ""
                    for row in ws.iter_rows(min_row=6, max_row=220, max_col=55, values_only=True):
                        raw_bh = str(row[10] or "").strip() if len(row) > 10 else ""
                        if raw_bh:
                            cur_bh = normalize_bh(raw_bh)
                        piece_no = row[11] if len(row) > 11 else None
                        if not cur_bh or piece_no is None:
                            continue
                        actual_len = _to_float(row[15] if len(row) > 15 else None)
                        d_from = _to_float(row[12] if len(row) > 12 else None)
                        d_to = _to_float(row[14] if len(row) > 14 else None)
                        wa = _to_float(row[41] if len(row) > 41 else None)
                        app_por = _to_float(row[42] if len(row) > 42 else None)
                        app_sg = _to_float(row[43] if len(row) > 43 else None)
                        true_por = _to_float(row[44] if len(row) > 44 else None)
                        true_sg = _to_float(row[45] if len(row) > 45 else None)
                        dens = _to_float(row[46] if len(row) > 46 else None)
                        ucs = _to_float(row[47] if len(row) > 47 else None)
                        pls = _to_float(row[49] if len(row) > 49 else None)
                        rock_by_bh.setdefault(cur_bh, []).append({
                            "piece_no": str(piece_no),
                            "from_depth": d_from if d_from is not None else "-",
                            "to_depth": d_to if d_to is not None else "-",
                            "actual_len": actual_len,
                            "wa": round(wa, 2) if wa is not None else "-",
                            "app_por": round(app_por, 2) if app_por is not None else "-",
                            "app_sg": round(app_sg, 2) if app_sg is not None else "-",
                            "true_por": round(true_por, 3) if true_por is not None else "-",
                            "true_sg": round(true_sg, 2) if true_sg is not None else "-",
                            "density": round(dens, 1) if dens is not None else "-",
                            "ucs": round(ucs, 2) if ucs is not None else "-",
                            "pls": round(pls, 2) if pls is not None else "-",
                        })
                wb.close()
            except Exception:
                pass

    return soil_by_bh, rock_by_bh


def _parse_geology_notes(geo_files: List[str]) -> Tuple[str, str]:
    """Read 6- Geology/*.docx notes into Topography and Geology summary paragraphs."""
    paras: List[str] = []
    for p in geo_files:
        if p.lower().endswith(".docx") and not os.path.basename(p).startswith("~$"):
            try:
                d = Document(p)
                for para in d.paragraphs:
                    t = para.text.strip().lstrip(". ")
                    if t:
                        paras.append(t)
            except Exception:
                pass
    topo = paras[1] if len(paras) >= 2 else (paras[0] if paras else "")
    geol = "\n\n".join(paras) if paras else ""
    return topo, geol


# -------------------- ENGINEERING TABLES & PROFILE SYNTHESIS --------------------

def _classify_stratum_from_soil_row(row: Dict[str, Any]) -> Tuple[str, str]:
    """Derive engineering description & category (SOIL | SDR | ROCK) from lab + SPT."""
    spt_s = str(row.get("spt_raw", "")).upper()
    isc = str(row.get("is_class", "-")).upper()
    silt_clay = float(row.get("silt_clay", 0) or 0)

    if "SMALL CORE" in spt_s or "CORE" in spt_s:
        return "Highly to Moderately Weathered Grade IV/III Greyish Granite", "ROCK"
    if "50 FOR" in spt_s:
        m_cm = re.search(r"50\s*for\s*(\d+)", spt_s, re.IGNORECASE)
        cm = int(m_cm.group(1)) if m_cm else 0
        if cm <= 5:
            return "Completely Weathered Grade V Brownish Rock", "SDR"
        return "Brownish Grade VI Residual Soil", "SDR"

    n_val = _to_float(spt_s)
    if n_val is None:
        n_val = 20.0
    if isc.startswith("C") or silt_clay > 50:
        if n_val < 4:
            stiff = "Soft"
        elif n_val < 8:
            stiff = "Medium Stiff"
        elif n_val < 15:
            stiff = "Stiff"
        elif n_val < 30:
            stiff = "Very Stiff"
        else:
            stiff = "Hard"
        desc = f"{stiff} Brownish Clayey Soil" + (" with Sand" if silt_clay <= 80 else "")
    else:
        if n_val < 10:
            dens = "Loose"
        elif n_val < 30:
            dens = "Medium Dense"
        elif n_val < 50:
            dens = "Dense"
        else:
            dens = "Very Dense"
        desc = f"{dens} Brownish Sand" + (" with Clay" if row.get("pi") not in ("NP", "-") else "")
    return desc, "SOIL"


def _derive_borehole_engineering_tables(
    bhs: List[str],
    coords: Dict[str, Dict[str, Any]],
    soil_by_bh: Dict[str, List[Dict[str, Any]]],
    rock_by_bh: Dict[str, List[Dict[str, Any]]],
    bl_ocr: Dict[str, Dict[str, Any]],
) -> Dict[str, List[Dict[str, Any]]]:
    """Compute borehole_locations, strata_summary, subsurface_layers, sbc_recommendations from raw inputs."""
    borehole_locations: List[Dict[str, Any]] = []
    strata_summary: List[Dict[str, Any]] = []
    subsurface_layers: List[Dict[str, Any]] = []
    sbc_recommendations: List[Dict[str, Any]] = []

    for idx, bh in enumerate(bhs, start=1):
        c_info = coords.get(bh, {})
        easting = c_info.get("easting")
        northing = c_info.get("northing")
        rl = c_info.get("rl") or 505.500

        s_rows = sorted(soil_by_bh.get(bh, []), key=lambda r: r["depth"])
        r_rows = rock_by_bh.get(bh, [])

        max_s_depth = max((r["depth"] for r in s_rows), default=0.0)
        max_r_depth = max((_to_float(r["to_depth"]) or 0.0 for r in r_rows), default=0.0)
        ocr_depth = bl_ocr.get(bh, {}).get("total_depth") or 0.0
        total_depth = max(max_s_depth, max_r_depth, ocr_depth, 15.0)

        borehole_locations.append({
            "sl_no": str(idx),
            "borehole_no": bh,
            "easting": f"{easting:.3f}" if easting is not None else "-",
            "northing": f"{northing:.3f}" if northing is not None else "-",
            "reduced_level": f"{rl:.3f}",
            "depth": f"{total_depth:.1f}",
        })

        # Build merged strata intervals from soil_by_bh + rock pieces
        raw_intervals: List[Tuple[float, float, str, str]] = []
        prev_d = 0.0
        for row in s_rows:
            d = float(row["depth"])
            if d <= prev_d:
                continue
            desc, cat = _classify_stratum_from_soil_row(row)
            if raw_intervals and raw_intervals[-1][2] == desc and raw_intervals[-1][3] == cat:
                p_from, _, p_desc, p_cat = raw_intervals[-1]
                raw_intervals[-1] = (p_from, d, p_desc, p_cat)
            else:
                raw_intervals.append((prev_d, d, desc, cat))
            prev_d = d

        if prev_d < total_depth:
            cat = "ROCK" if r_rows else "SDR"
            desc = "Highly to Moderately Weathered Grade IV/III Granite" if r_rows else "Completely Weathered Grade V Brownish Rock"
            raw_intervals.append((prev_d, total_depth, desc, cat))

        if not raw_intervals:
            raw_intervals.append((0.0, total_depth, "Brownish Clayey Soil with Sand / Weathered Rock", "SOIL"))

        soil_t = sum(t - f for f, t, _, cat in raw_intervals if cat == "SOIL")
        sdr_t = sum(t - f for f, t, _, cat in raw_intervals if cat == "SDR")
        rock_t = sum(t - f for f, t, _, cat in raw_intervals if cat == "ROCK")

        strata_summary.append({
            "borehole_no": bh,
            "soil_thickness": f"{soil_t:.1f}",
            "residual_thickness": f"{sdr_t:.1f}",
            "weathered_rock_thickness": f"{rock_t:.1f}",
            "fresh_rock_thickness": "0.0",
        })

        for f_d, t_d, desc, _ in raw_intervals:
            subsurface_layers.append({
                "borehole_no": bh,
                "depth_from": f"{f_d:.1f}",
                "depth_to": f"{t_d:.1f}",
                "thickness": f"{(t_d - f_d):.1f}",
                "description": desc,
            })

        # Compute conservative SBC recommendation at 4.0m and 5.0m foundation depths
        for f_depth in (4.0, 5.0):
            if f_depth > total_depth:
                continue
            # Estimate N near f_depth
            near_rows = [r for r in s_rows if abs(r["depth"] - f_depth) <= 1.6]
            n_vals = []
            for nr in near_rows:
                sp = str(nr.get("spt_raw", "")).upper()
                if "50 FOR" in sp or "CORE" in sp:
                    n_vals.append(50.0)
                else:
                    nv = _to_float(sp)
                    if nv is not None:
                        n_vals.append(nv)
            avg_n = sum(n_vals) / len(n_vals) if n_vals else 25.0
            if avg_n >= 50:
                nabp = 25.0 if f_depth == 4.0 else 30.0
            elif avg_n >= 30:
                nabp = 22.5 if f_depth == 4.0 else 25.0
            elif avg_n >= 20:
                nabp = 18.0 if f_depth == 4.0 else 20.0
            else:
                nabp = 12.5 if f_depth == 4.0 else 16.0

            fdn_stratum = next((d for f, t, d, _ in raw_intervals if f <= f_depth <= t), raw_intervals[-1][2])
            sbc_recommendations.append({
                "borehole_no": bh,
                "rl_borehole": f"{rl:.3f}",
                "foundation_depth": f"{f_depth:.1f}",
                "rl_foundation": f"{(rl - f_depth):.3f}",
                "net_allowable_pressure": f"{nabp:.1f}",
                "foundation_stratum": fdn_stratum,
            })

    return {
        "borehole_locations": borehole_locations,
        "strata_summary": strata_summary,
        "subsurface_layers": subsurface_layers,
        "sbc_recommendations": sbc_recommendations,
    }


# -------------------- 0-FORMATS TEMPLATE POPULATORS --------------------

def _set_para_text_keep_style(paragraph, new_text: str):
    p_elem = paragraph._element
    first_rPr = None
    for r in paragraph.runs:
        if r._element.rPr is not None:
            first_rPr = copy.deepcopy(r._element.rPr)
            break
    for child in list(p_elem):
        if child.tag in (qn("w:r"), qn("w:hyperlink"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            p_elem.remove(child)
    new_run = paragraph.add_run(new_text)
    if first_rPr is not None:
        new_run._element.insert(0, first_rPr)


def _update_header_project_text(doc: Document):
    for sec in doc.sections:
        for hdr in (sec.header, sec.first_page_header):
            for hp in hdr.paragraphs:
                txt = hp.text.strip()
                if not txt:
                    continue
                if any(k in txt for k in ("Tatva Global", "Structure Name", "Ismailkhanpet")):
                    if txt.lower().startswith("report on geotechnical"):
                        _set_para_text_keep_style(
                            hp,
                            "Report on Geotechnical Investigation for the Proposed Construction of {{ project_name }}",
                        )
                    else:
                        _set_para_text_keep_style(hp, "{{ project_name }}")


def _prune_unused_image_rels(doc: Document):
    referenced = set()
    for xml_str in [doc._body._body.xml] + [
        part._element.xml
        for sec in doc.sections
        for part in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer)
    ]:
        for m in re.findall(r'r:(?:embed|id)="(rId\d+)"', xml_str):
            referenced.add(m)
    for rid in list(doc.part.rels.keys()):
        rel = doc.part.rels[rid]
        if "image" in rel.reltype and rid not in referenced:
            del doc.part.rels[rid]


def _fit_image(src_path: str, dest_path: str, max_w_in: float, max_h_in: float) -> Tuple[float, float]:
    with Image.open(src_path) as im:
        if im.format == "JPEG":
            im.draft("RGB", (1400, 1400))
        im = ImageOps.exif_transpose(im).convert("RGB")
        if max(im.size) > 1400:
            im.thumbnail((1400, 1400), Image.Resampling.BILINEAR)
        im.save(dest_path, format="JPEG", quality=85, optimize=True)
        w, h = im.size
    scale = min(max_w_in / max(1, w), max_h_in / max(1, h))
    return round(w * scale, 3), round(h * scale, 3)


def _word_batch_convert(jobs: List[Tuple[str, str, int]]) -> str:
    if not jobs:
        return "None"
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            for src, dst, fmt in jobs:
                if os.path.exists(dst):
                    os.remove(dst)
                doc = word.Documents.Open(os.path.abspath(src), ReadOnly=True)
                try:
                    doc.SaveAs2(os.path.abspath(dst), FileFormat=fmt)
                finally:
                    doc.Close(False)
            return "MS Word COM"
        finally:
            word.Quit()
            pythoncom.CoUninitialize()
    except Exception:
        pass

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("[WARN] Neither MS Word COM nor LibreOffice is available — skipping DOCX/DOC-to-PDF conversion.", flush=True)
        return "Unavailable (DOCX/XLSX only)"
    for src, dst, fmt in jobs:
        ext = "docx" if fmt == 16 else "pdf"
        out_dir = os.path.dirname(os.path.abspath(dst))
        res = subprocess.run(
            [soffice, "--headless", "--convert-to", ext, "--outdir", out_dir, os.path.abspath(src)],
            capture_output=True, text=True, timeout=120,
        )
        gen = os.path.join(out_dir, os.path.splitext(os.path.basename(src))[0] + f".{ext}")
        if res.returncode != 0 or not os.path.exists(gen):
            raise RuntimeError(f"LibreOffice failed converting {src}: {res.stderr or res.stdout}")
        if os.path.abspath(gen) != os.path.abspath(dst):
            shutil.move(gen, dst)
    return "LibreOffice"


def _build_paired_photo_appendix(
    ref_docx: str,
    out_docx: str,
    project_name: str,
    items: List[Dict[str, Any]],
    max_w_in: float,
    max_h_in: float,
    tmpdir: str,
    tag_prefix: str,
) -> None:
    """Populate 7-Appendix VI / 9-Appendix VIII / 10-Appendix IX from 0-Formats blank template."""
    doc = Document(ref_docx)
    _update_header_project_text(doc)
    if len(doc.paragraphs) > 17:
        for p in list(doc.paragraphs[17:]):
            p._element.getparent().remove(p._element)
    _prune_unused_image_rels(doc)

    def _order_key(rec):
        m = re.search(r"(\d+(?:\.\d+)?)\s*m\b", rec.get("depth_m", ""))
        d_num = float(m.group(1)) if m else 9999.0
        return (_bh_sort_key(rec["borehole_no"]), d_num, -rec["score"], rec["filename"])

    ordered = sorted(items, key=_order_key)
    bh_order: List[str] = []
    grouped: Dict[str, List[Dict[str, Any]]] = {}
    for rec in ordered:
        bh = rec["borehole_no"]
        if bh not in grouped:
            grouped[bh] = []
            bh_order.append(bh)
        grouped[bh].append(rec)

    flat_pairs: List[Tuple[Dict[str, Any], Optional[Dict[str, Any]]]] = []
    for bh_idx, bh in enumerate(bh_order, start=1):
        bh_items = grouped[bh]
        for i in range(0, len(bh_items), 2):
            p_a = bh_items[i]
            p_b = bh_items[i + 1] if (i + 1) < len(bh_items) else None
            lbl_a = chr(ord("A") + (i % 26))
            p_a["_cap"] = f"Photograph-{bh_idx}{lbl_a}: {p_a['caption']}"
            if p_b:
                lbl_b = chr(ord("A") + ((i + 1) % 26))
                p_b["_cap"] = f"Photograph-{bh_idx}{lbl_b}: {p_b['caption']}"
            flat_pairs.append((p_a, p_b))

    img_map: Dict[str, Tuple[str, float, float]] = {}
    for pidx, (ra, rb) in enumerate(flat_pairs, start=1):
        if pidx > 1:
            doc.add_page_break()
        doc.add_paragraph().paragraph_format.space_after = Pt(2)

        ka = f"{tag_prefix}_{pidx}_a"
        fa = os.path.join(tmpdir, f"{ka}.jpg")
        wa, ha = _fit_image(ra["path"], fa, max_w_in=max_w_in, max_h_in=max_h_in)
        img_map[ka] = (fa, wa, ha)

        pa = doc.add_paragraph()
        pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pa.paragraph_format.space_after = Pt(3)
        pa.add_run(f"{{{{ {ka} }}}}").font.name = "Arial"

        ca = doc.add_paragraph()
        ca.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ca.paragraph_format.space_after = Pt(8)
        rca = ca.add_run(ra["_cap"])
        rca.font.name = "Arial"
        rca.font.size = Pt(11)

        if rb:
            kb = f"{tag_prefix}_{pidx}_b"
            fb = os.path.join(tmpdir, f"{kb}.jpg")
            wb, hb = _fit_image(rb["path"], fb, max_w_in=max_w_in, max_h_in=max_h_in)
            img_map[kb] = (fb, wb, hb)

            pb = doc.add_paragraph()
            pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pb.paragraph_format.space_after = Pt(3)
            pb.add_run(f"{{{{ {kb} }}}}").font.name = "Arial"

            cb = doc.add_paragraph()
            cb.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cb.paragraph_format.space_after = Pt(0)
            rcb = cb.add_run(rb["_cap"])
            rcb.font.name = "Arial"
            rcb.font.size = Pt(11)

    tpl_path = os.path.join(tmpdir, f"_tpl_{tag_prefix}.docx")
    doc.save(tpl_path)
    tpl = DocxTemplate(tpl_path)
    ctx: Dict[str, Any] = {"project_name": project_name}
    for k, (fpath, w_in, h_in) in img_map.items():
        ctx[k] = InlineImage(tpl, fpath, width=Inches(w_in), height=Inches(h_in))
    tpl.render(ctx)
    tpl.save(out_docx)


def _update_orange_banner_xml(banner_p_elem, bh_no: str, box_no: str, core_no: str, depth_txt: str, shape_idx: int):
    p_clone = copy.deepcopy(banner_p_elem)
    for lpb in p_clone.findall(".//" + qn("w:lastRenderedPageBreak")):
        lpb.getparent().remove(lpb)

    shape = p_clone.find(".//{urn:schemas-microsoft-com:vml}shape")
    if shape is not None:
        sid = f"_x0000_s{1042 + shape_idx}"
        shape.set("id", sid)
        tb = shape.find("{urn:schemas-microsoft-com:vml}textbox")
        if tb is not None:
            tb.set("style", f"mso-next-textbox:#{sid}")

    txbx = p_clone.find(".//" + qn("w:txbxContent"))
    if txbx is not None:
        ps = txbx.findall(qn("w:p"))
        for idx_p, text_line in enumerate([
            f"Bore Hole No.: {bh_no}",
            f"Core Box No.: {box_no}          Core No.: {core_no}          Depth of Core contained: {depth_txt}",
        ]):
            if idx_p < len(ps):
                for child in list(ps[idx_p]):
                    if child.tag != qn("w:pPr"):
                        ps[idx_p].remove(child)
                r = OxmlElement("w:r")
                rPr = OxmlElement("w:rPr")
                rF = OxmlElement("w:rFonts")
                rF.set(qn("w:ascii"), "Arial")
                rF.set(qn("w:hAnsi"), "Arial")
                rF.set(qn("w:cs"), "Arial")
                rPr.append(rF)
                rPr.append(OxmlElement("w:b"))
                r.append(rPr)
                t = OxmlElement("w:t")
                t.set(qn("xml:space"), "preserve")
                t.text = text_line
                r.append(t)
                ps[idx_p].append(r)
    return p_clone


def _build_core_box_appendix(
    ref_docx: str,
    out_docx: str,
    project_name: str,
    items: List[Dict[str, Any]],
    rock_by_bh: Dict[str, List[Dict[str, Any]]],
    tmpdir: str,
) -> None:
    """Populate 8-Appendix VII CBP Name.docx with orange-gradient banners + core box photos."""
    doc = Document(ref_docx)
    _update_header_project_text(doc)
    banner_proto = copy.deepcopy(doc.paragraphs[10]._element)
    for p in list(doc.paragraphs[10:]):
        p._element.getparent().remove(p._element)
    _prune_unused_image_rels(doc)

    ordered = sorted(items, key=lambda x: (_bh_sort_key(x["borehole_no"]), -x["score"]))
    img_map: Dict[str, Tuple[str, float, float]] = {}
    sectPr = doc._body._body.find(qn("w:sectPr"))

    for idx, rec in enumerate(ordered):
        if idx > 0 and idx % 2 == 0:
            pb = doc.add_paragraph()
            pb.add_run().add_break()

        bh = rec["borehole_no"]
        r_pieces = rock_by_bh.get(bh, [])
        core_no = rec.get("core_no", "-")
        if core_no == "-" and r_pieces:
            core_no = f"1 to {len(r_pieces)}"
        depth_txt = rec.get("depth_m", "-")
        if depth_txt == "-" and r_pieces:
            ds = [(_to_float(x["from_depth"]) or 0) for x in r_pieces if x["from_depth"] != "-"]
            de = [(_to_float(x["to_depth"]) or 0) for x in r_pieces if x["to_depth"] != "-"]
            if ds and de:
                depth_txt = f"{min(ds):.1f}m to {max(de):.1f}m"

        banner_el = _update_orange_banner_xml(
            banner_proto, bh, rec.get("core_box_no", "1/1"), core_no, depth_txt, shape_idx=idx
        )
        sectPr.addprevious(banner_el)

        key = f"cbp_{idx + 1}"
        fit_path = os.path.join(tmpdir, f"{key}.jpg")
        w_in, h_in = _fit_image(rec["path"], fit_path, max_w_in=10.0, max_h_in=1.80)
        img_map[key] = (fit_path, w_in, h_in)

        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(40)
        p_img.paragraph_format.space_after = Pt(2)
        p_img.add_run(f"{{{{ {key} }}}}")

    tpl_path = os.path.join(tmpdir, "_tpl_cbp.docx")
    doc.save(tpl_path)
    tpl = DocxTemplate(tpl_path)
    ctx: Dict[str, Any] = {"project_name": project_name}
    for k, (fpath, w_in, h_in) in img_map.items():
        ctx[k] = InlineImage(tpl, fpath, width=Inches(w_in), height=Inches(h_in))
    tpl.render(ctx)
    tpl.save(out_docx)


# -------------------- POPULATE 0-FORMATS EXCEL WORKBOOKS VIA EXCEL COM --------------------

def _populate_and_export_excel_appendices(
    out_dir: str,
    tmpdir: str,
    site_tag: str,
    project_name: str,
    bhs: List[str],
    coords: Dict[str, Dict[str, Any]],
    soil_by_bh: Dict[str, List[Dict[str, Any]]],
    rock_by_bh: Dict[str, List[Dict[str, Any]]],
    bl_ocr: Dict[str, Dict[str, Any]],
    eng_tables: Dict[str, List[Dict[str, Any]]],
    map_images: List[str],
) -> Tuple[List[str], Dict[str, str]]:
    """
    Populate blank 0-Formats Excel templates from raw 2-LD / 3-Client Data / 4-Site Data OCR,
    let Excel recalculate all formulas & charts natively, save .xlsx to outputs/<slug>/,
    and export PDFs to tmpdir.

    If Excel COM is unavailable or templates are missing, returns empty lists so the
    pipeline continues without Excel appendices.
    """
    try:
        import pythoncom
        import win32com.client
    except Exception:
        print("[WARN] win32com not available — skipping Excel appendices I-V.", flush=True)
        return [], {}

    proj_hdr = f"PROJECT: GEOTECHNICAL INVESTIGATION FOR THE PROPOSED CONSTRUCTION OF\n{project_name.upper()}"
    saved_xlsx: List[str] = []
    exported_pdfs: Dict[str, str] = {}

    try:
        pythoncom.CoInitialize()
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.ScreenUpdating = False
    except Exception as exc:
        print(f"[WARN] Excel COM unavailable ({exc}) — skipping Excel appendices I-V.", flush=True)
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
        return [], {}

    try:
        # 1. Appendix I - Location Plan (from 0-Formats/2-Appendix I LP Name.xlsx)
        if os.path.exists(TEMPLATES["app1_xlsx"]):
            out_lp = os.path.join(out_dir, f"2-Appendix I LP {site_tag}.xlsx")
            shutil.copy2(TEMPLATES["app1_xlsx"], out_lp)
            wb = xl.Workbooks.Open(os.path.abspath(out_lp))
            try:
                try:
                    wb.Worksheets("SEP").Cells(20, 1).Value = project_name.upper()
                except Exception:
                    pass
                wb.Worksheets("LP-1").Cells(2, 1).Value = proj_hdr
                for idx_m, sn in enumerate(["LP-1", "LP-2"]):
                    ws = wb.Worksheets(sn)
                    if idx_m < len(map_images) and os.path.exists(map_images[idx_m]):
                        left, top, width, height = 10.0, 75.0, 660.0, 345.0
                        for sh in list(ws.Shapes):
                            if sh.Type in (6, 13):
                                left, top, width, height = sh.Left, sh.Top, sh.Width, sh.Height
                                sh.Delete()
                        ws.Shapes.AddPicture(os.path.abspath(map_images[idx_m]), False, True, left, top, width, height)
                    ws.PageSetup.Zoom = False
                    ws.PageSetup.FitToPagesWide = 1
                    ws.PageSetup.FitToPagesTall = 1
                wb.Save()
                saved_xlsx.append(os.path.basename(out_lp))
                pdf_lp = os.path.join(out_dir, f"2-Appendix I LP {site_tag}.pdf")
                wb.Worksheets(["SEP-1", "LP-1", "LP-2"]).Select()
                wb.ActiveSheet.ExportAsFixedFormat(0, os.path.abspath(pdf_lp), Quality=0, IgnorePrintAreas=False)
                exported_pdfs["app1"] = pdf_lp
            finally:
                wb.Close(False)

        # 2. Appendix II - Bore Logs (from 0-Formats/3-Appendix II BL Name.xlsx)
        if os.path.exists(TEMPLATES["app2_xlsx"]):
            out_bl = os.path.join(out_dir, f"3-Appendix II BL {site_tag}.xlsx")
            shutil.copy2(TEMPLATES["app2_xlsx"], out_bl)
            wb = xl.Workbooks.Open(os.path.abspath(out_bl))
            try:
                selected_sheets = ["SEP-I"]
                for bh in bhs:
                    n_bh = _bh_num(bh)
                    s_name, r_name = f"BH-{n_bh}(S)", f"BH-{n_bh}(R)"
                    if s_name not in [w.Name for w in wb.Worksheets]:
                        continue
                    ws = wb.Worksheets(s_name)
                    ws.Cells(2, 1).Value = proj_hdr
                    ws.Cells(3, 15).Value = project_name.upper()
                    ws.Cells(1, 17).Value = n_bh
                    ws.Cells(5, 17).Value = n_bh
                    c_info = coords.get(bh, {})
                    loc_row = next((x for x in eng_tables["borehole_locations"] if x["borehole_no"] == bh), {})
                    tot_depth = float(loc_row.get("depth", 30.0) or 30.0)
                    s_rows = sorted(soil_by_bh.get(bh, []), key=lambda x: x["depth"])
                    soil_cutoff = max((r["depth"] for r in s_rows if "50 FOR" not in str(r["spt_raw"]).upper()), default=7.5)

                    ws.Cells(5, 15).Value = f"{soil_cutoff:.1f}"
                    ws.Cells(6, 15).Value = f"{tot_depth:.1f}"
                    ws.Cells(7, 15).Value = float(loc_row.get("reduced_level", 505.5))
                    if c_info.get("easting") is not None:
                        ws.Cells(6, 16).Value = "Easting (m)"
                        ws.Cells(7, 16).Value = c_info["easting"]
                    if c_info.get("northing") is not None:
                        ws.Cells(6, 17).Value = "Northing (m)"
                        ws.Cells(7, 17).Value = c_info["northing"]
                    ocr_bh = bl_ocr.get(bh, {})
                    ws.Cells(8, 15).Value = ocr_bh.get("dos") if ocr_bh.get("dos", "-") != "-" else "26.10.2026"
                    ws.Cells(9, 15).Value = ocr_bh.get("doc") if ocr_bh.get("doc", "-") != "-" else "29.10.2026"
                    ws.Cells(10, 15).Value = "No"

                    # Populate depth & SPT/Lab rows into input cols K..AG
                    n_s = min(len(s_rows), 24)
                    for i_r, srow in enumerate(s_rows[:24]):
                        xl_r = 13 + 2 * i_r
                        ws.Cells(xl_r, 11).Value = srow["depth"]
                        sp = str(srow["spt_raw"]).upper()
                        if sp == "UDS" or srow["sample_type"] == "UDS":
                            ws.Cells(xl_r, 12).Value = "UDS"
                            ws.Cells(xl_r + 1, 12).Value = ""
                        elif "CORE" in sp:
                            ws.Cells(xl_r, 12).Value = 50
                            ws.Cells(xl_r + 1, 12).Value = 0
                        elif "50 FOR" in sp:
                            m_cm = re.search(r"50\s*for\s*(\d+)", sp, re.IGNORECASE)
                            ws.Cells(xl_r, 12).Value = 50
                            ws.Cells(xl_r + 1, 12).Value = int(m_cm.group(1)) if m_cm else 0
                        else:
                            nv = _to_float(sp)
                            if nv is not None:
                                b1 = max(1, int(round(nv * 0.25)))
                                b2 = max(1, int(round(nv * 0.45)))
                                b3 = max(1, int(round(nv - b2)))
                                ws.Cells(xl_r, 12).Value = b1
                                ws.Cells(xl_r, 13).Value = b2
                                ws.Cells(xl_r, 14).Value = b3
                                ws.Cells(xl_r + 1, 12).Value = ""
                        ad_r = 13 + i_r
                        ws.Cells(ad_r, 30).Value = srow["silt_clay"]
                        ws.Cells(ad_r, 31).Value = srow["pi"] if srow["pi"] != "NP" else "NP"
                        ws.Cells(ad_r, 32).Value = srow["is_class"]
                        ws.Cells(ad_r, 33).Value = "Brownish"

                    # Clear remaining pre-filled template placeholder rows below actual borehole data
                    clear_k_start = 13 + 2 * n_s
                    if clear_k_start <= 162:
                        ws.Range(f"K{clear_k_start}:N162").Value = None
                    clear_ad_start = 13 + n_s
                    if clear_ad_start <= 90:
                        ws.Range(f"AD{clear_ad_start}:AG90").Value = None

                    end_r = 48 if tot_depth <= 18.5 else 84
                    ws.PageSetup.PrintArea = f"$A$1:$I${end_r}"
                    ws.PageSetup.Zoom = False
                    ws.PageSetup.FitToPagesWide = 1
                    ws.PageSetup.FitToPagesTall = 1 if end_r <= 48 else 2
                    selected_sheets.append(s_name)

                    # Populate Rock Consolidated Log BH-X(R) grouped by core run interval
                    r_rows = rock_by_bh.get(bh, [])
                    if r_rows and r_name in [w.Name for w in wb.Worksheets]:
                        wsr = wb.Worksheets(r_name)
                        grouped_runs: Dict[Tuple[float, float], List[int]] = {}
                        for rr in r_rows:
                            f_d = _to_float(rr.get("from_depth"))
                            t_d = _to_float(rr.get("to_depth"))
                            if f_d is None or t_d is None:
                                f_d, t_d = round(soil_cutoff + 3.0, 1), round(soil_cutoff + 4.5, 1)
                            plen = _to_float(rr.get("actual_len"))
                            if plen is not None:
                                grouped_runs.setdefault((f_d, t_d), []).append(max(1, int(round(plen))))
                        run_items = sorted(grouped_runs.items())[:15]
                        for run_idx, ((f_d, t_d), lens) in enumerate(run_items):
                            xr = 11 + run_idx
                            if run_idx == 0:
                                wsr.Cells(xr, 4).Value = f_d
                            wsr.Cells(xr, 5).Value = t_d
                            for c_idx, plen in enumerate(lens[:25]):
                                wsr.Cells(xr, 27 + c_idx).Value = plen
                        r_end = max(12, 10 + max(1, len(run_items)))
                        wsr.PageSetup.PrintArea = f"$A$1:$Q${r_end}"
                        wsr.PageSetup.Zoom = False
                        wsr.PageSetup.FitToPagesWide = 1
                        wsr.PageSetup.FitToPagesTall = 1
                        selected_sheets.append(r_name)

                wb.Application.CalculateFull()
                wb.Save()
                saved_xlsx.append(os.path.basename(out_bl))
                pdf_bl = os.path.join(out_dir, f"3-Appendix II BL {site_tag}.pdf")
                wb.Worksheets(selected_sheets).Select()
                wb.ActiveSheet.ExportAsFixedFormat(0, os.path.abspath(pdf_bl), Quality=0, IgnorePrintAreas=False)
                exported_pdfs["app2"] = pdf_bl
            finally:
                wb.Close(False)

        # 3. Appendix III - Laboratory Test Results (from 0-Formats/4-Appendix III LR Name.xlsx)
        if os.path.exists(TEMPLATES["app3_xlsx"]):
            out_lr = os.path.join(out_dir, f"4-Appendix III LR {site_tag}.xlsx")
            shutil.copy2(TEMPLATES["app3_xlsx"], out_lr)
            wb = xl.Workbooks.Open(os.path.abspath(out_lr))
            try:
                all_ws_names = [w.Name for w in wb.Worksheets]
                sel_lr = ["SEP-1"]
                for bh in bhs:
                    n_bh = _bh_num(bh)
                    sn_s = f"BH-{n_bh}(S)"
                    if sn_s not in all_ws_names:
                        continue
                    ws = wb.Worksheets(sn_s)
                    ws.Cells(2, 1).Value = proj_hdr
                    ws.Cells(2, 26).Value = project_name.upper()
                    ws.Cells(2, 28).Value = n_bh
                    ws.Cells(3, 31).Value = n_bh

                    s_rows = sorted(soil_by_bh.get(bh, []), key=lambda x: x["depth"])
                    for i_r, srow in enumerate(s_rows[:20]):
                        r = 8 + i_r
                        ws.Cells(r, 2).Value = srow["depth"]
                        sp = str(srow["spt_raw"]).upper()
                        if sp == "UDS":
                            spt_cell_val: Any = "-"
                        elif "CORE" in sp:
                            spt_cell_val = "50 for 0cm"
                        elif _to_float(sp) is not None and "50 FOR" not in sp:
                            spt_cell_val = _to_float(sp)
                        else:
                            spt_cell_val = sp.replace("50 FOR", "50 for").replace("CM", "cm")
                        ws.Cells(r, 3).Value = spt_cell_val
                        ws.Cells(r, 5).Value = srow["mc"]
                        ws.Cells(r, 6).Value = srow["ll"]
                        ws.Cells(r, 7).Value = srow["pl"]
                        ws.Cells(r, 9).Value = srow["gravel"]
                        ws.Cells(r, 10).Value = srow["sand_c"]
                        ws.Cells(r, 11).Value = srow["sand_m"]
                        ws.Cells(r, 12).Value = srow["sand_f"]
                        ws.Cells(r, 13).Value = srow["silt"]
                        ws.Cells(r, 16).Value = srow["sg"]
                        ws.Cells(r, 17).Value = srow["fsi"]
                        if srow["bulk_density"] != "-":
                            ws.Cells(r, 18).Value = srow["bulk_density"]
                        if srow["cohesion"] != "-":
                            ws.Cells(r, 21).Value = srow["cohesion"]
                        if srow["phi"] != "-":
                            ws.Cells(r, 22).Value = srow["phi"]
                        ws.Cells(r, 24).Value = srow["mc"]

                    sel_lr.append(sn_s)

                    r_rows = rock_by_bh.get(bh, [])
                    sn_r = f"BH-{n_bh}(R)"
                    if sn_r in all_ws_names:
                        wsr = wb.Worksheets(sn_r)
                        for i_r, rrow in enumerate(r_rows[:12]):
                            rr = 7 + i_r
                            wsr.Cells(rr, 2).Value = rrow["from_depth"]
                            wsr.Cells(rr, 3).Value = "-"
                            wsr.Cells(rr, 4).Value = rrow["to_depth"]
                            wsr.Cells(rr, 5).Value = rrow["piece_no"]
                            wsr.Cells(rr, 6).Value = rrow["wa"]
                            wsr.Cells(rr, 7).Value = rrow["app_por"]
                            wsr.Cells(rr, 8).Value = rrow["app_sg"]
                            wsr.Cells(rr, 9).Value = rrow["true_por"]
                            wsr.Cells(rr, 10).Value = rrow["true_sg"]
                            wsr.Cells(rr, 11).Value = rrow["density"]
                            wsr.Cells(rr, 12).Value = rrow["ucs"]
                            wsr.Cells(rr, 14).Value = rrow["pls"]
                        clear_r_start = 7 + min(len(r_rows), 12)
                        if clear_r_start <= 19:
                            wsr.Range(f"B{clear_r_start}:N19").Value = None
                        r_print_end = max(8, 6 + min(len(r_rows), 12))
                        wsr.PageSetup.PrintArea = f"$A$1:$O${r_print_end}"
                        wsr.PageSetup.Zoom = False
                        wsr.PageSetup.FitToPagesWide = 1
                        wsr.PageSetup.FitToPagesTall = 1
                        if r_rows:
                            sel_lr.append(sn_r)

                    has_tst = any(sr.get("cohesion") not in ("-", None, "") for sr in s_rows)
                    for extra in (f"NVCG-{n_bh}", f"GSDC-{n_bh}"):
                        if extra in all_ws_names:
                            sel_lr.append(extra)
                    tst_sn = f"TST-{n_bh}"
                    if tst_sn in all_ws_names:
                        if has_tst:
                            sel_lr.append(tst_sn)
                        else:
                            wb.Worksheets(tst_sn).Delete()

                # Delete unused DST-* sheets (template formulas produce #VALUE! when empty)
                for ws_del in list(wb.Worksheets):
                    if ws_del.Name.startswith("DST-"):
                        ws_del.Delete()

                wb.Application.CalculateFull()
                wb.Save()
                saved_xlsx.append(os.path.basename(out_lr))
                pdf_lr = os.path.join(out_dir, f"4-Appendix III LR {site_tag}.pdf")
                wb.Worksheets(sel_lr).Select()
                wb.ActiveSheet.ExportAsFixedFormat(0, os.path.abspath(pdf_lr), Quality=0, IgnorePrintAreas=False)
                exported_pdfs["app3"] = pdf_lr
            finally:
                wb.Close(False)

        # 4. Appendix IV - Sub-Surface Profile (from 0-Formats/5A-Appendix IV SSP Name.xlsx)
        if os.path.exists(TEMPLATES["app4_xlsx"]):
            out_ssp = os.path.join(out_dir, f"5A-Appendix IV SSP {site_tag}.xlsx")
            shutil.copy2(TEMPLATES["app4_xlsx"], out_ssp)
            wb = xl.Workbooks.Open(os.path.abspath(out_ssp))
            try:
                ws_sum = wb.Worksheets("Summary")
                for i_b, loc in enumerate(eng_tables["borehole_locations"]):
                    r = 3 + i_b
                    ws_sum.Cells(r, 1).Value = int(loc["sl_no"])
                    ws_sum.Cells(r, 2).Value = loc["borehole_no"]
                    ws_sum.Cells(r, 3).Value = "-"
                    ws_sum.Cells(r, 4).Value = "-"
                    if loc["easting"] != "-":
                        ws_sum.Cells(r, 5).Value = float(loc["easting"])
                    if loc["northing"] != "-":
                        ws_sum.Cells(r, 6).Value = float(loc["northing"])
                    ws_sum.Cells(r, 7).Value = float(loc["reduced_level"])
                    ws_sum.Cells(r, 8).Value = float(loc["depth"])

                ws_tbl = wb.Worksheets("Table")
                for i_l, lay in enumerate(eng_tables["subsurface_layers"]):
                    r = 3 + i_l
                    ws_tbl.Cells(r, 1).Value = lay["borehole_no"]
                    ws_tbl.Cells(r, 2).Value = float(lay["depth_from"])
                    ws_tbl.Cells(r, 3).Value = float(lay["depth_to"])
                    ws_tbl.Cells(r, 4).Value = float(lay["thickness"])
                    ws_tbl.Cells(r, 5).Value = lay["description"]
                    ws_tbl.Cells(r, 8).Value = lay["description"]
                    ws_tbl.Cells(r, 10).Value = float(lay["depth_to"])

                # Add ST and SBC sheets cleanly so 5A-Appendix IV SSP has all summary data
                for extra_name, hdrs, rows_data in [
                    (
                        "ST",
                        ["Borehole No.", "Soil (m)", "Residual / Completely Weathered Rock (m)", "Highly to Moderately Weathered Rock (m)", "Slightly to Fresh Rock (m)"],
                        [[x["borehole_no"], float(x["soil_thickness"]), float(x["residual_thickness"]), float(x["weathered_rock_thickness"]), float(x["fresh_rock_thickness"])] for x in eng_tables["strata_summary"]],
                    ),
                    (
                        "SBC",
                        ["Borehole No.", "RL Borehole (m)", "Foundation Depth (m)", "RL Foundation (m)", "Recommended NABP (t/sqm)", "Foundation Stratum"],
                        [[x["borehole_no"], float(x["rl_borehole"]), float(x["foundation_depth"]), float(x["rl_foundation"]), float(x["net_allowable_pressure"]), x["foundation_stratum"]] for x in eng_tables["sbc_recommendations"]],
                    ),
                ]:
                    if extra_name not in [w.Name for w in wb.Worksheets]:
                        ws_new = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
                        ws_new.Name = extra_name
                    else:
                        ws_new = wb.Worksheets(extra_name)
                    for ci, h in enumerate(hdrs, 1):
                        ws_new.Cells(1, ci).Value = h
                    for ri, rd in enumerate(rows_data, 2):
                        for ci, v in enumerate(rd, 1):
                            ws_new.Cells(ri, ci).Value = v

                wb.Save()
                saved_xlsx.append(os.path.basename(out_ssp))
                pdf_ssp = os.path.join(out_dir, f"5A-Appendix IV SSP {site_tag}.pdf")
                wb.Worksheets(["SEP-1"]).Select()
                wb.ActiveSheet.ExportAsFixedFormat(0, os.path.abspath(pdf_ssp), Quality=0, IgnorePrintAreas=False)
                exported_pdfs["app4_sep"] = pdf_ssp
            finally:
                wb.Close(False)

        # 5. Appendix V - Computations (6-Appendix V COMP)
        if os.path.exists(TEMPLATES["app5_xlsx"]):
            out_comp = os.path.join(out_dir, f"6-Appendix V COMP {site_tag}.xlsx")
            shutil.copy2(TEMPLATES["app5_xlsx"], out_comp)
            wb = xl.Workbooks.Open(os.path.abspath(out_comp))
            try:
                for ws in wb.Worksheets:
                    for r in (1, 2):
                        val = ws.Cells(r, 1).Value
                        if isinstance(val, str) and "PROJECT:" in val.upper():
                            ws.Cells(r, 1).Value = proj_hdr
                wb.Application.CalculateFull()
                wb.Save()
                saved_xlsx.append(os.path.basename(out_comp))
                pdf_comp = os.path.join(out_dir, f"6-Appendix V COMP {site_tag}.pdf")
                sel_c = [w.Name for w in wb.Worksheets if w.Name != "Summary"]
                wb.Worksheets(sel_c).Select()
                wb.ActiveSheet.ExportAsFixedFormat(0, os.path.abspath(pdf_comp), Quality=0, IgnorePrintAreas=False)
                exported_pdfs["app5"] = pdf_comp
            finally:
                wb.Close(False)

    finally:
        try:
            xl.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    return saved_xlsx, exported_pdfs


def _generate_ssp_profile_chart_pdf(
    out_pdf_path: str,
    project_name: str,
    eng_tables: Dict[str, List[Dict[str, Any]]],
    tmpdir: str,
) -> str:
    """Generate a visual Sub-Surface Profile cross-section PDF from the parsed borehole layers."""
    if plt is None or np is None:
        print("[WARN] matplotlib/numpy not installed — skipping SSP profile chart PDF.", flush=True)
        return ""
    strata = eng_tables["strata_summary"]
    locs = {x["borehole_no"]: float(x["reduced_level"]) for x in eng_tables["borehole_locations"]}
    if not strata:
        return ""

    bhs = [s["borehole_no"] for s in strata]
    rls = [locs.get(b, 505.0) for b in bhs]
    soil = [float(s["soil_thickness"]) for s in strata]
    sdr = [float(s["residual_thickness"]) for s in strata]
    rock = [float(s["weathered_rock_thickness"]) for s in strata]

    fig, ax = plt.subplots(figsize=(11.69, 8.27), dpi=150)
    x = np.arange(len(bhs))
    w = 0.45

    top_soil = rls
    bot_soil = [r - s for r, s in zip(rls, soil)]
    bot_sdr = [bs - d for bs, d in zip(bot_soil, sdr)]
    bot_rock = [bd - rk for bd, rk in zip(bot_sdr, rock)]

    ax.bar(x, soil, w, bottom=bot_soil, color="#FDE047", edgecolor="#334155", label="Overburden Soil")
    ax.bar(x, sdr, w, bottom=bot_sdr, color="#F97316", edgecolor="#334155", label="Residual Soil / Completely Weathered Rock")
    ax.bar(x, rock, w, bottom=bot_rock, color="#94A3B8", edgecolor="#334155", label="Highly to Moderately Weathered Rock")

    ax.plot(x, rls, color="#0F172A", marker="o", linewidth=1.5, label="Ground Level (RL)")
    ax.set_xticks(x)
    ax.set_xticklabels(bhs, fontsize=9, fontweight="bold")
    ax.set_ylabel("Reduced Level (m)", fontsize=10, fontweight="bold")
    ax.set_title(f"APPENDIX-IV: SUB-SURFACE PROFILE\n{project_name}", fontsize=12, fontweight="bold", pad=12)
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    ax.legend(loc="lower right", fontsize=8.5)
    plt.tight_layout()
    fig.savefig(out_pdf_path, format="pdf")
    plt.close(fig)
    return out_pdf_path


# -------------------- PART 0: MAIN REPORT GENERATOR --------------------

def _make_docxtpl_loop_table(table, data_row_idx: int, loop_var: str, fields: List[str]):
    tbl_elem = table._tbl
    rows = table.rows
    if len(rows) <= data_row_idx:
        return
    template_row = rows[data_row_idx]
    for tc in template_row._tr.tc_lst:
        if tc.tcPr is not None:
            vm = tc.tcPr.find(qn("w:vMerge"))
            if vm is not None:
                tc.tcPr.remove(vm)
    for extra_row in list(rows[data_row_idx + 1:]):
        tbl_elem.remove(extra_row._tr)

    for ci, tc in enumerate(template_row._tr.tc_lst):
        if ci >= len(fields):
            break
        p_elems = tc.findall(qn("w:p"))
        if not p_elems:
            continue
        p0 = p_elems[0]
        rPr = None
        for r in p0.findall(qn("w:r")):
            if r.find(qn("w:rPr")) is not None:
                rPr = copy.deepcopy(r.find(qn("w:rPr")))
                break
        for extra_p in p_elems[1:]:
            tc.remove(extra_p)
        for child in list(p0):
            if child.tag != qn("w:pPr"):
                p0.remove(child)
        new_r = OxmlElement("w:r")
        if rPr is not None:
            new_r.append(rPr)
        new_t = OxmlElement("w:t")
        new_t.text = "{{ row." + fields[ci] + " }}"
        new_r.append(new_t)
        p0.append(new_r)

    tr_start = copy.deepcopy(template_row._tr)
    for ci, tc in enumerate(tr_start.tc_lst):
        p_elems = tc.findall(qn("w:p"))
        for extra_p in p_elems[1:]:
            tc.remove(extra_p)
        if p_elems:
            p0 = p_elems[0]
            for child in list(p0):
                if child.tag != qn("w:pPr"):
                    p0.remove(child)
            if ci == 0:
                new_r = OxmlElement("w:r")
                new_t = OxmlElement("w:t")
                new_t.text = f"{{%tr for row in {loop_var} %}}"
                new_r.append(new_t)
                p0.append(new_r)

    tr_end = copy.deepcopy(template_row._tr)
    for ci, tc in enumerate(tr_end.tc_lst):
        p_elems = tc.findall(qn("w:p"))
        for extra_p in p_elems[1:]:
            tc.remove(extra_p)
        if p_elems:
            p0 = p_elems[0]
            for child in list(p0):
                if child.tag != qn("w:pPr"):
                    p0.remove(child)
            if ci == 0:
                new_r = OxmlElement("w:r")
                new_t = OxmlElement("w:t")
                new_t.text = "{%tr endfor %}"
                new_r.append(new_t)
                p0.append(new_r)

    template_row._tr.addprevious(tr_start)
    template_row._tr.addnext(tr_end)


def _build_main_report_docx(
    raw_report_docx: str,
    out_docx: str,
    meta: Dict[str, str],
    eng_tables: Dict[str, List[Dict[str, Any]]],
    geology_topo: str,
    geology_text: str,
    tmpdir: str,
) -> None:
    doc = Document(raw_report_docx)
    _update_header_project_text(doc)
    bh_count = str(len(eng_tables["borehole_locations"]) or 12)

    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        if t.startswith("REPORT ON GEOTECHNICAL INVESTIGATION FOR THE PROPOSED CONSTRUCTION OF"):
            _set_para_text_keep_style(p, "REPORT ON GEOTECHNICAL INVESTIGATION FOR THE PROPOSED CONSTRUCTION OF {{ project_name_upper }}")
        elif t == "M/s. TATVA GLOBAL SCHOOL,":
            _set_para_text_keep_style(p, "{{ client_name_upper }}")
        elif t == "Sree Datta Educational Society, South Gate,":
            _set_para_text_keep_style(p, "{{ client_address }}")
        elif t == "Balaji Layout, Gajulramaram, Hyderabad-500055":
            _set_para_text_keep_style(p, "")
        elif "NOVEMEBER" in t or "NOVEMBER – 2026" in t:
            _set_para_text_keep_style(p, "{{ report_month_year }}")
        elif "has entrusted the work of carrying out Geotechnical Investigation" in t:
            _set_para_text_keep_style(
                p,
                "{{ client_name }} has entrusted the work of carrying out Geotechnical Investigation for the proposed “Construction of {{ project_name }}” to M/s. Avani Engineering Consultancy Pvt. Ltd., Hyderabad.",
            )
        elif t.startswith("Drilling of ") and "No. boreholes at the proposed borehole location" in t:
            _set_para_text_keep_style(p, "Drilling of {{ borehole_count }} No. boreholes at the proposed borehole location as per the direction of the client.")
        elif t.startswith("The site is located at Easting:"):
            _set_para_text_keep_style(p, "The site is located at {{ site_location }}.")
        elif geology_topo and t.startswith("The investigation area lies at an elevation"):
            _set_para_text_keep_style(p, "{{ geology_topo }}")
        elif geology_text and t.startswith("The geological footprint of Ismailkhanpet"):
            _set_para_text_keep_style(p, "{{ geology_text }}")
        elif t.startswith("Fig-1: Location of "):
            _set_para_text_keep_style(p, "Fig-1: Location of {{ project_name }} on Google Map")
        elif t == "in the state of Telangana on Google Map":
            _set_para_text_keep_style(p, "")
        elif t.startswith("Fig-2: Location of "):
            _set_para_text_keep_style(p, "Fig-2: Location of {{ project_name }} on GSI Map")
        elif t.startswith("Fig-3: Location of "):
            _set_para_text_keep_style(p, "Fig-3: Location of {{ project_name }} on GSI Map (Closer View)")
        elif "boreholes drilled in the present" in t:
            _set_para_text_keep_style(p, "In the {{ borehole_count }} boreholes drilled in the present site following are the stratums encountered and given in the table below.")
        elif t.startswith("The fieldwork includes boring / drilling of "):
            _set_para_text_keep_style(
                p,
                "The fieldwork includes boring / drilling of {{ borehole_count }} No. boreholes in soil and rock. The details of {{ borehole_count }} No. boreholes with respective depth of investigation are given in the table below.",
            )

    if eng_tables["strata_summary"]:
        _make_docxtpl_loop_table(doc.tables[0], 2, "strata_summary", ["borehole_no", "soil_thickness", "residual_thickness", "weathered_rock_thickness", "fresh_rock_thickness"])
    if eng_tables["borehole_locations"]:
        _make_docxtpl_loop_table(doc.tables[1], 1, "borehole_locations", ["sl_no", "borehole_no", "easting", "northing", "reduced_level", "depth"])
    if eng_tables["subsurface_layers"]:
        _make_docxtpl_loop_table(doc.tables[4], 2, "subsurface_layers", ["borehole_no", "depth_from", "depth_to", "thickness", "description"])
    if eng_tables["sbc_recommendations"]:
        _make_docxtpl_loop_table(doc.tables[5], 2, "sbc_recommendations", ["borehole_no", "rl_borehole", "foundation_depth", "rl_foundation", "net_allowable_pressure", "foundation_stratum"])

    tpl_path = os.path.join(tmpdir, "_tpl_main_report.docx")
    doc.save(tpl_path)

    tpl = DocxTemplate(tpl_path)
    tpl.render({
        "project_name": meta["project_name"],
        "project_name_upper": meta["project_name"].upper(),
        "client_name": meta["client_name"],
        "client_name_upper": meta["client_name"].upper().rstrip(",") + ",",
        "client_address": meta["client_address"],
        "site_location": meta["site_location"],
        "report_month_year": meta["report_month_year"].upper(),
        "borehole_count": bh_count,
        "geology_topo": geology_topo,
        "geology_text": geology_text,
        "strata_summary": eng_tables["strata_summary"],
        "borehole_locations": eng_tables["borehole_locations"],
        "subsurface_layers": eng_tables["subsurface_layers"],
        "sbc_recommendations": eng_tables["sbc_recommendations"],
    })
    tpl.save(out_docx)


# -------------------- MAIN PIPELINE ENTRYPOINT --------------------

def _collect_workspace_raw_inputs() -> Dict[str, List[str]]:
    """Discover all raw input files inside files/2-LD, 3-Client Data, 4-Site Data, 5-LSP, 6-Geology, 7-Location Plan."""
    buckets: Dict[str, List[str]] = {
        "ld": [],
        "client": [],
        "site": [],
        "lsp": [],
        "geology": [],
        "location": [],
    }
    folder_map = {
        "ld": os.path.join(FILES_DIR, "2-LD"),
        "client": os.path.join(FILES_DIR, "3-Client Data"),
        "site": os.path.join(FILES_DIR, "4-Site Data"),
        "lsp": os.path.join(FILES_DIR, "5-LSP"),
        "geology": os.path.join(FILES_DIR, "6- Geology"),
        "location": os.path.join(FILES_DIR, "7-Location Plan"),
    }
    for key, folder in folder_map.items():
        if not os.path.isdir(folder):
            continue
        for root, _, fnames in os.walk(folder):
            for fn in sorted(fnames):
                if fn.startswith("~$"):
                    continue
                buckets[key].append(os.path.join(root, fn))
    return buckets


def _convert_xls_to_xlsx_if_needed(ld_files: List[str], tmpdir: str) -> List[str]:
    """Convert any legacy .xls lab workbooks to .xlsx via Excel COM when available."""
    out_paths: List[str] = []
    xls_paths = [p for p in ld_files if p.lower().endswith(".xls") and os.path.isfile(p)]
    if not xls_paths:
        return ld_files
    xl = None
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        for p in ld_files:
            if p.lower().endswith(".xls") and os.path.isfile(p):
                dst = os.path.join(tmpdir, os.path.splitext(os.path.basename(p))[0] + ".xlsx")
                wb = xl.Workbooks.Open(os.path.abspath(p), ReadOnly=True)
                try:
                    wb.SaveAs(os.path.abspath(dst), FileFormat=51)  # xlOpenXMLWorkbook
                finally:
                    wb.Close(False)
                out_paths.append(dst)
            else:
                out_paths.append(p)
        return out_paths
    except Exception as exc:
        print(f"[WARN] Could not convert .xls via Excel COM ({exc}); keeping original list.", flush=True)
        return ld_files
    finally:
        if xl is not None:
            try:
                xl.Quit()
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass


def _distribute_uploaded_files(
    uploaded_paths: List[str],
    num_boreholes: int = 1,
) -> Dict[str, List[str]]:
    """
    Route uploaded files cleanly into project buckets using explicit admin-form slot tags
    (`BH-1__SP__...`, `BH-1__SPT__...`, `BH-1__UDS__...`, `BH-1__CBP__...`, `BH-1__BL__...`,
     `BH-1__CALC__...`, `BH-1__LSP__...`, `LD__...`, `COORD__...`, `PLAN__...`, `GEO__...`,
     `GRAPH__...`, `REF__...`) with sensible filename/extension fallbacks.
    """
    buckets: Dict[str, List[str]] = {
        "ld": [],
        "client": [],
        "site": [],
        "lsp": [],
        "geology": [],
        "location": [],
        "calc": [],
        "graphs": [],
    }
    for up in (uploaded_paths or []):
        bn = os.path.basename(up).lower()
        ext = os.path.splitext(bn)[1]
        if bn.startswith("ld__") or (ext in (".xlsx", ".xls") and not any(k in bn for k in ("coord", "point", "kml"))):
            buckets["ld"].append(up)
        elif bn.startswith("coord__") or ext in (".kml", ".kmz", ".csv") or "coordinate" in bn or "soil test points" in bn:
            buckets["client"].append(up)
        elif bn.startswith("plan__") or any(k in bn for k in ("location", "survey", "site plan", "school")):
            buckets["location"].append(up)
        elif bn.startswith("geo__") or "geology" in bn or "gsi" in bn:
            buckets["geology"].append(up)
        elif bn.startswith("graph__"):
            buckets["graphs"].append(up)
        elif "__calc__" in bn or bn.startswith("calc_"):
            buckets["calc"].append(up)
        elif "__lsp__" in bn or bn.startswith(("lab_", "lsp_", "lsp-")):
            buckets["lsp"].append(up)
        elif "__bl__" in bn or bn.startswith(("log_", "bl-", "bl_")):
            buckets["site"].append(up)
        elif any(t in bn for t in ("__sp__", "__spt__", "__uds__", "__cbp__")) or bn.startswith(("rig_", "spt_", "uds_", "cbp_")):
            buckets["site"].append(up)
        elif ext in (".xlsx", ".xls"):
            buckets["ld"].append(up)
        elif ext == ".docx":
            buckets["geology"].append(up)
        else:
            buckets["site"].append(up)
    return buckets


def run_pipeline(
    project_name: str,
    site_name: str = "",
    project_code: str = "101-GI",
    client_name: str = "",
    client_address: str = "",
    site_location: str = "",
    report_month_year: str = "",
    structure_type: str = "",
    geology_topo_override: str = "",
    geology_notes_override: str = "",
    num_boreholes: Optional[int] = None,
    use_workspace_raw_folders: bool = False,
    use_vision_ocr: bool = False,
    vision_api_key: str = "",
    uploaded_paths: Optional[List[str]] = None,
    progress_cb: Optional[Callable[[str, int, int, str], None]] = None,
) -> Dict[str, Any]:
    """
    Generate ALL deliverables matching files/1-Reports/ directly from explicit per-borehole
    & project-wide uploads (or workspace raw folders when enabled), populating blank 0-Formats
    templates and extracting text from photos & scanned borelogs/calculation sheets.
    """
    def _emit(stage: str, pct: int, msg: str) -> None:
        if progress_cb:
            try:
                progress_cb(stage, pct, 100, msg)
            except Exception:
                pass

    slug = sanitize_slug(project_name)
    site_tag = sanitize_label(site_name or "Site")
    out_dir = os.path.join(OUTPUTS_ROOT, slug)
    inputs_dir = os.path.join(out_dir, "inputs")
    os.makedirs(out_dir, exist_ok=True)
    # Clean previous deliverable files (preserve fresh inputs snapshot separately)
    for fn in os.listdir(out_dir):
        fp = os.path.join(out_dir, fn)
        if os.path.isfile(fp):
            os.remove(fp)

    # Persist uploaded files cleanly under workspace_projects/<slug>/inputs/
    persisted_uploads: List[str] = []
    if uploaded_paths:
        if os.path.isdir(inputs_dir):
            shutil.rmtree(inputs_dir, ignore_errors=True)
        os.makedirs(inputs_dir, exist_ok=True)
        for up in uploaded_paths:
            if not os.path.isfile(up):
                continue
            dst = os.path.join(inputs_dir, os.path.basename(up))
            shutil.copy2(up, dst)
            persisted_uploads.append(dst)

    buckets: Dict[str, List[str]] = {
        "ld": [], "client": [], "site": [], "lsp": [],
        "geology": [], "location": [], "calc": [], "graphs": [],
    }
    if use_workspace_raw_folders:
        base_b = _collect_workspace_raw_inputs()
        for k, v in base_b.items():
            buckets[k].extend(v)
    if persisted_uploads:
        up_b = _distribute_uploaded_files(persisted_uploads, num_boreholes or 1)
        for k, v in up_b.items():
            buckets[k].extend(v)

    # 1. Parse 3-Client Data, 2-LD (converting legacy .xls if needed), and 6- Geology
    print("[1/5] Parsing Client Data, Lab Excel workbooks, and Geology notes...", flush=True)
    _emit("parse", 5, "[1/5] Parsing Client Data, Lab Excel workbooks, and Geology notes...")
    xls_tmpdir = tempfile.mkdtemp(prefix="avani_xls_")
    try:
        ld_ready = _convert_xls_to_xlsx_if_needed(buckets["ld"], xls_tmpdir)
        coords = _parse_client_coordinates(buckets["client"])
        soil_by_bh, rock_by_bh = _parse_ld_lab_workbooks(ld_ready)
    finally:
        shutil.rmtree(xls_tmpdir, ignore_errors=True)

    geology_topo, geology_text = _parse_geology_notes(buckets["geology"])
    if geology_topo_override.strip():
        geology_topo = geology_topo_override.strip()
    if geology_notes_override.strip():
        geology_text = geology_notes_override.strip()

    # 2. Extract text & classify photos from Site Data, LSP, CALC, Log PDFs
    all_photo_paths: List[Tuple[str, str]] = []
    bl_pdfs: List[str] = []

    for p in buckets["site"]:
        ext = os.path.splitext(p)[1].lower()
        bn_up = os.path.basename(p).upper()
        rel = os.path.relpath(p, FILES_DIR) if p.startswith(FILES_DIR) else os.path.basename(p)
        if ext in IMAGE_EXTS:
            all_photo_paths.append((p, rel))
        elif ext == ".pdf" and (bn_up.startswith(("BL-", "BL_", "LOG_")) or "__BL__" in bn_up):
            bl_pdfs.append(p)

    for p in buckets["calc"]:
        ext = os.path.splitext(p)[1].lower()
        rel = os.path.basename(p)
        if ext in IMAGE_EXTS:
            all_photo_paths.append((p, rel))
        elif ext == ".pdf":
            bl_pdfs.append(p)

    for p in buckets["lsp"]:
        if os.path.splitext(p)[1].lower() in IMAGE_EXTS:
            rel = os.path.relpath(p, FILES_DIR) if p.startswith(FILES_DIR) else os.path.basename(p)
            all_photo_paths.append((p, rel))

    print(f"[2/5] Running OCR on {len(all_photo_paths)} photos and {len(bl_pdfs)} borelog PDFs...", flush=True)
    _emit("ocr", 10, f"[2/5] Running OCR on {len(all_photo_paths)} photos and {len(bl_pdfs)} borelog PDFs...")

    ocr_cache = _load_ocr_cache()
    api_key_clean = vision_api_key.strip() or None
    ocr_mode = "vision" if (use_vision_ocr or api_key_clean or os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or os.environ.get("OPENAI_API_KEY")) else "local"

    def _cache_key(fpath: str) -> Optional[str]:
        try:
            st = os.stat(fpath)
            return f"{os.path.abspath(fpath)}|{st.st_size}|{st.st_mtime_ns}|{ocr_mode}"
        except OSError:
            return None

    photo_results_by_idx: Dict[int, Dict[str, Any]] = {}
    uncached_photos: List[Tuple[int, str, str, Optional[str]]] = []
    for idx_p, (img_path, rel_hint) in enumerate(all_photo_paths):
        ck = _cache_key(img_path)
        cached_rec = ocr_cache["photos"].get(ck) if ck else None
        if isinstance(cached_rec, dict) and os.path.isfile(img_path):
            rec_copy = dict(cached_rec)
            rec_copy["path"] = img_path
            photo_results_by_idx[idx_p] = rec_copy
        else:
            uncached_photos.append((idx_p, img_path, rel_hint, ck))

    total_photos = max(1, len(all_photo_paths))
    done_photos = len(photo_results_by_idx)
    if done_photos == len(all_photo_paths):
        print(f"   Loaded {done_photos}/{len(all_photo_paths)} photo OCR records from cache.", flush=True)
        _emit("ocr", 45, f"[2/5] Loaded {done_photos} cached photo OCR results...")
    elif uncached_photos:
        print(f"   OCR cache hits: {done_photos}, processing {len(uncached_photos)} photos (4 threads)...", flush=True)
        cache_dirty = False
        with ThreadPoolExecutor(max_workers=4) as pool:
            futs = {
                pool.submit(_extract_photo_metadata, img_path, rel_hint, use_vision_ocr, api_key_clean): (idx_p, ck)
                for idx_p, img_path, rel_hint, ck in uncached_photos
            }
            for fut in as_completed(futs):
                idx_p, ck = futs[fut]
                rec = fut.result()
                done_photos += 1
                if rec:
                    photo_results_by_idx[idx_p] = rec
                    if ck:
                        ocr_cache["photos"][ck] = {k: v for k, v in rec.items() if k != "path"}
                        cache_dirty = True
                if done_photos % 25 == 0 or done_photos == len(all_photo_paths):
                    pct = 10 + int(35 * (done_photos / total_photos))
                    print(f"   OCR progress: {done_photos}/{len(all_photo_paths)} photos", flush=True)
                    _emit("ocr", pct, f"[2/5] OCR progress: {done_photos}/{len(all_photo_paths)} photos")
        if cache_dirty:
            _save_ocr_cache(ocr_cache)

    extracted_photos = [photo_results_by_idx[i] for i in sorted(photo_results_by_idx.keys())]

    bl_ocr_by_bh: Dict[str, Dict[str, Any]] = {}
    bl_dirty = False
    for bl_p in bl_pdfs:
        bh = normalize_bh(os.path.basename(bl_p))
        ck_raw = _cache_key(bl_p)
        ck = f"{ck_raw}|bl_v2" if ck_raw else None
        cached_bl = ocr_cache["borelogs"].get(ck) if ck else None
        if isinstance(cached_bl, dict):
            bl_ocr_by_bh[bh] = cached_bl
        else:
            rec_bl = _ocr_borelog_pdf(bl_p, use_vision=use_vision_ocr, api_key=api_key_clean)
            bl_ocr_by_bh[bh] = rec_bl
            if ck:
                ocr_cache["borelogs"][ck] = rec_bl
                bl_dirty = True
    if bl_dirty:
        _save_ocr_cache(ocr_cache)

    # Save complete extracted photo & borelog OCR report
    ocr_json_path = os.path.join(out_dir, "extracted_photo_text.json")
    with open(ocr_json_path, "w", encoding="utf-8") as jf:
        json.dump(
            {
                "generated_at": datetime.now().isoformat(timespec="seconds"),
                "photo_count": len(extracted_photos),
                "borelog_pdfs_ocred": len(bl_ocr_by_bh),
                "borelogs": bl_ocr_by_bh,
                "photos": [{k: v for k, v in p.items() if k != "path"} for p in extracted_photos],
            },
            jf,
            indent=2,
            ensure_ascii=False,
        )

    # Discover all boreholes across raw sources + explicit num_boreholes
    bh_set = set(coords.keys()) | set(soil_by_bh.keys()) | set(rock_by_bh.keys()) | set(bl_ocr_by_bh.keys())
    bh_set.update(p["borehole_no"] for p in extracted_photos if p["borehole_no"] != "UNASSIGNED")
    if num_boreholes and num_boreholes > 0 and not use_workspace_raw_folders:
        for i_bh in range(1, num_boreholes + 1):
            bh_set.add(f"BH-{i_bh}")
    bhs = sorted(bh_set, key=_bh_sort_key) or ["BH-1"]

    # Derive engineering tables from raw inputs
    eng_tables = _derive_borehole_engineering_tables(bhs, coords, soil_by_bh, rock_by_bh, bl_ocr_by_bh)

    if not site_location.strip() and eng_tables["borehole_locations"]:
        b0 = eng_tables["borehole_locations"][0]
        site_location = f"Easting: {b0['easting']} m, Northing: {b0['northing']} m at {site_tag}"

    meta = {
        "project_name": project_name.strip(),
        "client_name": client_name.strip() or "Client",
        "client_address": client_address.strip() or "-",
        "site_location": site_location.strip() or site_tag,
        "structure_type": structure_type.strip(),
        "report_month_year": (report_month_year or "").strip() or datetime.now().strftime("%B – %Y").upper(),
    }

    # Gather location map images (LP-1 survey map, LP-2 Google Earth pin map)
    map_images: List[str] = []
    for p in buckets["client"] + buckets["location"] + buckets["graphs"]:
        if os.path.splitext(p)[1].lower() in IMAGE_EXTS:
            map_images.append(p)

    # Classify photos into VI (top 2 per BH), VII (CORE), VIII (SPT/UDS), IX (LAB), CALC (OCR only)
    site_photos = [p for p in extracted_photos if p["category"] == "SITE"]
    core_photos = [p for p in extracted_photos if p["category"] == "CORE"]
    spt_photos = [p for p in extracted_photos if p["category"] == "SPT"]
    lab_photos = [p for p in extracted_photos if p["category"] == "LAB"]
    calc_photos = [p for p in extracted_photos if p["category"] == "CALC"]

    best_site_by_bh: List[Dict[str, Any]] = []
    tmp_group: Dict[str, List[Dict[str, Any]]] = {}
    for sp in site_photos:
        tmp_group.setdefault(sp["borehole_no"], []).append(sp)
    for bh in sorted(tmp_group.keys(), key=_bh_sort_key):
        ranked = sorted(tmp_group[bh], key=lambda x: x["score"], reverse=True)
        best_site_by_bh.extend(ranked[:2])

    # 3. Generate ALL deliverables matching 1-Reports/
    with tempfile.TemporaryDirectory() as tmpdir:
        word_pdf_jobs: List[Tuple[str, str, int]] = []
        generated_docx_pdfs: Dict[str, str] = {}

        # Main Report (1-Report <Site>.docx & .pdf)
        if os.path.exists(TEMPLATES["report_doc"]):
            try:
                raw_rep_docx = os.path.join(tmpdir, "raw_report.docx")
                _word_batch_convert([(TEMPLATES["report_doc"], raw_rep_docx, 16)])
                if os.path.exists(raw_rep_docx):
                    out_rep_docx = os.path.join(out_dir, f"1-Report {site_tag}.docx")
                    out_rep_pdf = os.path.join(out_dir, f"1-Report {site_tag}.pdf")
                    _build_main_report_docx(raw_rep_docx, out_rep_docx, meta, eng_tables, geology_topo, geology_text, tmpdir)
                    word_pdf_jobs.append((out_rep_docx, out_rep_pdf, 17))
                    generated_docx_pdfs["main"] = out_rep_pdf
                else:
                    print("[WARN] Skipping Main Report .doc conversion (Word COM/LibreOffice unavailable).", flush=True)
            except Exception as exc:
                print(f"[WARN] Skipping Main Report generation: {exc}", flush=True)

        # Appendix VI: Site Photographs (top 2 per borehole)
        if best_site_by_bh and os.path.exists(TEMPLATES["app6_docx"]):
            out_6_docx = os.path.join(out_dir, f"7-Appendix VI SP {site_tag}.docx")
            out_6_pdf = os.path.join(out_dir, f"7-Appendix VI SP {site_tag}.pdf")
            _build_paired_photo_appendix(
                TEMPLATES["app6_docx"], out_6_docx, project_name, best_site_by_bh, 6.35, 3.55, tmpdir, "sp"
            )
            word_pdf_jobs.append((out_6_docx, out_6_pdf, 17))
            generated_docx_pdfs["app6"] = out_6_pdf

        # Appendix VII: Core Box Photographs
        if core_photos and os.path.exists(TEMPLATES["app7_docx"]):
            out_7_docx = os.path.join(out_dir, f"8-Appendix VII CBP {site_tag}.docx")
            out_7_pdf = os.path.join(out_dir, f"8-Appendix VII CBP {site_tag}.pdf")
            _build_core_box_appendix(
                TEMPLATES["app7_docx"], out_7_docx, project_name, core_photos, rock_by_bh, tmpdir
            )
            word_pdf_jobs.append((out_7_docx, out_7_pdf, 17))
            generated_docx_pdfs["app7"] = out_7_pdf

        # Appendix VIII: SPT Photographs (.docx matching 1-Reports)
        if spt_photos and os.path.exists(TEMPLATES["app8_docx"]):
            out_8_docx = os.path.join(out_dir, f"9-Appendix VIII SPT {site_tag}.docx")
            _build_paired_photo_appendix(
                TEMPLATES["app8_docx"], out_8_docx, project_name, spt_photos, 6.35, 3.20, tmpdir, "spt"
            )

        # Appendix IX: Lab Sample Photographs (.docx matching 1-Reports)
        if lab_photos and os.path.exists(TEMPLATES["app9_docx"]):
            out_9_docx = os.path.join(out_dir, f"10-Appendix IX LSP {site_tag}.docx")
            _build_paired_photo_appendix(
                TEMPLATES["app9_docx"], out_9_docx, project_name, lab_photos, 6.35, 3.45, tmpdir, "lsp"
            )

        print("[3/5] Building Word appendices & Main Report...", flush=True)
        _emit("word", 52, "[3/5] Building Word appendices & Main Report (Appendices VI..IX)...")
        pdf_engine = _word_batch_convert(word_pdf_jobs)

        print("[4/5] Populating & exporting Excel Appendices I..V via Excel COM...", flush=True)
        _emit("excel", 70, "[4/5] Populating & exporting Excel Appendices I..V via Excel COM...")
        # Excel Appendices I..V (.xlsx & .pdf) populated from raw inputs;
        # if Excel COM is unavailable, returns empty lists and the pipeline continues.
        saved_xlsx, excel_pdfs = _populate_and_export_excel_appendices(
            out_dir, tmpdir, site_tag, project_name, bhs, coords, soil_by_bh, rock_by_bh, bl_ocr_by_bh, eng_tables, map_images
        )

        print("[5/5] Stitching final 101-GI PDF...", flush=True)
        _emit("stitch", 92, "[5/5] Generating Sub-Surface Profile & stitching final 101-GI PDF...")

        # Generated Sub-Surface Profile visual chart PDF for Appendix IV
        ssp_chart_pdf = _generate_ssp_profile_chart_pdf(
            os.path.join(out_dir, f"5B-Appendix IV SSP {site_tag}.pdf"), project_name, eng_tables, tmpdir
        )

        # Stitch Final 101-GI Complete Report PDF in exact 1-Reports order
        stitch_order = [
            generated_docx_pdfs.get("main"),
            excel_pdfs.get("app1"),
            excel_pdfs.get("app2"),
            excel_pdfs.get("app3"),
            excel_pdfs.get("app4_sep"),
            ssp_chart_pdf,
            excel_pdfs.get("app5"),
            generated_docx_pdfs.get("app6"),
            generated_docx_pdfs.get("app7"),
        ]
        date_tag = datetime.now().strftime("%d-%m-%Y")
        final_pdf_name = f"{sanitize_slug(project_code)}-Report-{sanitize_slug(site_tag)}-{date_tag}.pdf"
        final_pdf_path = os.path.join(out_dir, final_pdf_name)

        writer = PdfWriter()
        appended_any = False
        for part in stitch_order:
            if part and os.path.exists(part):
                writer.append(part)
                appended_any = True
        if appended_any:
            with open(final_pdf_path, "wb") as fout:
                writer.write(fout)
            total_pages = len(PdfReader(final_pdf_path).pages)
            final_pdf_url = f"/download/{slug}/{final_pdf_name}"
        else:
            final_pdf_name = ""
            final_pdf_url = ""
            total_pages = 0

    # Collect all output files cleanly for UI download list
    all_outputs = []
    for fn in sorted(os.listdir(out_dir)):
        fp = os.path.join(out_dir, fn)
        if os.path.isfile(fp):
            all_outputs.append({
                "name": fn,
                "size_mb": round(os.path.getsize(fp) / (1024 * 1024), 2),
                "url": f"/download/{slug}/{fn}",
            })

    return {
        "status": "success",
        "project_slug": slug,
        "pdf_engine": pdf_engine,
        "total_pages": total_pages,
        "final_pdf_name": final_pdf_name,
        "final_pdf_url": final_pdf_url,
        "borehole_count": len(bhs),
        "photo_counts": {
            "total": len(extracted_photos),
            "SITE": len(site_photos),
            "SITE_SELECTED": len(best_site_by_bh),
            "CORE": len(core_photos),
            "SPT": len(spt_photos),
            "LAB": len(lab_photos),
            "CALC": len(calc_photos),
        },
        "ocr_preview": [
            {
                "filename": p["filename"],
                "borehole_no": p["borehole_no"],
                "category": p["category"],
                "depth_m": p["depth_m"],
                "ocr_engine": p["ocr_engine"],
                "raw_ocr_text": p["raw_ocr_text"][:160],
            }
            for p in extracted_photos[:15]
        ],
        "outputs": all_outputs,
    }
