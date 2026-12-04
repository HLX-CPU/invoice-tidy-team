#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
invoice_kit.py - 发票自动整理核心引擎（离线拖拽 + 全平台 AI 通用 CLI）

核心能力：
1. new-batch : 新采购批次，从 1 开始编号，自动建目录 + 写 .invoice-batch.json
2. append    : 同批次补交发票，递归扫描整个项目根，严格沿全局最大号 max_seq + 1 续编，跨子目录查重
3. add-image : 供 AI 视觉识别截图/拍照后统一入库、编号、查重、记账
4. audit     : 扫描/审计已有项目，输出全局最大号、跳号/重号/重复项，并可补建 .invoice-batch.json
5. list-batches : 列出工作目录下的最近批次项目（供 Windows .bat 交互选择）
"""

from __future__ import annotations

import argparse
import csv
from dataclasses import dataclass, asdict
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from typing import Any, Optional

from pypdf import PdfReader
from PIL import Image, ImageOps

META_FILENAME = ".invoice-batch.json"
APP_HOME = Path.home() / ".invoicetidy"
STATE_DIR = APP_HOME / "batches"
CONFIG_FILE = APP_HOME / "config.json"
CSV_FILENAME = "发票明细.csv"


def load_user_config() -> dict[str, Any]:
    if CONFIG_FILE.is_file():
        try:
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_user_config(patch: dict[str, Any]) -> None:
    APP_HOME.mkdir(parents=True, exist_ok=True)
    cfg = load_user_config()
    cfg.update(patch)
    CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def get_default_out_parent() -> str:
    cfg = load_user_config()
    d = cfg.get("default_out_dir")
    if d and os.path.isdir(d):
        return d
    return str(Path.home() / "Documents" / "Invoices")
DEFAULT_DPI = 250
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp"}
PDF_EXTS = {".pdf"}

# 匹配已有标准命名：<序号>-<金额>.png / <序号>-<金额>-01.png / <序号>-<金额>-实物.jpg / <序号>-<金额>-实物-2.jpg
STD_NAME_RE = re.compile(
    r"^(?P<seq>\d+)-(?P<amount>\d+(?:\.\d{1,2})?)(?:-(?P<tag>实物(?:-\d+)?|发票|\d{2}))?$"
)

CN_DIGITS = {
    "零": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4,
    "伍": 5, "陆": 6, "柒": 7, "捌": 8, "玖": 9,
}
CN_INT_UNITS = {"拾": 10, "佰": 100, "仟": 1000}
CN_SEC_UNITS = {"万": 10_000, "亿": 100_000_000}
CN_UPPER_RE = re.compile(r"[零壹贰叁肆伍陆柒捌玖拾佰仟万亿]+[圆元][零壹贰叁肆伍陆柒捌玖角分整正]*")

SUB_BATCH_CN_NUM = {
    1: "一", 2: "二", 3: "三", 4: "四", 5: "五",
    6: "六", 7: "七", 8: "八", 9: "九", 10: "十",
}


def find_pdftoppm() -> str:
    found = shutil.which("pdftoppm")
    if found:
        return found
    fallbacks = [
        Path.home() / ".cache" / "codex-runtimes" / "codex-primary-runtime" / "dependencies" / "native" / "poppler" / "Library" / "bin" / "pdftoppm.exe",
        Path(r"C:\Program Files\poppler\Library\bin\pdftoppm.exe"),
        Path(r"C:\poppler\Library\bin\pdftoppm.exe"),
    ]
    for fb in fallbacks:
        if fb.is_file():
            return str(fb)
    raise RuntimeError("未找到 pdftoppm，请先安装 Poppler 并将其 bin 目录加入 PATH。")


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def fmt_amount(val: Decimal) -> str:
    return f"{val.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):.2f}"


def fmt_dir_amount(val: Decimal) -> str:
    q = val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    s = f"{q:.2f}"
    if s.endswith(".00"):
        return s[:-3]
    if s.endswith("0"):
        return s[:-1]
    return s


def parse_cn_upper_amount(text: str) -> Optional[Decimal]:
    """将中文大写金额（如 壹佰零贰圆肆角捌分）解析为 Decimal。"""
    text = text.strip().replace("元", "圆").replace("整", "").replace("正", "")
    if "圆" not in text:
        return None
    int_part, dec_part = text.split("圆", 1)

    total_int = 0
    sec_val = 0
    num = 0
    for ch in int_part:
        if ch in CN_DIGITS:
            num = CN_DIGITS[ch]
        elif ch in CN_INT_UNITS:
            unit = CN_INT_UNITS[ch]
            if num == 0 and ch == "拾":
                num = 1
            sec_val += num * unit
            num = 0
        elif ch in CN_SEC_UNITS:
            sec_val += num
            total_int += sec_val * CN_SEC_UNITS[ch]
            sec_val = 0
            num = 0
        else:
            return None
    total_int += sec_val + num

    jiao = 0
    fen = 0
    cur = 0
    for ch in dec_part:
        if ch in CN_DIGITS:
            cur = CN_DIGITS[ch]
        elif ch == "角":
            jiao = cur
            cur = 0
        elif ch == "分":
            fen = cur
            cur = 0
        else:
            return None

    return Decimal(total_int) + Decimal(jiao) * Decimal("0.1") + Decimal(fen) * Decimal("0.01")


@dataclass
class ParsedInvoice:
    source_path: str
    file_type: str  # "pdf" | "image"
    pages: int
    invoice_no: str
    date: str
    amount: Optional[str]
    seller: str
    item_summary: str
    sha256: str
    confidence: str  # "high" | "low"
    error: str = ""


def _normalize_ocr_text(txt: str) -> str:
    """规范化 OCR 输出：去除中文字符间空格、去除小数点周边空格、统一全角标点。"""
    out_lines = []
    for raw in txt.splitlines():
        ln = raw.strip()
        if not ln:
            continue
        # 全角点/冒号/括号转半角或统一
        ln = ln.replace("．", ".").replace("：", ":").replace("（", "(").replace("）", ")")
        # 去掉 CJK 字符之间的多余空格（Windows OCR 会在每个汉字之间插空格）
        ln = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])", "", ln)
        # 去掉数字与小数点、数字与货币符号、数字与年月日之间的空格
        ln = re.sub(r"(?<=\d)\s*\.\s*(?=\d)", ".", ln)
        ln = re.sub(r"(?<=[¥￥Y])\s+(?=\d)", "", ln)
        ln = re.sub(r"(?<=\d)\s+(?=[年月日])", "", ln)
        ln = re.sub(r"(?<=[年月日])\s+(?=\d)", "", ln)
        # 去掉连续数字之间的偶发空格（如 20 位发票号或税号）
        ln = re.sub(r"(?<=\d)\s+(?=\d{2,})", "", ln)
        out_lines.append(ln)
    return "\n".join(out_lines)


def _extract_fields_from_text(txt: str, is_ocr: bool = False) -> dict[str, Any]:
    """从 PDF 文本层或 OCR 文本中提取发票核心字段，并用大小写金额交叉核验。"""
    norm = _normalize_ocr_text(txt) if is_ocr else txt

    # 1. 发票号码（优先 20 位全电发票号）
    inv_no = ""
    m20 = re.search(r"(?<!\d)(\d{20})(?!\d)", norm)
    if m20:
        inv_no = m20.group(1)
    else:
        m8 = re.search(r"发票号码[:：\s]*(\d{8,20})", norm)
        if m8:
            inv_no = m8.group(1)

    # 2. 开票日期
    date_str = ""
    md = re.search(r"(20\d{2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", norm)
    if md:
        date_str = f"{int(md.group(1)):04d}-{int(md.group(2)):02d}-{int(md.group(3)):02d}"

    # 3. 价税合计：优先“中文大写 + 小写数字”交叉核验
    amount_dec: Optional[Decimal] = None
    confidence = "low"

    # 收集全文候选小写金额（兼容 OCR 把 ¥ 识别成 Y）
    low_candidates: list[Decimal] = []
    for m_low in re.finditer(r"(?:[¥￥]|(?:\(小写\)\s*Y?)|\bY)\s*([0-9,]+\.\d{2})", norm):
        try:
            low_candidates.append(Decimal(m_low.group(1).replace(",", "")))
        except InvalidOperation:
            pass

    upper_matches = list(CN_UPPER_RE.finditer(norm))
    for um in upper_matches:
        parsed_upper = parse_cn_upper_amount(um.group(0))
        if parsed_upper is None:
            continue
        tail = norm[um.end(): um.end() + 45]
        m_low = re.search(r"[¥￥Y]?\s*([0-9,]+\.\d{2})", tail)
        if m_low:
            low_dec = Decimal(m_low.group(1).replace(",", ""))
            if low_dec == parsed_upper:
                amount_dec = low_dec
                confidence = "high"
                break
        if parsed_upper in low_candidates:
            amount_dec = parsed_upper
            confidence = "high"
            break
        if amount_dec is None:
            amount_dec = parsed_upper
            confidence = "high"

    # 兜底：找 (小写) 紧跟金额，否则取所有候选金额最大值
    if amount_dec is None:
        m_small = re.search(r"\(小写\)\s*[¥￥Y]?\s*([0-9,]+\.\d{2})", norm)
        if m_small:
            amount_dec = Decimal(m_small.group(1).replace(",", ""))
            confidence = "medium"
        elif low_candidates:
            amount_dec = max(low_candidates)
            confidence = "medium"

    # 4. 销售方名称（常见模式：排除标题和购买方行，提取公司/商行/个体户等）
    seller = ""
    lines = [ln.strip() for ln in norm.splitlines() if ln.strip()]
    for ln in lines:
        if "纳税人" in ln or "信用代码" in ln or "购买方" in ln or "电子发" in ln or "普通发票" in ln:
            continue
        if any(k in ln for k in ("有限公司", "商行", "个体工商户", "经营部", "科技", "五金", "贸易", "器材", "中心", "厂")):
            cleaned = re.sub(r"^[销购]?\s*名称[:：\s]*", "", ln).strip()
            if 2 <= len(cleaned) <= 40:
                seller = cleaned
                break

    # 5. 项目名称摘要（提取 *分类*名称 或 分类*名称）
    items = []
    for m_it in re.finditer(r"(?:\*[^*\n]{1,16}\*|[\u4e00-\u9fff]{2,8}\s*\*\s*)([^\s\n*]{1,20})", norm):
        name = m_it.group(1).strip()
        if name and name not in items:
            items.append(name)
    item_summary = "、".join(items[:3])

    return {
        "invoice_no": inv_no,
        "date": date_str,
        "amount": fmt_amount(amount_dec) if amount_dec is not None else None,
        "seller": seller,
        "item_summary": item_summary,
        "confidence": confidence if amount_dec is not None else "low",
    }


def _ocr_image_text(img_path: Path) -> tuple[str, str]:
    """
    离线 OCR 提取图片文字，返回 (text, error)。
    优先尝试已安装的 rapidocr / rapidocr_onnxruntime；在 Windows 上自动零依赖回退至系统原生 Windows.Media.Ocr。
    """
    # 1. 尝试 rapidocr / rapidocr_onnxruntime
    for mod_name in ("rapidocr_onnxruntime", "rapidocr"):
        try:
            mod = __import__(mod_name)
            cls = getattr(mod, "RapidOCR", None)
            if cls is not None:
                engine = cls()
                result, _ = engine(str(img_path))
                if result:
                    lines = [item[1] for item in result if len(item) >= 2]
                    return "\n".join(lines), ""
        except Exception:
            pass

    # 2. Windows 10/11 原生离线 OCR（零依赖）
    if sys.platform == "win32":
        ps_script = r"""
param([string]$ImgPath)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType=WindowsRuntime]
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
function Await($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($ImgPath)) ([Windows.Storage.StorageFile])
$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if ($null -eq $engine) {
    $lang = New-Object Windows.Globalization.Language("zh-Hans-CN")
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
}
$res = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
foreach ($line in $res.Lines) { Write-Output $line.Text }
"""
        try:
            with tempfile.NamedTemporaryFile("w", suffix=".ps1", encoding="utf-8", delete=False) as tf:
                tf.write(ps_script)
                ps_path = tf.name
            try:
                proc = subprocess.run(
                    ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_path, str(img_path.resolve())],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    timeout=30,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
            finally:
                try:
                    os.unlink(ps_path)
                except OSError:
                    pass
            if proc.returncode == 0 and proc.stdout.strip():
                return proc.stdout, ""
            return "", f"Windows原生OCR未识别到内容: {proc.stderr.strip()[:120]}"
        except Exception as e:
            return "", f"Windows原生OCR异常: {e}"

    return "", "未安装离线 OCR 引擎（可安装 rapidocr-onnxruntime 或在 AI 对话中视觉识别）"


def parse_pdf_invoice(pdf_path: Path) -> ParsedInvoice:
    digest = sha256_file(pdf_path)
    try:
        reader = PdfReader(str(pdf_path))
        pages = len(reader.pages)
        txt = "\n".join((p.extract_text() or "") for p in reader.pages)
    except Exception as e:
        return ParsedInvoice(
            source_path=str(pdf_path), file_type="pdf", pages=0,
            invoice_no="", date="", amount=None, seller="", item_summary="",
            sha256=digest, confidence="low", error=f"PDF读取失败: {e}",
        )

    fields = _extract_fields_from_text(txt, is_ocr=False)
    ocr_err = ""

    # 若 PDF 为无文字层扫描件（或未提取到价税合计），自动渲染首页走离线 OCR 兜底
    if fields["amount"] is None and pages >= 1:
        try:
            with tempfile.TemporaryDirectory(prefix="invoicetidy_ocr_") as td:
                pngs = render_pdf_to_pngs(pdf_path, Path(td), "page1", 1, dpi=200)
                if pngs:
                    ocr_txt, ocr_err = _ocr_image_text(pngs[0])
                    if ocr_txt.strip():
                        ocr_fields = _extract_fields_from_text(ocr_txt, is_ocr=True)
                        for k in ("amount", "invoice_no", "date", "seller", "item_summary", "confidence"):
                            if not fields.get(k) and ocr_fields.get(k):
                                fields[k] = ocr_fields[k]
        except Exception as e:
            ocr_err = f"扫描件OCR兜底失败: {e}"

    return ParsedInvoice(
        source_path=str(pdf_path),
        file_type="pdf",
        pages=pages,
        invoice_no=fields["invoice_no"],
        date=fields["date"],
        amount=fields["amount"],
        seller=fields["seller"],
        item_summary=fields["item_summary"],
        sha256=digest,
        confidence=fields["confidence"],
        error="" if fields["amount"] is not None else (ocr_err or "未能提取价税合计"),
    )


def try_ocr_image_invoice(img_path: Path) -> ParsedInvoice:
    """使用离线 OCR（rapidocr 或 Windows 原生 OCR）解析发票截图/照片。"""
    digest = sha256_file(img_path)
    ocr_txt, ocr_err = _ocr_image_text(img_path)
    if not ocr_txt.strip():
        return ParsedInvoice(
            source_path=str(img_path), file_type="image", pages=1,
            invoice_no="", date="", amount=None, seller="", item_summary="",
            sha256=digest, confidence="low",
            error=ocr_err or "OCR未能识别图片文字",
        )

    fields = _extract_fields_from_text(ocr_txt, is_ocr=True)
    return ParsedInvoice(
        source_path=str(img_path),
        file_type="image",
        pages=1,
        invoice_no=fields["invoice_no"],
        date=fields["date"],
        amount=fields["amount"],
        seller=fields["seller"],
        item_summary=fields["item_summary"],
        sha256=digest,
        confidence=fields["confidence"],
        error="" if fields["amount"] is not None else "OCR未能提取价税合计",
    )


def compress_image_to_limit(img_path: Path, max_mb: float = 0.0, force_jpeg: bool = False) -> dict[str, Any]:
    """
    将发票 PNG 或实物 JPG 智能压缩至 max_mb (MB) 以内：
    - max_mb <= 0 或当前体积已达标：原样不动（不损耗画质）。
    - JPG（实物照）：自动 EXIF 纠偏 -> 优先高质量二分降质 (92..60) -> 仍超限则等比缩边。
    - PNG（发票图）：优先 optimize + 调色板无损/高保真压缩 -> 仍超限则等比温和缩边，确保文字清晰。
    """
    orig_bytes = img_path.stat().st_size
    if not max_mb or max_mb <= 0:
        return {"path": str(img_path), "orig_bytes": orig_bytes, "final_bytes": orig_bytes, "compressed": False}

    limit_bytes = int(max_mb * 1024 * 1024)
    if orig_bytes <= limit_bytes and not force_jpeg:
        return {"path": str(img_path), "orig_bytes": orig_bytes, "final_bytes": orig_bytes, "compressed": False}

    suffix = ".jpg" if force_jpeg else img_path.suffix.lower()
    with Image.open(img_path) as raw_im:
        im = ImageOps.exif_transpose(raw_im)
        if suffix in (".jpg", ".jpeg"):
            if im.mode not in ("RGB", "L"):
                im = im.convert("RGB")
            cur_im = im
            # 最多缩边 6 轮，每轮内二分寻找最高可用质量
            for _ in range(7):
                lo, hi = 55, 92
                best_bytes = None
                while lo <= hi:
                    mid = (lo + hi) // 2
                    buf = __import__("io").BytesIO()
                    cur_im.save(buf, format="JPEG", quality=mid, optimize=True, progressive=True)
                    data = buf.getvalue()
                    if len(data) <= limit_bytes:
                        best_bytes = data
                        lo = mid + 1
                    else:
                        hi = mid - 1
                if best_bytes is not None:
                    img_path.write_bytes(best_bytes)
                    return {"path": str(img_path), "orig_bytes": orig_bytes, "final_bytes": len(best_bytes), "compressed": True}
                # 质量降到 55 仍超限，等比缩放长边至 0.82
                nw, nh = max(600, int(cur_im.width * 0.82)), max(600, int(cur_im.height * 0.82))
                if (nw, nh) == cur_im.size:
                    break
                cur_im = cur_im.resize((nw, nh), Image.Resampling.LANCZOS)
            # 兜底写出当前最小版本
            buf = __import__("io").BytesIO()
            cur_im.save(buf, format="JPEG", quality=55, optimize=True)
            data = buf.getvalue()
            img_path.write_bytes(data)
            return {"path": str(img_path), "orig_bytes": orig_bytes, "final_bytes": len(data), "compressed": True}

        # PNG（主要用于发票高清图：先 optimize -> 再 256 色自适应调色板 -> 仍超限再温和缩边）
        cur_im = im.convert("RGB") if im.mode in ("RGBA", "CMYK", "P") else im
        for step in range(6):
            # 1) 直接 optimize
            buf = __import__("io").BytesIO()
            cur_im.save(buf, format="PNG", optimize=True, compress_level=9)
            data = buf.getvalue()
            if len(data) <= limit_bytes:
                img_path.write_bytes(data)
                return {"path": str(img_path), "orig_bytes": orig_bytes, "final_bytes": len(data), "compressed": True}
            # 2) 自适应调色板量化（对红章+白底+黑字发票体积缩小极明显且文字锐利）
            q_im = cur_im.convert("P", palette=Image.Palette.ADAPTIVE, colors=128)
            buf2 = __import__("io").BytesIO()
            q_im.save(buf2, format="PNG", optimize=True, compress_level=9)
            data2 = buf2.getvalue()
            if len(data2) <= limit_bytes:
                img_path.write_bytes(data2)
                return {"path": str(img_path), "orig_bytes": orig_bytes, "final_bytes": len(data2), "compressed": True}
            # 3) 温和缩边
            nw, nh = max(900, int(cur_im.width * 0.85)), max(600, int(cur_im.height * 0.85))
            if (nw, nh) == cur_im.size:
                img_path.write_bytes(data2 if len(data2) < len(data) else data)
                return {"path": str(img_path), "orig_bytes": orig_bytes, "final_bytes": min(len(data2), len(data)), "compressed": True}
            cur_im = cur_im.resize((nw, nh), Image.Resampling.LANCZOS)

        buf = __import__("io").BytesIO()
        cur_im.convert("P", palette=Image.Palette.ADAPTIVE, colors=128).save(buf, format="PNG", optimize=True, compress_level=9)
        data = buf.getvalue()
        img_path.write_bytes(data)
        return {"path": str(img_path), "orig_bytes": orig_bytes, "final_bytes": len(data), "compressed": True}


def compress_folder_images(folder: Path, max_mb: float) -> dict[str, Any]:
    """将指定文件夹中所有超过 max_mb 的发票 PNG 和实物 JPG 批量压缩至上限以内。"""
    if not folder.is_dir() or not max_mb or max_mb <= 0:
        return {"checked": 0, "compressed": 0, "saved_bytes": 0}
    checked = 0
    compressed = 0
    saved = 0
    for p in sorted(folder.iterdir()):
        if not p.is_file() or p.suffix.lower() not in IMAGE_EXTS:
            continue
        checked += 1
        r = compress_image_to_limit(p, max_mb=max_mb)
        if r["compressed"]:
            compressed += 1
            saved += max(0, r["orig_bytes"] - r["final_bytes"])
    return {"checked": checked, "compressed": compressed, "saved_bytes": saved}


def pair_physical_photo(
    invoice_path: Path,
    photo_path: Path,
    max_mb: float = 0.0,
    move_source: bool = False,
) -> Path:
    """
    将实物照片按对应发票命名规范保存为 <序号>-<金额>-实物.jpg；
    若同一张发票已存在实物照，则自动递增命名为 <序号>-<金额>-实物-2.jpg、-3.jpg，绝不覆盖。
    """
    inv = Path(invoice_path).resolve()
    src = Path(photo_path).resolve()
    m = STD_NAME_RE.match(inv.stem)
    if not m:
        raise ValueError(f"发票文件名不符合标准格式: {inv.name}")

    base = f"{m.group('seq')}-{m.group('amount')}-实物"
    target = inv.parent / f"{base}.jpg"
    idx = 2
    while target.exists():
        target = inv.parent / f"{base}-{idx}.jpg"
        idx += 1

    with Image.open(src) as raw_im:
        im = ImageOps.exif_transpose(raw_im)
        if im.mode != "RGB":
            im = im.convert("RGB")
        im.save(target, format="JPEG", quality=92, optimize=True, progressive=True)

    if max_mb and max_mb > 0:
        compress_image_to_limit(target, max_mb=max_mb, force_jpeg=True)

    if move_source and src != target and src.exists():
        try:
            src.unlink()
        except OSError:
            pass
    return target


def render_pdf_to_pngs(
    pdf_path: Path,
    out_dir: Path,
    base_stem: str,
    pages: int,
    dpi: int = DEFAULT_DPI,
    max_mb: float = 0.0,
) -> list[Path]:
    pdftoppm = find_pdftoppm()
    out_dir.mkdir(parents=True, exist_ok=True)
    generated: list[Path] = []
    for pno in range(1, pages + 1):
        suffix = f"-{pno:02d}" if pages > 1 else ""
        # 注意：绝不能用 Path.with_suffix，因为 base_stem 里自带小数点（如 37-18.00）
        prefix = str(out_dir / f"{base_stem}{suffix}")
        target = Path(f"{prefix}.png")
        if target.exists():
            raise FileExistsError(f"目标文件已存在，拒绝覆盖: {target}")
        subprocess.run(
            [pdftoppm, "-png", "-r", str(dpi), "-f", str(pno), "-l", str(pno), "-singlefile", str(pdf_path), prefix],
            check=True,
            capture_output=True,
        )
        if not target.is_file() or target.stat().st_size < 1000:
            raise RuntimeError(f"渲染输出异常: {target}")
        with Image.open(target) as im:
            im.verify()
        if max_mb and max_mb > 0:
            compress_image_to_limit(target, max_mb=max_mb)
        generated.append(target)
    return generated


def _state_file_for(batch_root: Path) -> Path:
    """将元数据集中保存在 ~/.invoicetidy/batches/ 下，确保用户发票目录 100% 零杂文件。"""
    key = hashlib.sha256(str(batch_root.resolve()).lower().encode("utf-8")).hexdigest()[:16]
    return STATE_DIR / f"{key}.json"


def locate_batch_root(path: Path) -> Path:
    """从给定目录向上查找已登记的批次根目录；找不到则返回原目录。"""
    cur = path.resolve()
    for p in [cur, *cur.parents]:
        if _state_file_for(p).is_file() or (p / META_FILENAME).is_file():
            return p
        if p.parent == p:
            break
    return cur


def scan_existing_batch(batch_root: Path) -> dict[str, Any]:
    """
    递归扫描整个项目根目录（含所有子目录），计算真实的全局 max_seq、已存在序号集合、
    合并外部状态库中的发票号和 SHA-256（不在用户目录内生成任何 json 杂文件）。
    """
    batch_root = batch_root.resolve()
    state_path = _state_file_for(batch_root)
    legacy_meta_path = batch_root / META_FILENAME
    if state_path.is_file():
        meta = json.loads(state_path.read_text(encoding="utf-8"))
    elif legacy_meta_path.is_file():
        meta = json.loads(legacy_meta_path.read_text(encoding="utf-8"))
    else:
        meta = {
            "batch_name": batch_root.name,
            "batch_root": str(batch_root),
            "created_at": datetime.now().strftime("%Y-%m-%d"),
            "max_seq": 0,
            "invoices": {},
            "hashes": {},
        }

    meta.setdefault("invoices", {})
    meta.setdefault("hashes", {})

    disk_seqs: dict[int, list[dict[str, str]]] = {}
    max_disk_seq = 0
    ignored_dirs = {"重复发票", "待人工核对", "原始PDF", "核算资料"}

    for p in batch_root.rglob("*"):
        if not p.is_file():
            continue
        rel_parts = p.relative_to(batch_root).parts
        if any(part in ignored_dirs for part in rel_parts):
            continue
        if p.suffix.lower() not in IMAGE_EXTS:
            continue
        m = STD_NAME_RE.match(p.stem)
        if not m:
            continue
        seq = int(m.group("seq"))
        amt = m.group("amount")
        tag = m.group("tag") or ""
        if seq > max_disk_seq:
            max_disk_seq = seq
        disk_seqs.setdefault(seq, []).append({
            "file": str(p.relative_to(batch_root)).replace("\\", "/"),
            "amount": amt,
            "tag": tag,
        })

    # 合并磁盘最大号与元数据最大号，确保手工放进去的文件也绝不撞号
    global_max_seq = max(int(meta.get("max_seq", 0)), max_disk_seq)
    meta["max_seq"] = global_max_seq

    # 计算总金额（按每个序号取第一张发票图的金额，不含纯实物照重复计）
    total = Decimal("0.00")
    invoice_count = 0
    missing_seqs = []
    if max_disk_seq > 0:
        for s in range(1, max_disk_seq + 1):
            entries = disk_seqs.get(s)
            if not entries:
                missing_seqs.append(s)
                continue
            inv_entries = [e for e in entries if not str(e["tag"]).startswith("实物")]
            chosen = inv_entries[0] if inv_entries else entries[0]
            try:
                total += Decimal(chosen["amount"])
                invoice_count += 1
            except InvalidOperation:
                pass

    return {
        "batch_root": str(batch_root),
        "meta_exists": state_path.is_file() or legacy_meta_path.is_file(),
        "global_max_seq": global_max_seq,
        "invoice_count": invoice_count,
        "total_amount": fmt_amount(total),
        "missing_seqs": missing_seqs,
        "disk_seqs": disk_seqs,
        "meta": meta,
    }


def save_meta(batch_root: Path, meta: dict[str, Any]) -> None:
    STATE_DIR.mkdir(parents=True, exist_ok=True)
    meta["batch_root"] = str(batch_root.resolve())
    meta["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _state_file_for(batch_root).write_text(
        json.dumps(meta, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def migrate_meta_root(old_root: Path, new_root: Path, meta: dict[str, Any]) -> None:
    """批次目录重命名（如拼接总金额）后，同步迁移外部状态账本，确保后续查重 100% 命中。"""
    old_state = _state_file_for(old_root)
    save_meta(new_root, meta)
    if old_state.is_file() and old_state != _state_file_for(new_root):
        try:
            old_state.unlink()
        except OSError:
            pass


def write_batch_csv(out_dir: Path, rows: list[dict[str, Any]]) -> Path:
    csv_path = out_dir / CSV_FILENAME
    exists = csv_path.is_file()
    fieldnames = ["序号", "所属目录", "开票日期", "价税合计", "发票号码", "销售方", "项目摘要", "输出文件", "源文件"]
    with csv_path.open("a" if exists else "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        if not exists:
            writer.writeheader()
        for r in rows:
            writer.writerow(r)
    return csv_path


def collect_input_files(inputs: list[str]) -> list[Path]:
    files: list[Path] = []
    seen: set[Path] = set()
    for raw in inputs:
        p = Path(raw).resolve()
        if not p.exists():
            continue
        if p.is_file():
            if p.suffix.lower() in (PDF_EXTS | IMAGE_EXTS) and p not in seen:
                seen.add(p)
                files.append(p)
        elif p.is_dir():
            for child in sorted(p.rglob("*")):
                if child.is_file() and child.suffix.lower() in (PDF_EXTS | IMAGE_EXTS) and child not in seen:
                    seen.add(child)
                    files.append(child)
    return files


def guess_next_sub_dir_name(batch_root: Path) -> str:
    """根据已有 '第X次发票发送*' 文件夹，自动推算下一个子文件夹名称。"""
    max_n = 1
    cn_to_num = {v: k for k, v in SUB_BATCH_CN_NUM.items()}
    for d in batch_root.iterdir():
        if not d.is_dir():
            continue
        m = re.match(r"^第([一二三四五六七八九十\d]+)次发票发送", d.name)
        if m:
            tok = m.group(1)
            n = int(tok) if tok.isdigit() else cn_to_num.get(tok, 1)
            if n > max_n:
                max_n = n
    next_n = max_n + 1
    cn = SUB_BATCH_CN_NUM.get(next_n, str(next_n))
    return f"第{cn}次发票发送"


def process_files_into_batch(
    batch_root: Path,
    out_dir: Path,
    input_files: list[Path],
    meta: dict[str, Any],
    start_seq: int,
    dpi: int = DEFAULT_DPI,
    keep_order: bool = False,
    archive_pdf: bool = False,
    move_images: bool = False,
    write_csv: bool = False,
    max_mb: float = 0.0,
) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    parsed_list: list[ParsedInvoice] = []
    for f in input_files:
        if f.suffix.lower() in PDF_EXTS:
            parsed_list.append(parse_pdf_invoice(f))
        else:
            parsed_list.append(try_ocr_image_invoice(f))

    if not keep_order:
        parsed_list.sort(key=lambda x: (x.date or "9999-99-99", x.invoice_no or "z", Path(x.source_path).name))

    cur_seq = start_seq
    added: list[dict[str, Any]] = []
    duplicates: list[dict[str, Any]] = []
    manual_review: list[dict[str, Any]] = []
    csv_rows: list[dict[str, Any]] = []
    added_total = Decimal("0.00")

    known_inv_nos: dict[str, Any] = meta.setdefault("invoices", {})
    known_hashes: dict[str, Any] = meta.setdefault("hashes", {})

    for item in parsed_list:
        src = Path(item.source_path)

        # 1. 无法识别金额 -> 放入 待人工核对/
        if item.amount is None:
            review_dir = out_dir / "待人工核对"
            review_dir.mkdir(parents=True, exist_ok=True)
            dst = review_dir / src.name
            if not dst.exists():
                shutil.copy2(src, dst)
            manual_review.append({
                "source": str(src),
                "saved_to": str(dst),
                "reason": item.error or "未能识别金额",
            })
            continue

        # 2. 全局查重（优先 20 位发票号，其次文件 SHA-256）
        dup_reason = ""
        existing_ref = None
        if item.invoice_no and item.invoice_no in known_inv_nos:
            dup_reason = f"发票号码 {item.invoice_no} 已存在"
            existing_ref = known_inv_nos[item.invoice_no]
        elif item.sha256 in known_hashes:
            dup_reason = "文件内容与已有发票完全相同"
            existing_ref = known_hashes[item.sha256]

        if dup_reason:
            dup_dir = out_dir / "重复发票"
            dup_dir.mkdir(parents=True, exist_ok=True)
            dst = dup_dir / src.name
            if not dst.exists():
                shutil.copy2(src, dst)
            duplicates.append({
                "source": str(src),
                "saved_to": str(dst),
                "invoice_no": item.invoice_no,
                "amount": item.amount,
                "reason": dup_reason,
                "existing": existing_ref,
            })
            continue

        # 3. 分配新序号并生成高清 PNG
        seq = cur_seq
        cur_seq += 1
        base_stem = f"{seq}-{item.amount}"

        if item.file_type == "pdf":
            outputs = render_pdf_to_pngs(src, out_dir, base_stem, item.pages, dpi=dpi, max_mb=max_mb)
            if archive_pdf:
                arch_dir = batch_root / "原始PDF"
                arch_dir.mkdir(parents=True, exist_ok=True)
                arch_dst = arch_dir / f"{base_stem}.pdf"
                if not arch_dst.exists():
                    shutil.copy2(src, arch_dst)
        else:
            dst = out_dir / f"{base_stem}.png"
            if dst.exists():
                raise FileExistsError(f"目标文件已存在: {dst}")
            with Image.open(src) as im:
                im.save(dst, format="PNG")
            if max_mb and max_mb > 0:
                compress_image_to_limit(dst, max_mb=max_mb)
            if move_images and src.resolve() != dst.resolve():
                src.unlink()
            outputs = [dst]

        rel_first = str(outputs[0].relative_to(batch_root)).replace("\\", "/")
        record = {
            "seq": seq,
            "amount": item.amount,
            "invoice_no": item.invoice_no,
            "date": item.date,
            "seller": item.seller,
            "item_summary": item.item_summary,
            "file": rel_first,
            "outputs": [str(p) for p in outputs],
            "source": str(src),
        }
        added.append(record)
        added_total += Decimal(item.amount)

        if item.invoice_no:
            known_inv_nos[item.invoice_no] = {
                "seq": seq,
                "amount": item.amount,
                "file": rel_first,
                "date": item.date,
                "seller": item.seller,
                "item": item.item_summary,
            }
        known_hashes[item.sha256] = {"seq": seq, "file": rel_first}
        meta["max_seq"] = max(int(meta.get("max_seq", 0)), seq)

        csv_rows.append({
            "序号": seq,
            "所属目录": str(out_dir.relative_to(batch_root)).replace("\\", "/") if out_dir != batch_root else ".",
            "开票日期": item.date,
            "价税合计": item.amount,
            "发票号码": item.invoice_no,
            "销售方": item.seller,
            "项目摘要": item.item_summary,
            "输出文件": ", ".join(p.name for p in outputs),
            "源文件": src.name,
        })

    csv_path = write_batch_csv(out_dir, csv_rows) if (write_csv and csv_rows) else None
    save_meta(batch_root, meta)

    return {
        "batch_root": str(batch_root),
        "out_dir": str(out_dir),
        "added_count": len(added),
        "added_total": fmt_amount(added_total),
        "new_max_seq": meta["max_seq"],
        "duplicate_count": len(duplicates),
        "manual_review_count": len(manual_review),
        "csv_path": str(csv_path) if csv_path else None,
        "added": added,
        "duplicates": duplicates,
        "manual_review": manual_review,
    }


def cmd_new_batch(args: argparse.Namespace) -> int:
    files = collect_input_files(args.inputs)
    if not files:
        print("错误：未找到可处理的 PDF 或图片文件。", file=sys.stderr)
        return 1

    out_parent = Path(args.out_parent).resolve()
    out_parent.mkdir(parents=True, exist_ok=True)
    raw_name = (args.name or datetime.now().strftime("%Y-%m-%d_发票整理")).strip()
    batch_root = out_parent / raw_name
    if batch_root.exists() and any(batch_root.iterdir()):
        # 若同名目录非空，自动加时间戳避免误覆盖
        batch_root = out_parent / f"{raw_name}_{datetime.now().strftime('%H%M%S')}"
    batch_root.mkdir(parents=True, exist_ok=True)

    meta = {
        "batch_name": raw_name,
        "created_at": datetime.now().strftime("%Y-%m-%d"),
        "max_seq": 0,
        "invoices": {},
        "hashes": {},
    }

    res = process_files_into_batch(
        batch_root=batch_root,
        out_dir=batch_root,
        input_files=files,
        meta=meta,
        start_seq=1,
        dpi=args.dpi,
        keep_order=args.keep_order,
        archive_pdf=args.archive_pdf,
        max_mb=getattr(args, "max_mb", 0.0),
    )

    # 可选：把本批总金额附加到新建目录名后（如 十二月物资验收-359.55）
    if args.append_total_to_dir and res["added_count"] > 0:
        amt_tag = fmt_dir_amount(Decimal(res["added_total"]))
        new_root = batch_root.with_name(f"{batch_root.name}-{amt_tag}")
        if not new_root.exists():
            batch_root.rename(new_root)
            migrate_meta_root(batch_root, new_root, meta)
            res["batch_root"] = str(new_root)
            res["out_dir"] = str(new_root)
            if res["csv_path"]:
                res["csv_path"] = str(new_root / CSV_FILENAME)

    emit_result(res, args.json)
    return 0


def cmd_append(args: argparse.Namespace) -> int:
    files = collect_input_files(args.inputs)
    if not files:
        print("错误：未找到可处理的 PDF 或图片文件。", file=sys.stderr)
        return 1

    batch_root = locate_batch_root(Path(args.batch_root))
    if not batch_root.is_dir():
        print(f"错误：批次根目录不存在: {batch_root}", file=sys.stderr)
        return 1

    scan = scan_existing_batch(batch_root)
    meta = scan["meta"]
    start_seq = scan["global_max_seq"] + 1

    if args.auto_sub_dir:
        sub_name = guess_next_sub_dir_name(batch_root)
        out_dir = batch_root / sub_name
    elif args.sub_dir:
        out_dir = batch_root / args.sub_dir.strip()
    else:
        out_dir = batch_root

    res = process_files_into_batch(
        batch_root=batch_root,
        out_dir=out_dir,
        input_files=files,
        meta=meta,
        start_seq=start_seq,
        dpi=args.dpi,
        keep_order=args.keep_order,
        archive_pdf=args.archive_pdf,
        max_mb=getattr(args, "max_mb", 0.0),
    )
    res["previous_max_seq"] = scan["global_max_seq"]

    if args.append_total_to_dir and out_dir != batch_root and res["added_count"] > 0 and not re.search(r"-\d+(?:\.\d+)?$", out_dir.name):
        amt_tag = fmt_dir_amount(Decimal(res["added_total"]))
        new_sub = out_dir.with_name(f"{out_dir.name}-{amt_tag}")
        if not new_sub.exists():
            out_dir.rename(new_sub)
            res["out_dir"] = str(new_sub)
            if res["csv_path"]:
                res["csv_path"] = str(new_sub / CSV_FILENAME)
            # 同步更新 meta 里的相对路径
            old_prefix = f"{out_dir.name}/"
            new_prefix = f"{new_sub.name}/"
            for rec in meta.get("invoices", {}).values():
                if isinstance(rec, dict) and str(rec.get("file", "")).startswith(old_prefix):
                    rec["file"] = new_prefix + rec["file"][len(old_prefix):]
            save_meta(batch_root, meta)

    emit_result(res, args.json)
    return 0


def cmd_add_image(args: argparse.Namespace) -> int:
    """供 AI 视觉识别图片发票后调用，统一走全局编号、查重和记账。"""
    src = Path(args.file).resolve()
    if not src.is_file():
        print(f"错误：图片不存在: {src}", file=sys.stderr)
        return 1

    batch_root = locate_batch_root(Path(args.batch_root))
    batch_root.mkdir(parents=True, exist_ok=True)
    scan = scan_existing_batch(batch_root)
    meta = scan["meta"]

    out_dir = (batch_root / args.sub_dir.strip()) if args.sub_dir else batch_root
    out_dir.mkdir(parents=True, exist_ok=True)

    amt_str = fmt_amount(Decimal(args.amount))
    inv_no = (args.invoice_no or "").strip()
    digest = sha256_file(src)

    known_inv_nos = meta.setdefault("invoices", {})
    known_hashes = meta.setdefault("hashes", {})

    if inv_no and inv_no in known_inv_nos:
        res = {"status": "duplicate", "reason": f"发票号码 {inv_no} 已存在", "existing": known_inv_nos[inv_no]}
        emit_result(res, args.json)
        return 2
    if digest in known_hashes:
        res = {"status": "duplicate", "reason": "文件哈希已存在", "existing": known_hashes[digest]}
        emit_result(res, args.json)
        return 2

    seq = scan["global_max_seq"] + 1
    dst = out_dir / f"{seq}-{amt_str}.png"
    if dst.exists():
        print(f"错误：目标文件已存在: {dst}", file=sys.stderr)
        return 1

    with Image.open(src) as im:
        im.save(dst, format="PNG")
    if args.move and src.resolve() != dst.resolve():
        src.unlink()

    rel_file = str(dst.relative_to(batch_root)).replace("\\", "/")
    if inv_no:
        known_inv_nos[inv_no] = {
            "seq": seq, "amount": amt_str, "file": rel_file,
            "date": args.date or "", "seller": args.seller or "", "item": args.item or "",
        }
    known_hashes[digest] = {"seq": seq, "file": rel_file}
    meta["max_seq"] = seq
    save_meta(batch_root, meta)

    write_batch_csv(out_dir, [{
        "序号": seq,
        "所属目录": str(out_dir.relative_to(batch_root)).replace("\\", "/") if out_dir != batch_root else ".",
        "开票日期": args.date or "",
        "价税合计": amt_str,
        "发票号码": inv_no,
        "销售方": args.seller or "",
        "项目摘要": args.item or "",
        "输出文件": dst.name,
        "源文件": src.name,
    }])

    res = {
        "status": "added",
        "seq": seq,
        "amount": amt_str,
        "output": str(dst),
        "new_max_seq": seq,
    }
    emit_result(res, args.json)
    return 0


def cmd_audit(args: argparse.Namespace) -> int:
    batch_root = locate_batch_root(Path(args.batch_root))
    if not batch_root.is_dir():
        print(f"错误：目录不存在: {batch_root}", file=sys.stderr)
        return 1
    scan = scan_existing_batch(batch_root)
    if args.init_meta:
        save_meta(batch_root, scan["meta"])
        scan["meta_initialized"] = True
    out = {k: v for k, v in scan.items() if k not in ("disk_seqs", "meta")}
    out["known_invoice_nos_count"] = len(scan["meta"].get("invoices", {}))
    emit_result(out, args.json)
    return 0


def cmd_list_batches(args: argparse.Namespace) -> int:
    parent = Path(args.parent).resolve()
    if not parent.is_dir():
        return 1
    ignored = {"原始PDF", "核算资料", "outputs"}
    dirs = [d for d in parent.iterdir() if d.is_dir() and d.name not in ignored]
    dirs.sort(key=lambda d: d.stat().st_mtime, reverse=True)
    items = []
    for d in dirs[: args.limit]:
        scan = scan_existing_batch(d)
        items.append({
            "name": d.name,
            "path": str(d),
            "max_seq": scan["global_max_seq"],
            "invoice_count": scan["invoice_count"],
            "total_amount": scan["total_amount"],
        })
    if args.json:
        print(json.dumps(items, ensure_ascii=False, indent=2))
    else:
        for i, it in enumerate(items, 1):
            print(f"{i}|{it['name']}|{it['max_seq']}|{it['total_amount']}|{it['path']}")
    return 0


def emit_result(res: dict[str, Any], as_json: bool) -> None:
    if as_json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return
    print("========================================")
    if "added_count" in res:
        print(f"项目根目录 : {res['batch_root']}")
        print(f"本次输出目录: {res['out_dir']}")
        if "previous_max_seq" in res:
            print(f"沿用全局最大号: {res['previous_max_seq']} -> 续编至 {res['new_max_seq']}")
        else:
            print(f"新批次编号 : 1 -> {res['new_max_seq']}")
        print(f"成功转换   : {res['added_count']} 张，小计 ¥{res['added_total']}")
        for r in res.get("added", []):
            print(f"  + {Path(r['outputs'][0]).name:18s} | {r['date'] or '未知日期'} | ¥{r['amount']} | {r['item_summary'] or r['seller']}")
        if res.get("duplicate_count"):
            print(f"拦截重复   : {res['duplicate_count']} 张（已放入 重复发票/）")
            for d in res["duplicates"]:
                print(f"  ! {Path(d['source']).name} -> {d['reason']}")
        if res.get("manual_review_count"):
            print(f"待人工核对 : {res['manual_review_count']} 张（已放入 待人工核对/）")
            for m in res["manual_review"]:
                print(f"  ? {Path(m['source']).name} -> {m['reason']}")
        if res.get("csv_path"):
            print(f"明细汇总表 : {res['csv_path']}")
    else:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    print("========================================")


def cmd_interactive_new(args: argparse.Namespace) -> int:
    print("============================================================")
    print("  【新批次发票整理（从 1 开始编号）】")
    print(f"  输出父目录：{args.out_parent}")
    print("============================================================")
    if not args.inputs:
        print("  用法：直接把一张或多张发票 PDF（或整个文件夹）拖到本图标上松手！")
        return 0
    print(f"  已拖入 {len(args.inputs)} 个路径。")
    try:
        name = input("请输入新批次名称（直接回车默认使用今天日期）: ").strip()
    except EOFError:
        name = ""
    ns = argparse.Namespace(
        out_parent=args.out_parent,
        name=name,
        inputs=args.inputs,
        dpi=DEFAULT_DPI,
        keep_order=False,
        archive_pdf=False,
        append_total_to_dir=True,
        json=False,
    )
    return cmd_new_batch(ns)


def cmd_interactive_append(args: argparse.Namespace) -> int:
    print("============================================================")
    print("  【同批次追加发票（沿所属项目全局最大号续编）】")
    print("============================================================")
    if not args.inputs:
        print("  用法：直接把补交的发票 PDF（或文件夹）拖到本图标上松手！")
        return 0

    parent = Path(args.out_parent).resolve()
    ignored = {"原始PDF", "核算资料", "outputs"}
    dirs = [d for d in parent.iterdir() if d.is_dir() and d.name not in ignored] if parent.is_dir() else []
    dirs.sort(key=lambda d: d.stat().st_mtime, reverse=True)
    dirs = dirs[:8]
    if not dirs:
        print(f"未在 {parent} 下找到已有批次，请先使用“1-新批次整理”。")
        return 1

    print("  最近的采购批次项目：")
    scans = []
    for idx, d in enumerate(dirs, 1):
        sc = scan_existing_batch(d)
        scans.append((d, sc))
        print(f"    [{idx}] {d.name}   (当前最大号: {sc['global_max_seq']}, 已计总额: ¥{sc['total_amount']})")

    print()
    try:
        raw_choice = input("请选择要追加的项目编号（直接回车默认选 [1]）: ").strip()
    except EOFError:
        raw_choice = "1"
    if not raw_choice:
        raw_choice = "1"
    if not raw_choice.isdigit() or not (1 <= int(raw_choice) <= len(scans)):
        print("输入编号无效，已取消。")
        return 1

    target_dir, target_scan = scans[int(raw_choice) - 1]
    print(f"  已选定项目：{target_dir.name}（将沿全局最大号 {target_scan['global_max_seq']} 之后续编）")
    print()
    print("  子文件夹选项：")
    print("    - 直接回车：自动新建下一个“第N次发票发送”子文件夹")
    print("    - 输入名称（如 第三次发票发送）：放入指定子文件夹")
    print("    - 输入 . ：直接放入项目根目录")
    try:
        sub_raw = input("请输入子文件夹名称（回车自动顺延第N次）: ").strip()
    except EOFError:
        sub_raw = ""

    ns = argparse.Namespace(
        batch_root=str(target_dir),
        sub_dir="" if sub_raw in ("", ".") else sub_raw,
        auto_sub_dir=(sub_raw == ""),
        inputs=args.inputs,
        dpi=DEFAULT_DPI,
        keep_order=False,
        archive_pdf=False,
        append_total_to_dir=(sub_raw == ""),
        json=False,
    )
    return cmd_append(ns)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="发票自动整理统一 CLI 引擎")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_new = sub.add_parser("new-batch", help="新采购批次整理（从 1 开始编号）")
    p_new.add_argument("--out-parent", required=True, help="输出父目录")
    p_new.add_argument("--name", default="", help="新建批次目录名（默认当天日期）")
    p_new.add_argument("--inputs", nargs="+", required=True, help="输入的 PDF/图片/文件夹")
    p_new.add_argument("--dpi", type=int, default=DEFAULT_DPI)
    p_new.add_argument("--max-mb", type=float, default=0.0, help="单张图片体积上限(MB)，0表示不限制")
    p_new.add_argument("--keep-order", action="store_true", help="按传入顺序编号（默认按开票日期排序）")
    p_new.add_argument("--archive-pdf", action="store_true", help="将原 PDF 复制归档到 原始PDF/")
    p_new.add_argument("--append-total-to-dir", action="store_true", help="在新建目录名末尾拼接总金额")
    p_new.add_argument("--json", action="store_true")
    p_new.set_defaults(func=cmd_new_batch)

    p_app = sub.add_parser("append", help="同批次补交发票（沿整个项目全局最大号续编）")
    p_app.add_argument("--batch-root", required=True, help="所属采购批次根目录")
    p_app.add_argument("--sub-dir", default="", help="目标子目录名（如 第四次发票发送）")
    p_app.add_argument("--auto-sub-dir", action="store_true", help="自动按 第N次发票发送 递增建子目录")
    p_app.add_argument("--inputs", nargs="+", required=True, help="输入的 PDF/图片/文件夹")
    p_app.add_argument("--dpi", type=int, default=DEFAULT_DPI)
    p_app.add_argument("--max-mb", type=float, default=0.0, help="单张图片体积上限(MB)，0表示不限制")
    p_app.add_argument("--keep-order", action="store_true")
    p_app.add_argument("--archive-pdf", action="store_true")
    p_app.add_argument("--append-total-to-dir", action="store_true")
    p_app.add_argument("--json", action="store_true")
    p_app.set_defaults(func=cmd_append)

    p_img = sub.add_parser("add-image", help="将 AI 视觉识别后的发票截图统一编号入库")
    p_img.add_argument("--batch-root", required=True)
    p_img.add_argument("--sub-dir", default="")
    p_img.add_argument("--file", required=True)
    p_img.add_argument("--amount", required=True)
    p_img.add_argument("--invoice-no", default="")
    p_img.add_argument("--date", default="")
    p_img.add_argument("--seller", default="")
    p_img.add_argument("--item", default="")
    p_img.add_argument("--move", action="store_true", help="转换后移除原截图")
    p_img.add_argument("--json", action="store_true")
    p_img.set_defaults(func=cmd_add_image)

    p_aud = sub.add_parser("audit", help="审计已有批次目录并输出全局最大号与总额")
    p_aud.add_argument("--batch-root", required=True)
    p_aud.add_argument("--init-meta", action="store_true", help="补建/刷新 .invoice-batch.json")
    p_aud.add_argument("--json", action="store_true")
    p_aud.set_defaults(func=cmd_audit)

    p_lst = sub.add_parser("list-batches", help="列出父目录下最近的批次目录")
    p_lst.add_argument("--parent", required=True)
    p_lst.add_argument("--limit", type=int, default=8)
    p_lst.add_argument("--json", action="store_true")
    p_lst.set_defaults(func=cmd_list_batches)

    p_in = sub.add_parser("interactive-new", help="桌面拖拽交互式新批次整理")
    p_in.add_argument("--out-parent", default=get_default_out_parent())
    p_in.add_argument("inputs", nargs="*")
    p_in.set_defaults(func=cmd_interactive_new)

    p_ia = sub.add_parser("interactive-append", help="桌面拖拽交互式同批次追加")
    p_ia.add_argument("--out-parent", default=get_default_out_parent())
    p_ia.add_argument("inputs", nargs="*")
    p_ia.set_defaults(func=cmd_interactive_append)

    return p


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
