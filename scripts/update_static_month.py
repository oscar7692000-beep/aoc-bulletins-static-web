# -*- coding: utf-8 -*-
"""
法務部矯正署彰化監獄戒護業務查詢系統（第二版・純網頁版）
116年起每月新增 Word (.doc/.docx) / 掃描公文 (.pdf/.jpg/.png) Python 只增不蓋累加匯入工具
- 同仁查詢端：100% 純靜態網頁（index.html），免 Python。
- 承辦人更新端：使用本 Python 腳本自動解析 Word / PDF / OCR 並累加寫入 custom-bulletins.js，
  永久保留 bulletins-data.js（100～115年12月）及先前已匯入月份。
"""
import json
import os
import re
import shutil
import struct
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
INBOX_DIR = os.path.join(BASE_DIR, "待匯入新宣達")
ARCHIVE_DIR = os.path.join(INBOX_DIR, "已匯入封存")
ATT_DIR = os.path.join(BASE_DIR, "attachments")
CUSTOM_JS = os.path.join(BASE_DIR, "custom-bulletins.js")

GROUPS = ["安全督導組", "綜合規劃組", "教化輔導組", "後勤資源組", "矯正醫療組"]

CHAPTER_RULES = [
    ("ch16", ["死刑"]),
    ("ch15", ["死亡", "相驗", "亡故", "病逝", "身亡"]),
    ("ch13", ["假釋", "假審會", "撤銷假釋"]),
    ("ch14", ["釋放", "更刑", "誤釋", "更生保護", "期滿出監", "接續執行"]),
    ("ch12", ["陳情", "申訴", "訴狀", "起訴", "行政訴訟", "國家賠償", "監察院", "投書"]),
    ("ch09", ["接見", "通信", "書信", "郵包", "家屬", "懇親", "遠距接見", "行動接見", "電話接見", "律師接見"]),
    ("ch10", ["保管", "保管金", "零用金", "財物", "遺留物", "匯入款"]),
    ("ch11", ["違規", "懲罰", "獎勵", "返家探視", "賠償", "和解", "記點"]),
    ("ch08", ["醫療", "健保", "傳染病", "結核病", "保外醫治", "愛滋", "HIV", "備用藥品", "藥品", "診間", "醫護", "看診", "衛生", "自殺防治", "自傷", "精神", "戒斷", "健康照護", "健康檢查", "吸菸", "吸菸區", "戒菸", "菸害"]),
    ("ch05", ["作業", "視同作業", "職業訓練", "職訓", "勞作金", "實習材料", "技能訓練", "工場"]),
    ("ch06", ["教化", "輔導", "文康", "書展", "圖書", "宗教", "處遇課程", "累進處遇", "家庭支持", "修復式司法", "性侵害", "家庭聯絡", "家庭聯繫", "受刑人教育", "收容人教育", "輔導教育", "高關懷家庭"]),
    ("ch07", ["給養", "飲食", "副食", "伙食", "合作社", "被服", "服制", "飲水", "購買", "主、副食品", "主副食品", "副食品", "進貨查驗", "食材"]),
    ("ch02", ["入監", "新收", "收監", "區隔調查", "接收", "施用毒品", "管理資訊系統", "和緩處遇", "作息處遇"]),
    ("ch03", ["監禁", "舍房", "獨居", "跨性別", "和室", "移監", "收容處所", "外役監", "遴選"]),
    ("ch04", ["戒護", "戒具", "手銬", "腳鐐", "聯鎖", "保護室", "鎮靜室", "器械", "警械", "安檢", "安全檢查", "違禁品", "毒品", "手機", "巡查", "巡邏", "監視", "監控", "外醫", "借提", "提訊", "解還", "應變", "脫逃", "暴行", "囚情", "囚情動態", "通報", "督勤", "督導查察", "實彈射擊", "機動勤務", "矯正戰技", "戰技手冊", "有異狀", "發病"]),
    ("ch01", ["總則", "訓練", "演習", "資安", "資訊安全", "個資", "專款", "經費", "採購", "聯絡", "銜牌", "勤務"]),
]


def classify_chapter(text: str, group: str = "") -> str:
    txt = text or ""
    if any(k in txt for k in ("督勤", "督導查察", "實彈射擊", "機動勤務", "矯正戰技", "戰技手冊", "有異狀", "發病", "囚情", "囚情動態")):
        return "ch04"
    if any(k in txt for k in ("保外醫治", "愛滋", "HIV", "健康照護", "吸菸", "戒菸", "菸害")):
        return "ch08"
    if any(k in txt for k in ("施用毒品", "和緩處遇", "作息處遇")):
        return "ch02"
    if any(k in txt for k in ("修復式司法", "性侵害", "家庭聯絡", "家庭聯繫", "受刑人教育", "高關懷家庭")):
        return "ch06"
    if any(k in txt for k in ("主、副食品", "主副食品", "副食品", "進貨查驗")):
        return "ch07"
    scores = {ch: sum(1 for kw in kws if kw in txt) for ch, kws in CHAPTER_RULES}
    scores = {k: v for k, v in scores.items() if v > 0}
    if scores:
        return max(scores.items(), key=lambda x: (x[1], x[0] != "ch01"))[0]
    return {"矯正醫療組": "ch08", "教化輔導組": "ch06", "後勤資源組": "ch07", "安全督導組": "ch04"}.get(group, "ch01")


def detect_group(filename: str, text: str) -> str:
    head = (filename or "") + " " + (text or "")[:250]
    for g in GROUPS:
        if g in head:
            return g
    return "安全督導組"


def extract_doc_numbers(text: str) -> str:
    norm = (text or "").translate(str.maketrans("０１２３４５６７８９", "0123456789"))
    found, seen = [], set()
    for m in re.findall(r"[\u4e00-\u9fff]{2,10}字第\s*\d{6,14}\s*號", norm):
        clean = re.sub(r"\s+", "", m)
        if clean not in seen:
            seen.add(clean)
            found.append(clean)
    return "、".join(found)


def make_title(text: str, fallback: str = "宣達事項") -> str:
    c = re.sub(r"\s+", " ", text or "").strip()
    first = re.split(r"[。；：\r\n]", c, maxsplit=1)[0].strip()
    if len(first) > 46:
        return first[:45] + "…"
    return first or fallback


def parse_ym(text: str):
    m = re.search(r"(\d{2,3})\s*年\s*(\d{1,2})\s*月", text or "")
    return (int(m.group(1)), int(m.group(2))) if m else (None, None)


def split_top_items(cell_text: str) -> list:
    t = (cell_text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not t or t in ("無", "無。", "本月份無宣達事項", "本月無宣達事項", "（無）", "(無)", "-"):
        return []
    blocks, curr = [], []
    pat = re.compile(r"^\s*([一二三四五六七八九十]{1,3})、\s*(.*)$")
    for line in t.split("\n"):
        s = line.strip()
        if not s:
            continue
        m = pat.match(s)
        if m:
            if curr:
                blocks.append("\n".join(curr).strip())
            curr = [m.group(2).strip() or s]
        else:
            curr.append(s)
    if curr:
        blocks.append("\n".join(curr).strip())
    return [b for b in blocks if b and b not in ("無", "無。")]


def read_docx_stdlib(docx_path: str):
    """純 Python 標準函式庫解析 .docx（零第三方套件，完全不需安裝 python-docx）"""
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(docx_path, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)

    def elem_text(el):
        lines = []
        for p in el.findall(".//w:p", ns):
            parts = [t.text for t in p.findall(".//w:t", ns) if t.text]
            if parts:
                lines.append("".join(parts))
        return "\n".join(lines).strip()

    paragraphs = []
    body = root.find("w:body", ns)
    if body is not None:
        for child in body:
            if child.tag.endswith("}p"):
                parts = [t.text for t in child.findall(".//w:t", ns) if t.text]
                if parts:
                    paragraphs.append("".join(parts).strip())

    tables = []
    for tbl in root.findall(".//w:tbl", ns):
        rows = []
        for tr in tbl.findall("./w:tr", ns):
            cells = [elem_text(tc) for tc in tr.findall("./w:tc", ns)]
            if cells:
                rows.append(cells)
        if rows:
            tables.append(rows)
    return paragraphs, tables


class _OleFileReader:
    """純 Python MS-CFB (OLE2) 讀取器，免安裝 Word / 第三方套件"""
    FREESECT = 0xFFFFFFFF
    ENDOFCHAIN = 0xFFFFFFFE

    def __init__(self, data: bytes):
        self.data = data
        if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            raise ValueError("非標準 MS-DOC OLE2 檔案格式")
        sector_shift = struct.unpack_from("<H", data, 0x1E)[0]
        self.sector_size = 1 << sector_shift
        mini_shift = struct.unpack_from("<H", data, 0x20)[0]
        self.mini_sector_size = 1 << mini_shift
        self.num_fat_sectors = struct.unpack_from("<I", data, 0x2C)[0]
        self.first_dir_sector = struct.unpack_from("<I", data, 0x30)[0]
        self.mini_cutoff = struct.unpack_from("<I", data, 0x38)[0]
        self.first_minifat_sector = struct.unpack_from("<I", data, 0x3C)[0]
        self.first_difat_sector = struct.unpack_from("<I", data, 0x44)[0]
        self.num_difat_sectors = struct.unpack_from("<I", data, 0x48)[0]

        difat = list(struct.unpack_from("<109I", data, 0x4C))
        difat_sec = self.first_difat_sector
        for _ in range(self.num_difat_sectors):
            if difat_sec in (self.FREESECT, self.ENDOFCHAIN):
                break
            off = self._sector_offset(difat_sec)
            entries = struct.unpack_from(f"<{self.sector_size // 4}I", data, off)
            difat.extend(entries[:-1])
            difat_sec = entries[-1]

        self.fat = []
        for s in difat[: self.num_fat_sectors]:
            if s in (self.FREESECT, self.ENDOFCHAIN):
                continue
            off = self._sector_offset(s)
            self.fat.extend(struct.unpack_from(f"<{self.sector_size // 4}I", data, off))

        dir_bytes = self._read_chain(self.first_dir_sector)
        self.entries = {}
        root_start = None
        root_size = 0
        for i in range(len(dir_bytes) // 128):
            e = dir_bytes[i * 128 : (i + 1) * 128]
            name_len = struct.unpack_from("<H", e, 0x40)[0]
            if name_len < 2 or name_len > 64:
                continue
            name = e[: name_len - 2].decode("utf-16le", errors="ignore")
            obj_type = e[0x42]
            start_sec = struct.unpack_from("<I", e, 0x74)[0]
            size = struct.unpack_from("<Q", e, 0x78)[0] & 0xFFFFFFFF
            if obj_type == 5:
                root_start, root_size = start_sec, size
            elif obj_type == 2:
                self.entries[name] = (start_sec, size)

        self.mini_stream = self._read_chain(root_start, root_size) if root_start is not None else b""
        self.minifat = []
        if self.first_minifat_sector not in (self.FREESECT, self.ENDOFCHAIN):
            mf_bytes = self._read_chain(self.first_minifat_sector)
            self.minifat = list(struct.unpack_from(f"<{len(mf_bytes) // 4}I", mf_bytes, 0))

    def _sector_offset(self, sec: int) -> int:
        return (sec + 1) * self.sector_size

    def _read_chain(self, start_sec: int, max_size: int = None) -> bytes:
        chunks = []
        sec = start_sec
        seen = set()
        while sec not in (self.FREESECT, self.ENDOFCHAIN) and sec not in seen and sec < len(self.fat):
            seen.add(sec)
            off = self._sector_offset(sec)
            chunks.append(self.data[off : off + self.sector_size])
            sec = self.fat[sec]
        raw = b"".join(chunks)
        return raw[:max_size] if max_size is not None else raw

    def read_stream(self, name: str) -> bytes:
        start_sec, size = self.entries[name]
        if size < self.mini_cutoff and self.mini_stream:
            chunks = []
            sec = start_sec
            seen = set()
            while sec not in (self.FREESECT, self.ENDOFCHAIN) and sec not in seen and sec < len(self.minifat):
                seen.add(sec)
                off = sec * self.mini_sector_size
                chunks.append(self.mini_stream[off : off + self.mini_sector_size])
                sec = self.minifat[sec]
            return b"".join(chunks)[:size]
        return self._read_chain(start_sec, size)


def _clean_word_field_codes(text: str) -> str:
    out, depth, in_result = [], 0, []
    for ch in text:
        if ch == "\x13":
            depth += 1
            in_result.append(False)
        elif ch == "\x14":
            if in_result:
                in_result[-1] = True
        elif ch == "\x15":
            if depth > 0:
                depth -= 1
                in_result.pop()
        else:
            if depth == 0 or (in_result and in_result[-1]):
                out.append(ch)
    return "".join(out)


def read_doc_stdlib(doc_path: str):
    """純 Python OLE2 Piece Table 解析 .doc（完全不需啟動 MS Word），回傳 (paragraphs, tables)"""
    with open(doc_path, "rb") as f:
        ole = _OleFileReader(f.read())
    word_doc = ole.read_stream("WordDocument")
    flags = struct.unpack_from("<H", word_doc, 0x000A)[0]
    table_name = "1Table" if (flags & 0x0200) else "0Table"
    table_stream = ole.read_stream(table_name)

    ccp_text = struct.unpack_from("<I", word_doc, 0x004C)[0]
    fc_clx = struct.unpack_from("<I", word_doc, 0x01A2)[0]
    lcb_clx = struct.unpack_from("<I", word_doc, 0x01A6)[0]

    clx = table_stream[fc_clx : fc_clx + lcb_clx]
    pos = 0
    while pos < len(clx):
        clxt = clx[pos]
        if clxt == 0x01:
            cb = struct.unpack_from("<H", clx, pos + 1)[0]
            pos += 3 + cb
        elif clxt == 0x02:
            lcb = struct.unpack_from("<I", clx, pos + 1)[0]
            plc = clx[pos + 5 : pos + 5 + lcb]
            break
        else:
            break
    else:
        raise ValueError("CLX 中找不到 Pcdt (Piece Table)")

    n = (len(plc) - 4) // 12
    cps = struct.unpack_from(f"<{n + 1}I", plc, 0)
    pcd_base = (n + 1) * 4
    pieces = []
    for i in range(n):
        char_count = cps[i + 1] - cps[i]
        if char_count <= 0:
            continue
        fc_val = struct.unpack_from("<I", plc, pcd_base + i * 8 + 2)[0]
        if fc_val & 0x40000000:
            byte_off = (fc_val & 0x3FFFFFFF) // 2
            chunk = word_doc[byte_off : byte_off + char_count].decode("cp1252", errors="ignore")
        else:
            byte_off = fc_val & 0x3FFFFFFF
            chunk = word_doc[byte_off : byte_off + char_count * 2].decode("utf-16le", errors="ignore")
        pieces.append(chunk)

    raw_text = "".join(pieces)
    if ccp_text > 0:
        raw_text = raw_text[:ccp_text]
    raw_text = _clean_word_field_codes(raw_text)

    tables = []
    if "\x07\x07" in raw_text:
        rows = []
        for raw_row in raw_text.split("\x07\x07"):
            cells = [c.replace("\r", "\n").replace("\x0b", "\n").strip() for c in raw_row.split("\x07")]
            if any(cells):
                rows.append(cells)
        if rows:
            tables.append(rows)

    plain = raw_text.replace("\x07", "\n").replace("\r", "\n").replace("\x0b", "\n")
    paragraphs = [re.sub(r"[\x00-\x1f]", "", ln).strip() for ln in plain.splitlines()]
    paragraphs = [p for p in paragraphs if p]
    return paragraphs, tables


def extract_pdf_or_ocr(file_path: str, ext: str) -> str:
    # 1. Try pure PDF text extraction first via pymupdf if installed
    if ext == ".pdf":
        try:
            import pymupdf
            doc = pymupdf.open(file_path)
            parts = []
            for i, page in enumerate(doc, 1):
                txt = page.get_text("text").strip()
                if txt:
                    parts.append(f"【第 {i} 頁】\n{txt}")
            doc.close()
            merged = "\n\n".join(parts)
            if len(re.findall(r"[\u4e00-\u9fff]", merged)) >= 20:
                return merged
        except Exception:
            pass
    # 2. Fallback to Windows 10/11 built-in zh-Hant-TW WinRT OCR via PowerShell
    ps_script = os.path.join(BASE_DIR, "scripts", "update_static_month.ps1")
    if os.path.exists(ps_script):
        fn_name = "Run-WinOcrPdf" if ext == ".pdf" else "Run-WinOcrImage"
        ps = f'''
$ErrorActionPreference = "SilentlyContinue"
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime]
$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{ $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and $_.IsGenericMethod }})[0]
function Await-Op($op, $resType) {{ $t = $asTask.MakeGenericMethod($resType).Invoke($null, @($op)); $t.Wait(); return $t.Result }}
$lang = [Windows.Globalization.Language]::new("zh-Hant-TW")
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
if (-not $engine) {{ $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }}
$file = Await-Op ([Windows.Storage.StorageFile]::GetFileFromPathAsync($env:OCR_TARGET)) ([Windows.Storage.StorageFile])
if ($env:OCR_EXT -eq ".pdf") {{
  $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
  $asTaskVoid = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{ $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and -not $_.IsGenericMethod }})[0]
  $pdf = Await-Op ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
  $out = @()
  for ($i=0; $i -lt [Math]::Min([int]$pdf.PageCount, 8); $i++) {{
    $p = $pdf.GetPage($i)
    $mem = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    $tv = $asTaskVoid.Invoke($null, @($p.RenderToStreamAsync($mem))); $tv.Wait(); $mem.Seek(0)
    $dec = Await-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($mem)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp = Await-Op ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $res = Await-Op ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
    if ($res.Text) {{ $out += "【第 $($i+1) 頁】`n$($res.Text)" }}
    $mem.Dispose(); $p.Dispose()
  }}
  [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
  Write-Output ($out -join "`n`n")
}} else {{
  $st = Await-Op ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
  $dec = Await-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($st)) ([Windows.Graphics.Imaging.BitmapDecoder])
  $bmp = Await-Op ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
  $res = Await-Op ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
  $st.Dispose()
  [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
  Write-Output $res.Text
}}
'''
        env = os.environ.copy()
        env["OCR_TARGET"] = os.path.abspath(file_path)
        env["OCR_EXT"] = ext
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], env=env, capture_output=True, text=True, encoding="utf-8", errors="ignore")
        if r.stdout.strip():
            return r.stdout.strip()
    return "（已掛載公文原檔，可於並排比對視窗檢視原件）"


def load_existing() -> list:
    if not os.path.exists(CUSTOM_JS):
        return []
    raw = open(CUSTOM_JS, "r", encoding="utf-8").read()
    items = []
    m = re.search(r"const\s+customItems\s*=\s*(\[[\s\S]*?\]);", raw)
    if m:
        try:
            items.extend(json.loads(m.group(1)))
        except Exception:
            pass
    # 相容讀取第一版 extraItems / legacyV1Items
    for var_name in ("extraItems", "legacyV1Items"):
        m_v1 = re.search(rf"const\s+{var_name}\s*=\s*(\[[\s\S]*?\]);", raw)
        if m_v1:
            try:
                for idx, it in enumerate(json.loads(m_v1.group(1)), 1):
                    if "group_name" in it:
                        items.append(it)
                    else:
                        yr, mo = int(it.get("year") or 0), int(it.get("month") or 0)
                        kws = it.get("keywords") or []
                        items.append({
                            "id": it.get("id") or (900000 + idx),
                            "group_name": it.get("group") or "安全督導組",
                            "roc_year": yr, "roc_month": mo,
                            "period_label": it.get("ymLabel") or (f"{yr}年{mo}月" if yr else ""),
                            "item_no": str(it.get("itemNo") or "1"),
                            "chapter_id": it.get("category") or "ch01",
                            "title": it.get("title") or "宣達事項",
                            "content": it.get("content") or "",
                            "doc_numbers": it.get("docRef") or "",
                            "tags": "、".join(kws) if isinstance(kws, list) else str(kws),
                            "source_file": "第一版匯入遷移",
                            "attachment_name": "", "attachment_path": "", "ocr_text": "", "attachments": [],
                        })
            except Exception:
                pass
    return items


def save_custom(items: list):
    js_out = f"""// 本檔存放「116年1月起每月新增匯入」的宣達事項（純網頁版累加檔，絕不覆蓋 bulletins-data.js 內 100-115年資料）
// 同時向下相容第一版格式 (extraItems / window.BULLETINS_DATA.items) 自動轉換載入至第二版
(function () {{
  const customItems = {json.dumps(items, ensure_ascii=False, indent=2)};
  const legacyV1Items = [];

  function normalizeFromV1(it, idx) {{
    if (it && it.group_name) return it;
    const yr = Number(it.year || 0);
    const mo = Number(it.month || 0);
    const kws = Array.isArray(it.keywords) ? it.keywords.join("、") : (it.keywords || "");
    return {{
      id: it.id || (900000 + idx),
      group_name: it.group || "安全督導組",
      roc_year: yr,
      roc_month: mo,
      period_label: it.ymLabel || (yr > 0 ? `${{yr}}年${{mo}}月` : ""),
      item_no: String(it.itemNo || "1"),
      chapter_id: it.category || "ch01",
      title: it.title || "宣達事項",
      content: it.content || "",
      doc_numbers: it.docRef || "",
      tags: kws,
      source_file: "第一版匯入遷移",
      attachment_name: "",
      attachment_path: "",
      ocr_text: "",
      attachments: [],
    }};
  }}

  const allExtra = customItems.concat(legacyV1Items.map(normalizeFromV1));
  if (window.BULLETINS_DATA && Array.isArray(window.BULLETINS_DATA.items) && window.BULLETINS_DATA.items.length) {{
    allExtra.push(...window.BULLETINS_DATA.items.map(normalizeFromV1));
  }}

  if (Array.isArray(window.STATIC_BULLETINS) && allExtra.length) {{
    const groupRank = {{ "安全督導組": 1, "綜合規劃組": 2, "教化輔導組": 3, "後勤資源組": 4, "矯正醫療組": 5 }};
    const seen = new Set(window.STATIC_BULLETINS.map((x) => `${{x.group_name}}|${{x.roc_year}}|${{x.roc_month}}|${{(x.content || "").slice(0, 50)}}`));
    const deduped = allExtra.filter((x) => {{
      const k = `${{x.group_name}}|${{x.roc_year}}|${{x.roc_month}}|${{(x.content || "").slice(0, 50)}}`;
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    }});
    const merged = deduped.concat(window.STATIC_BULLETINS);
    merged.sort((a, b) => {{
      if ((b.roc_year || 0) !== (a.roc_year || 0)) return (b.roc_year || 0) - (a.roc_year || 0);
      if ((b.roc_month || 0) !== (a.roc_month || 0)) return (b.roc_month || 0) - (a.roc_month || 0);
      const ga = groupRank[a.group_name] || 9;
      const gb = groupRank[b.group_name] || 9;
      if (ga !== gb) return ga - gb;
      return (a.id || 0) - (b.id || 0);
    }});
    window.STATIC_BULLETINS = merged;
  }}
}})();
"""
    with open(CUSTOM_JS, "w", encoding="utf-8") as f:
        f.write(js_out)


def main():
    os.makedirs(INBOX_DIR, exist_ok=True)
    os.makedirs(ARCHIVE_DIR, exist_ok=True)
    os.makedirs(ATT_DIR, exist_ok=True)

    candidates = [
        fn for fn in sorted(os.listdir(INBOX_DIR))
        if os.path.splitext(fn)[1].lower() in (".docx", ".doc", ".pdf", ".png", ".jpg", ".jpeg") and not fn.startswith("~$")
    ]
    if not candidates:
        print("「待匯入新宣達/」資料夾內目前沒有新的 Word (.doc/.docx) 或掃描公文 (.pdf/.png/.jpg) 檔案。")
        return

    existing = load_existing()
    seen = {
        (it.get("group_name"), it.get("roc_year"), it.get("roc_month"), (it.get("content") or "")[:50])
        for it in existing
    }
    next_id = max([100000] + [int(it.get("id") or 0) for it in existing]) + 1
    added = 0

    with tempfile.TemporaryDirectory() as tmp_dir:
        for fn in candidates:
            full = os.path.join(INBOX_DIR, fn)
            ext = os.path.splitext(fn)[1].lower()
            file_added = 0
            try:
                if ext in (".docx", ".doc"):
                    paragraphs, tables = read_doc_stdlib(full) if ext == ".doc" else read_docx_stdlib(full)
                    header = fn + " " + " ".join(paragraphs[:4])
                    if tables and tables[0]:
                        header += " " + " ".join(tables[0][0])
                    group = detect_group(fn, header)
                    fb_y, fb_m = parse_ym(fn)

                    parsed_any = False
                    for tbl in tables:
                        for row in tbl:
                            if len(row) < 2:
                                continue
                            yr, mo = parse_ym(row[0].strip())
                            if yr is None:
                                continue
                            parsed_any = True
                            for idx, txt in enumerate(split_top_items(row[1].strip()), 1):
                                key = (group, yr, mo, txt[:50])
                                if key not in seen:
                                    seen.add(key)
                                    existing.append({
                                        "id": next_id, "group_name": group, "roc_year": yr, "roc_month": mo,
                                        "period_label": f"{yr}年{mo}月", "item_no": str(idx),
                                        "chapter_id": classify_chapter(txt, group),
                                        "title": make_title(txt), "content": txt,
                                        "doc_numbers": extract_doc_numbers(txt), "tags": "",
                                        "source_file": fn, "attachment_name": "", "attachment_path": "",
                                        "ocr_text": "", "attachments": [],
                                    })
                                    next_id += 1
                                    added += 1
                                    file_added += 1

                    if not parsed_any and fb_y is not None:
                        body = "\n".join(p for p in paragraphs if p)
                        for idx, txt in enumerate(split_top_items(body), 1):
                            key = (group, fb_y, fb_m, txt[:50])
                            if key not in seen:
                                seen.add(key)
                                existing.append({
                                    "id": next_id, "group_name": group, "roc_year": fb_y, "roc_month": fb_m,
                                    "period_label": f"{fb_y}年{fb_m}月", "item_no": str(idx),
                                    "chapter_id": classify_chapter(txt, group),
                                    "title": make_title(txt), "content": txt,
                                    "doc_numbers": extract_doc_numbers(txt), "tags": "",
                                    "source_file": fn, "attachment_name": "", "attachment_path": "",
                                    "ocr_text": "", "attachments": [],
                                })
                                next_id += 1
                                added += 1
                                file_added += 1
                    print(f"[完成] Word 匯入 {fn}：新增 {file_added} 筆")
                else:
                    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                    stored = f"{stamp}_{fn}"
                    shutil.copy2(full, os.path.join(ATT_DIR, stored))
                    ocr_text = extract_pdf_or_ocr(full, ext)
                    group = detect_group(fn, ocr_text)
                    yr, mo = parse_ym(fn)
                    if yr is None:
                        yr, mo = parse_ym(ocr_text)
                    if yr is None:
                        now = datetime.now()
                        yr, mo = now.year - 1911, now.month
                    key = (group, yr, mo, ocr_text[:50])
                    if key not in seen:
                        seen.add(key)
                        existing.append({
                            "id": next_id, "group_name": group, "roc_year": yr, "roc_month": mo,
                            "period_label": f"{yr}年{mo}月", "item_no": "1",
                            "chapter_id": classify_chapter(ocr_text, group),
                            "title": make_title(ocr_text, os.path.splitext(fn)[0]),
                            "content": ocr_text,
                            "doc_numbers": extract_doc_numbers(fn + " " + ocr_text), "tags": "",
                            "source_file": fn, "attachment_name": fn, "attachment_path": stored,
                            "ocr_text": ocr_text,
                            "attachments": [{"id": stamp, "name": fn, "path": stored, "ocr_text": ocr_text}],
                        })
                        next_id += 1
                        added += 1
                        file_added += 1
                    print(f"[完成] 掃描公文 OCR 匯入 {fn}：新增 {file_added} 筆（附件：{stored}）")
                shutil.move(full, os.path.join(ARCHIVE_DIR, fn))
            except Exception as e:
                print(f"[失敗] {fn}：{e}")

    save_custom(existing)
    print(f"\n全部處理完成！本次新增 {added} 筆，累計自訂月份資料共 {len(existing)} 筆（100-115年基礎資料完整保留）。")


if __name__ == "__main__":
    main()
