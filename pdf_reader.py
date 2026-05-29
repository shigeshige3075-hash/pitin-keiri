"""PDF請求書から経費情報を抽出する。

優先順位:
  1) Claude API でPDFをネイティブ解析（スキャン画像PDFも対応、区分自動推定）
     - ANTHROPIC_API_KEY 環境変数が必要
  2) pdfplumber でテキスト抽出 + ルールベース推定
  3) テキスト抽出失敗時に OCR (tesseract) にフォールバック
"""
import base64
import os
import re
from pathlib import Path
from typing import Optional

import pdfplumber

# Claude API（任意）
try:
    import anthropic
    from pydantic import BaseModel, Field
    _ANTHROPIC_IMPORTED = True
except Exception:
    _ANTHROPIC_IMPORTED = False

# OCR は任意（未インストールでも動く）
try:
    from pdf2image import convert_from_path
    import pytesseract
    _OCR_PY_IMPORTED = True
except Exception:
    _OCR_PY_IMPORTED = False


def ocr_status() -> dict:
    """OCRの利用可否を診断して返す。テンプレートで案内に使う。"""
    if not _OCR_PY_IMPORTED:
        return {"ready": False, "reason": "pytesseract/pdf2image が未インストール (pip install pytesseract pdf2image)"}
    try:
        ver = str(pytesseract.get_tesseract_version())
    except Exception:
        return {"ready": False, "reason": "tesseract バイナリが未インストール (Homebrewで `brew install tesseract tesseract-lang poppler`)"}
    # popplerチェック（pdf2imageが内部で使う）
    try:
        from pdf2image.pdf2image import _page_count  # noqa: F401
        return {"ready": True, "reason": f"tesseract {ver}"}
    except Exception as ex:
        return {"ready": True, "reason": f"tesseract {ver} (popplerは実行時確認)"}


OCR_AVAILABLE = _OCR_PY_IMPORTED


# 自社名（宛先として書かれていたら除外する）
SELF_PATTERNS = [
    re.compile(r"PIT\s*IN", re.IGNORECASE),
    re.compile(r"ピット\s*イン"),
    re.compile(r"ピットイン"),
]

JP_ERA = {"令和": 2018, "平成": 1988, "昭和": 1925}


def _is_self(name: str) -> bool:
    return any(p.search(name) for p in SELF_PATTERNS)


# ----------------------------- 日付 -----------------------------

def _convert_jp_date(text: str) -> Optional[str]:
    m = re.search(r"(令和|平成|昭和)\s*(\d+|元)\s*年\s*(\d+)\s*月\s*(\d+)\s*日", text)
    if not m:
        return None
    era, y, mo, d = m.group(1), m.group(2), int(m.group(3)), int(m.group(4))
    y = 1 if y == "元" else int(y)
    return f"{JP_ERA[era] + y}-{mo:02d}-{d:02d}"


def _find_date(text: str) -> str:
    m = re.search(r"(20\d{2})[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", text)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    jp = _convert_jp_date(text)
    return jp or ""


# ----------------------------- 金額 -----------------------------

AMOUNT_LABELS = [
    "合計金額", "請求金額", "ご請求金額", "お支払金額", "支払金額",
    "金額合計", "税込合計", "総合計", "総額", "ご請求額", "請求額",
    "合計", "TOTAL",
]

YEN_NUM = r"[¥￥]?\s*([0-9][0-9,]{2,})\s*円?"


def _find_amount(text: str) -> int:
    """金額の推定。

    順番:
      1) 「合計」等のラベル直後の数字
      2) 「合計」等のラベル直前の数字（小計と合計の縦並びでラベルが下に来る帳票向け）
      3) ¥/￥ がついた数字のうち最大値（保険）
    """
    compact = re.sub(r"[ 　\t]", "", text)

    # 1) ラベル直後
    for label in AMOUNT_LABELS:
        for src in (text, compact):
            pat = re.escape(label) + r"[\s:：]*" + YEN_NUM
            for m in re.finditer(pat, src, flags=re.IGNORECASE):
                v = int(m.group(1).replace(",", ""))
                if v >= 100:
                    return v

    # 2) ラベル直前（行内・行頭から30文字）
    for label in AMOUNT_LABELS:
        for src in (text, compact):
            pat = YEN_NUM + r"\s*" + re.escape(label)
            for m in re.finditer(pat, src, flags=re.IGNORECASE):
                v = int(m.group(1).replace(",", ""))
                if v >= 100:
                    return v

    # 3) ¥/￥ がついた金額の最大値
    yen_amounts = [int(x.replace(",", ""))
                   for x in re.findall(r"[¥￥]\s*([0-9][0-9,]{2,})", text)
                   if int(x.replace(",", "")) >= 100]
    if yen_amounts:
        return max(yen_amounts)

    # 4) 「円」付きの最大値
    yen_amounts2 = [int(x.replace(",", ""))
                    for x in re.findall(r"([0-9][0-9,]{3,})\s*円", text)
                    if int(x.replace(",", "")) >= 1000]
    if yen_amounts2:
        return max(yen_amounts2)

    return 0


# ----------------------------- 支払先 -----------------------------

# 法人サフィックス（プレフィックスもある）
LEGAL = r"(?:株式会社|有限会社|合同会社|合名会社|合資会社|㈱|\(株\)|（株）)"

# 「株式会社XX」 — 後ろに最大20文字の社名（区切り文字まで）
COMPANY_AFTER = re.compile(LEGAL + r"\s*([一-鿿ぁ-ヿA-Za-z0-9・\-‐]+(?:\s[A-Za-z][A-Za-z0-9]+)?)")
# 「XX株式会社」 — 前に最大15文字の社名（行頭または空白から）
COMPANY_BEFORE = re.compile(r"(?:^|[\s　])([一-鿿ぁ-ヿA-Za-z0-9・\-‐]{1,15})" + LEGAL)

ADDRESSEE_HINTS = ("御中", "宛")
SENDER_HINTS = ("運営", "発行元", "請求元", "発行者", "売主", "請求書発行", "見積発行")


def _strip_business_prefix(name: str) -> str:
    """社名の頭についた助詞・前置きを削る（'下記の通り御見積申し上げます株式会社' のような汚染対策）。"""
    # ひらがなが3文字以上連続して始まる場合は、それ以降の漢字/カナ部分から取り直す
    m = re.search(r"[一-鿿ァ-ヿ][一-鿿ァ-ヿA-Za-z0-9・\-‐]*$", name)
    return m.group(0) if m else name


def _iter_company_candidates(text: str):
    """会社名候補と簡易スコアを返す。"""
    lines = text.splitlines()

    # 宛先行（御中/様）と、その直前の行を「宛先文脈」としてマーク
    addressee_idx = set()
    for i, ln in enumerate(lines):
        s = ln.strip()
        if any(h in s for h in ADDRESSEE_HINTS):
            addressee_idx.add(i)
            if i > 0:
                addressee_idx.add(i - 1)
        # 「XX 様」「様」単独行（個人宛も含む） … ただし「お客様」は除外
        if re.search(r"(?<!お客)様", s) and "お客様" not in s:
            addressee_idx.add(i)
            if i > 0:
                addressee_idx.add(i - 1)

    out = []
    for i, line in enumerate(lines):
        s = line.strip()
        if not s:
            continue
        # 「株式会社」の出現位置以降を見る（行頭の前置きを切る）
        for m in COMPANY_AFTER.finditer(s):
            social_suffix = m.group(0).split()[0] if m.group(0).split() else LEGAL  # for debug
            tail = m.group(1).strip()
            if not tail or len(tail) < 2:
                continue
            full = re.sub(r"\s+", "", s[m.start():m.start() + 30]).rstrip("、。,.:：")
            # 「株式会社XX」抽出
            mm = re.match(LEGAL + r"([一-鿿ぁ-ヿA-Za-z0-9・\-‐]{2,20})", full)
            if not mm:
                continue
            name = re.sub(LEGAL, "", full[:mm.end()], count=1)
            full_name = full[:mm.end()]
            if _is_self(full_name):
                continue
            score = 0
            if i in addressee_idx:
                score -= 100
            if any(h in s for h in SENDER_HINTS):
                score += 50
            score += max(0, 40 - i)  # 上の方ほど優先
            out.append((full_name[:60], score, s))

        for m in COMPANY_BEFORE.finditer(s):
            prefix = m.group(1).strip()
            prefix = _strip_business_prefix(prefix)
            if len(prefix) < 2:
                continue
            full_name = prefix + (m.group(0).split(prefix, 1)[1] if prefix in m.group(0) else "株式会社")
            full_name = re.sub(r"\s+", "", full_name)[:60]
            if _is_self(full_name):
                continue
            score = 0
            if i in addressee_idx:
                score -= 100
            if any(h in s for h in SENDER_HINTS):
                score += 50
            score += max(0, 40 - i)
            out.append((full_name, score, s))

    # 重複を統合（同じ名前で最高スコア）
    best = {}
    for name, score, line in out:
        if name not in best or best[name][0] < score:
            best[name] = (score, line)
    return [(n, s, l) for n, (s, l) in best.items()]


def _find_payee(text: str) -> str:
    candidates = _iter_company_candidates(text)
    if candidates:
        candidates.sort(key=lambda x: -x[1])
        # 自社っぽいスコア（-50以下）は最後の手段にする
        positives = [c for c in candidates if c[1] > -50]
        chosen = (positives or candidates)[0]
        return chosen[0]

    # 会社名サフィックスがないPDF用（UPHOUSEなど）: 1ページ目末尾30文字内の英大文字主体の短い行
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    for ln in reversed(lines[-10:]):
        if 2 <= len(ln) <= 30 and not _is_self(ln):
            if re.search(r"^[A-Z][A-Z\s]+$", ln) or re.search(r"^[一-鿿ァ-ヿ]{2,15}$", ln):
                return ln
    return lines[0][:60] if lines else ""


# ----------------------------- メインAPI -----------------------------

def _extract_text(pdf_path: Path) -> tuple[str, str]:
    """(text, source) を返す。sourceは 'pdfplumber' or 'ocr' or 'empty'"""
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join((p.extract_text() or "") for p in pdf.pages)
    if len(text.strip()) >= 30:
        return text, "pdfplumber"
    status = ocr_status()
    if not status["ready"]:
        return text, "empty"
    try:
        images = convert_from_path(str(pdf_path), dpi=200)
        ocr_text = "\n".join(pytesseract.image_to_string(img, lang="jpn+eng")
                             for img in images)
        return ocr_text, "ocr"
    except Exception:
        return text, "empty"


def extract_invoice(pdf_path: Path, categories: Optional[list] = None,
                    payment_methods: Optional[list] = None) -> dict:
    """AI抽出を優先、失敗時にルールベースへフォールバック。"""
    if ai_status()["ready"] and categories:
        try:
            return _extract_with_ai(pdf_path, categories, payment_methods or [])
        except Exception as ex:
            result = _extract_with_rule(pdf_path)
            result["ai_error"] = f"{type(ex).__name__}: {ex}"
            return result
    return _extract_with_rule(pdf_path)


def _extract_with_rule(pdf_path: Path) -> dict:
    text, source = _extract_text(pdf_path)
    return {
        "method": "rule",
        "text": text,
        "source": source,
        "date": _find_date(text),
        "amount": _find_amount(text),
        "payee": _find_payee(text),
        "suggested_category": "",
        "payment_method": "",
        "item": "",
        "confidence": "",
        "notes": "",
        "candidates": {
            "amounts": sorted({int(x.replace(",", ""))
                               for x in re.findall(r"([0-9]{1,3}(?:,[0-9]{3})+|\d{4,})", text)
                               if int(x.replace(",", "")) >= 1000}, reverse=True)[:20],
            "dates": list({m.group(0) for m in re.finditer(r"(20\d{2}[-/.年]\s*\d{1,2}\s*[-/.月]\s*\d{1,2})", text)})[:10],
            "companies": [c[0] for c in sorted(_iter_company_candidates(text), key=lambda x: -x[1])[:8]],
        },
    }


# ----------------------------- AI抽出（Claude API） -----------------------------

def ai_status() -> dict:
    """Claude AI抽出の利用可否を診断。"""
    if not _ANTHROPIC_IMPORTED:
        return {"ready": False,
                "reason": "anthropic SDK 未インストール（pip install anthropic）"}
    if not os.environ.get("ANTHROPIC_API_KEY"):
        return {"ready": False,
                "reason": "環境変数 ANTHROPIC_API_KEY が未設定。Anthropic Console (https://console.anthropic.com) でAPIキーを取得し、"
                          "ターミナルで `export ANTHROPIC_API_KEY=sk-ant-...` を実行してから app.py を起動してください"}
    return {"ready": True, "reason": "Claude API (claude-opus-4-7) で抽出"}


_AI_SYSTEM_PROMPT_TEMPLATE = """あなたはパーソナルジム「PIT IN」（兵庫県内3店舗：大久保・加古川・西神南）の経理アシスタントです。請求書・見積書・領収書・支払明細書のPDFから、社内会計システムに登録する経費情報を正確に抽出してください。

【重要ルール】
1. 支払先(payee): PIT INは宛先（顧客）です。**差出人（請求元の業者・店舗名）** を抽出してください。
   - ✗ NG: 「株式会社PIT IN様」「茂山様」（宛名）
   - ✓ OK: 「株式会社小田製材所」「㈱ペーパークラフトイトウ」「関西電力株式会社」（差出人）
   - 屋号のみ（例: UPHOUSE、Amazon）も可

2. 日付(date): 請求書発行日／見積発行日／取引日を YYYY-MM-DD 形式で。
   - 和暦「令和X年Y月Z日」は西暦に変換（令和=2018+X）
   - 不明なら空文字 ""

3. 金額(amount): **税込合計** を整数（円）で。
   - 優先キーワード: 「合計」「請求金額」「お支払金額」「税込合計」「総額」
   - 全角￥や半角¥、漢字間スペース（合 計 金 額）にも対応
   - 不明なら 0

4. 項目(item): 何を購入したか短く（10-20文字程度）
   - 例: 「電気代5月分」「ペーパータオル」「PR封筒200枚」「事務所改修工事」

5. 信頼度(confidence): high（明確）／medium（推定含む）／low（曖昧）

【経費区分(category)】次のいずれかを必ず選んでください：
{categories}

【支払方法(payment_method)】次のいずれか（書類から判断、不明なら空文字 ""）：
{methods}

不明な項目は推測せず、空文字 "" や 0 を返してください。複数候補がある場合は notes に書いてください。"""


def _extract_with_ai(pdf_path: Path, categories: list, payment_methods: list) -> dict:
    """Claude API で PDF を直接読み、構造化抽出する。"""

    class InvoiceData(BaseModel):
        date: str = Field(description="取引日 YYYY-MM-DD、不明なら空文字")
        amount: int = Field(description="税込合計金額（円）、不明なら0")
        payee: str = Field(description="支払先（差出人の業者名・屋号）")
        category: str = Field(description="経費区分（登録済みリストから1つ）")
        payment_method: str = Field(default="", description="支払方法または空文字")
        item: str = Field(default="", description="主要な品目・サービス内容")
        confidence: str = Field(default="medium", description="high/medium/low")
        notes: str = Field(default="", description="補足・要確認事項")

    client = anthropic.Anthropic()
    pdf_data = base64.standard_b64encode(pdf_path.read_bytes()).decode("utf-8")
    system_prompt = _AI_SYSTEM_PROMPT_TEMPLATE.format(
        categories=", ".join(categories),
        methods=", ".join(payment_methods) if payment_methods else "現金, 振込, 口座引落, クレジット, PayPay, その他",
    )

    response = client.messages.parse(
        model="claude-opus-4-7",
        max_tokens=1024,
        system=[{
            "type": "text",
            "text": system_prompt,
            "cache_control": {"type": "ephemeral"},
        }],
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "document",
                    "source": {
                        "type": "base64",
                        "media_type": "application/pdf",
                        "data": pdf_data,
                    },
                },
                {"type": "text",
                 "text": "このPDFから経費情報を抽出してください。指定された経費区分の中から最も適切なものを選んでください。"},
            ],
        }],
        output_format=InvoiceData,
    )

    parsed = response.parsed_output
    usage = response.usage
    return {
        "method": "ai",
        "source": "claude-opus-4-7",
        "text": "",  # AI抽出時はテキストは不要（PDFを直接読んでいる）
        "date": parsed.date,
        "amount": parsed.amount,
        "payee": parsed.payee,
        "suggested_category": parsed.category,
        "payment_method": parsed.payment_method,
        "item": parsed.item,
        "confidence": parsed.confidence,
        "notes": parsed.notes,
        "usage": {
            "input": usage.input_tokens,
            "output": usage.output_tokens,
            "cache_read": getattr(usage, "cache_read_input_tokens", 0),
            "cache_write": getattr(usage, "cache_creation_input_tokens", 0),
        },
        "candidates": {"amounts": [], "dates": [], "companies": []},
    }
