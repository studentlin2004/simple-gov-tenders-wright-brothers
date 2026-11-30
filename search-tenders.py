#!/usr/bin/env python3
"""
萊特兄弟有限公司（ALBATROS / RBF）政府採購標案自動搜尋與歷史決標分析工具

資料來源：g0v / OpenFun 台灣政府採購標案開放 API (https://pcc-api.openfun.app)
功能特色：
  1. 零外部套件依賴（僅使用 Python 3 內建標準函式庫，免 pip install 直接執行）
  2. 內建萊特兄弟專屬關鍵字組合（飛機模型、飛安宣導、紀念品、宣導品、鑰匙圈、臂章等）
  3. 自動過濾無關工程／修繕／清潔保全雜訊，並依航空／模型／禮品契合度排序
  4. 自動抓取標案詳情：機關聯絡人、電話分機、Email、截止投標時間、預算／決標金額、得標廠商
  5. 自動輸出終端機摘要 + Excel 不亂碼 CSV (utf-8-sig) + Markdown 完整報表

快速使用方式：
  python3 search-tenders.py                        # 預設掃描近期相關招標與決標公告
  python3 search-tenders.py --preset aviation      # 挖掘歷年航空／飛機模型／飛安宣導標案與窗口名單
  python3 search-tenders.py -k "鑰匙圈,臂章,徽章"   # 自訂關鍵字搜尋
  python3 search-tenders.py --type open --days 30  # 只看最近 30 天內招標公告
  python3 search-tenders.py -i                     # 啟動互動式選單模式
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

API_BASE = "https://pcc-api.openfun.app/api"

# 預設關鍵字組：(關鍵字, 最多抓幾頁)
PRESET_KEYWORDS: dict[str, list[tuple[str, int]]] = {
    "default": [
        ("飛機模型", 1),
        ("航空模型", 1),
        ("飛安宣導", 1),
        ("飛安", 1),
        ("鑰匙圈", 1),
        ("臂章", 1),
        ("紀念章", 1),
        ("宣導品", 1),
        ("文創紀念品", 1),
        ("紀念品", 1),
    ],
    "aviation": [
        ("飛機模型", 2),
        ("航空模型", 1),
        ("機模", 1),
        ("機場模型", 1),
        ("飛安宣導", 2),
        ("飛安", 1),
        ("航空站", 1),
        ("民航", 1),
        ("航太", 1),
        ("飛行", 1),
        ("鑰匙圈", 1),
        ("臂章", 1),
    ],
    "gift": [
        ("宣導品", 2),
        ("紀念品", 2),
        ("文創商品", 1),
        ("伴手禮", 1),
        ("禮贈品", 1),
        ("鑰匙圈", 1),
        ("臂章", 1),
        ("徽章", 1),
        ("模型", 1),
    ],
}

# 目標機關／場域關鍵字（航空、機場、博物館、文化觀光）
DOMAIN_TERMS = [
    "飛機",
    "航空",
    "機模",
    "機場",
    "民航",
    "飛安",
    "航太",
    "空軍",
    "飛行",
    "科工館",
    "科學工藝博物館",
    "科學教育館",
    "天文科學",
    "博物館",
    "觀光",
    "文化局",
    "文化部",
]

# 萊特兄弟核心強項產品詞（模型、地圖、鑰匙圈、臂章、徽章、金工）
CORE_PRODUCT_TERMS = [
    "飛機模型",
    "航空模型",
    "機模",
    "比例地圖",
    "地圖模型",
    "模型",
    "鑰匙圈",
    "飄帶",
    "行李吊牌",
    "臂章",
    "徽章",
    "紀念章",
    "金工",
    "書籤",
    "教具",
]

# 一般禮贈品／文創宣導詞
GENERAL_GIFT_TERMS = [
    "紀念品",
    "宣導品",
    "宣導",
    "禮品",
    "禮贈品",
    "伴手禮",
    "文創",
    "吊飾",
    "磁鐵",
    "設計製作",
]

# 自動排除的非本業雜訊詞（工程、修繕、勞務外包、資安軟硬體等）
NOISE_TITLE_TERMS = [
    "新建工程",
    "整修",
    "修繕",
    "改善工程",
    "裝修工程",
    "土木",
    "建築",
    "水電",
    "空調",
    "冷氣",
    "電梯",
    "消防",
    "清潔",
    "保全",
    "環境維護",
    "除草",
    "膳食",
    "伙食",
    "便當",
    "食材",
    "醫療",
    "藥品",
    "疫苗",
    "檢驗試劑",
    "伺服器",
    "電腦設備",
    "網路設備",
    "資安",
    "軟體維護",
    "系統維護",
    "系統建置",
    "入口網",
    "監視系統",
    "瀝青",
    "鋪面",
    "路燈",
    "排水",
    "清運",
    "保險",
    "租賃",
    "包車",
    "遊覽車",
    "機票",
    "住宿",
    "印刷服務",
]


_PREFER_CURL = False


def fetch_json(endpoint: str, params: dict[str, Any], retries: int = 2) -> dict[str, Any]:
    """呼叫 PCC API 取得 JSON，若 Python SSL/Cloudflare 受阻自動切換並記憶使用系統 curl。"""
    global _PREFER_CURL
    query_str = urllib.parse.urlencode(params)
    url = f"{API_BASE}/{endpoint}?{query_str}"
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36"
        ),
        "Accept": "application/json",
    }
    curl_bin = shutil.which("curl")

    last_err: Exception | None = None
    for attempt in range(retries + 1):
        if not _PREFER_CURL:
            try:
                req = urllib.request.Request(url, headers=headers)
                with urllib.request.urlopen(req, timeout=15) as resp:
                    raw = resp.read().decode("utf-8")
                    return json.loads(raw)
            except Exception as err:
                last_err = err
                if curl_bin:
                    _PREFER_CURL = True

        if curl_bin:
            try:
                cmd = [
                    curl_bin,
                    "-sSLg",
                    "--max-time",
                    "15",
                    "-H",
                    f"User-Agent: {headers['User-Agent']}",
                    "-H",
                    "Accept: application/json",
                    url,
                ]
                proc = subprocess.run(cmd, capture_output=True, text=True, check=True)
                out = proc.stdout.strip()
                if out.startswith("{"):
                    return json.loads(out)
                last_err = RuntimeError(out[:120] or "非預期 API 回應")
            except Exception as curl_err:
                last_err = curl_err

        if attempt < retries:
            time.sleep(0.5 * (attempt + 1))

    raise RuntimeError(f"無法連線至標案 API ({url}): {last_err}")


def parse_yyyymmdd(date_int: int | str | None) -> dt.date | None:
    if not date_int:
        return None
    s = str(date_int).strip()
    if len(s) == 8 and s.isdigit():
        return dt.date(int(s[:4]), int(s[4:6]), int(s[6:8]))
    return None


def parse_roc_datetime(roc_str: str | None) -> dt.datetime | None:
    """解析民國日期時間字串，例如 '115/12/05 17:00' 或 '115/12/05'。"""
    if not roc_str:
        return None
    m = re.search(r"(\d{2,3})/(\d{1,2})/(\d{1,2})(?:\s+(\d{1,2}):(\d{1,2}))?", roc_str.strip())
    if not m:
        return None
    year = int(m.group(1)) + 1911
    month = int(m.group(2))
    day = int(m.group(3))
    hour = int(m.group(4)) if m.group(4) is not None else 23
    minute = int(m.group(5)) if m.group(5) is not None else 59
    try:
        return dt.datetime(year, month, day, hour, minute)
    except ValueError:
        return None


def parse_money_str(val: Any) -> int | None:
    """將 '700,000元' 或 700000 轉為整數金額。"""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return int(val)
    s = str(val).split("\n")[0].split("\r")[0]
    digits = re.sub(r"[^\d]", "", s)
    return int(digits) if digits else None


def format_money(amount: int | None) -> str:
    if amount is None:
        return "未公開"
    return f"NT$ {amount:,}"


def classify_notice_type(notice_type: str) -> str:
    """將公告類型歸類為 open(招標/徵求中)、award(決標)、fail(無法決標/廢標)、other。"""
    if not notice_type:
        return "other"
    if "無法決標" in notice_type or "廢標" in notice_type or "撤銷" in notice_type:
        return "fail"
    if "決標" in notice_type or "定期彙送" in notice_type:
        return "award"
    if any(k in notice_type for k in ("招標", "公開取得", "公開徵求", "閱覽")):
        return "open"
    return "other"


def is_noise_record(title: str, category: str, strict_aviation_words: bool = False) -> bool:
    """判斷是否為工程、維修、資訊設備等非萊特兄弟業務範圍之雜訊標案。"""
    if category.startswith("工程類"):
        return True
    for term in NOISE_TITLE_TERMS:
        if term in title:
            return True
    # 若用「航空站」、「飛安」、「民航」等場域詞抓回來的案子，若無任何產品/活動/宣導字眼且偏向機務營運，進一步檢查
    if strict_aviation_words:
        operational_noise = ["航電", "發動機", "雷達", "助航燈光", "跑道道面", "消防車", "空橋", "行李轉盤", "塔台設備"]
        if any(w in title for w in operational_noise):
            return True
    return False


def compute_relevance_score(title: str, unit_name: str, matched_keywords: set[str]) -> tuple[int, str]:
    """計算與萊特兄弟（航空文創／模型／紀念禮品）的契合度分數與標籤。"""
    text = f"{unit_name} {title}"
    score = 0
    has_domain = any(t in text for t in DOMAIN_TERMS)
    has_core_product = any(t in title for t in CORE_PRODUCT_TERMS)
    has_gift = any(t in title for t in GENERAL_GIFT_TERMS)

    for term in DOMAIN_TERMS:
        if term in text:
            score += 4
    for term in CORE_PRODUCT_TERMS:
        if term in title:
            score += 4
    for term in GENERAL_GIFT_TERMS:
        if term in title:
            score += 2

    score += min(len(matched_keywords), 3)

    if has_domain and (has_core_product or has_gift):
        score += 6
        badge = "🔥 極高契合（目標機關×本業產品）"
    elif has_core_product:
        score += 3
        badge = "🎯 核心品項（模型/鑰匙圈/臂章/金工）"
    elif has_domain:
        badge = "✈️ 目標場域（航空/館所/文化觀光）"
    elif has_gift:
        badge = "🎁 禮贈品契合（宣導品/紀念品/文創）"
    else:
        badge = "📌 一般相關"

    return score, badge


def clean_whitespace(text: str | None) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", text).strip()


def enrich_tender_detail(case: dict[str, Any]) -> None:
    """呼叫 /api/tender 補齊聯絡人、電話、Email、截止投標日、官方連結等細節。"""
    unit_id = case.get("unit_id")
    job_number = case.get("job_number")
    if not unit_id or not job_number:
        return

    try:
        data = fetch_json("tender", {"unit_id": unit_id, "job_number": job_number})
    except Exception as err:
        print(f"  ⚠️ 略過標案詳情 ({job_number})：{err}", file=sys.stderr)
        return

    records = data.get("records") or []
    if not records:
        return

    # 依日期由舊到新合併資訊，讓最新公告覆蓋舊欄位，同時保留招標公告才有的聯絡信箱與截止日
    records_sorted = sorted(records, key=lambda r: r.get("date") or 0)
    for rec in records_sorted:
        detail = rec.get("detail") or {}
        if detail.get("url"):
            case["pcc_url"] = detail["url"]

        for key_prefix in ("機關資料", "已公告資料", "無法決標公告", "公開徵求廠商提供參考資料"):
            contact = detail.get(f"{key_prefix}:聯絡人")
            phone = detail.get(f"{key_prefix}:聯絡電話")
            email = detail.get(f"{key_prefix}:電子郵件信箱")
            dept = detail.get(f"{key_prefix}:單位名稱")
            if contact:
                case["contact_name"] = clean_whitespace(contact)
            if phone:
                case["contact_phone"] = clean_whitespace(phone)
            if email:
                case["contact_email"] = clean_whitespace(email)
            if dept and not case.get("dept_name"):
                case["dept_name"] = clean_whitespace(dept)

        deadline = detail.get("領投開標:截止投標") or detail.get("公開徵求廠商提供參考資料:截止收件日期")
        if deadline:
            case["deadline"] = clean_whitespace(deadline)

        proc_level = detail.get("採購資料:採購金額級距") or detail.get("已公告資料:採購金額級距")
        if proc_level:
            case["procurement_level"] = clean_whitespace(proc_level)

        method = detail.get("招標資料:招標方式") or detail.get("已公告資料:招標方式")
        if method:
            case["tender_method"] = clean_whitespace(method)

        budget_raw = detail.get("採購資料:預算金額") or detail.get("已公告資料:預算金額")
        parsed_budget = parse_money_str(budget_raw)
        if parsed_budget and not case.get("budget_amount"):
            case["budget_amount"] = parsed_budget

        award_raw = detail.get("決標資料:總決標金額")
        parsed_award = parse_money_str(award_raw)
        if parsed_award and not case.get("award_amount"):
            case["award_amount"] = parsed_award


def search_and_collect(
    keyword_plan: list[tuple[str, int]],
    days: int,
    max_budget: int,
    notice_filter: str,
    unit_keyword: str,
    enable_noise_filter: bool,
    detail_limit: int,
) -> list[dict[str, Any]]:
    today = dt.date.today()
    cutoff_date = today - dt.timedelta(days=days) if days > 0 else None

    # 以 (unit_id, job_number) 聚合去重
    aggregated: dict[tuple[str, str], dict[str, Any]] = {}

    broad_field_keywords = {"航空站", "飛安", "民航", "航太", "飛行"}

    for kw, max_pages in keyword_plan:
        for page in range(1, max_pages + 1):
            print(f"🔍 正在搜尋關鍵字「{kw}」（第 {page} 頁）...", flush=True)
            try:
                resp = fetch_json("searchbytitle", {"query": kw, "page": page})
            except Exception as err:
                print(f"  ⚠️ 關鍵字「{kw}」查詢失敗：{err}", file=sys.stderr)
                break

            records = resp.get("records") or []
            if not records:
                break

            reached_cutoff = False
            for rec in records:
                rec_date = parse_yyyymmdd(rec.get("date"))
                if cutoff_date and rec_date and rec_date < cutoff_date:
                    reached_cutoff = True
                    continue

                brief = rec.get("brief") or {}
                title = clean_whitespace(brief.get("title") or "")
                category = clean_whitespace(brief.get("category") or "")
                notice_type = clean_whitespace(brief.get("type") or "")
                unit_name = clean_whitespace(rec.get("unit_name") or "")
                dept_name = clean_whitespace(rec.get("dept_name") or "")
                unit_id = str(rec.get("unit_id") or "")
                job_number = str(rec.get("job_number") or title)

                if unit_keyword and (unit_keyword not in unit_name and unit_keyword not in dept_name):
                    continue

                if enable_noise_filter and is_noise_record(
                    title, category, strict_aviation_words=(kw in broad_field_words if (broad_field_words := broad_field_keywords) else False)
                ):
                    continue

                key = (unit_id, job_number)
                companies = (brief.get("companies") or {}).get("names") or []
                budget = parse_money_str(rec.get("budget_amount"))
                award = parse_money_str(rec.get("award_amount"))

                if key not in aggregated:
                    fallback_url = (
                        "https://ronnywang.github.io/pcc-viewer/tender.html?"
                        + urllib.parse.urlencode({"unit_id": unit_id, "job_number": job_number})
                    )
                    aggregated[key] = {
                        "date": rec.get("date") or 0,
                        "date_obj": rec_date,
                        "date_str": rec_date.isoformat() if rec_date else str(rec.get("date") or ""),
                        "unit_id": unit_id,
                        "unit_name": unit_name,
                        "dept_name": dept_name,
                        "job_number": job_number,
                        "title": title,
                        "category": category,
                        "notice_type": notice_type,
                        "status_group": classify_notice_type(notice_type),
                        "budget_amount": budget,
                        "award_amount": award,
                        "winners": list(dict.fromkeys(companies)),
                        "matched_keywords": {kw},
                        "deadline": "",
                        "contact_name": "",
                        "contact_phone": "",
                        "contact_email": "",
                        "procurement_level": "",
                        "tender_method": "",
                        "pcc_url": fallback_url,
                    }
                else:
                    existing = aggregated[key]
                    existing["matched_keywords"].add(kw)
                    # 若遇到更新日期的公告，更新最新狀態
                    if (rec.get("date") or 0) > existing["date"]:
                        existing["date"] = rec.get("date") or 0
                        existing["date_obj"] = rec_date
                        existing["date_str"] = rec_date.isoformat() if rec_date else existing["date_str"]
                        existing["notice_type"] = notice_type
                        existing["status_group"] = classify_notice_type(notice_type)
                    if budget and not existing["budget_amount"]:
                        existing["budget_amount"] = budget
                    if award and not existing["award_amount"]:
                        existing["award_amount"] = award
                    if category and not existing["category"]:
                        existing["category"] = category
                    if dept_name and not existing["dept_name"]:
                        existing["dept_name"] = dept_name
                    for c in companies:
                        if c not in existing["winners"]:
                            existing["winners"].append(c)

            total_pages = int(resp.get("total_pages") or 1)
            if reached_cutoff or page >= total_pages:
                break
            time.sleep(0.3)

    # 篩選預算上限與公告類型
    results: list[dict[str, Any]] = []
    for case in aggregated.values():
        date_obj: dt.date | None = case.get("date_obj")
        is_recent_open = (
            case["status_group"] == "open"
            and (date_obj is None or (today - date_obj).days <= 25)
        )
        case["is_recent_open"] = is_recent_open

        if notice_filter == "open" and not is_recent_open:
            continue
        if notice_filter == "award" and case["status_group"] != "award":
            continue

        ref_amount = case["budget_amount"] or case["award_amount"]
        if max_budget > 0 and ref_amount is not None and ref_amount > max_budget:
            continue

        score, badge = compute_relevance_score(
            case["title"], case["unit_name"], case["matched_keywords"]
        )
        case["score"] = score
        case["badge"] = badge
        results.append(case)

    # 排序：近期招標中優先，其次依契合度分數與日期由新到舊排序
    results.sort(
        key=lambda x: (
            1 if x["is_recent_open"] else 0,
            x["score"],
            x["date"],
        ),
        reverse=True,
    )

    # 挑選要補齊詳情的優先名單：兼顧「近期招標中」與「高契合歷史決標窗口」
    recent_open_list = [c for c in results if c["is_recent_open"]]
    other_lead_list = [c for c in results if not c["is_recent_open"]]
    half = max(detail_limit // 2, 1)
    to_enrich: list[dict[str, Any]] = []
    if notice_filter == "open":
        to_enrich = recent_open_list[:detail_limit]
    elif notice_filter == "award":
        to_enrich = other_lead_list[:detail_limit]
    else:
        open_quota = min(len(recent_open_list), max(half, detail_limit - len(other_lead_list)))
        lead_quota = min(len(other_lead_list), detail_limit - open_quota)
        to_enrich = recent_open_list[:open_quota] + other_lead_list[:lead_quota]

    enriched_ids = {id(c) for c in to_enrich}
    if to_enrich:
        print(f"📇 正在補齊前 {len(to_enrich)} 筆重點標案的承辦窗口電話、信箱與截止時間...", flush=True)
        for idx, case in enumerate(to_enrich, start=1):
            enrich_tender_detail(case)
            if idx < len(to_enrich):
                time.sleep(0.3)

    now = dt.datetime.now()
    for case in results:
        deadline_dt = parse_roc_datetime(case.get("deadline"))
        if case["is_recent_open"]:
            if deadline_dt:
                if deadline_dt >= now:
                    case["open_state_label"] = f"🟢 招標中（截止：{case['deadline']}）"
                else:
                    case["open_state_label"] = f"⚪ 已截止待決標（截止：{case['deadline']}）"
            else:
                case["open_state_label"] = "🟢 近期招標／徵求公告"
        elif case["status_group"] == "award":
            case["open_state_label"] = "🏆 已決標（潛在開發窗口）"
        elif case["status_group"] == "open":
            case["open_state_label"] = "⚪ 歷史招標公告（已逾常見等標期）"
        else:
            case["open_state_label"] = case["notice_type"]

    # 若補齊詳情後預算超過上限，再做一次精準過濾
    if max_budget > 0:
        results = [
            c
            for c in results
            if (c["budget_amount"] or c["award_amount"]) is None
            or (c["budget_amount"] or c["award_amount"]) <= max_budget
        ]

    # 重新排序讓確認未截止的 🟢 排最前
    results.sort(
        key=lambda x: (
            1 if "🟢" in x.get("open_state_label", "") else 0,
            x["score"],
            x["date"],
        ),
        reverse=True,
    )

    return results


def format_unit_full(unit_name: str, dept_name: str) -> str:
    if not dept_name or dept_name == unit_name or dept_name in unit_name:
        return unit_name
    return f"{unit_name} {dept_name}".strip()


def export_reports(results: list[dict[str, Any]], out_dir: Path, args: argparse.Namespace) -> tuple[Path, Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    csv_path = out_dir / "tenders-report.csv"
    md_path = out_dir / "tenders-report.md"

    csv_headers = [
        "契合度",
        "狀態",
        "最新公告日期",
        "截止投標時間",
        "機關名稱",
        "單位處室",
        "標案名稱",
        "預算金額",
        "決標金額",
        "採購級距/招標方式",
        "得標或投標廠商",
        "承辦聯絡人",
        "聯絡電話",
        "公務Email",
        "命中關鍵字",
        "標案案號",
        "官方公告或檢視連結",
    ]

    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(csv_headers)
        for c in results:
            level_method = " / ".join(filter(None, [c.get("procurement_level"), c.get("tender_method")]))
            writer.writerow([
                c["badge"],
                c.get("open_state_label", c["notice_type"]),
                c["date_str"],
                c.get("deadline", ""),
                c["unit_name"],
                c.get("dept_name", ""),
                c["title"],
                c["budget_amount"] if c["budget_amount"] is not None else "",
                c["award_amount"] if c["award_amount"] is not None else "",
                level_method,
                "、".join(c["winners"]),
                c.get("contact_name", ""),
                c.get("contact_phone", ""),
                c.get("contact_email", ""),
                "、".join(sorted(c["matched_keywords"])),
                c["job_number"],
                c["pcc_url"],
            ])

    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    open_cases = [c for c in results if "🟢" in c.get("open_state_label", "")]
    other_cases = [c for c in results if "🟢" not in c.get("open_state_label", "")]

    lines: list[str] = [
        "# 萊特兄弟有限公司（RBF）政府標案自動搜尋報表",
        "",
        f"- **產出時間：** `{now_str}`",
        f"- **搜尋範圍：** {'最近 ' + str(args.days) + ' 天' if args.days > 0 else '歷年全部紀錄'}",
        f"- **預算上限篩選：** {'NT$ ' + format(args.max_budget, ',') + ' 以下（未公開預算者亦保留）' if args.max_budget > 0 else '不限金額'}",
        f"- **共篩選出：** **{len(results)} 筆** 相關標案（其中招標／未截止 **{len(open_cases)} 筆**、歷史決標與潛在窗口 **{len(other_cases)} 筆**）",
        "",
        "---",
        "",
        "## 一、招標中／公開取得報價公告（可評估投標或去電詢問規格）",
        "",
    ]

    if not open_cases:
        lines.append("> 目前篩選條件下暫無未截止之公開招標案件（建議參考下方「歷史決標機關窗口」主動寄送 1 頁公司簡介開發 ≤15 萬小額採購！）。")
        lines.append("")
    else:
        for idx, c in enumerate(open_cases, start=1):
            unit_full = format_unit_full(c["unit_name"], c.get("dept_name", ""))
            contact_info = " ｜ ".join(
                filter(None, [c.get("contact_name"), c.get("contact_phone"), c.get("contact_email")])
            ) or "（請點選下方公告連結查看）"
            lines.extend([
                f"### {idx}. [{c['title']}]({c['pcc_url']})",
                f"- **契合度：** {c['badge']} ｜ **狀態：** {c.get('open_state_label')}",
                f"- **招標機關：** {unit_full}（案號：`{c['job_number']}`）",
                f"- **公告日期：** {c['date_str']} ｜ **預算金額：** {format_money(c['budget_amount'])}",
                f"- **承辦窗口：** {contact_info}",
                "",
            ])

    lines.extend([
        "---",
        "",
        "## 二、近期／歷年決標紀錄與已截止案件（最佳小額採購陌生開發名單！）",
        "",
        "> **實戰用法：** 這些機關「真的編過相關預算」！直接用下方的承辦處室、電話與 Email，寄出倉庫裡的 `company-intro-by-agency.md`（1 頁簡介）與 `outreach-templates.md`（開發信），爭取他們下一次 ≤15 萬小額採購直接找我們報價。",
        "",
        "| 契合度 | 公告日 | 機關與處室 | 標案名稱 | 預算 / 決標金額 | 得標廠商 | 承辦人與聯絡方式 |",
        "| :--- | :---: | :--- | :--- | :--- | :--- | :--- |",
    ])

    for c in other_cases[:80]:
        unit_full = format_unit_full(c["unit_name"], c.get("dept_name", ""))
        amounts = f"預算 {format_money(c['budget_amount'])}<br>決標 {format_money(c['award_amount'])}"
        winners = "、".join(c["winners"][:2]) if c["winners"] else "-"
        contact_parts = list(filter(None, [c.get("contact_name"), c.get("contact_phone"), c.get("contact_email")]))
        contact_str = "<br>".join(contact_parts) if contact_parts else "-"
        safe_title = c["title"].replace("|", "｜")
        lines.append(
            f"| {c['badge']} | {c['date_str']} | {unit_full} | [{safe_title}]({c['pcc_url']}) | {amounts} | {winners} | {contact_str} |"
        )

    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return csv_path, md_path


def print_terminal_summary(results: list[dict[str, Any]], csv_path: Path, md_path: Path) -> None:
    print("\n" + "=" * 78)
    print(f"✅ 搜尋完成！共找到 {len(results)} 筆去重後的高關聯標案／決標紀錄")
    print("=" * 78)

    open_cases = [c for c in results if "🟢" in c.get("open_state_label", "")]
    lead_cases = [c for c in results if "🟢" not in c.get("open_state_label", "")]

    print(f"\n【一、招標中／徵求報價案件】（共 {len(open_cases)} 筆，顯示前 8 筆）")
    print("-" * 78)
    if not open_cases:
        print("  目前無未截止案件（小額採購 ≤15 萬免上網公告，請直接參考下方歷史採購機關主動聯繫！）")
    else:
        for idx, c in enumerate(open_cases[:8], start=1):
            unit_full = format_unit_full(c["unit_name"], c.get("dept_name", ""))
            contact = " / ".join(filter(None, [c.get("contact_name"), c.get("contact_phone"), c.get("contact_email")]))
            print(f"  {idx}. {c['badge']} {c['title']}")
            print(f"     機關：{unit_full} ｜ 預算：{format_money(c['budget_amount'])} ｜ {c.get('open_state_label')}")
            if contact:
                print(f"     窗口：{contact}")
            print(f"     連結：{c['pcc_url']}")

    print(f"\n【二、近期／歷史決標與潛在客戶窗口】（共 {len(lead_cases)} 筆，顯示前 10 筆）")
    print("-" * 78)
    for idx, c in enumerate(lead_cases[:10], start=1):
        unit_full = format_unit_full(c["unit_name"], c.get("dept_name", ""))
        winners = "、".join(c["winners"][:2]) if c["winners"] else "未載明"
        contact = " / ".join(filter(None, [c.get("contact_name"), c.get("contact_phone"), c.get("contact_email")]))
        print(f"  {idx}. [{c['date_str']}] {c['badge']} {c['title']}")
        print(
            f"     機關：{unit_full} ｜ 預算：{format_money(c['budget_amount'])} ｜ 決標：{format_money(c['award_amount'])} ｜ 得標：{winners}"
        )
        if contact:
            print(f"     窗口：{contact}")

    print("\n" + "=" * 78)
    print("📂 已自動匯出完整報表（可直接用 Excel 或編輯器開啟）：")
    print(f"   1. Excel 報表 (UTF-8 BOM 不亂碼)：{csv_path}")
    print(f"   2. Markdown 完整報告 (含官方連結)：{md_path}")
    print("=" * 78 + "\n")


def run_interactive_prompt(args: argparse.Namespace) -> None:
    print("\n✈️  萊特兄弟有限公司（ALBATROS / RBF）政府標案搜尋器")
    print("-" * 56)
    print("  1) 【日常巡檢】掃描最近 120 天相關招標中與決標案件（預設）")
    print("  2) 【航空大挖寶】挖掘近 5 年航空／飛機模型／飛安宣導歷史決標與承辦電話")
    print("  3) 【禮贈品快篩】只看最近 30 天內全台招標中的宣導品／紀念品／文創標案")
    print("  4) 【自訂搜尋】自行輸入關鍵字與篩選天數")
    choice = input("\n請輸入選項編號 [1-4，直接按 Enter 選 1]：").strip() or "1"

    if choice == "2":
        args.preset = "aviation"
        args.days = 1825
        args.max_budget = 3000000
    elif choice == "3":
        args.preset = "gift"
        args.days = 30
        args.type = "open"
    elif choice == "4":
        kw = input("請輸入搜尋關鍵字（多個請用逗號分隔，如 飛機模型,紀念品,鑰匙圈）：").strip()
        if kw:
            args.keywords = kw
        days_in = input("請輸入往前搜尋天數（0 代表不限年份查全部，預設 180）：").strip()
        if days_in.isdigit():
            args.days = int(days_in)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="萊特兄弟有限公司（RBF）台灣政府採購標案自動搜尋與歷史決標分析腳本"
    )
    parser.add_argument(
        "-p",
        "--preset",
        choices=["default", "aviation", "gift"],
        default="default",
        help="內建關鍵字組合：default(日常綜合)、aviation(航空與模型深挖)、gift(禮贈品快篩)",
    )
    parser.add_argument(
        "-k",
        "--keywords",
        type=str,
        default="",
        help="自訂關鍵字，以逗號分隔（例如：'飛機模型,機場,鑰匙圈,臂章'），設定後將優先於 preset",
    )
    parser.add_argument(
        "-d",
        "--days",
        type=int,
        default=120,
        help="搜尋最近 N 天內的公告（設為 0 則不限年份搜尋所有歷史紀錄，預設：120）",
    )
    parser.add_argument(
        "-m",
        "--max-budget",
        type=int,
        default=1500000,
        help="預算／決標金額上限（預設 1500000 即 150 萬未達公告金額上限；設 0 為不限金額）",
    )
    parser.add_argument(
        "-t",
        "--type",
        choices=["all", "open", "award"],
        default="all",
        help="篩選公告類型：all(全部)、open(只看招標/徵求中)、award(只看決標紀錄)",
    )
    parser.add_argument(
        "-u",
        "--unit",
        type=str,
        default="",
        help="篩選機關名稱包含特定字詞（例如：'航空' 或 '臺北市' 或 '桃園'）",
    )
    parser.add_argument(
        "--detail-limit",
        type=int,
        default=18,
        help="自動抓取幾筆標案的詳細聯絡電話、Email 與截止時間（預設：18）",
    )
    parser.add_argument(
        "--no-filter",
        action="store_true",
        help="關閉工程／修繕／清潔等無關雜訊自動過濾",
    )
    parser.add_argument(
        "-o",
        "--out-dir",
        type=str,
        default="reports",
        help="報表輸出資料夾路徑（預設：reports）",
    )
    parser.add_argument(
        "-i",
        "--interactive",
        action="store_true",
        help="啟動互動式選單模式",
    )
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    if args.interactive:
        run_interactive_prompt(args)

    if args.keywords.strip():
        custom_kws = [k.strip() for k in re.split(r"[,，、\s]+", args.keywords.strip()) if k.strip()]
        keyword_plan = [(kw, 1) for kw in custom_kws]
    else:
        keyword_plan = PRESET_KEYWORDS[args.preset]

    results = search_and_collect(
        keyword_plan=keyword_plan,
        days=args.days,
        max_budget=args.max_budget,
        notice_filter=args.type,
        unit_keyword=args.unit.strip(),
        enable_noise_filter=not args.no_filter,
        detail_limit=args.detail_limit,
    )

    repo_root = Path(__file__).resolve().parent
    out_dir = Path(args.out_dir)
    if not out_dir.is_absolute():
        out_dir = repo_root / out_dir

    csv_path, md_path = export_reports(results, out_dir, args)
    print_terminal_summary(results, csv_path, md_path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
