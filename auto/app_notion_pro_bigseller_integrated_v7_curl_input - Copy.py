import os
import re
import json
import ast
from io import BytesIO
from datetime import datetime
from typing import Dict, Any, List, Tuple, Optional

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import requests

# PDF / barcode / qr
from reportlab.pdfgen import canvas
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.graphics.barcode import code128
from reportlab.graphics.barcode import qr
from reportlab.graphics.shapes import Drawing
from reportlab.graphics import renderPDF

import zipfile


# ============================================================
#                       CONFIG / STORAGE
# ============================================================
ORDERS_FILE_KEY = "uploaded_orders"
SKU_MEMORY_FILE = "sku_memory.json"
PRINTED_MEMORY_FILE = "printed_ids.json"

MAX_LABELS_PER_PDF_DEFAULT = 500

# Font names used by ReportLab (will be set by _ensure_fonts)
FONT_REG = "Helvetica"
FONT_BOLD = "Helvetica-Bold"


# ============================================================
#                       UTIL
# ============================================================
def load_json(path: str, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path: str, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        st.error(f"Lỗi lưu file {path}: {e}")


def safe_uid(prefix: str, s: str) -> str:
    return f"{prefix}-{abs(hash(s))}"


def sstr(x) -> str:
    if x is None:
        return ""
    try:
        if pd.isna(x):
            return ""
    except Exception:
        pass
    return str(x).strip()


def split_ids(ids_text: str) -> List[str]:
    if not ids_text:
        return []
    txt = ids_text.replace("\n", ",").replace("\t", ",")
    parts = [p.strip() for p in txt.split(",") if p.strip()]
    seen = set()
    out = []
    for p in parts:
        if p not in seen:
            seen.add(p)
            out.append(p)
    return out


def join_ids(ids: List[str]) -> str:
    return ", ".join(ids)


def mark_ids_as_printed(new_ids: List[str], printed_ids: List[str]) -> List[str]:
    s = set(printed_ids)
    s.update(new_ids)
    return sorted(s)


def calc_print_stats(orders_with_sku: pd.DataFrame, printed_ids: List[str]) -> Dict[str, int]:
    printed_set = set(printed_ids)
    total_orders = int(orders_with_sku["ID đơn hàng"].nunique())
    printed_orders = int(
        orders_with_sku[orders_with_sku["ID đơn hàng"].isin(printed_set)]["ID đơn hàng"].nunique()
    )
    return {
        "total_orders": total_orders,
        "printed_orders": printed_orders,
        "not_printed_orders": total_orders - printed_orders,
    }


def status_of_ids(ids_text: str, printed_set: set) -> Tuple[str, int, int]:
    ids_list = split_ids(ids_text)
    total = len(ids_list)
    printed_count = sum(1 for x in ids_list if x in printed_set)
    if total <= 0:
        return ("none", printed_count, total)
    if printed_count == 0:
        return ("bad", printed_count, total)
    if printed_count == total:
        return ("ok", printed_count, total)
    return ("warn", printed_count, total)


def tag_name(kind: str) -> str:
    if kind == "ok":
        return "Đã in"
    if kind == "warn":
        return "Đang in"
    return "Chưa in"


def tag_chip_html(kind: str, pc: int, total: int) -> str:
    if kind == "none":
        return '<span class="chip bad">⚠️ Không có ID</span>'
    if kind == "bad":
        return '<span class="chip bad">🖨 Chưa in</span>'
    if kind == "ok":
        return '<span class="chip ok">✅ Đã in</span>'
    return f'<span class="chip warn">⏳ Đang in {pc}/{total}</span>'


def first_existing_col(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    cols = set(df.columns)
    for c in candidates:
        if c in cols:
            return c
    return None


# ============================================================
#                       LOAD / BUILD DATA
# ============================================================
@st.cache_data(show_spinner=False)
def load_orders_from_excel(file) -> pd.DataFrame:
    df = pd.read_excel(file)

    # tối thiểu để tool SKU hoạt động
    required = ["ID đơn hàng", "Số lượng", "Tên phân loại"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        st.error("File Excel thiếu cột bắt buộc: " + ", ".join(missing))
        st.stop()

    # optional
    if "Link hình ảnh" not in df.columns:
        df["Link hình ảnh"] = ""

    if "SKU" not in df.columns:
        df["SKU"] = ""

    df["ID đơn hàng"] = df["ID đơn hàng"].astype(str)
    if "ID nội bộ" in df.columns:
        df["ID nội bộ"] = df["ID nội bộ"].astype(str)
    df["Số lượng"] = pd.to_numeric(df["Số lượng"], errors="coerce").fillna(0).astype(int)
    df["Tên phân loại"] = df["Tên phân loại"].astype(str).str.strip()
    df["Link hình ảnh"] = df["Link hình ảnh"].astype(str)
    df["SKU"] = df["SKU"].astype(str)

    return df


# ============================================================
#                 BIGSELLER (API) - LOAD DATA
# ============================================================
def _bigseller_min_headers(cookie: str) -> Dict[str, str]:
    # BigSeller đôi khi trả về HTML/404 nếu thiếu một số header "browser-like".
    # Các header dưới đây là bản tối giản nhưng khá giống request từ Chrome.
    return {
        "accept": "application/json, text/plain, */*",
        "accept-language": "vi,en-US;q=0.9,en;q=0.8",
        "content-type": "application/json",
        "clienttype": "1",
        "origin": "https://www.bigseller.com",
        "referer": "https://www.bigseller.com/web/order/index.htm?status=new",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-origin",
        "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "cookie": cookie.strip(),
    }


def parse_bigseller_curl(curl_text: str) -> Tuple[str, Dict[str, str], Dict[str, Any]]:
    """Parse cURL copied from DevTools (Copy as cURL).

    Hỗ trợ cả dạng Windows CMD (có dấu ^, ^") và dạng bash.

    Returns:
        (url, headers, payload_json)

    Notes:
        - Bỏ qua các header theo dõi (baggage, sentry-trace, priority, sec-ch-ua*, sec-fetch*).
        - Nếu cURL có cả -b và -H cookie:, ưu tiên -b.
    """
    raw = (curl_text or "").strip()
    if not raw:
        raise ValueError("cURL rỗng")

    # 1) Normalize Windows CMD escaping
    txt = raw
    # nối dòng kiểu: ^\n
    txt = re.sub(r"\^\s*\r?\n", " ", txt)
    # unescape: ^" -> " ; ^% -> %
    txt = txt.replace('^"', '"').replace('^%', '%')
    # một số bản copy có ^ trước { } hoặc :
    txt = txt.replace('^{', '{').replace('^}', '}').replace('^:', ':')
    # remove caret còn lại (best effort)
    txt = txt.replace('^', '')

    # 2) Extract URL
    m = re.search(r"\bcurl\s+(?:-X\s+\w+\s+)?\"?(https?://[^\"\s]+)\"?", txt, flags=re.IGNORECASE)
    if not m:
        raise ValueError("Không tìm thấy URL trong cURL")
    url = m.group(1).strip()

    # 3) Extract cookie (prefer -b)
    cookie = ""
    mb = re.search(r"\s-b\s+\"([^\"]*)\"", txt)
    if mb:
        cookie = (mb.group(1) or "").strip()
    if not cookie:
        mhc = re.findall(r"-H\s+\"cookie:\s*([^\"]*)\"", txt, flags=re.IGNORECASE)
        if mhc:
            cookie = (mhc[-1] or "").strip()

    # 4) Extract headers
    headers: Dict[str, str] = {}
    for hv in re.findall(r"-H\s+\"([^\"]+)\"", txt):
        if ":" not in hv:
            continue
        k, v = hv.split(":", 1)
        k = (k or "").strip().lower()
        v = (v or "").strip()
        if not k:
            continue
        # bỏ các header noise
        if k in {"baggage", "sentry-trace", "priority"}:
            continue
        if k.startswith("sec-ch-ua"):
            continue
        if k.startswith("sec-fetch"):
            continue
        headers[k] = v

    if cookie:
        headers["cookie"] = cookie

    # 5) Extract payload
    payload_text = ""
    md = re.search(r"--data-raw\s+\"(.*?)\"", txt)
    if not md:
        md = re.search(r"--data\s+\"(.*?)\"", txt)
    if md:
        payload_text = md.group(1)
    payload_text = (payload_text or "").strip()

    payload: Dict[str, Any] = {}
    if payload_text:
        # payload đôi khi đã là JSON chuẩn sau normalize
        try:
            payload = json.loads(payload_text)
        except Exception:
            # fallback: thử thay \\"
            try:
                payload = json.loads(payload_text.encode("utf-8", "ignore").decode("unicode_escape"))
            except Exception:
                raise ValueError("Không parse được JSON payload từ cURL")

    # đảm bảo content-type
    if "content-type" not in headers:
        headers["content-type"] = "application/json"
    if "accept" not in headers:
        headers["accept"] = "application/json, text/plain, */*"
    if "clienttype" not in headers:
        headers["clienttype"] = "1"
    if "origin" not in headers:
        headers["origin"] = "https://www.bigseller.com"
    if "referer" not in headers:
        headers["referer"] = "https://www.bigseller.com/web/order/index.htm"
    if "user-agent" not in headers:
        headers["user-agent"] = (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        )

    if "cookie" not in headers or not str(headers.get("cookie") or "").strip():
        raise ValueError("cURL không có cookie (-b hoặc header cookie:)")

    return url, headers, payload


def fetch_bigseller_orders_page(
    url: str,
    headers: Dict[str, str],
    payload_template: Dict[str, Any],
    page_no: int = 1,
    page_size: int = 50,
    timeout_sec: int = 30,
) -> Dict[str, Any]:
    """Gọi API BigSeller dựa trên cURL người dùng dán.
    - URL lấy từ cURL.
    - Header/Cookie lấy từ cURL.
    - Payload lấy từ cURL, chỉ override pageNo/pageSize.
    """
    if not url:
        raise ValueError("Thiếu URL")
    payload = dict(payload_template or {})
    payload["pageNo"] = int(page_no)
    payload["pageSize"] = int(page_size)

    r = requests.post(url, headers=headers, json=payload, timeout=timeout_sec)
    if r.status_code != 200:
        raise Exception(f"HTTP {r.status_code}: {r.text[:400]}")

    # Một số trường hợp hết phiên sẽ trả về HTML/redirect thay vì JSON
    ct = (r.headers.get("content-type") or "").lower()
    txt_head = (r.text or "")[:200].lower()
    if ("application/json" not in ct) and ("{" not in txt_head):
        raise Exception(
            "Phản hồi không phải JSON (có thể hết phiên / bị redirect). "
            f"content-type={ct!r}, head={r.text[:200]!r}"
        )

    try:
        return r.json()
    except Exception:
        raise Exception(f"Không parse được JSON. Raw: {r.text[:400]}")


def _deep_get(obj: Any, path: List[str], default=None):
    cur = obj
    for k in path:
        if isinstance(cur, dict) and k in cur:
            cur = cur[k]
        else:
            return default
    return cur


def _guess_list(resp: Dict[str, Any]) -> List[Dict[str, Any]]:
    # phổ biến: data.list / data.pageList / data.records / list
    # BigSeller đôi khi bọc thêm lớp page/pageInfo/result
    for p in (
        ["data", "list"],
        ["data", "pageList"],
        ["data", "records"],
        ["data", "rows"],
        ["data", "page", "list"],
        ["data", "page", "records"],
        ["data", "page", "rows"],
        ["data", "pageInfo", "list"],
        ["data", "pageInfo", "records"],
        ["data", "result", "list"],
        ["data", "result", "records"],
        ["data", "data", "list"],
        ["data", "data"],
        ["list"],
    ):
        v = _deep_get(resp, p, None)
        if isinstance(v, list):
            return v
    # fallback: tìm list đầu tiên ở tầng data
    data = resp.get("data")
    if isinstance(data, dict):
        for _, v in data.items():
            if isinstance(v, list):
                return v
    return []


def _guess_items(order: Dict[str, Any]) -> List[Dict[str, Any]]:
    for key in ("orderItemList", "itemList", "items", "goodsList", "productList", "detailList"):
        v = order.get(key)
        if isinstance(v, list):
            return v
    return []


def bigseller_to_orders_df(resp: Dict[str, Any], bucket: str = "") -> pd.DataFrame:
    """Chuyển response BigSeller thành DataFrame theo schema tool đang dùng:
    - ID đơn hàng, Số lượng, Tên phân loại, Link hình ảnh, SKU (optional)
    + một số cột vận đơn để in phiếu (nếu có).
    """
    orders = _guess_list(resp)
    rows: List[Dict[str, Any]] = []

    for od in orders:
        platform_oid = sstr(od.get("platformOrderId") or od.get("platform_order_id") or od.get("platformOrderNo") or "")
        internal_oid = sstr(od.get("id") or od.get("orderId") or od.get("orderSn") or "")
        oid = platform_oid or internal_oid
        bs_internal_id = internal_oid

        if not oid:
            continue

        tracking = sstr(od.get("trackingNo") or od.get("trackingNumber") or od.get("logisticsNo") or od.get("awb"))
        receiver = sstr(od.get("contactPerson") or od.get("receiverName") or od.get("consignee") or od.get("recipientName") or od.get("name"))
        phone = sstr(od.get("receiverPhone") or od.get("consigneePhone") or od.get("phone") or od.get("mobile"))
        address = sstr(od.get("recipient") or od.get("receiverAddress") or od.get("address") or od.get("fullAddress"))
        cod = od.get("codAmount") or od.get("cod") or od.get("cashOnDeliveryAmount")

        carrier = sstr(od.get("logisticsCompany") or od.get("carrierName") or od.get("shippingProvider"))
        platform = sstr(od.get("platform") or od.get("platformName") or od.get("channel") or "BigSeller")

        # Các cờ in từ BigSeller (nếu có)
        try:
            print_bill_mark = int(od.get("printBillMark") or 0)
        except Exception:
            print_bill_mark = 0
        try:
            print_label_mark = int(od.get("printLabelMark") or 0)
        except Exception:
            print_label_mark = 0
        try:
            print_pick_mark = int(od.get("printPickListMark") or 0)
        except Exception:
            print_pick_mark = 0
        try:
            print_ship_label_mark = int(od.get("printShipLabelMark") or 0)
        except Exception:
            print_ship_label_mark = 0
        bs_printed_flag = (print_bill_mark == 1) or (print_label_mark == 1) or (print_pick_mark == 1) or (print_ship_label_mark == 1)


        items = _guess_items(od)
        if not items:
            # vẫn tạo 1 dòng "trống" để không mất đơn
            rows.append(
                {
                    "ID đơn hàng": oid,
                    "ID nội bộ": bs_internal_id,
                    "Số lượng": 0,
                    "Tên phân loại": "(Không có item)",
                    "Tên sản phẩm": "",
                    "Link hình ảnh": "",
                    "SKU nguồn": "",
                    "SKU": "",
                    "Mã vận đơn": tracking,
                    "Tên người nhận": receiver,
                    "Số điện thoại": phone,
                    "Địa chỉ nhận hàng": address,
                    "Số tiền phải thu": cod if cod is not None else "",
                    "Tên vận chuyển": carrier,
                    "Sàn TMĐT": platform,
                    "BS_bucket": bucket,
                    "BS_printed": bs_printed_flag,
                    "BS_printBillMark": print_bill_mark,
                }
            )
            continue

        for it in items:
            # BigSeller: varAttr là "tên phân loại" (ví dụ: Màu hồng) để gộp/nhóm thành SKU nội bộ
            class_name = sstr(it.get("varAttr") or it.get("specName") or it.get("variationName") or it.get("varAttrName") or "")
            product_name = (
                sstr(it.get("itemName"))
                or sstr(it.get("productName"))
                or sstr(it.get("name"))
                or sstr(it.get("title"))
                or sstr(it.get("skuName"))
                or ""
            )

            qty = it.get("quantity") if it.get("quantity") is not None else it.get("qty")
            try:
                qty = int(float(qty)) if qty is not None and qty != "" else 0
            except Exception:
                qty = 0

            img = sstr(it.get("image") or it.get("imageUrl") or it.get("img") or it.get("picture") or it.get("picUrl") or it.get("skuImg") or it.get("inventorySkuImage"))
            source_sku = sstr(it.get("varSku") or it.get("sellerSku") or it.get("sku") or it.get("merchantSku") or it.get("outerSkuId") or it.get("inventorySku") or "")

            rows.append(
                {
                    "ID đơn hàng": oid,
                    "ID nội bộ": bs_internal_id,
                    "Số lượng": qty,
                    "Tên phân loại": (class_name or product_name or "(Chưa rõ phân loại)"),
                    "Tên sản phẩm": product_name,
                    "Link hình ảnh": img,
                    "SKU nguồn": source_sku,
                    "SKU": "",
                    "Mã vận đơn": tracking,
                    "Tên người nhận": receiver,
                    "Số điện thoại": phone,
                    "Địa chỉ nhận hàng": address,
                    "Số tiền phải thu": cod if cod is not None else "",
                    "Tên vận chuyển": carrier,
                    "Sàn TMĐT": platform,
                    "BS_bucket": bucket,
                    "BS_printed": bs_printed_flag,
                    "BS_printBillMark": print_bill_mark,
                }
            )

    df = pd.DataFrame(rows)
    if df.empty:
        return df

    # normalize
    df["ID đơn hàng"] = df["ID đơn hàng"].astype(str)
    df["Số lượng"] = pd.to_numeric(df["Số lượng"], errors="coerce").fillna(0).astype(int)
    df["Tên phân loại"] = df["Tên phân loại"].astype(str).str.strip()
    for c in ("Link hình ảnh", "SKU"):
        if c not in df.columns:
            df[c] = ""
        df[c] = df[c].astype(str)
    return df


def fetch_bigseller_orders_all(
    curl_text: str,
    bucket: str = "",
    max_pages: int = 10,
    page_size: int = 50,
) -> Tuple[pd.DataFrame, List[str], Optional[Dict[str, Any]]]:
    """Fetch nhiều trang, gộp thành 1 DataFrame.
    Trả về (df, logs).
    """
    logs: List[str] = []
    dfs: List[pd.DataFrame] = []
    debug_first_resp: Optional[Dict[str, Any]] = None

    url, headers, payload_template = parse_bigseller_curl(curl_text)

    for p in range(1, int(max_pages) + 1):
        resp = fetch_bigseller_orders_page(url=url, headers=headers, payload_template=payload_template, page_no=p, page_size=page_size)
        if debug_first_resp is None:
            debug_first_resp = resp
        dfp = bigseller_to_orders_df(resp, bucket=bucket)
        if dfp.empty:
            # thêm log debug để biết resp đang trả về gì
            code = resp.get("code")
            msg = resp.get("msg") or resp.get("message") or resp.get("error")
            data_keys = list(resp.get("data", {}).keys()) if isinstance(resp.get("data"), dict) else None
            # đính kèm head JSON để dễ debug (giới hạn độ dài)
            try:
                head = json.dumps(resp, ensure_ascii=False)[:1200]
            except Exception:
                head = str(resp)[:1200]
            logs.append(f"Trang {p}: 0 dòng (dừng). code={code!r}, msg={msg!r}, data_keys={data_keys}")
            logs.append(f"RESP_HEAD: {head}")
            break
        dfs.append(dfp)
        logs.append(f"Trang {p}: {len(dfp)} dòng")

        # dừng sớm nếu API trả về tổng số trang
        total_page = _deep_get(resp, ["data", "page", "totalPage"], None)
        if total_page is not None:
            try:
                if int(p) >= int(total_page):
                    break
            except Exception:
                pass
        # nếu backend có total/pages thì có thể dừng sớm (best effort)
        total = _deep_get(resp, ["data", "total"], None)
        if total is not None:
            try:
                total = int(total)
                if sum(len(x) for x in dfs) >= total:
                    break
            except Exception:
                pass

    if not dfs:
        return pd.DataFrame(), logs, debug_first_resp
    return pd.concat(dfs, ignore_index=True), logs, debug_first_resp



@st.cache_data(show_spinner=False)
def build_grouped_variants(orders_df: pd.DataFrame) -> pd.DataFrame:
    # Group theo "Tên phân loại" (varAttr) để người dùng gán/nhóm thành SKU nội bộ
    def _uniq_join(series: pd.Series) -> str:
        vals = []
        for v in series.astype(str).tolist():
            v = (v or "").strip()
            if v and v.lower() != "nan":
                vals.append(v)
        if not vals:
            return ""
        return ", ".join(sorted(set(vals)))

    agg = dict(
        Link=("Link hình ảnh", "first"),
        Tong_sp=("Số lượng", "sum"),
        ID_text=("ID đơn hàng", lambda x: join_ids(sorted(set(x.astype(str))))),
    )
    if "Tên sản phẩm" in orders_df.columns:
        agg["Ten_sp"] = ("Tên sản phẩm", "first")
    if "SKU nguồn" in orders_df.columns:
        agg["SKU_nguon"] = ("SKU nguồn", _uniq_join)

    grouped = orders_df.groupby("Tên phân loại", as_index=False).agg(**agg)
    grouped["So_don"] = grouped["ID_text"].apply(lambda s: len(split_ids(s)))
    return grouped


def apply_sku_memory(variants_df: pd.DataFrame, sku_memory: Dict[str, Any]) -> pd.DataFrame:
    work = variants_df.copy()
    work["SKU"] = work.get("SKU", "")
    work["Nhóm mã"] = ""
    work["Ghi chú"] = ""

    for idx, row in work.iterrows():
        name = row["Tên phân loại"]
        info = sku_memory.get(name)
        if info:
            work.at[idx, "SKU"] = info.get("sku", "") or work.at[idx, "SKU"]
            work.at[idx, "Nhóm mã"] = info.get("group", "")
            work.at[idx, "Ghi chú"] = info.get("note", "")
    return work


def update_sku_memory_from_editor(editor_df: pd.DataFrame, sku_memory: Dict[str, Any]) -> Dict[str, Any]:
    for _, row in editor_df.iterrows():
        name = str(row["Tên phân loại"])
        sku = str(row.get("SKU", "") or "").strip()
        group = str(row.get("Nhóm mã", "") or "").strip()
        note = str(row.get("Ghi chú", "") or "").strip()

        if any([sku, group, note]):
            sku_memory[name] = {"sku": sku, "group": group, "note": note}
        elif name in sku_memory:
            sku_memory.pop(name, None)
    return sku_memory


# ============================================================
#   PATCHABLE BLOCK: explode_orders_with_sku (SKU_x/SKU_y fix)
# ============================================================
#<PATCH:EXPLODE_START>
def explode_orders_with_sku(orders_df: pd.DataFrame, variants_with_sku: pd.DataFrame) -> pd.DataFrame:
    """
    Merge SKU from memory into orders_df.
    Nếu file Excel đã có SKU, merge sẽ sinh SKU_file / SKU_mem -> gộp lại về SKU.
    Ưu tiên SKU_mem (bộ nhớ) nếu có giá trị; nếu trống thì dùng SKU_file.
    """
    sku_map = variants_with_sku[["Tên phân loại", "SKU", "Nhóm mã", "Ghi chú"]].copy()
    merged = orders_df.merge(sku_map, on="Tên phân loại", how="left", suffixes=("_file", "_mem"))

    # gộp SKU
    if "SKU_mem" in merged.columns:
        if "SKU_file" in merged.columns:
            merged["SKU"] = merged["SKU_mem"].fillna(merged["SKU_file"])
        else:
            merged["SKU"] = merged["SKU_mem"]
    elif "SKU_file" in merged.columns:
        merged["SKU"] = merged["SKU_file"]
    else:
        merged["SKU"] = ""

    # dọn
    for c in ["SKU_file", "SKU_mem"]:
        if c in merged.columns:
            merged.drop(columns=[c], inplace=True)

    # nếu cột này không có trong file thì vẫn tạo rỗng
    for c in ["Nhóm mã", "Ghi chú"]:
        if c not in merged.columns:
            merged[c] = ""

    return merged
#<PATCH:EXPLODE_END>


@st.cache_data(show_spinner=False)
def build_sku_groups(tmp: pd.DataFrame) -> pd.DataFrame:
    sku_groups = (
        tmp.groupby("SKU", as_index=False)
        .agg(
            Anh=("Link hình ảnh", "first"),
            Tong_sp=("Số lượng", "sum"),
            ID_text=("ID đơn hàng", lambda x: join_ids(sorted(set(x.astype(str))))),
        )
    )
    sku_groups["So_don"] = sku_groups["ID_text"].apply(lambda s: len(split_ids(s)))
    return sku_groups


@st.cache_data(show_spinner=False)
def build_variant_in_sku(tmp: pd.DataFrame) -> pd.DataFrame:
    v = (
        tmp.groupby(["SKU", "Tên phân loại"], as_index=False)
        .agg(
            Anh=("Link hình ảnh", "first"),
            Tong_sp=("Số lượng", "sum"),
            ID_text=("ID đơn hàng", lambda x: join_ids(sorted(set(x.astype(str))))),
        )
    )
    v["So_don"] = v["ID_text"].apply(lambda s: len(split_ids(s)))
    return v


# ============================================================
#             GLOBAL CLIPBOARD HANDLER (FIXED)
# ============================================================
def ensure_state():
    st.session_state.setdefault("clipboard_text", "")
    st.session_state.setdefault("clipboard_nonce", 0)
    st.session_state.setdefault("copy_counts", {})
    st.session_state.setdefault("open_sku", None)

    st.session_state.setdefault("selected_skus", {})
    st.session_state.setdefault("sku_checkbox_keys", set())

    st.session_state.setdefault("show_picklist", False)
    st.session_state.setdefault("picklist_show_variants", False)

    st.session_state.setdefault("label_files", [])
    st.session_state.setdefault("label_zip", None)

    st.session_state.setdefault("active_tab_idx", 0)  # default SKU Database

    # BigSeller (API) cache in-session
    st.session_state.setdefault("bigseller_df", None)
    st.session_state.setdefault("bigseller_logs", [])


def clipboard_component():
    text = st.session_state.get("clipboard_text", "")
    nonce = int(st.session_state.get("clipboard_nonce", 0))

    components.html(
        f"""
        <script>
          (function() {{
            const nonce = {nonce};
            const text = {json.dumps(text)};
            window.__ot_last_nonce = window.__ot_last_nonce || 0;
            if (!nonce || nonce === window.__ot_last_nonce) return;
            window.__ot_last_nonce = nonce;

            function safeParent() {{
              try {{ return window.parent && window.parent.document ? window.parent : window; }}
              catch(e) {{ return window; }}
            }}
            const P = safeParent();
            const doc = P.document || document;

            function ensureBar() {{
              let bar = doc.getElementById("__ot_clipbar");
              if (bar) return bar;

              bar = doc.createElement("div");
              bar.id = "__ot_clipbar";
              bar.style.position = "fixed";
              bar.style.left = "50%";
              bar.style.bottom = "18px";
              bar.style.transform = "translateX(-50%)";
              bar.style.zIndex = "999999";
              bar.style.display = "none";
              bar.style.maxWidth = "92vw";
              bar.style.width = "680px";
              bar.style.boxShadow = "0 10px 24px rgba(15,23,42,0.14)";
              bar.style.borderRadius = "14px";
              bar.style.border = "1px solid rgba(15,23,42,0.10)";
              bar.style.background = "rgba(255,255,255,0.96)";
              bar.style.backdropFilter = "blur(8px)";
              bar.style.padding = "10px 12px";
              bar.style.fontFamily = 'ui-sans-serif, system-ui, -apple-system, "Segoe UI", Roboto, Helvetica, Arial';

              bar.innerHTML = `
                <div style="display:flex; gap:10px; align-items:center; justify-content:space-between;">
                  <div style="min-width:0;">
                    <div style="font-weight:900; color:#0f172a; line-height:1.2;">Clipboard bị chặn</div>
                    <div id="__ot_clip_preview" style="color:#64748b; font-size:12px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;"></div>
                  </div>

                  <div style="display:flex; gap:8px; align-items:center;">
                    <button id="__ot_clip_btn" style="
                      border-radius:12px; border:1px solid rgba(15,23,42,0.14);
                      background: rgba(37,99,235,0.08);
                      padding: 8px 12px; font-weight:900; cursor:pointer;
                      color:#0f172a;
                    ">📋 BẤM ĐỂ COPY</button>

                    <button id="__ot_clip_close" style="
                      border-radius:12px; border:1px solid rgba(15,23,42,0.14);
                      background: rgba(15,23,42,0.03);
                      padding: 8px 10px; font-weight:900; cursor:pointer;
                      color:#0f172a;
                    ">✖</button>
                  </div>
                </div>
              `;

              doc.body.appendChild(bar);
              bar.querySelector("#__ot_clip_close").onclick = () => {{ bar.style.display = "none"; }};
              return bar;
            }}

            async function tryWriteClipboard(t) {{
              try {{
                if (P.navigator && P.navigator.clipboard && P.navigator.clipboard.writeText) {{
                  await P.navigator.clipboard.writeText(t);
                  return true;
                }}
              }} catch (e1) {{}}
              try {{
                if (navigator.clipboard && navigator.clipboard.writeText) {{
                  await navigator.clipboard.writeText(t);
                  return true;
                }}
              }} catch (e2) {{}}
              return false;
            }}

            function execCopyFallback(t) {{
              try {{
                const ta = doc.createElement("textarea");
                ta.value = t;
                ta.setAttribute("readonly", "");
                ta.style.position = "fixed";
                ta.style.top = "0";
                ta.style.left = "-9999px";
                ta.style.opacity = "0";
                doc.body.appendChild(ta);
                ta.focus();
                ta.select();
                let ok = false;
                try {{ ok = doc.execCommand("copy"); }} catch (e) {{ ok = false; }}
                doc.body.removeChild(ta);
                return ok;
              }} catch (e) {{
                return false;
              }}
            }}

            (async () => {{
              const ok = await tryWriteClipboard(text);
              if (ok) {{
                const old = doc.getElementById("__ot_clipbar");
                if (old) old.style.display = "none";
                return;
              }}

              const bar = ensureBar();
              bar.querySelector("#__ot_clip_preview").textContent = (text || "").slice(0, 180);
              bar.querySelector("#__ot_clip_btn").onclick = async () => {{
                const ok2 = await tryWriteClipboard(text);
                if (ok2 || execCopyFallback(text)) bar.style.display = "none";
              }};
              bar.style.display = "block";
            }})();
          }})();
        </script>
        """,
        height=0,
    )


def do_copy(key: str, text: str):
    st.session_state["clipboard_text"] = text
    st.session_state["clipboard_nonce"] = int(st.session_state.get("clipboard_nonce", 0)) + 1
    counts = st.session_state["copy_counts"]
    counts[key] = int(counts.get(key, 0)) + 1
    st.toast(f"Copied ×{counts[key]}", icon="📋")


# ============================================================
#              PICKLIST PRINT (100x150) - HTML
# ============================================================
def picklist_table_html_100x150(rows: List[Dict[str, Any]]) -> str:
    def esc(s: str) -> str:
        return (s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    trs = []
    for r in rows:
        kind = r.get("kind", "")
        if kind == "title":
            trs.append(f"<tr><td class='title' colspan='2'>{esc(r.get('text',''))}</td></tr>")
        elif kind == "meta":
            trs.append(f"<tr><td class='meta' colspan='2'>{esc(r.get('text',''))}</td></tr>")
        elif kind == "sep":
            trs.append("<tr><td colspan='2' class='sep'></td></tr>")
        else:
            name = esc(str(r.get("name", "")))
            qty = r.get("qty", "")
            qty_txt = "" if qty is None or qty == "" else esc(str(qty))
            bold = bool(r.get("bold", False))
            cls = "name bold" if bold else "name"
            trs.append(
                f"<tr>"
                f"<td class='{cls}'>{name}</td>"
                f"<td class='qty'>{qty_txt}</td>"
                f"</tr>"
            )

    return f"""
    <html>
    <head>
      <meta charset="utf-8" />
      <style>
        @page {{
          size: 100mm 150mm;
          margin: 4mm;
        }}
        body {{
          font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono",
                       "Courier New", monospace;
          margin: 0;
          padding: 0;
          color: #000;
        }}
        .btns {{
          display:flex;
          gap:8px;
          margin: 6px 0 8px 0;
        }}
        button {{
          border-radius: 10px;
          border: 1px solid rgba(0,0,0,0.2);
          background: #fff;
          padding: 6px 10px;
          font-weight: 900;
          cursor: pointer;
        }}
        table {{
          width: 100%;
          border-collapse: collapse;
        }}
        td {{ vertical-align: top; padding: 0; }}
        .title {{ font-weight: 900; font-size: 16px; padding-bottom: 2mm; }}
        .meta {{ font-size: 12px; padding-bottom: 2mm; }}
        .sep {{
          height: 1px;
          border-top: 1px solid rgba(0,0,0,0.2);
          padding: 1.5mm 0;
        }}
        .name {{
          font-size: 14px;
          line-height: 1.25;
          padding-right: 2mm;
          word-break: break-word;
        }}
        .name.bold {{ font-weight: 900; }}
        .qty {{
          font-size: 14px;
          line-height: 1.25;
          text-align: right;
          white-space: nowrap;
          width: 18mm; /* cột số lượng thẳng hàng */
        }}
        @media print {{
          .btns {{ display:none; }}
          body {{ margin:0; }}
        }}
      </style>
    </head>
    <body>
      <div class="btns">
        <button onclick="window.print()">🖨 In</button>
      </div>
      <table>
        {''.join(trs)}
      </table>
    </body>
    </html>
    """


def build_picklist_rows(
    pick_df: pd.DataFrame,
    show_variants: bool,
    detail_df: Optional[pd.DataFrame] = None,
) -> List[Dict[str, Any]]:
    now_txt = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    rows: List[Dict[str, Any]] = [
        {"kind": "title", "text": "PHIẾU NHẶT HÀNG"},
        {"kind": "meta", "text": now_txt},
        {"kind": "sep"},
    ]

    if not show_variants:
        for _, r in pick_df.iterrows():
            rows.append({"kind": "sku", "name": str(r["SKU"]).strip(), "qty": int(r["Số lượng"]), "bold": False})
        return rows

    if detail_df is None:
        detail_df = pd.DataFrame(columns=["SKU", "Tên phân loại", "SL"])

    for _, r in pick_df.iterrows():
        sku = str(r["SKU"]).strip()
        rows.append({"kind": "sku", "name": sku, "qty": "", "bold": True})

        sub = detail_df[detail_df["SKU"].astype(str) == sku]
        for _, vr in sub.iterrows():
            vname = str(vr["Tên phân loại"]).strip()
            vqty = int(vr["SL"])
            rows.append({"kind": "variant", "name": f"↳ {vname}", "qty": vqty, "bold": False})

    return rows


# ============================================================
#         SHIPPING LABEL PDF (100x150) - REPORTLAB
# ============================================================

#<PATCH:FONTS_START>
def _ensure_fonts():
    """
    Windows: ưu tiên font hệ thống có tiếng Việt (Segoe UI / Tahoma / Arial).
    Nếu không đăng ký được thì fallback Helvetica.
    """
    global FONT_REG, FONT_BOLD

    # already ok?
    try:
        pdfmetrics.getFont(FONT_REG)
        pdfmetrics.getFont(FONT_BOLD)
        return
    except Exception:
        pass

    windir = os.environ.get("WINDIR", r"C:\Windows")
    font_dir = os.path.join(windir, "Fonts")

    candidates = [
        ("OT-SegoeUI", "segoeui.ttf", "segoeuib.ttf"),
        ("OT-Tahoma", "tahoma.ttf", "tahomabd.ttf"),
        ("OT-Arial", "arial.ttf", "arialbd.ttf"),
    ]

    for prefix, reg_file, bold_file in candidates:
        reg_path = os.path.join(font_dir, reg_file)
        bold_path = os.path.join(font_dir, bold_file)

        if os.path.exists(reg_path):
            try:
                pdfmetrics.registerFont(TTFont(prefix, reg_path))
                FONT_REG = prefix
            except Exception:
                continue

            if os.path.exists(bold_path):
                try:
                    pdfmetrics.registerFont(TTFont(prefix + "-B", bold_path))
                    FONT_BOLD = prefix + "-B"
                except Exception:
                    FONT_BOLD = FONT_REG
            else:
                FONT_BOLD = FONT_REG

            return

    FONT_REG = "Helvetica"
    FONT_BOLD = "Helvetica-Bold"
#<PATCH:FONTS_END>


def _draw_wrapped(c: canvas.Canvas, text: str, x: float, y: float, w: float, font: str, size: int, leading: float):
    c.setFont(font, size)
    words = (text or "").split()
    lines = []
    cur = ""
    for w0 in words:
        t = (cur + " " + w0).strip()
        if c.stringWidth(t, font, size) <= w:
            cur = t
        else:
            if cur:
                lines.append(cur)
            cur = w0
    if cur:
        lines.append(cur)

    yy = y
    for ln in lines:
        c.drawString(x, yy, ln)
        yy -= leading
    return yy


def _qr_drawing(data: str, size_pt: float) -> Drawing:
    widget = qr.QrCodeWidget(data or "")
    bounds = widget.getBounds()
    w = bounds[2] - bounds[0]
    h = bounds[3] - bounds[1]
    d = Drawing(size_pt, size_pt)
    d.add(widget)
    widget.scale(size_pt / w, size_pt / h)
    return d


def draw_shipping_label_one_page(c: canvas.Canvas, order: Dict[str, Any], items: pd.DataFrame):
    """
    Phiếu giao hàng 100x150mm (gần giống mẫu), mỗi trang 1 phiếu.
    """
    W, H = 100 * mm, 150 * mm
    m = 3.5 * mm

    c.setLineWidth(1)
    c.rect(m, m, W - 2 * m, H - 2 * m)

    # Header
    c.setFont(FONT_BOLD, 11)
    c.drawString(m + 3, H - m - 12, sstr(order.get("platform", "TikTok Shop")))
    c.drawCentredString(W / 2, H - m - 12, sstr(order.get("carrier", "J&T Express")))
    c.drawRightString(W - m - 3, H - m - 12, sstr(order.get("service", "ET")))

    # Tracking barcode
    track = sstr(order.get("tracking", ""))
    if track:
        bc = code128.Code128(track, barHeight=14 * mm, barWidth=0.35)
        bc_w = bc.width
        x_bc = (W - bc_w) / 2
        y_bc = H - m - 12 - 18 * mm
        bc.drawOn(c, x_bc, y_bc)
        c.setFont(FONT_BOLD, 12)
        c.drawCentredString(W / 2, y_bc - 12, track)

    # Side barcodes (optional)
    if track:
        side_bc = code128.Code128(track, barHeight=20 * mm, barWidth=0.25)
        c.saveState()
        c.translate(m + 2.5 * mm, H - m - 35 * mm)
        c.rotate(90)
        side_bc.drawOn(c, 0, 0)
        c.restoreState()

        c.saveState()
        c.translate(W - m - 2.5 * mm, H - m - 35 * mm)
        c.rotate(90)
        side_bc.drawOn(c, 0, -side_bc.width)
        c.restoreState()

    # Middle boxes
    y_top = H - m - 12 - 20 * mm - 20
    box_h = 48 * mm
    left_w = 62 * mm
    right_w = (W - 2 * m) - left_w - 2
    x0 = m + 1
    y0 = y_top - box_h

    c.rect(x0, y0, left_w, box_h)
    c.rect(x0 + left_w + 2, y0, right_w, box_h)

    # Left box content
    c.setFont(FONT_BOLD, 9)
    c.drawString(x0 + 3, y_top - 12, "Đối tác giao hàng")
    c.setFont(FONT_REG, 9)
    c.drawString(x0 + 3, y_top - 24, sstr(order.get("carrier_line", ""))[:38])

    c.setFont(FONT_BOLD, 9)
    c.drawString(x0 + 3, y_top - 38, "Người nhận")
    c.setFont(FONT_BOLD, 10)
    c.drawString(x0 + 3, y_top - 52, sstr(order.get("receiver", ""))[:30])

    c.setFont(FONT_REG, 9)
    c.drawString(x0 + 3, y_top - 64, sstr(order.get("phone", ""))[:30])

    addr = sstr(order.get("address", ""))
    _draw_wrapped(c, addr, x0 + 3, y_top - 78, left_w - 6, FONT_REG, 9, 11)

    # Right box content (COD + QR)
    xr = x0 + left_w + 2
    cod = sstr(order.get("cod", ""))
    c.setFont(FONT_BOLD, 14)
    c.drawCentredString(xr + right_w / 2, y_top - 22, cod if cod else " ")

    qdata = track or sstr(order.get("order_id", ""))
    d = _qr_drawing(qdata, 24 * mm)
    renderPDF.draw(d, c, xr + right_w - 26 * mm, y0 + 6 * mm)

    # Order ID
    c.setFont(FONT_BOLD, 10)
    c.drawString(x0 + 3, y0 - 12, f"Order ID: {sstr(order.get('order_id',''))}")

    # Bottom items table
    table_top = y0 - 16
    table_h = 36 * mm
    ty0 = table_top - table_h
    c.rect(m + 1, ty0, W - 2 * m - 2, table_h)

    c.setLineWidth(1)
    c.line(m + 1, table_top - 12, W - m - 1, table_top - 12)

    c.setFont(FONT_BOLD, 9)
    c.drawString(m + 4, table_top - 9, "Item")
    c.drawString(m + 22, table_top - 9, "Name")
    c.drawRightString(W - m - 6, table_top - 9, "Qty")

    c.setFont(FONT_REG, 8)
    max_rows = 4
    start_y = table_top - 24
    row_gap = 9.5

    if "Số lượng" in items.columns:
        total_qty = int(pd.to_numeric(items["Số lượng"], errors="coerce").fillna(0).sum())
    else:
        total_qty = 0

    shown = items.head(max_rows).copy()
    for i, (_, r) in enumerate(shown.iterrows(), start=1):
        name = sstr(r.get("Tên sản phẩm", "")) or sstr(r.get("Tên phân loại", ""))
        qty = int(r.get("Số lượng", 0) or 0)
        y = start_y - (i - 1) * row_gap

        c.drawString(m + 4, y, str(i))

        name_w = (W - 2 * m - 2) - 44
        nm = name
        while c.stringWidth(nm, FONT_REG, 8) > name_w and len(nm) > 3:
            nm = nm[:-1]
        if nm != name:
            nm = nm[:-3] + "..."
        c.drawString(m + 22, y, nm)

        c.drawRightString(W - m - 6, y, str(qty))

    c.setFont(FONT_BOLD, 9)
    c.drawRightString(W - m - 6, ty0 + 6, f"Total: {total_qty}")

    c.showPage()


def generate_shipping_label_pdfs(
    df_raw: pd.DataFrame,
    order_ids: List[str],
    max_pages_per_pdf: int,
) -> Tuple[List[Dict[str, Any]], Optional[Dict[str, Any]]]:
    """
    Tạo PDF phiếu giao hàng 100x150mm.
    - Mỗi trang 1 phiếu
    - Mỗi file tối đa max_pages_per_pdf (mặc định 500)
    - Nếu nhiều file => tạo ZIP chứa tất cả
    """
    _ensure_fonts()

    files: List[Dict[str, Any]] = []
    chunks = [order_ids[i : i + max_pages_per_pdf] for i in range(0, len(order_ids), max_pages_per_pdf)]
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    # mapping linh hoạt cho file excel mới (có thể lệch tên chút)
    col_tracking = first_existing_col(df_raw, ["Mã vận đơn", "Mã vận chuyển", "Tracking", "Tracking No", "AWB"])
    col_receiver = first_existing_col(df_raw, ["Tên người nhận", "Người nhận", "Receiver", "Recipient"])
    col_phone = first_existing_col(df_raw, ["Số điện thoại", "SĐT", "Phone", "Mobile"])
    col_addr = first_existing_col(df_raw, ["Địa chỉ nhận hàng", "Địa chỉ", "Address"])
    col_cod = first_existing_col(df_raw, ["Số tiền phải thu", "COD", "Tiền thu hộ"])
    col_carrier = first_existing_col(df_raw, ["Tên vận chuyển", "Đơn vị vận chuyển", "Carrier"])
    col_platform = first_existing_col(df_raw, ["Sàn TMĐT", "Nền tảng", "Platform"])

    col_product = first_existing_col(df_raw, ["Tên sản phẩm", "Sản phẩm", "Product"])
    # fallback dùng Tên phân loại luôn có

    for idx, chunk in enumerate(chunks, start=1):
        buf = BytesIO()
        c = canvas.Canvas(buf, pagesize=(100 * mm, 150 * mm))
        c.setFont(FONT_REG, 9)

        for oid in chunk:
            sub = df_raw[df_raw["ID đơn hàng"].astype(str) == str(oid)].copy()

            tracking = sstr(sub[col_tracking].iloc[0]) if col_tracking and len(sub) else ""
            receiver = sstr(sub[col_receiver].iloc[0]) if col_receiver and len(sub) else ""
            phone = sstr(sub[col_phone].iloc[0]) if col_phone and len(sub) else ""
            address = sstr(sub[col_addr].iloc[0]) if col_addr and len(sub) else ""
            carrier_line = sstr(sub[col_carrier].iloc[0]) if col_carrier and len(sub) else ""
            platform = sstr(sub[col_platform].iloc[0]) if col_platform and len(sub) else "TikTok Shop"

            cod = ""
            if col_cod and len(sub):
                v = sub[col_cod].iloc[0]
                if not pd.isna(v):
                    try:
                        cod = f"{int(float(v)):,}".replace(",", ".")
                    except Exception:
                        cod = sstr(v)

            carrier_short = "J&T Express" if ("j&t" in carrier_line.lower()) else (carrier_line or "J&T Express")
            service = "ET"

            order = {
                "platform": platform,
                "carrier": carrier_short,
                "service": service,
                "carrier_line": carrier_line,
                "tracking": tracking,
                "order_id": str(oid),
                "receiver": receiver,
                "phone": phone,
                "address": address,
                "cod": cod,
            }

            # items for table
            cols = []
            if col_product:
                cols.append(col_product)
            cols += ["Tên phân loại", "Số lượng"]
            cols = [cname for cname in cols if cname in sub.columns]
            items = sub[cols].copy() if cols else pd.DataFrame(columns=["Tên phân loại", "Số lượng"])
            if "Số lượng" in items.columns:
                items["Số lượng"] = pd.to_numeric(items["Số lượng"], errors="coerce").fillna(0).astype(int)

            # normalize item name key
            if col_product and col_product in items.columns and "Tên sản phẩm" not in items.columns:
                items.rename(columns={col_product: "Tên sản phẩm"}, inplace=True)

            draw_shipping_label_one_page(c, order, items)

        c.save()
        pdf_bytes = buf.getvalue()
        buf.close()

        if len(chunks) > 1:
            name = f"phieu_giao_hang_{ts}_part{idx}_({len(chunk)}).pdf"
        else:
            name = f"phieu_giao_hang_{ts}_({len(chunk)}).pdf"
        files.append({"name": name, "bytes": pdf_bytes})

    zip_obj = None
    if len(files) >= 2:
        zbuf = BytesIO()
        with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
            for f in files:
                z.writestr(f["name"], f["bytes"])
        zip_obj = {"name": f"phieu_giao_hang_{ts}_ALL.zip", "bytes": zbuf.getvalue()}
        zbuf.close()

    return files, zip_obj


# ============================================================
#                UPGRADE SYSTEM (SELF PATCH)
# ============================================================
def _read_self_file(app_path: str) -> str:
    with open(app_path, "r", encoding="utf-8") as f:
        return f.read()


def _write_self_file(app_path: str, text: str):
    with open(app_path, "w", encoding="utf-8") as f:
        f.write(text)


def _backup_file(app_path: str) -> str:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    bkp = app_path + f".bak_{ts}"
    with open(app_path, "r", encoding="utf-8") as fsrc:
        content = fsrc.read()
    with open(bkp, "w", encoding="utf-8") as fdst:
        fdst.write(content)
    return bkp


def apply_patch_text(app_text: str, patch_text: str) -> Tuple[str, List[str]]:
    """
    Patch format đơn giản để bạn dán:

    OP:REPLACE_BETWEEN
    START:#<PATCH:EXPLODE_START>
    END:#<PATCH:EXPLODE_END>
    CONTENT:
    <dán code mới vào đây>
    END_CONTENT

    (có thể nhiều khối REPLACE_BETWEEN)

    hoặc OP:REGEX_REPLACE
    PATTERN:<regex>
    FLAGS:DOTALL|IGNORECASE
    REPL:
    <replacement>
    END_REPL
    """
    logs = []
    out = app_text

    lines = patch_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()

        if line == "OP:REPLACE_BETWEEN":
            i += 1
            start = end = None
            # read START/END
            while i < len(lines) and lines[i].strip() != "CONTENT:":
                l = lines[i].strip()
                if l.startswith("START:"):
                    start = l[len("START:"):].strip()
                elif l.startswith("END:"):
                    end = l[len("END:"):].strip()
                i += 1

            if i >= len(lines) or lines[i].strip() != "CONTENT:":
                logs.append("❌ PATCH lỗi: thiếu dòng CONTENT:")
                break

            i += 1
            content_lines = []
            while i < len(lines) and lines[i].strip() != "END_CONTENT":
                content_lines.append(lines[i])
                i += 1

            if i >= len(lines):
                logs.append("❌ PATCH lỗi: thiếu END_CONTENT")
                break

            i += 1  # skip END_CONTENT

            if not start or not end:
                logs.append("❌ PATCH lỗi: thiếu START hoặc END")
                continue

            start_idx = out.find(start)
            end_idx = out.find(end)
            if start_idx == -1 or end_idx == -1 or end_idx <= start_idx:
                logs.append(f"❌ Không tìm thấy marker START/END: {start} ... {end}")
                continue

            new_block = "\n".join(content_lines).rstrip() + "\n"
            # keep markers: replace between markers ONLY (exclusive)
            # we will replace from after start marker line to before end marker
            start_line_end = out.find("\n", start_idx)
            if start_line_end == -1:
                logs.append("❌ Marker START lỗi (không có newline)")
                continue

            replace_from = start_line_end + 1
            replace_to = end_idx
            out = out[:replace_from] + new_block + out[replace_to:]
            logs.append(f"✅ REPLACE_BETWEEN ok: {start} → {end}")
            continue

        if line == "OP:REGEX_REPLACE":
            i += 1
            pattern = None
            flags = 0
            repl = ""
            while i < len(lines) and lines[i].strip() != "REPL:":
                l = lines[i].strip()
                if l.startswith("PATTERN:"):
                    pattern = l[len("PATTERN:"):].strip()
                elif l.startswith("FLAGS:"):
                    fl = l[len("FLAGS:"):].strip().upper()
                    if "DOTALL" in fl:
                        flags |= re.DOTALL
                    if "IGNORECASE" in fl:
                        flags |= re.IGNORECASE
                i += 1
            if i >= len(lines) or lines[i].strip() != "REPL:":
                logs.append("❌ PATCH lỗi: thiếu REPL:")
                break
            i += 1
            repl_lines = []
            while i < len(lines) and lines[i].strip() != "END_REPL":
                repl_lines.append(lines[i])
                i += 1
            if i >= len(lines):
                logs.append("❌ PATCH lỗi: thiếu END_REPL")
                break
            i += 1
            repl = "\n".join(repl_lines)

            if not pattern:
                logs.append("❌ PATCH lỗi: thiếu PATTERN")
                continue

            new_out, n = re.subn(pattern, repl, out, count=1, flags=flags)
            out = new_out
            logs.append(f"✅ REGEX_REPLACE: replaced={n}")
            continue

        i += 1

    return out, logs


# ============================================================
#                       UI / CSS
# ============================================================
def inject_css():
    st.markdown(
        """
        <style>
          :root{
            --bg:#f6f7fb;
            --card:#ffffff;
            --text:#0f172a;
            --muted:#64748b;
            --border:rgba(15,23,42,0.10);
            --shadow2: 0 6px 16px rgba(15,23,42,0.06);
            --detailYellow: rgba(255, 250, 205, 0.22);
            --detailBorder: rgba(234, 179, 8, 0.18);
          }
          .stApp { background: var(--bg); }
          .block-container { padding-top: 0.8rem; padding-bottom: 1.3rem; max-width: 1560px; }
          #MainMenu, footer { visibility: hidden; height: 0; }
          header { background: transparent !important; }

          html, body, [class*="css"]{
            font-family: ui-sans-serif, system-ui, -apple-system, "Segoe UI", Roboto, Helvetica, Arial;
            color: var(--text);
          }

          section[data-testid="stSidebar"]{
            background: linear-gradient(180deg, #ffffff 0%, #fbfbfe 100%);
            border-right: 1px solid var(--border);
          }

          .stTextInput input, .stTextArea textarea, .stSelectbox div, .stMultiSelect div{
            background: var(--card) !important;
            border: 1px solid rgba(15,23,42,0.12) !important;
            color: var(--text) !important;
            border-radius: 12px !important;
          }

          .stButton button{
            border-radius: 12px !important;
            border: 1px solid rgba(15,23,42,0.12) !important;
            background: var(--card) !important;
            color: var(--text) !important;
            padding: 0.45rem 0.75rem !important;
            font-weight: 900 !important;
          }
          .stButton button:hover{
            background: rgba(37,99,235,0.06) !important;
            border-color: rgba(37,99,235,0.26) !important;
          }

          [data-testid="stMetric"]{
            background: var(--card);
            border: 1px solid var(--border);
            border-radius: 14px;
            padding: 10px 12px 6px 12px;
            box-shadow: var(--shadow2);
          }
          [data-testid="stMetricValue"]{ font-size: 24px !important; }

          .card{
            background: var(--card);
            border: 1px solid var(--border);
            border-radius: 14px;
            padding: 10px 12px;
            box-shadow: var(--shadow2);
          }
          .muted{ color: var(--muted); font-size: 12px; }
          .title{ color: var(--text); font-size: 16px; font-weight: 900; letter-spacing: -0.2px; }

          .chip{
            display:inline-flex; align-items:center; gap:6px;
            padding: 4px 10px;
            border-radius: 999px;
            border: 1px solid rgba(15,23,42,0.12);
            background: rgba(15,23,42,0.04);
            color:#334155;
            font-size: 12px;
            font-weight: 800;
            white-space: nowrap;
          }
          .chip.ok   { background: rgba(22,163,74,0.10);  border-color: rgba(22,163,74,0.22);  color:#166534; }
          .chip.warn { background: rgba(245,158,11,0.12); border-color: rgba(245,158,11,0.24); color:#92400e; }
          .chip.bad  { background: rgba(239,68,68,0.10);  border-color: rgba(239,68,68,0.22);  color:#991b1b; }

          .hr{
            height:1px; border:none;
            background: linear-gradient(90deg, transparent, rgba(15,23,42,0.15), transparent);
            margin: 10px 0;
          }

          .db-header{
            display:grid;
            grid-template-columns: 44px 2.2fr 1.2fr 0.8fr 0.9fr 1.2fr 1.0fr 0.8fr;
            gap:10px;
            padding: 10px 10px;
            border: 1px solid var(--border);
            border-radius: 12px;
            background: rgba(15,23,42,0.03);
            font-size: 12px;
            color: #475569;
            font-weight: 900;
          }
          .db-sku{ font-weight: 950; font-size: 13px; color: #0f172a; line-height: 1.2; }
          .db-sub{ font-size: 12px; color: #64748b; margin-top: 1px; line-height: 1.2; }

          /* Sticky toolbar (không kẹt scroll) */
          span.ot-sticky-marker{ display:none; }
          div[data-testid="stVerticalBlock"]:has(span.ot-sticky-marker){
            position: sticky;
            top: 8px;
            z-index: 2000;
            background: rgba(246,247,251,0.92);
            backdrop-filter: blur(10px);
            border: 1px solid var(--border);
            border-radius: 16px;
            box-shadow: var(--shadow2);
            padding: 10px 10px 6px 10px;
          }

          /* Hover highlight row */
          .ot-skulist div[data-testid="stHorizontalBlock"]{
            border-radius: 14px;
            padding: 4px 6px;
            transition: background 120ms ease;
          }
          .ot-skulist div[data-testid="stHorizontalBlock"]:hover{
            background: rgba(37,99,235,0.06);
          }

          /* Expander detail yellow */
          span.detail-marker{ display:none; }
          div[data-testid="stExpander"]:has(span.detail-marker){
            border: none !important;
            background: transparent !important;
            box-shadow: none !important;
          }
          div[data-testid="stExpander"]:has(span.detail-marker) summary{ display:none !important; }
          div[data-testid="stExpander"]:has(span.detail-marker) .streamlit-expanderContent{
            background: var(--detailYellow) !important;
            border: 1px solid var(--detailBorder) !important;
            border-radius: 16px !important;
            padding: 12px 12px !important;
            box-shadow: var(--shadow2) !important;
          }
          div[data-testid="stExpander"]:has(span.detail-marker) .db-header{
            background: rgba(255,255,255,0.78) !important;
            border-color: rgba(234, 179, 8, 0.14) !important;
          }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_header():
    st.markdown(
        """
        <div class="card" style="background: linear-gradient(135deg, rgba(37,99,235,0.10), rgba(99,102,241,0.08)); border: 1px solid rgba(37,99,235,0.14);">
          <div style="display:flex; align-items:flex-start; justify-content:space-between; gap:12px;">
            <div>
              <div class="title" style="font-size:20px;">📦 OrderTool — Notion Pro (Fast)</div>
              <div class="muted" style="margin-top:4px;">
                SKU Database • chọn nhiều SKU • in phiếu nhặt • xuất phiếu giao hàng PDF (100×150) • có Nâng cấp tự vá lỗi
              </div>
            </div>
            <div>
              <span class="chip" style="background: rgba(37,99,235,0.10); border-color: rgba(37,99,235,0.20); color:#1d4ed8;">SKU view</span>
            </div>
          </div>
        </div>
        <hr class="hr" />
        """,
        unsafe_allow_html=True,
    )


# ============================================================
#                       MAIN
# ============================================================
def main():
    st.set_page_config(page_title="OrderTool — Notion Pro (Fast)", layout="wide")
    inject_css()
    ensure_state()
    clipboard_component()
    render_header()

    


    # ---------------- Sidebar ----------------
    st.sidebar.caption("📥 Nguồn dữ liệu")
    data_source = st.sidebar.radio("", ["BigSeller (API)", "Excel"], index=0, key="data_source")

    uploaded = None
    orders_df_api = None

    if data_source == "Excel":
        st.sidebar.caption("📄 Chọn file Excel")
        uploaded = st.sidebar.file_uploader("", type=["xlsx", "xls"], key=ORDERS_FILE_KEY)
    else:
        st.sidebar.caption("🔐 BigSeller cURL (DevTools → Network → pageList.json → Copy → Copy as cURL)")
        curl_in = st.sidebar.text_area(
            "",
            value=st.session_state.get("bigseller_curl", ""),
            height=220,
            placeholder=(
                "Dán nguyên khối lệnh cURL vào đây (Windows CMD hoặc bash đều được).\n"
                "Ví dụ bắt đầu bằng: curl \"https://www.bigseller.com/api/v1/order/new/pageList.json\" ..."
            ),
            key="bigseller_curl_input",
        )
        st.session_state["bigseller_curl"] = curl_in

        st.sidebar.caption("⚙️ Tham số tải đơn")
        bs_page_size = st.sidebar.selectbox("Số dòng/trang", [20, 50, 100], index=1, key="bigseller_page_size")
        bs_max_pages = st.sidebar.number_input("Số trang tối đa", min_value=1, max_value=200, value=10, step=1, key="bigseller_max_pages")

        if st.sidebar.button("🔄 Tải dữ liệu từ BigSeller", use_container_width=True, disabled=(not curl_in.strip())):
            try:
                with st.spinner("Đang tải BigSeller..."):
                    df_api, logs, debug_first_resp = fetch_bigseller_orders_all(
                        curl_text=curl_in.strip(),
                        bucket="All",
                        max_pages=int(bs_max_pages),
                        page_size=int(bs_page_size),
                    )
                st.session_state["bigseller_df"] = df_api
                st.session_state["bigseller_logs"] = logs
                st.session_state["bigseller_debug_resp"] = debug_first_resp
                st.success(f"Đã tải: {len(df_api)} dòng")
                st.rerun()
            except Exception as e:
                st.error(f"Lỗi tải BigSeller: {e}")

        if st.session_state.get("bigseller_logs"):

            with st.sidebar.expander("📄 Log tải dữ liệu", expanded=False):
                st.code("\n".join(st.session_state["bigseller_logs"]), language="text")

        # Debug response (ẩn mặc định) để biết API trả về cấu trúc gì khi không ra dữ liệu
        if st.session_state.get("bigseller_debug_resp"):
            with st.sidebar.expander("🧪 Debug response (ẩn thông tin nhạy cảm)", expanded=False):
                resp = st.session_state.get("bigseller_debug_resp") or {}
                if isinstance(resp, dict):
                    safe = {
                        "code": resp.get("code"),
                        "msg": resp.get("msg") or resp.get("message") or resp.get("error"),
                        "data_keys": list(resp.get("data", {}).keys()) if isinstance(resp.get("data"), dict) else None,
                    }
                else:
                    safe = {"type": str(type(resp))}
                st.json(safe)

        orders_df_api = st.session_state.get("bigseller_df")
    st.sidebar.markdown("---")
    tabs = ["📌 SKU Database", "🛠 Gán SKU & Lưu"]
    active_label = st.sidebar.radio("", tabs, index=int(st.session_state["active_tab_idx"]), key="tab_radio")
    st.session_state["active_tab_idx"] = tabs.index(active_label)
    active_tab = st.session_state["active_tab_idx"]

    st.sidebar.markdown("---")
    st.sidebar.caption("🧠 Bộ nhớ / trạng thái")
    sku_memory = load_json(SKU_MEMORY_FILE, default={})
    printed_ids = load_json(PRINTED_MEMORY_FILE, default=[])
    printed_set = set(printed_ids)

    c1, c2 = st.sidebar.columns(2)
    with c1:
        st.caption("SKU đã lưu")
        st.metric("", len(sku_memory))
    with c2:
        st.caption("ID đã in")
        st.metric("", len(printed_ids))

    with st.sidebar.expander("⚙️ Tùy chọn", expanded=False):
        if st.button("🧹 Xóa danh sách đã in", use_container_width=True):
            save_json(PRINTED_MEMORY_FILE, [])
            st.success("Đã xóa printed_ids.json")
            st.rerun()
        if st.button("🧼 Xóa bộ nhớ SKU", use_container_width=True):
            save_json(SKU_MEMORY_FILE, {})
            st.success("Đã xóa sku_memory.json")
            st.rerun()

    # ===== UPGRADE SYSTEM UI =====
    with st.sidebar.expander("🧩 Nâng cấp phần mềm (dán patch)", expanded=False):
        app_path = os.path.abspath(__file__)
        st.caption("File app hiện tại:")
        st.code(app_path, language="text")
        patch_text = st.text_area(
            "Dán PATCH vào đây rồi bấm Áp dụng",
            height=180,
            placeholder="OP:REPLACE_BETWEEN\nSTART:#<PATCH:EXPLODE_START>\nEND:#<PATCH:EXPLODE_END>\nCONTENT:\n<code mới>\nEND_CONTENT",
        )
        confirm = st.checkbox("Tôi hiểu: sẽ backup file .py trước khi vá", value=False)
        if st.button("🛠 Áp dụng PATCH", use_container_width=True, disabled=(not confirm or not patch_text.strip())):
            try:
                original = _read_self_file(app_path)
                patched, logs = apply_patch_text(original, patch_text)
                if patched == original:
                    st.warning("Không có thay đổi nào (có thể marker không khớp).")
                    st.write("\n".join(logs))
                else:
                    bkp = _backup_file(app_path)
                    _write_self_file(app_path, patched)
                    st.success(f"Đã vá xong. Backup: {bkp}")
                    st.write("\n".join(logs))
                    st.info("Bấm Rerun / F5 để chạy code mới.")
            except Exception as e:
                st.error(f"Lỗi khi vá: {e}")


    # ---------------- Main ----------------
    if data_source == "Excel":
        if uploaded is None:
            st.markdown(
                """
                <div class="card">
                  <div class="title">👈 Chưa có file Excel</div>
                  <div class="muted" style="margin-top:4px;">Chọn nguồn <b>Excel</b> và upload file để bắt đầu.</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            return
        orders_df = load_orders_from_excel(uploaded)
    else:
        if orders_df_api is None or (hasattr(orders_df_api, "empty") and orders_df_api.empty):
            st.markdown(
                """
                <div class="card">
                  <div class="title">👈 Chưa có dữ liệu BigSeller</div>
                  <div class="muted" style="margin-top:4px;">
                    Dán <b>Cookie</b> ở sidebar rồi bấm <b>Tải dữ liệu từ BigSeller</b>.
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            return
        orders_df = orders_df_api.copy()

    # ===== Split dữ liệu theo yêu cầu =====
    # Dữ liệu vào sẽ có 2 phần:
    # 1) Chờ xử lý: toàn bộ đơn vừa tải
    # 2) Chờ in: tách theo “đã in phiếu / chưa in phiếu” (dựa trên BigSeller printBillMark + printed_ids.json)
    st.sidebar.markdown("---")
    st.sidebar.caption("📦 Phân loại dữ liệu")
    data_bucket = st.sidebar.radio(
        "",
        ["Chờ xử lý", "Chờ in — Chưa in phiếu", "Chờ in — Đã in phiếu"],
        index=0,
        key="data_bucket",
    )

    # Chuẩn hoá cờ in từ BigSeller (nếu thiếu)
    if "BS_printed" not in orders_df.columns:
        orders_df["BS_printed"] = False
    if "BS_printBillMark" not in orders_df.columns:
        orders_df["BS_printBillMark"] = 0

    bill_mark = pd.to_numeric(orders_df.get("BS_printBillMark", 0), errors="coerce").fillna(0).astype(int)
    printed_server = bill_mark.eq(1) | orders_df.get("BS_printed", False).astype(bool)
    printed_local = orders_df["ID đơn hàng"].astype(str).isin(printed_set)
    is_printed = printed_server | printed_local

    if data_bucket == "Chờ in — Chưa in phiếu":
        orders_df = orders_df[~is_printed].copy()
    elif data_bucket == "Chờ in — Đã in phiếu":
        orders_df = orders_df[is_printed].copy()

    grouped_variants = build_grouped_variants(orders_df)

    # variants table for editor
    variants = grouped_variants.rename(
        columns={"Link": "Link hình ảnh", "Tong_sp": "Tổng số lượng", "So_don": "Số lượng đơn hàng", "Ten_sp": "Tên sản phẩm", "SKU_nguon": "SKU nguồn"}
    )
    base_cols = ["Tên phân loại", "Link hình ảnh", "Tổng số lượng", "ID_text", "Số lượng đơn hàng"]
    optional_cols = []
    for c in ("Tên sản phẩm", "SKU nguồn"):
        if c in variants.columns:
            optional_cols.append(c)
    variants = variants[base_cols + optional_cols].rename(columns={"ID_text": "Danh sách ID đơn hàng"})

    # apply memory
    variants = apply_sku_memory(variants, sku_memory)

    # merge into raw orders
    orders_with_sku = explode_orders_with_sku(orders_df, variants)

    # warning missing SKU
    missing_sku_df = variants[variants["SKU"].fillna("").astype(str).str.strip().eq("")][["Tên phân loại"]].copy()
    if len(missing_sku_df) > 0:
        sample = missing_sku_df["Tên phân loại"].head(10).tolist()
        st.warning(
            f"⚠️ Có **{len(missing_sku_df)}** phân loại chưa gán SKU.\n\n"
            + "\n".join([f"- {x}" for x in sample])
        )

    # ============================================================
    # TAB: Gán SKU & Lưu
    # ============================================================
    if active_tab == 1:
        st.markdown(
            """
            <div class="card">
              <div class="title">🛠 Gán SKU & Lưu</div>
              <div class="muted" style="margin-top:4px;">Chỉnh bảng → bấm lưu → lần sau tự nhớ.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown('<hr class="hr" />', unsafe_allow_html=True)

        q = st.text_input("🔎 Tìm nhanh (Tên phân loại / SKU)", placeholder="Nhập để lọc…").strip()
        editor_df = variants[["Tên phân loại", "SKU", "Nhóm mã", "Ghi chú"]].copy()
        if q:
            editor_df = editor_df[
                editor_df["Tên phân loại"].str.contains(q, case=False, na=False)
                | editor_df["SKU"].astype(str).str.contains(q, case=False, na=False)
            ]

        edited_df = st.data_editor(
            editor_df,
            num_rows="fixed",
            use_container_width=True,
            column_config={
                "Tên phân loại": st.column_config.TextColumn("Tên phân loại", disabled=True, width="large"),
                "SKU": st.column_config.TextColumn("SKU"),
                "Nhóm mã": st.column_config.TextColumn("Nhóm mã"),
                "Ghi chú": st.column_config.TextColumn("Ghi chú"),
            },
            key="sku_editor",
        )

        csave, cinfo = st.columns([1.2, 3.8])
        with csave:
            if st.button("💾 Lưu cấu hình SKU", use_container_width=True):
                new_memory = update_sku_memory_from_editor(edited_df, sku_memory)
                save_json(SKU_MEMORY_FILE, new_memory)
                st.success("Đã lưu sku_memory.json")
                st.rerun()
        with cinfo:
            st.markdown(
                f"<div class='card'><div class='muted'>Đang lưu: <b>{len(sku_memory)}</b> phân loại.</div></div>",
                unsafe_allow_html=True,
            )
        return

    # ============================================================
    # TAB: SKU Database
    # ============================================================
    tmp = orders_with_sku.copy()
    tmp["SKU"] = tmp["SKU"].fillna("").astype(str)
    tmp.loc[tmp["SKU"].str.strip() == "", "SKU"] = "(Chưa có SKU)"

    stats = calc_print_stats(tmp, printed_ids)
    m1, m2, m3, m4 = st.columns([1, 1, 1, 1])
    m1.metric("Tổng đơn", stats["total_orders"])
    m2.metric("Đã in", stats["printed_orders"])
    m3.metric("Chưa in", stats["not_printed_orders"])
    m4.metric("Số SKU", tmp["SKU"].nunique())

    st.markdown('<hr class="hr" />', unsafe_allow_html=True)

    sku_groups = build_sku_groups(tmp)
    variant_in_sku = build_variant_in_sku(tmp)

    # multi select ID combine
    def build_unique_ids(texts: List[str]) -> List[str]:
        seen = set()
        out = []
        for t in texts:
            for _id in split_ids(t):
                if _id not in seen:
                    seen.add(_id)
                    out.append(_id)
        return out

    sku_to_ids_text = dict(zip(sku_groups["SKU"].astype(str), sku_groups["ID_text"].astype(str)))
    selected_map = st.session_state.get("selected_skus", {})
    selected_sku_list = [s for s, ok in selected_map.items() if ok and s in sku_to_ids_text]
    selected_texts = [sku_to_ids_text[s] for s in selected_sku_list]
    selected_ids = build_unique_ids(selected_texts)
    combined_text = join_ids(selected_ids)

    # sticky toolbar
    with st.container():
        st.markdown("<span class='ot-sticky-marker'></span>", unsafe_allow_html=True)

        top_a, top_b, top_c = st.columns([2.4, 1.2, 1.4], gap="small")
        with top_a:
            st.markdown(
                f"""
                <div class="card" style="padding:8px 10px; box-shadow:none; background: rgba(255,255,255,0.75);">
                  <div style="font-weight:950; font-size:13px;">✅ Chọn nhiều SKU</div>
                  <div class="muted" style="margin-top:2px;">
                    Đã chọn: <b>{len(selected_sku_list)}</b> SKU • ID gộp (lọc trùng): <b>{len(selected_ids)}</b>
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with top_b:
            st.session_state["show_picklist"] = st.checkbox("🖨 Phiếu nhặt", value=bool(st.session_state["show_picklist"]))
            st.session_state["picklist_show_variants"] = st.checkbox(
                "Hiện phân loại", value=bool(st.session_state["picklist_show_variants"])
            )
        with top_c:
            export_limit = st.number_input(
                "Số phiếu giao hàng xuất",
                min_value=1,
                max_value=50000,
                value=MAX_LABELS_PER_PDF_DEFAULT,
                step=50,
            )
            only_unprinted_labels = st.checkbox("Chỉ xuất đơn CHƯA in", value=False)
            mark_after_export = st.checkbox("Mark đã in sau khi xuất", value=False)

        b1, b2, b3, b4 = st.columns([1.2, 1.0, 0.8, 1.4], gap="small")
        with b1:
            multi_copy_key = "multi::sku::copy"
            multi_copied_n = int(st.session_state["copy_counts"].get(multi_copy_key, 0))
            if st.button(f"📋 Copy ID ×{multi_copied_n}", disabled=(len(selected_ids) == 0), use_container_width=True):
                do_copy(multi_copy_key, combined_text)
                st.rerun()

        with b2:
            if st.button("✅ Mark đã in", disabled=(len(selected_ids) == 0), use_container_width=True):
                save_json(PRINTED_MEMORY_FILE, mark_ids_as_printed(selected_ids, printed_ids))
                st.toast("Đã đánh dấu đã in (nhiều SKU)", icon="✅")
                st.rerun()

        with b3:
            if st.button(
                "🧹 Bỏ chọn",
                disabled=(len(st.session_state.get("sku_checkbox_keys", set())) == 0),
                use_container_width=True,
            ):
                st.session_state["selected_skus"] = {}
                for k in list(st.session_state.get("sku_checkbox_keys", set())):
                    st.session_state[k] = False
                st.session_state["show_picklist"] = False
                st.rerun()

        with b4:
            if st.button("📦 Xuất phiếu giao hàng (PDF)", use_container_width=True):
                all_order_ids = list(pd.unique(orders_df["ID đơn hàng"].astype(str)))
                if only_unprinted_labels:
                    all_order_ids = [oid for oid in all_order_ids if oid not in printed_set]

                all_order_ids = all_order_ids[: int(export_limit)]

                files, zip_obj = generate_shipping_label_pdfs(
                    orders_df,
                    all_order_ids,
                    max_pages_per_pdf=MAX_LABELS_PER_PDF_DEFAULT,
                )
                st.session_state["label_files"] = files
                st.session_state["label_zip"] = zip_obj

                if mark_after_export:
                    save_json(PRINTED_MEMORY_FILE, mark_ids_as_printed(all_order_ids, printed_ids))

                st.success(
                    f"Đã tạo {len(all_order_ids)} phiếu. File: {len(files)} PDF" + (" + ZIP" if zip_obj else "")
                )
                st.rerun()

    # downloads for labels
    if st.session_state.get("label_files"):
        st.markdown(
            "<div class='card'><div class='title'>⬇️ Tải phiếu giao hàng</div><div class='muted'>Mỗi trang 1 phiếu (100×150mm).</div></div>",
            unsafe_allow_html=True,
        )
        st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)

        z = st.session_state.get("label_zip")
        if z:
            st.download_button(
                "⬇️ Tải 1 lần (ZIP chứa tất cả PDF)",
                data=z["bytes"],
                file_name=z["name"],
                mime="application/zip",
                use_container_width=True,
            )

        for f in st.session_state["label_files"]:
            st.download_button(
                f"⬇️ {f['name']}",
                data=f["bytes"],
                file_name=f["name"],
                mime="application/pdf",
                use_container_width=True,
                key=safe_uid("dlpdf", f["name"]),
            )

        if st.button("🧽 Xóa file đã tạo", use_container_width=True):
            st.session_state["label_files"] = []
            st.session_state["label_zip"] = None
            st.rerun()

    # filters
    st_map = sku_groups["ID_text"].apply(lambda s: status_of_ids(s, printed_set))
    sku_groups["status_kind"] = st_map.apply(lambda t: t[0])
    sku_groups["printed_count"] = st_map.apply(lambda t: t[1])
    sku_groups["total_ids"] = st_map.apply(lambda t: t[2])
    sku_groups["Tag"] = sku_groups["status_kind"].apply(tag_name)

    f1, f2, f3, f4, f5 = st.columns([2.0, 2.2, 2.0, 1.2, 1.6], gap="small")
    with f1:
        search_sku = st.text_input("🔎 Tìm SKU", placeholder="Nhập SKU…").strip()
    with f2:
        tag_filter = st.multiselect(
            "🏷 Filter tag",
            ["Chưa in", "Đang in", "Đã in"],
            default=["Chưa in", "Đang in", "Đã in"],
        )
    with f3:
        sort_opt = st.selectbox(
            "Sắp xếp",
            [
                "Số đơn (giảm dần)",
                "SKU A→Z",
                "SKU Z→A",
                "Số đơn (tăng dần)",
                "Tổng sản phẩm (giảm dần)",
                "Tổng sản phẩm (tăng dần)",
            ],
            index=0,
        )
    with f4:
        page_size = st.selectbox("Dòng/trang", [20, 30, 50, 80, 120], index=1, key="t3_pagesize")
    with f5:
        show_variant_lines = st.checkbox("Hiện phân loại (gọn)", value=True)
        show_id_box = st.checkbox("Hiện ô ID (SKU)", value=False)

    # picklist render
    if st.session_state.get("show_picklist", False) and len(selected_sku_list) > 0:
        pick = sku_groups[sku_groups["SKU"].astype(str).isin([str(x) for x in selected_sku_list])].copy()
        pick_df = pick.rename(columns={"Tong_sp": "Số lượng"})[["SKU", "Số lượng"]].copy()
        pick_df["Số lượng"] = pd.to_numeric(pick_df["Số lượng"], errors="coerce").fillna(0).astype(int)
        pick_df = pick_df.sort_values(["Số lượng", "SKU"], ascending=[False, True], kind="mergesort")

        detail_df = None
        if st.session_state.get("picklist_show_variants", False):
            detail = tmp[tmp["SKU"].astype(str).isin([str(x) for x in selected_sku_list])].copy()
            detail["Số lượng"] = pd.to_numeric(detail["Số lượng"], errors="coerce").fillna(0).astype(int)
            detail_df = (
                detail.groupby(["SKU", "Tên phân loại"], as_index=False)
                .agg(SL=("Số lượng", "sum"))
                .sort_values(["SKU", "SL", "Tên phân loại"], ascending=[True, False, True], kind="mergesort")
            )

        rows = build_picklist_rows(
            pick_df=pick_df,
            show_variants=bool(st.session_state["picklist_show_variants"]),
            detail_df=detail_df,
        )
        components.html(picklist_table_html_100x150(rows), height=520, scrolling=True)

    st.markdown('<hr class="hr" />', unsafe_allow_html=True)

    # view list
    view = sku_groups.copy()
    if search_sku:
        view = view[view["SKU"].str.contains(search_sku, case=False, na=False)]
    if tag_filter:
        view = view[view["Tag"].isin(tag_filter)]

    if sort_opt == "Số đơn (giảm dần)":
        view = view.sort_values("So_don", ascending=False, kind="mergesort")
    elif sort_opt == "Số đơn (tăng dần)":
        view = view.sort_values("So_don", ascending=True, kind="mergesort")
    elif sort_opt == "Tổng sản phẩm (giảm dần)":
        view = view.sort_values("Tong_sp", ascending=False, kind="mergesort")
    elif sort_opt == "Tổng sản phẩm (tăng dần)":
        view = view.sort_values("Tong_sp", ascending=True, kind="mergesort")
    elif sort_opt == "SKU A→Z":
        view = view.sort_values("SKU", ascending=True, kind="mergesort")
    elif sort_opt == "SKU Z→A":
        view = view.sort_values("SKU", ascending=False, kind="mergesort")

    total_rows = len(view)
    total_pages = max(1, (total_rows + page_size - 1) // page_size)
    page = st.number_input("Trang", min_value=1, max_value=total_pages, value=1, step=1, key="t3_page")
    start = (page - 1) * page_size
    end = min(total_rows, start + page_size)
    view_page = view.iloc[start:end]

    st.markdown(
        """
        <div class="db-header" style="grid-template-columns: 44px 2.2fr 1.2fr 0.8fr 0.9fr 1.2fr 1.0fr 0.6fr 0.8fr;">
          <div>Ảnh</div>
          <div>SKU</div>
          <div>Trạng thái</div>
          <div>Số đơn</div>
          <div>Tổng SP</div>
          <div>Copy</div>
          <div>Đã in</div>
          <div>Chọn</div>
          <div>Chi tiết</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.caption(f"Hiển thị: **{len(view_page)} / {total_rows}** SKU (Trang {page}/{total_pages})")

    st.markdown("<div class='ot-skulist'>", unsafe_allow_html=True)

    open_sku = st.session_state.get("open_sku")

    for _, row in view_page.iterrows():
        sku = row["SKU"]
        ids_text = row["ID_text"]
        kind = row["status_kind"]
        pc = int(row["printed_count"])
        total = int(row["total_ids"])
        copy_key = f"sku::{sku}"
        copied_n = int(st.session_state["copy_counts"].get(copy_key, 0))

        col_img, col_sku, col_tag, col_od, col_qty, col_copy, col_mark, col_sel, col_detail = st.columns(
            [0.9, 3.6, 2.2, 1.0, 1.1, 1.6, 1.0, 0.7, 0.9],
            gap="small",
        )
        with col_img:
            img_url = sstr(row.get("Anh", ""))
            if img_url:
                st.image(img_url, width=44)
            else:
                st.markdown(
                    "<div style='width:44px;height:44px;border-radius:10px;"
                    "border:1px solid rgba(15,23,42,0.10);"
                    "background:rgba(15,23,42,0.03);'></div>",
                    unsafe_allow_html=True,
                )
        with col_sku:
            st.markdown(
                f"<div class='db-sku'>{sku}</div>"
                f"<div class='db-sub'>ID: {total} • đã in: {pc}</div>",
                unsafe_allow_html=True,
            )
        with col_tag:
            st.markdown(tag_chip_html(kind, pc, total), unsafe_allow_html=True)
        with col_od:
            st.markdown(f"<div style='font-weight:950;'>{int(row['So_don'])}</div>", unsafe_allow_html=True)
        with col_qty:
            st.markdown(f"<div style='font-weight:950;'>{int(row['Tong_sp'])}</div>", unsafe_allow_html=True)
        with col_copy:
            if st.button(f"📋 Copy ×{copied_n}", key=safe_uid("t3copy", sku), use_container_width=True):
                do_copy(copy_key, ids_text)
                st.rerun()
        with col_mark:
            if st.button("✅", key=safe_uid("t3mark", sku), use_container_width=True):
                new_ids = split_ids(ids_text)
                save_json(PRINTED_MEMORY_FILE, mark_ids_as_printed(new_ids, printed_ids))
                st.toast("Đã đánh dấu đã in (SKU)", icon="✅")
                st.rerun()
        with col_sel:
            sk_key = safe_uid("skusel", sku)
            st.session_state["sku_checkbox_keys"].add(sk_key)
            checked = st.checkbox(
                "Chọn",
                key=sk_key,
                value=bool(st.session_state.get("selected_skus", {}).get(sku, False)),
                label_visibility="collapsed",
            )
            st.session_state["selected_skus"][sku] = bool(checked)

        with col_detail:
            is_open = (open_sku == sku)
            if st.button("🔎" if not is_open else "✖", key=safe_uid("t3detail", sku), use_container_width=True):
                st.session_state["open_sku"] = None if is_open else sku
                st.rerun()

        if st.session_state.get("open_sku") == sku:
            with st.expander(" ", expanded=True):
                st.markdown("<span class='detail-marker'></span>", unsafe_allow_html=True)

                st.markdown(
                    "<div class='card'>"
                    "<div class='title'>Chi tiết SKU</div>"
                    "<div class='muted' style='margin-top:2px;'>Danh sách phân loại thuộc SKU này</div>"
                    "</div>",
                    unsafe_allow_html=True,
                )

                if show_variant_lines:
                    vdf = variant_in_sku[variant_in_sku["SKU"] == sku].copy()
                    if len(vdf) == 0:
                        st.caption("Không có phân loại trong SKU này.")
                    else:
                        st.markdown(
                            """
                            <div class="db-header" style="grid-template-columns: 44px 2.8fr 1.2fr 0.8fr 0.9fr 1.2fr 0.9fr; margin-top:8px;">
                              <div>Ảnh</div>
                              <div>Phân loại</div>
                              <div>Trạng thái</div>
                              <div>Số đơn</div>
                              <div>Tổng SP</div>
                              <div>Copy</div>
                              <div>Đã in</div>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )

                        for _, vr in vdf.iterrows():
                            vname = vr["Tên phân loại"]
                            vids_text = vr["ID_text"]
                            vkind, vpc, vtotal = status_of_ids(vids_text, printed_set)
                            vcopy_key = f"var::{sku}::{vname}"
                            vcopied_n = int(st.session_state["copy_counts"].get(vcopy_key, 0))

                            vv1, vv2, vv3, vv4, vv5, vv6, vv7 = st.columns(
                                [0.9, 3.9, 2.2, 1.0, 1.1, 1.6, 1.0],
                                gap="small",
                            )
                            with vv1:
                                img_url = sstr(vr.get("Anh", ""))
                                if img_url:
                                    st.image(img_url, width=44)
                                else:
                                    st.markdown(
                                        "<div style='width:44px;height:44px;border-radius:10px;"
                                        "border:1px solid rgba(15,23,42,0.10);"
                                        "background:rgba(15,23,42,0.03);'></div>",
                                        unsafe_allow_html=True,
                                    )
                            with vv2:
                                st.markdown(
                                    f"<div class='db-sku'>{vname}</div>"
                                    f"<div class='db-sub'>ID: {vtotal} • đã in: {vpc}</div>",
                                    unsafe_allow_html=True,
                                )
                            with vv3:
                                st.markdown(tag_chip_html(vkind, vpc, vtotal), unsafe_allow_html=True)
                            with vv4:
                                st.markdown(
                                    f"<div style='font-weight:950;'>{int(vr['So_don'])}</div>",
                                    unsafe_allow_html=True,
                                )
                            with vv5:
                                st.markdown(
                                    f"<div style='font-weight:950;'>{int(vr['Tong_sp'])}</div>",
                                    unsafe_allow_html=True,
                                )
                            with vv6:
                                if st.button(
                                    f"📋 Copy ×{vcopied_n}",
                                    key=safe_uid("vcopy", f"{sku}|{vname}"),
                                    use_container_width=True,
                                ):
                                    do_copy(vcopy_key, vids_text)
                                    st.rerun()
                            with vv7:
                                if st.button(
                                    "✅",
                                    key=safe_uid("vmark", f"{sku}|{vname}"),
                                    use_container_width=True,
                                ):
                                    new_ids = split_ids(vids_text)
                                    save_json(PRINTED_MEMORY_FILE, mark_ids_as_printed(new_ids, printed_ids))
                                    st.toast("Đã đánh dấu đã in (phân loại)", icon="✅")
                                    st.rerun()

                if show_id_box:
                    st.markdown(
                        "<div class='card' style='margin-top:8px;'><div class='title'>ID đơn hàng (SKU)</div></div>",
                        unsafe_allow_html=True,
                    )
                    ids_box = st.text_area("", value=ids_text, height=80, key=safe_uid("idsbox", sku))
                    a1, a2 = st.columns([1.5, 1.0])
                    with a1:
                        ckey = f"sku_box::{sku}"
                        cn = int(st.session_state["copy_counts"].get(ckey, 0))
                        if st.button(
                            f"📋 Copy ô ID ×{cn}", key=safe_uid("copybox", sku), use_container_width=True
                        ):
                            do_copy(ckey, ids_box)
                            st.rerun()
                    with a2:
                        if st.button("✅ Mark theo ô", key=safe_uid("markbox", sku), use_container_width=True):
                            new_ids = split_ids(ids_box)
                            save_json(PRINTED_MEMORY_FILE, mark_ids_as_printed(new_ids, printed_ids))
                            st.toast("Đã mark theo ô ID", icon="✅")
                            st.rerun()

    st.markdown("</div>", unsafe_allow_html=True)


if __name__ == "__main__":
    main()