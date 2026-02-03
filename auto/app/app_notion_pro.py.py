import os
import re
import json
import ast
from datetime import datetime
from typing import Dict, Any, List, Tuple, Optional

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components




# ============================================================
#                       CONFIG / STORAGE
# ============================================================
ORDERS_FILE_KEY = "uploaded_orders"
SKU_MEMORY_FILE = "sku_memory.json"
PRINTED_MEMORY_FILE = "printed_ids.json"




# ============================================================
#                 BIGSELLER cURL AUTO-LOAD
# ============================================================
CURL_CAPTURE_ENV = "BIGSELLER_CAPTURE_PATH"
DEFAULT_CURL_AUTH_FILENAMES = [
    "bigseller_auth.json",
    os.path.join("native_host", "bigseller_auth.json"),
]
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


# ----------------------------
# BigSeller cURL auto loader
# ----------------------------
def _find_bigseller_auth_file() -> Optional[str]:
    """
    Tìm file bigseller_auth.json do native host ghi ra.
    Ưu tiên:
      1) Env BIGSELLER_CAPTURE_PATH
      2) Cùng thư mục với app
      3) Thư mục cha của app
      4) CWD
    """
    env_p = os.environ.get(CURL_CAPTURE_ENV, "").strip()
    if env_p and os.path.exists(env_p):
        return env_p

    here = os.path.abspath(os.path.dirname(__file__))
    candidates = []
    candidates += [os.path.join(here, n) for n in DEFAULT_CURL_AUTH_FILENAMES]
    candidates += [os.path.join(os.path.dirname(here), n) for n in DEFAULT_CURL_AUTH_FILENAMES]
    candidates += [os.path.join(os.getcwd(), n) for n in DEFAULT_CURL_AUTH_FILENAMES]

    for p in candidates:
        if os.path.exists(p):
            return p
    return None


def _read_curl_from_auth_file(path: str) -> str:
    """
    Support:
      {"curl": "..."}
      {"payload":{"curl":"..."}}
    """
    try:
        with open(path, "r", encoding="utf-8") as f:
            obj = json.load(f)
        if isinstance(obj, dict):
            if isinstance(obj.get("curl"), str):
                return obj["curl"]
            payload = obj.get("payload")
            if isinstance(payload, dict) and isinstance(payload.get("curl"), str):
                return payload["curl"]
    except Exception:
        return ""
    return ""


def _autorefresh_curl_if_changed():
    """
    Đọc cURL từ bigseller_auth.json nếu file thay đổi.
    Không đụng tới chức năng khác.
    """
    p = _find_bigseller_auth_file()
    st.session_state["bigseller_auth_path"] = p or ""

    if not p or not os.path.exists(p):
        return

    try:
        mtime = os.path.getmtime(p)
    except Exception:
        return

    if not st.session_state.get("auto_load_curl", True):
        return

    if float(st.session_state.get("bigseller_auth_mtime", 0.0)) == float(mtime):
        return

    curl = _read_curl_from_auth_file(p).strip()
    if curl:
        st.session_state["bigseller_curl"] = curl
        st.session_state["bigseller_auth_mtime"] = float(mtime)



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
    df["Số lượng"] = pd.to_numeric(df["Số lượng"], errors="coerce").fillna(0).astype(int)
    df["Tên phân loại"] = df["Tên phân loại"].astype(str).str.strip()
    df["Link hình ảnh"] = df["Link hình ảnh"].astype(str)
    df["SKU"] = df["SKU"].astype(str)

    return df


@st.cache_data(show_spinner=False)
def build_grouped_variants(orders_df: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        orders_df.groupby("Tên phân loại", as_index=False)
        .agg(
            Link=("Link hình ảnh", "first"),
            Tong_sp=("Số lượng", "sum"),
            ID_text=("ID đơn hàng", lambda x: join_ids(sorted(set(x.astype(str))))),
        )
    )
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

    # --- NEW: đơn 1 phân loại nhưng số lượng (tách 2x / 3x) ---
    # Tiêu chí:
    #   - Đơn chỉ có 1 'Tên phân loại' duy nhất (order_n_variants == 1)
    #   - 2x: số lượng của SKU trong đơn == 2
    #   - 3x: số lượng của SKU trong đơn >= 3
    try:
        if "Tên phân loại" in tmp.columns:
            order_stats = (
                tmp.groupby("ID đơn hàng", as_index=False)
                .agg(order_n_variants=("Tên phân loại", "nunique"))
            )
        else:
            # fallback: nếu thiếu cột phân loại, coi như không có nhóm 2x/3x
            order_stats = pd.DataFrame({"ID đơn hàng": [], "order_n_variants": []})

        sku_order_qty = (
            tmp.groupby(["SKU", "ID đơn hàng"], as_index=False)
            .agg(sku_qty=("Số lượng", "sum"))
        )

        per = sku_order_qty.merge(order_stats, on="ID đơn hàng", how="left")
        per["order_n_variants"] = pd.to_numeric(per["order_n_variants"], errors="coerce").fillna(0).astype(int)
        per["sku_qty"] = pd.to_numeric(per["sku_qty"], errors="coerce").fillna(0).astype(int)

        per2 = per[(per["order_n_variants"] == 1) & (per["sku_qty"] == 2)].copy()
        per3 = per[(per["order_n_variants"] == 1) & (per["sku_qty"] == 3)].copy()

        ids_map2 = (
            per2.groupby("SKU")["ID đơn hàng"]
            .apply(lambda x: join_ids(sorted(set(x.astype(str)))))
            .to_dict()
        )
        cnt_map2 = per2.groupby("SKU")["ID đơn hàng"].nunique().to_dict()

        ids_map3 = (
            per3.groupby("SKU")["ID đơn hàng"]
            .apply(lambda x: join_ids(sorted(set(x.astype(str)))))
            .to_dict()
        )
        cnt_map3 = per3.groupby("SKU")["ID đơn hàng"].nunique().to_dict()

        sku_groups["ID_text_2x"] = sku_groups["SKU"].astype(str).map(ids_map2).fillna("")
        sku_groups["So_don_2x"] = sku_groups["SKU"].astype(str).map(cnt_map2).fillna(0).astype(int)

        sku_groups["ID_text_3x"] = sku_groups["SKU"].astype(str).map(ids_map3).fillna("")
        sku_groups["So_don_3x"] = sku_groups["SKU"].astype(str).map(cnt_map3).fillna(0).astype(int)
    except Exception:
        sku_groups["ID_text_2x"] = ""
        sku_groups["So_don_2x"] = 0
        sku_groups["ID_text_3x"] = ""
        sku_groups["So_don_3x"] = 0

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




@st.cache_data(show_spinner=False)
def build_multi_orders(tmp: pd.DataFrame) -> pd.DataFrame:
    '''
    Tách riêng các đơn có nhiều sản phẩm / nhiều phân loại.

    Cách nhận diện:
    - >=2 phân loại (cột 'Tên phân loại'),
      HOẶC 1 phân loại nhưng tổng số lượng >=4.

    'Loại' = giá trị của cột **Tên phân loại** trong Excel.
    '''
    if tmp is None or tmp.empty:
        return pd.DataFrame(columns=["ID đơn hàng", "So_dong", "So_phan_loai", "So_sku", "Tong_sp", "Items"])

    g = (
        tmp.groupby("ID đơn hàng", as_index=False)
        .agg(
            So_dong=("Tên phân loại", "size"),
            So_phan_loai=("Tên phân loại", "nunique"),
            So_sku=("SKU", "nunique"),
            Tong_sp=("Số lượng", "sum"),
        )
    )

    multi = g[(g["So_phan_loai"] >= 2) | ((g["So_phan_loai"] == 1) & (g["Tong_sp"] >= 4))].copy()

    if multi.empty:
        multi["Items"] = []
        return multi

    # Build "loại nào" (items string): mỗi phân loại + qty (gộp)
    detail = (
        tmp.groupby(["ID đơn hàng", "Tên phân loại"], as_index=False)
        .agg(Qty=("Số lượng", "sum"))
        .sort_values(["ID đơn hàng", "Tên phân loại"], kind="mergesort")
    )
    detail["item"] = detail["Tên phân loại"].astype(str) + " x" + detail["Qty"].fillna(0).astype(int).astype(str)

    items_map = detail.groupby("ID đơn hàng")["item"].apply(lambda s: " | ".join(list(s))).reset_index(name="Items")
    multi = multi.merge(items_map, on="ID đơn hàng", how="left")
    return multi.sort_values(["So_phan_loai", "So_dong", "Tong_sp"], ascending=False, kind="mergesort")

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

    st.session_state.setdefault("active_tab_idx", 0)  # default SKU Database

    # BigSeller cURL (auto-load)
    st.session_state.setdefault("auto_load_curl", True)
    st.session_state.setdefault("bigseller_auth_path", "")
    st.session_state.setdefault("bigseller_auth_mtime", 0.0)
    st.session_state.setdefault("bigseller_curl", "")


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


def pin_toolbar_component():
    """
    GHIM toolbar chắc chắn bằng JS: tìm marker <span class="ot-sticky-marker"> rồi ghim block cha.
    Chạy lặp để chống Streamlit rerender làm mất style.
    """
    components.html(
        r"""
        <script>
        (function () {
          function safeDoc() {
            try { return window.parent && window.parent.document ? window.parent.document : document; }
            catch (e) { return document; }
          }
          const doc = safeDoc();

          function applyPin() {
            const marker = doc.querySelector("span.ot-sticky-marker");
            if (!marker) return;

            let block = marker.closest('div[data-testid="stVerticalBlock"]');
            if (!block) {
              let p = marker.parentElement;
              for (let i = 0; i < 14 && p; i++) {
                if (p.getAttribute && p.getAttribute("data-testid") === "stVerticalBlock") { block = p; break; }
                p = p.parentElement;
              }
            }
            if (!block) return;

            block.style.position = "fixed";
            block.style.top = "8px";
            block.style.left = "50%";
            block.style.transform = "translateX(-50%)";
            block.style.zIndex = "2147483647";
            block.style.background = "rgba(246,247,251,0.96)";
            block.style.backdropFilter = "blur(10px)";
            block.style.border = "1px solid rgba(15,23,42,0.10)";
            block.style.borderRadius = "16px";
            block.style.boxShadow = "0 10px 24px rgba(15,23,42,0.10)";
            block.style.padding = "10px 10px 6px 10px";

            const vw = Math.max(doc.documentElement.clientWidth || 0, window.innerWidth || 0);
            const w = Math.min(1560, vw - 32);
            block.style.width = w + "px";

            const container = doc.querySelector('div[data-testid="stAppViewContainer"] .main .block-container');
            if (container) container.style.paddingTop = "170px";
          }

          applyPin();
          setInterval(applyPin, 300);
          window.addEventListener("resize", applyPin);
        })();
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
      
          .db-headcell{
            padding: 10px 10px;
            border: 1px solid var(--border);
            border-radius: 12px;
            background: rgba(15,23,42,0.03);
            font-size: 12px;
            color: #475569;
            font-weight: 900;
            white-space: nowrap;
          }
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
    _autorefresh_curl_if_changed()
    clipboard_component()
    render_header()

    # ---------------- Sidebar ----------------
    st.sidebar.caption("📄 Chọn file Excel")
    uploaded = st.sidebar.file_uploader("", type=["xlsx", "xls"], key=ORDERS_FILE_KEY)

    # ---- BigSeller cURL (auto) ----
    with st.sidebar.expander("🧷 BigSeller cURL (tự nạp)", expanded=False):
        st.checkbox(
            "Tự nạp cURL từ bigseller_auth.json",
            value=bool(st.session_state.get("auto_load_curl", True)),
            key="auto_load_curl",
        )

        auth_path = st.session_state.get("bigseller_auth_path", "") or _find_bigseller_auth_file() or ""
        if auth_path:
            st.caption("Nguồn cURL:")
            st.code(auth_path, language="text")
        else:
            st.warning("Không tìm thấy bigseller_auth.json. Hãy bấm BS ▶ trong extension (Full Auto).")

        cA, cB = st.columns(2)
        with cA:
            if st.button("🔄 Nạp lại", use_container_width=True, key="reload_curl_btn"):
                st.session_state["bigseller_auth_mtime"] = 0.0
                _autorefresh_curl_if_changed()
                st.toast("Đã nạp lại cURL", icon="🔄")
        with cB:
            if st.button("📋 Copy cURL", use_container_width=True, key="copy_curl_btn"):
                do_copy("curl::copy", st.session_state.get("bigseller_curl", ""))

        st.text_area(
            "cURL hiện tại",
            value=st.session_state.get("bigseller_curl", ""),
            height=140,
            key="bigseller_curl_view",
        )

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
    if uploaded is None:
        st.markdown(
            """
            <div class="card">
              <div class="title">👈 Chưa có file Excel</div>
              <div class="muted" style="margin-top:4px;">Upload file Excel để bắt đầu.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        return

    orders_df = load_orders_from_excel(uploaded)
    grouped_variants = build_grouped_variants(orders_df)

    # variants table for editor
    variants = grouped_variants.rename(
        columns={"Link": "Link hình ảnh", "Tong_sp": "Tổng số lượng", "So_don": "Số lượng đơn hàng"}
    )
    variants = variants[["Tên phân loại", "Link hình ảnh", "Tổng số lượng", "ID_text", "Số lượng đơn hàng"]].rename(
        columns={"ID_text": "Danh sách ID đơn hàng"}
    )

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

    # Multi-orders: nhiều phân loại hoặc 1 phân loại nhưng tổng số lượng >=4
    multi_orders = build_multi_orders(tmp)

    # Bảng SKU phía dưới chỉ lấy đơn 1 phân loại và số lượng <= 3 (x1/x2/x3)
    multi_ids = set(multi_orders["ID đơn hàng"].astype(str).tolist()) if not multi_orders.empty else set()
    tmp_sku = tmp[~tmp["ID đơn hàng"].astype(str).isin(multi_ids)].copy()

    sku_groups = build_sku_groups(tmp_sku)
    variant_in_sku = build_variant_in_sku(tmp_sku)

    with st.expander("🧩 Đơn có nhiều sản phẩm / nhiều phân loại", expanded=False):
        st.caption(
            "App dựa vào cột **Tên phân loại** trong Excel để biết 'loại'. "
            "Một đơn sẽ được đưa vào đây nếu **có >=2 phân loại**, hoặc **chỉ 1 phân loại nhưng tổng số lượng >= 4**. "
            "Cột **Items** bên dưới cho bạn thấy rõ đơn đó gồm những loại nào."
        )

        if multi_orders.empty:
            st.success("Không có đơn nhiều sản phẩm / nhiều phân loại trong file này.")
        else:
            view_multi = multi_orders.copy()
            view_multi["Đã in"] = view_multi["ID đơn hàng"].astype(str).apply(lambda x: "✅" if x in printed_set else "")
            st.dataframe(
                view_multi[["Đã in", "ID đơn hàng", "So_dong", "So_phan_loai", "So_sku", "Tong_sp", "Items"]],
                use_container_width=True,
                hide_index=True,
            )

            opts = view_multi["ID đơn hàng"].astype(str).tolist()
            sel_multi = st.multiselect("Chọn đơn để Copy / Mark / In", opts, default=[], key="multi_orders_sel")

            cA, cB, cC = st.columns([1, 1, 1])
            with cA:
                if st.button("📋 Copy ID (nhóm đơn này)", use_container_width=True, key="multi_copy_ids"):
                    do_copy("multi_orders_ids", "\n".join(sel_multi))
            with cB:
                if st.button("✅ Mark đã in (đơn đã chọn)", use_container_width=True, key="multi_mark_printed"):
                    if sel_multi:
                        save_json(PRINTED_MEMORY_FILE, mark_ids_as_printed(sel_multi, printed_ids))
                        st.toast("Đã mark đã in (đơn nhiều phân loại)", icon="✅")
                        st.rerun()
            with cC:
                if st.button("📋 Copy nội dung phiếu (Order + loại)", use_container_width=True, key="multi_copy_slip"):
                    if sel_multi:
                        blocks = []
                        for oid in sel_multi:
                            sub = tmp[tmp["ID đơn hàng"].astype(str) == str(oid)]
                            d = (
                                sub.groupby(["SKU", "Tên phân loại"], as_index=False)
                                .agg(Qty=("Số lượng", "sum"))
                                .sort_values(["SKU", "Tên phân loại"], kind="mergesort")
                            )
                            blocks.append(f"ORDER: {oid}")
                            for _, rr in d.iterrows():
                                sku = str(rr.get("SKU", "")).strip()
                                name = str(rr.get("Tên phân loại", "")).strip()
                                qty = int(rr.get("Qty", 0) or 0)
                                label = f"[{sku}] {name}" if sku and sku != "(Chưa có SKU)" else name
                                blocks.append(f"- {label} x{qty}")
                            blocks.append("")
                        do_copy("multi_orders_slip", "\n".join(blocks))

            show_multi_print = st.checkbox("🖨 Xem trước & in phiếu nhặt (100x150) cho các đơn đã chọn", value=False, key="multi_show_print")
            if show_multi_print:
                if not sel_multi:
                    st.info("Chọn ít nhất 1 đơn ở trên để xem trước.")
                else:
                    components.html(multi_order_picklist_html_100x150(tmp, sel_multi), height=560, scrolling=True)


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

        top_a, top_b = st.columns([2.4, 1.2], gap="small")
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

        b1, b2, b3 = st.columns([1.2, 1.0, 0.8], gap="small")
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

    # Header (dùng st.columns giống row để KHÔNG bị lệch cột)
    SKU_COL_WEIGHTS = [0.9, 3.6, 2.2, 1.0, 1.1, 1.15, 1.15, 1.6, 1.0, 0.7, 0.9]
    h_img, h_sku, h_status, h_orders, h_total, h_2x, h_3x, h_copy, h_done, h_sel, h_detail = st.columns(
        SKU_COL_WEIGHTS, gap="small"
    )
    with h_img:
        st.markdown("<div class='db-headcell'>Ảnh</div>", unsafe_allow_html=True)
    with h_sku:
        st.markdown("<div class='db-headcell'>SKU</div>", unsafe_allow_html=True)
    with h_status:
        st.markdown("<div class='db-headcell'>Trạng thái</div>", unsafe_allow_html=True)
    with h_orders:
        st.markdown("<div class='db-headcell'>Số đơn</div>", unsafe_allow_html=True)
    with h_total:
        st.markdown("<div class='db-headcell'>Tổng SP</div>", unsafe_allow_html=True)
    with h_2x:
        st.markdown("<div class='db-headcell'>2x Copy</div>", unsafe_allow_html=True)
    with h_3x:
        st.markdown("<div class='db-headcell'>3x Copy</div>", unsafe_allow_html=True)
    with h_copy:
        st.markdown("<div class='db-headcell'>Copy</div>", unsafe_allow_html=True)
    with h_done:
        st.markdown("<div class='db-headcell'>Đã in</div>", unsafe_allow_html=True)
    with h_sel:
        st.markdown("<div class='db-headcell'>Chọn</div>", unsafe_allow_html=True)
    with h_detail:
        st.markdown("<div class='db-headcell'>Chi tiết</div>", unsafe_allow_html=True)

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
        ids_text_2x = str(row.get("ID_text_2x", "") or "")
        so_don_2x = int(row.get("So_don_2x", 0) or 0)
        copy2_key = f"sku2x::{sku}"
        copied2_n = int(st.session_state["copy_counts"].get(copy2_key, 0))
        ids_text_3x = str(row.get("ID_text_3x", "") or "")
        so_don_3x = int(row.get("So_don_3x", 0) or 0)
        copy3_key = f"sku3x::{sku}"
        copied3_n = int(st.session_state["copy_counts"].get(copy3_key, 0))

        col_img, col_sku, col_tag, col_od, col_qty, col_copy2, col_copy3, col_copy, col_mark, col_sel, col_detail = st.columns(
            [0.9, 3.6, 2.2, 1.0, 1.1, 1.15, 1.15, 1.6, 1.0, 0.7, 0.9],
            gap="small",
        )
        with col_img:
            st.image(row["Anh"], width=44)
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
        with col_copy2:
            # Chỉ hiện nút nếu SKU có đơn "1 phân loại" và số lượng == 2
            if so_don_2x > 0:
                label2 = f"📋 2x ({so_don_2x})" + (f" ×{copied2_n}" if copied2_n > 0 else "")
                if st.button(label2, key=safe_uid("t3copy2x", sku), use_container_width=True):
                    do_copy(copy2_key, ids_text_2x)
                    st.rerun()
            else:
                st.write("")
        with col_copy3:
            # Chỉ hiện nút nếu SKU có đơn "1 phân loại" và số lượng >= 3
            if so_don_3x > 0:
                label3 = f"📋 3x ({so_don_3x})" + (f" ×{copied3_n}" if copied3_n > 0 else "")
                if st.button(label3, key=safe_uid("t3copy3x", sku), use_container_width=True):
                    do_copy(copy3_key, ids_text_3x)
                    st.rerun()
            else:
                st.write("")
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
                                st.image(vr["Anh"], width=44)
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
