#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
APP THỐNG KÊ CỐT THÉP & TỔ HỢP CẮT - PHỐI THÉP - TẬN DỤNG ĐOẠN DƯ (DXF -> EXCEL)
Chạy độc lập trên Windows / macOS / Linux với giao diện desktop (Tkinter) hoặc dòng lệnh (CLI).

Cài đặt thư viện cần thiết (1 lần duy nhất):
    pip install openpyxl matplotlib numpy

Cách chạy:
    python app_thong_ke_thep.py
"""

import os
import re
import sys
import math
import zipfile
import tempfile
import threading
from collections import Counter, defaultdict

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.chart import BarChart, Reference


APP_VERSION = "5.51"
IS_FROZEN = bool(getattr(sys, "frozen", False))
TRIAL_DAYS = 1
AUTHOR_INFO = {
    "author": "Dương Trai",
    "phone": "0962.481.543",
    "zalo": "0962.481.543",
    "email": "duongtrai1993@gmail.com",
}
_LICENSE_SECRET = b"TKT_CAD_PRO_HMAC_2026_SECRET_V1"


def get_machine_id() -> str:
    import hashlib, uuid, platform
    raw_parts = []
    if sys.platform.startswith("win"):
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography") as k:
                val, _ = winreg.QueryValueEx(k, "MachineGuid")
                if val:
                    raw_parts.append(str(val))
        except Exception:
            pass
    raw_parts.append(str(uuid.getnode()))
    raw_parts.append(platform.node() or "PC")
    digest = hashlib.sha256(("|".join(raw_parts) + "|TKT2026").encode("utf-8")).hexdigest().upper()
    return f"TKT-{digest[0:4]}-{digest[4:8]}-{digest[8:12]}"


def _sign_license_payload(machine_id: str, expiry_str: str) -> str:
    import hmac, hashlib
    msg = f"{machine_id.strip().upper()}|{expiry_str.strip().upper()}".encode("utf-8")
    return hmac.new(_LICENSE_SECRET, msg, hashlib.sha256).hexdigest().upper()[:12]


def verify_license_key(key_str: str, machine_id: str = None):
    import datetime
    mid = (machine_id or get_machine_id()).strip().upper()
    k = (key_str or "").strip().upper()
    # Format: TKTKEY-<TKT-XXXX-XXXX-XXXX>-<EXPIRY>-<SIG12>
    m = re.match(r"^TKTKEY-(TKT-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4})-(PERMANENT|\d{4}-\d{2}-\d{2})-([0-9A-F]{12})$", k)
    if not m:
        return False, "Định dạng License Key không hợp lệ."
    k_mid, exp_s, sig = m.group(1), m.group(2), m.group(3)
    if k_mid != mid:
        return False, "Key này được cấp cho máy khác (không khớp Mã máy)."
    expected_sig = _sign_license_payload(k_mid, exp_s)
    if sig != expected_sig:
        return False, "Mã xác thực (chữ ký) License Key không đúng."
    if exp_s == "PERMANENT":
        return True, "Đã kích hoạt (Vĩnh viễn)"
    try:
        exp_dt = datetime.date.fromisoformat(exp_s)
    except Exception:
        return False, "Ngày hết hạn trong Key không hợp lệ."
    today = datetime.date.today()
    if today > exp_dt:
        return False, f"License Key đã hết hạn vào ngày {exp_dt.strftime('%d/%m/%Y')}."
    return True, f"Đã kích hoạt (HSD: {exp_dt.strftime('%d/%m/%Y')})"


def _get_license_paths():
    local_app = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    state_dir = os.path.join(local_app, "TKT_CAD_PRO")
    os.makedirs(state_dir, exist_ok=True)
    state_file = os.path.join(state_dir, "license_state.json")
    base_dir = os.path.dirname(os.path.abspath(sys.argv[0] if getattr(sys, "frozen", False) else __file__))
    key_file = os.path.join(base_dir, "license.key")
    return state_file, key_file


def save_license_key(key_str: str):
    _, key_file = _get_license_paths()
    with open(key_file, "w", encoding="utf-8") as f:
        f.write(key_str.strip())


def get_license_status():
    import json, time, hmac, hashlib
    mid = get_machine_id()
    state_file, key_file = _get_license_paths()

    if os.path.exists(key_file):
        try:
            with open(key_file, "r", encoding="utf-8") as f:
                k_val = f.read().strip()
            ok, msg = verify_license_key(k_val, mid)
            if ok:
                return ("activated", msg, 9999, mid)
        except Exception:
            pass

    now_ts = int(time.time())
    first_ts = now_ts
    last_ts = now_ts
    loaded_ok = False
    if os.path.exists(state_file):
        try:
            with open(state_file, "r", encoding="utf-8") as f:
                st = json.load(f)
            ft = int(st.get("first_ts", 0))
            lt = int(st.get("last_ts", 0))
            sig = str(st.get("sig", ""))
            chk_sig = hmac.new(_LICENSE_SECRET, f"{mid}|{ft}|{lt}".encode("utf-8"), hashlib.sha256).hexdigest()[:16]
            if ft > 0 and sig == chk_sig:
                first_ts = ft
                last_ts = max(lt, now_ts)
                loaded_ok = True
        except Exception:
            pass

    if not loaded_ok or not os.path.exists(state_file):
        new_sig = hmac.new(_LICENSE_SECRET, f"{mid}|{first_ts}|{last_ts}".encode("utf-8"), hashlib.sha256).hexdigest()[:16]
        try:
            with open(state_file, "w", encoding="utf-8") as f:
                json.dump({"first_ts": first_ts, "last_ts": last_ts, "sig": new_sig}, f)
        except Exception:
            pass
    else:
        new_sig = hmac.new(_LICENSE_SECRET, f"{mid}|{first_ts}|{last_ts}".encode("utf-8"), hashlib.sha256).hexdigest()[:16]
        try:
            with open(state_file, "w", encoding="utf-8") as f:
                json.dump({"first_ts": first_ts, "last_ts": last_ts, "sig": new_sig}, f)
        except Exception:
            pass

    days_used = max(0, int((max(now_ts, last_ts) - first_ts) // 86400))
    days_left = max(0, TRIAL_DAYS - days_used)
    if days_left > 0:
        return ("trial", f"Dùng thử · còn {days_left} ngày", days_left, mid)
    return ("expired", "Hết hạn dùng thử — Cần kích hoạt bản quyền", 0, mid)


# ==============================================================================
# 1. DXF PARSER (HỖ TRỢ TKT KATA/KCS, BTKT BLOCK dangXX, VÀ BẢNG TỔ HỢP)
# ==============================================================================
def _first_line(val: str) -> str:
    if not val:
        return ""
    parts = [ln.strip() for ln in str(val).splitlines() if ln.strip()]
    return parts[0] if parts else ""


def decode_dxf_text(s: str) -> str:
    if not s:
        return ""
    s = s.replace("%%c", "Ø").replace("%%C", "Ø")
    s = s.replace("%%d", "°").replace("%%D", "°")
    s = s.replace("%%p", "±").replace("%%P", "±")
    s = s.replace("%%u", "").replace("%%U", "")

    def repl_u(m):
        try:
            return chr(int(m.group(1), 16))
        except Exception:
            return m.group(0)

    s = re.sub(r"\\U\+([0-9A-Fa-f]{4})", repl_u, s)
    s_clean = re.sub(r"\\[fFHWCQATp][^;]*;", "", s)
    s_clean = s_clean.replace("\\P", "\n").replace("{", "").replace("}", "")
    return s_clean.strip()


def read_dxf_entities(dxf_path: str):
    with open(dxf_path, "rb") as f:
        raw = f.read()

    text = None
    for enc in ("utf-8", "cp1252", "latin1"):
        try:
            text = raw.decode(enc)
            break
        except Exception:
            pass
    if text is None:
        text = raw.decode("utf-8", errors="ignore")

    lines = [line.rstrip("\r\n") for line in text.splitlines()]
    pairs = []
    i = 0
    while i + 1 < len(lines):
        try:
            pairs.append((int(lines[i].strip()), lines[i + 1]))
        except ValueError:
            pass
        i += 2

    ent_pairs = []
    in_ent = False
    idx = 0
    while idx < len(pairs):
        c, v = pairs[idx]
        if c == 0 and v.strip() == "SECTION":
            if idx + 1 < len(pairs) and pairs[idx + 1][0] == 2 and pairs[idx + 1][1].strip() == "ENTITIES":
                in_ent = True
                idx += 2
                continue
        elif c == 0 and v.strip() == "ENDSEC" and in_ent:
            break
        if in_ent:
            ent_pairs.append((c, v))
        idx += 1

    inserts = []
    polylines = []
    circles = []
    texts = []
    all_entities = []

    i = 0
    while i < len(ent_pairs):
        c, v = ent_pairs[i]
        if c == 0:
            etype = v.strip()
            j = i + 1
            ed = defaultdict(list)
            while j < len(ent_pairs) and ent_pairs[j][0] != 0:
                ed[ent_pairs[j][0]].append(ent_pairs[j][1])
                j += 1
            layer = ed[8][0].strip() if 8 in ed else ""

            if etype == "INSERT":
                bname = ed[2][0].strip() if 2 in ed else ""
                x = float(ed[10][0]) if 10 in ed else 0.0
                y = float(ed[20][0]) if 20 in ed else 0.0
                xscale = abs(float(ed[41][0])) if 41 in ed else 1.0
                yscale = abs(float(ed[42][0])) if 42 in ed else 1.0
                has_attrib = int(ed[66][0]) if 66 in ed else 0
                attribs = {}
                attrib_coords = {}
                if has_attrib == 1:
                    while j < len(ent_pairs):
                        ac, av = ent_pairs[j]
                        if ac == 0 and av.strip() == "ATTRIB":
                            k = j + 1
                            ad = defaultdict(list)
                            while k < len(ent_pairs) and ent_pairs[k][0] != 0:
                                ad[ent_pairs[k][0]].append(ent_pairs[k][1])
                                k += 1
                            tag = ad[2][0].strip() if 2 in ad else ""
                            val = decode_dxf_text(ad[1][0]) if 1 in ad else ""
                            ax = float(ad[10][0]) if 10 in ad else x
                            ay = float(ad[20][0]) if 20 in ad else y
                            attribs[tag] = val
                            attrib_coords[tag] = (ax, ay, val)
                            j = k
                        elif ac == 0 and av.strip() == "SEQEND":
                            j += 1
                            while j < len(ent_pairs) and ent_pairs[j][0] != 0:
                                j += 1
                            break
                        else:
                            break
                inserts.append({
                    "name": bname,
                    "x": x,
                    "y": y,
                    "xscale": xscale,
                    "yscale": yscale,
                    "layer": layer,
                    "attribs": attribs,
                    "attrib_coords": attrib_coords,
                })
                attr_summary = "; ".join(f"{k}={val}" for k, val in attribs.items() if val)
                all_entities.append((etype, layer, round(x, 1), round(y, 1), f"Block {bname}" + (f": {attr_summary}" if attr_summary else "")))

            elif etype == "LWPOLYLINE":
                xs = [float(val) for val in ed[10]]
                ys = [float(val) for val in ed[20]]
                flag = int(ed[70][0]) if 70 in ed else 0
                pts = list(zip(xs, ys))
                polylines.append({"layer": layer, "pts": pts, "closed": bool(flag & 1)})
                tot_l = sum(math.hypot(pts[k+1][0]-pts[k][0], pts[k+1][1]-pts[k][1]) for k in range(len(pts)-1))
                px0, py0 = pts[0] if pts else (0.0, 0.0)
                all_entities.append((etype, layer, round(px0, 1), round(py0, 1), f"{len(pts)} đỉnh, L={tot_l:.1f}"))

            elif etype == "POLYLINE":
                poly_pts = []
                while j < len(ent_pairs):
                    pc, pv = ent_pairs[j]
                    if pc == 0 and pv.strip() == "VERTEX":
                        k = j + 1
                        vd = defaultdict(list)
                        while k < len(ent_pairs) and ent_pairs[k][0] != 0:
                            vd[ent_pairs[k][0]].append(ent_pairs[k][1])
                            k += 1
                        if 10 in vd and 20 in vd:
                            poly_pts.append((float(vd[10][0]), float(vd[20][0])))
                        j = k
                    elif pc == 0 and pv.strip() == "SEQEND":
                        j += 1
                        while j < len(ent_pairs) and ent_pairs[j][0] != 0:
                            j += 1
                        break
                    else:
                        break
                if len(poly_pts) >= 2:
                    polylines.append({"layer": layer, "pts": poly_pts, "closed": False})
                px0, py0 = poly_pts[0] if poly_pts else (0.0, 0.0)
                all_entities.append((etype, layer, round(px0, 1), round(py0, 1), f"{len(poly_pts)} đỉnh"))

            elif etype == "LINE":
                x1 = float(ed[10][0]) if 10 in ed else 0.0
                y1 = float(ed[20][0]) if 20 in ed else 0.0
                x2 = float(ed[11][0]) if 11 in ed else x1
                y2 = float(ed[21][0]) if 21 in ed else y1
                seg_l = math.hypot(x2 - x1, y2 - y1)
                if any(k in layer.lower() for k in ("thep", "steel", "stirrup", "rebar")):
                    polylines.append({"layer": layer, "pts": [(x1, y1), (x2, y2)], "closed": False})
                all_entities.append((etype, layer, round(x1, 1), round(y1, 1), f"Đoạn thẳng L={seg_l:.1f}"))

            elif etype == "ARC":
                cx = float(ed[10][0]) if 10 in ed else 0.0
                cy = float(ed[20][0]) if 20 in ed else 0.0
                rad = float(ed[40][0]) if 40 in ed else 0.0
                a1 = float(ed[50][0]) if 50 in ed else 0.0
                a2 = float(ed[51][0]) if 51 in ed else 360.0
                all_entities.append((etype, layer, round(cx, 1), round(cy, 1), f"Cung R={rad:.1f} ({a1:.0f}°..{a2:.0f}°)"))

            elif etype == "CIRCLE":
                cx = float(ed[10][0]) if 10 in ed else 0.0
                cy = float(ed[20][0]) if 20 in ed else 0.0
                rad = float(ed[40][0]) if 40 in ed else 0.0
                circles.append({"layer": layer, "cx": cx, "cy": cy, "r": rad})
                all_entities.append((etype, layer, round(cx, 1), round(cy, 1), f"Tròn R={rad:.1f}"))

            elif etype == "DIMENSION":
                dim_txt = decode_dxf_text(ed[1][0]) if 1 in ed else ""
                meas = float(ed[42][0]) if 42 in ed else 0.0
                x = float(ed[10][0]) if 10 in ed else 0.0
                y = float(ed[20][0]) if 20 in ed else 0.0
                all_entities.append((etype, layer, round(x, 1), round(y, 1), dim_txt or f"Kích thước đo={meas:.1f}"))

            elif etype in ("TEXT", "MTEXT"):
                raw_t = "".join(ed[3]) + (ed[1][0] if 1 in ed else "")
                txt = decode_dxf_text(raw_t)
                x = float(ed[10][0]) if 10 in ed else 0.0
                y = float(ed[20][0]) if 20 in ed else 0.0
                texts.append({"type": etype, "layer": layer, "x": x, "y": y, "text": txt})
                all_entities.append((etype, layer, round(x, 1), round(y, 1), txt))

            i = j
        else:
            i += 1
    globals()['LAST_DXF_CIRCLES'] = circles
    return inserts, polylines, texts, all_entities


def pt_to_poly_dist(px, py, pts):
    best = 1e18
    for k in range(len(pts) - 1):
        x1, y1 = pts[k]
        x2, y2 = pts[k + 1]
        dx, dy = x2 - x1, y2 - y1
        l2 = dx * dx + dy * dy
        if l2 == 0:
            d = math.hypot(px - x1, py - y1)
        else:
            t = max(0.0, min(1.0, ((px - x1) * dx + (py - y1) * dy) / l2))
            d = math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))
        if d < best:
            best = d
    return best


def _snap_dim(val: float, step: int = 5) -> int:
    if val <= 0:
        return 0
    return max(5, int(round(val / step) * step))


def _infer_dims_from_nearby(L, extra_ctx=None):
    extra_ctx = extra_ctx or {}
    dims_near = extra_ctx.get("dims_near", [])
    cand_hooks = [
        _snap_dim(m_val)
        for m_val in dims_near
        if 100 <= m_val <= 2500 and m_val < L * 0.6
    ]
    if cand_hooks:
        h1 = cand_hooks[0]
        rem = max(50, L - h1)
        return ("l_left_up", {"D": h1, "F": rem}, {"F": "top"}, f"Móc L ước lượng từ DIM: {h1}+{rem}")
    return ("straight", {"F": L}, {"F": "top"}, f"Thanh thẳng: {L}")


def normalize_poly_pts(pts):
    """Chuẩn hóa danh sách đỉnh polyline CAD về khung [0..1] x [0..1] để vẽ chính xác hình dạng thực tế."""
    if not pts or len(pts) < 2:
        return None
    xs = [float(p[0]) for p in pts]
    ys = [float(p[1]) for p in pts]
    min_x, max_x = min(xs), max(xs)
    min_y, max_y = min(ys), max(ys)
    dx, dy = max_x - min_x, max_y - min_y
    if dx < 1e-6 and dy < 1e-6:
        return None
    # Nếu thanh vẽ thẳng đứng (dy > 2.2 * dx), xoay 90° sang nằm ngang cho gọn trong ô bảng Excel
    pts_use = list(zip(xs, ys))
    if dy > dx * 2.2:
        pts_use = [(y, -x) for x, y in pts_use]
        xs = [p[0] for p in pts_use]
        ys = [p[1] for p in pts_use]
        min_x, max_x = min(xs), max(xs)
        min_y, max_y = min(ys), max(ys)
        dx, dy = max_x - min_x, max_y - min_y
    w = max(1.0, dx)
    h = max(1.0, dy)
    return [
        [round((x - min_x) / w, 3) if dx > 1.0 else 0.5,
         round((y - min_y) / h, 3) if dy > 1.0 else 0.5]
        for x, y in pts_use
    ]


def classify_rebar_1row(pts, L, k_dict, layer, extra_ctx=None):
    """
    Nhận diện hình dạng cốt thép thông minh trực tiếp từ hình học đường vẽ (pts) gần ghi chú thép:
      - Đai kín (12 đỉnh HBC/KATA hoặc vòng khép kín 4-6 đỉnh) -> `stirrup`
      - Đai C / móc 135°-90° hoặc 135°-135° (6 đỉnh có đầu vát 45° + thân + móc 90°/135°) -> `hook_135_90` / `c_tie`
      - Thanh chữ U / kẹp biên 3 đoạn vuông góc (kể cả xoay ngang có 2 nhánh song song dài hơn cạnh đáy) -> `u_up` / `u_down`
      - Thanh chữ L 2 đoạn vuông góc (ngang hoặc đứng) -> `l_left_up` / `l_right_up` / `l_left_down` / `l_right_down`
      - Thanh nhấn cổ chai (`crank`, `crank_both`, `crank_hook`, `u_crank_u`)
      - Thanh thẳng (`straight`)
    """
    extra_ctx = extra_ctx or {}
    clean = [pts[0]]
    for p in pts[1:]:
        if math.hypot(p[0] - clean[-1][0], p[1] - clean[-1][1]) > 0.5:
            clean.append(p)
    if len(clean) < 2:
        return _infer_dims_from_nearby(L, extra_ctx)

    # 1. Đai kín 12 đỉnh (HBC_thepdai / KATA) hoặc vòng khép kín 4-6 đỉnh
    is_closed_loop = len(clean) >= 4 and math.hypot(clean[-1][0] - clean[0][0], clean[-1][1] - clean[0][1]) <= 15.0
    is_stirrup_layer = any(k in str(layer).lower() for k in ("dai", "stirrup", "strp"))
    if (len(clean) == 12 and is_stirrup_layer) or (is_closed_loop and len(clean) in (5, 6)):
        body_pts = clean[2:10] if len(clean) == 12 else clean[:-1]
        xs_b = [p[0] for p in body_pts]
        ys_b = [p[1] for p in body_pts]
        bx_raw = max(xs_b) - min(xs_b)
        by_raw = max(ys_b) - min(ys_b)
        if bx_raw > 5.0 and by_raw > 5.0:
            bx = _snap_dim(bx_raw)
            by = _snap_dim(by_raw)
            # Đảm bảo 2*(bx+by) không vượt L khi đường vẽ ở tỷ lệ khác
            if 2 * (bx + by) >= L and L > 200:
                sc = (L * 0.85) / (2.0 * (bx + by))
                bx = _snap_dim(bx * sc)
                by = _snap_dim(by * sc)
            rem = max(0, L - 2 * (bx + by))
            h1 = int(k_dict.get("L1", 0) or 0)
            h2 = int(k_dict.get("L2", 0) or 0)
            if h1 <= 0 and h2 > 0:
                h1 = max(0, rem - h2)
            elif h2 <= 0 and h1 > 0:
                h2 = max(0, rem - h1)
            elif h1 <= 0 and h2 <= 0:
                h1 = rem // 2
                h2 = rem - h1
            return (
                "stirrup",
                {"D": by, "E": bx, "G": h1, "H": h2},
                {"E": "bottom", "G": "top"},
                f"Đai kín {bx}×{by}, móc {h1}/{h2}",
            )

    # 2. Đai C / Móc 135°-90° hoặc 135°-135° (6 đỉnh: móc xiên 45° + đoạn bo + thân + đoạn bo + móc)
    if len(clean) == 6:
        s0_dx, s0_dy = clean[1][0] - clean[0][0], clean[1][1] - clean[0][1]
        s0_len = math.hypot(s0_dx, s0_dy)
        s4_dx, s4_dy = clean[5][0] - clean[4][0], clean[5][1] - clean[4][1]
        s4_len = math.hypot(s4_dx, s4_dy)
        s2_dx, s2_dy = clean[3][0] - clean[2][0], clean[3][1] - clean[2][1]
        s2_len = math.hypot(s2_dx, s2_dy)

        is_s0_diag = abs(s0_dx) > 10.0 and abs(s0_dy) > 10.0
        is_s4_diag = abs(s4_dx) > 10.0 and abs(s4_dy) > 10.0
        is_s4_orth = (abs(s4_dx) < 5.0 or abs(s4_dy) < 5.0) and s4_len > 30.0
        is_s2_orth = (abs(s2_dx) < 5.0 or abs(s2_dy) < 5.0) and s2_len > 40.0

        if ("L1" in k_dict or "L3" in k_dict) or (is_s2_orth and (is_s0_diag or is_s4_diag)):
            # Thân thực tế bao gồm phần bo góc hai đầu
            xs_all = [p[0] for p in clean]
            ys_all = [p[1] for p in clean]
            body_raw = (max(ys_all) - min(ys_all)) if abs(s2_dy) > abs(s2_dx) else (max(xs_all) - min(xs_all))
            mid_est = _snap_dim(body_raw)

            h1 = int(k_dict.get("L1", 0) or 0)
            h2 = int(k_dict.get("L3", 0) or 0)
            if h1 <= 0:
                h1 = _snap_dim(s0_len)
            if h2 <= 0:
                # Nếu là móc 90° ở đầu cuối, tính từ góc vuông (bo + cạnh móc)
                if is_s4_orth:
                    corner_arm = abs(clean[3][0] - clean[5][0]) if abs(s2_dy) > abs(s2_dx) else abs(clean[3][1] - clean[5][1])
                    h2 = _snap_dim(corner_arm)
                else:
                    h2 = _snap_dim(s4_len)

            # Điều chỉnh nhẹ móc đầu sao cho D + F + H == L chính xác
            if h1 + mid_est + h2 != L and L > 100:
                if abs((h1 + mid_est + h2) - L) <= 80:
                    h1 = max(40, L - mid_est - h2)
                else:
                    tot_est = max(1, h1 + mid_est + h2)
                    h1 = _snap_dim(h1 * L / tot_est)
                    h2 = _snap_dim(h2 * L / tot_est)
                    mid_est = max(50, L - h1 - h2)

            if is_s0_diag and is_s4_orth and not is_s4_diag:
                return (
                    "hook_135_90",
                    {"D": h1, "F": mid_est, "H": h2},
                    {"F": "bottom"},
                    f"Đai C móc 135°-90°: {h1}+{mid_est}+{h2}",
                )
            return (
                "c_tie",
                {"D": h1, "F": mid_est, "H": h2},
                {"F": "bottom"},
                f"Đai C móc 135°: {h1}+{mid_est}+{h2}",
            )

    # 3. Gộp các đoạn thẳng cùng phương liên tiếp để lấy danh sách đoạn thực (segs)
    raw_segs = []
    for k in range(len(clean) - 1):
        dx = clean[k + 1][0] - clean[k][0]
        dy = clean[k + 1][1] - clean[k][1]
        length = math.hypot(dx, dy)
        if length > 0.5:
            if raw_segs:
                pl, pdx, pdy = raw_segs[-1]
                dot = (pdx * dx + pdy * dy) / (pl * length)
                if dot > 0.998:  # cùng hướng thẳng hàng -> gộp
                    ndx, ndy = pdx + dx, pdy + dy
                    raw_segs[-1] = (math.hypot(ndx, ndy), ndx, ndy)
                    continue
            raw_segs.append((length, dx, dy))

    segs = list(raw_segs)
    if not segs:
        return ("straight", {"F": L}, {"F": "top"}, f"Thanh thẳng: {L}")

    # Loại bỏ tick đầu mũi tên 45° nhỏ (70-85mm) đặc trưng của KATA nếu có
    while len(segs) > 1 and abs(abs(segs[0][1]) - abs(segs[0][2])) < 2.0 and 70 <= segs[0][0] <= 85:
        segs.pop(0)
    while len(segs) > 1 and abs(abs(segs[-1][1]) - abs(segs[-1][2])) < 2.0 and 70 <= segs[-1][0] <= 85:
        segs.pop()

    cad_total_len = sum(s[0] for s in segs)
    scale_ratio = (L / cad_total_len) if cad_total_len > 1.0 else 1.0
    use_scale = (0.05 <= scale_ratio <= 20.0)

    def _seg_mm(seg_len):
        raw_v = abs(seg_len) * scale_ratio if use_scale else abs(seg_len)
        return _snap_dim(raw_v)

    # 3A. Thanh thẳng 1 đoạn
    if len(segs) == 1:
        return ("straight", {"F": L}, {"F": "top"}, f"Thanh thẳng: {L}")

    # 3B. Thanh 2 đoạn (chữ L - bất kể nằm ngang hay thẳng đứng)
    if len(segs) == 2:
        l0, dx0, dy0 = segs[0]
        l1, dx1, dy1 = segs[1]
        dot01 = (dx0 * dx1 + dy0 * dy1) / max(1e-6, l0 * l1)
        cross01 = dx0 * dy1 - dy0 * dx1
        if abs(dot01) < 0.35:  # góc ~90°
            a_mm = _seg_mm(l0)
            b_mm = max(50, L - a_mm)
            # Quy chuẩn: nhánh dài là F, nhánh móc ngắn ở D (trái) hoặc H (phải)
            if a_mm <= b_mm:
                stype_l = "l_left_up" if cross01 < 0 else "l_left_down"
                v_pos = "top" if stype_l == "l_left_up" else "bottom"
                return (stype_l, {"D": a_mm, "F": b_mm}, {"F": v_pos}, f"Thanh chữ L: {a_mm}+{b_mm}")
            else:
                stype_l = "l_right_up" if cross01 > 0 else "l_right_down"
                v_pos = "top" if stype_l == "l_right_up" else "bottom"
                return (stype_l, {"F": a_mm, "H": b_mm}, {"F": v_pos}, f"Thanh chữ L: {a_mm}+{b_mm}")

    # 3C. Thanh 3 đoạn (chữ U / kẹp biên xoay ngang hoặc dọc, hoặc chữ Z / nhấn cổ chai)
    if len(segs) == 3:
        l0, dx0, dy0 = segs[0]
        l1, dx1, dy1 = segs[1]
        l2, dx2, dy2 = segs[2]
        dot01 = (dx0 * dx1 + dy0 * dy1) / max(1e-6, l0 * l1)
        dot12 = (dx1 * dx2 + dy1 * dy2) / max(1e-6, l1 * l2)
        cross01 = dx0 * dy1 - dy0 * dx1
        cross12 = dx1 * dy2 - dy1 * dx2

        # Hai góc vuông ~90°
        if abs(dot01) < 0.35 and abs(dot12) < 0.35:
            d_mm = _seg_mm(l0)
            f_mm = _seg_mm(l1)
            h_mm = max(50, L - d_mm - f_mm)
            if cross01 * cross12 > 0:
                # Cùng chiều rẽ -> Chữ U (kể cả kẹp biên ngang như 1080+300+2180 hay 3200+300+4300)
                stype_u = "u_up" if cross01 > 0 else "u_down"
                v_pos = "top" if stype_u == "u_up" else "bottom"
                return (stype_u, {"D": d_mm, "F": f_mm, "H": h_mm}, {"F": v_pos}, f"Thanh chữ U: {d_mm}+{f_mm}+{h_mm}")
            else:
                # Rẽ ngược chiều -> Chữ Z / bậc thang
                return ("crank", {"E": d_mm, "F": f_mm, "G": h_mm}, {"E": "top", "F": "bottom", "G": "top"}, f"Thanh chữ Z: {d_mm}+{f_mm}+{h_mm}")

    # 4. Hệ tọa độ cục bộ cho các thanh nhấn cổ chai / đa đoạn (4+ đoạn)
    total_dx = sum(s[1] for s in segs)
    total_dy = sum(s[2] for s in segs)
    main_angle = math.atan2(total_dy, total_dx)
    cos_a, sin_a = math.cos(-main_angle), math.sin(-main_angle)

    local_segs = []
    for length, dx, dy in segs:
        u = dx * cos_a - dy * sin_a
        v = dx * sin_a + dy * cos_a
        local_segs.append((length, u, v))

    if all(abs(ls[2]) < 5.0 for ls in local_segs):
        return ("straight", {"F": L}, {"F": "top"}, f"Thanh thẳng: {L}")

    first_ls = local_segs[0]
    last_ls = local_segs[-1]
    left_perp = first_ls if (abs(first_ls[1]) < max(5.0, abs(first_ls[2]) * 0.25) and abs(first_ls[2]) > 35) else None
    right_perp = last_ls if (abs(last_ls[1]) < max(5.0, abs(last_ls[2]) * 0.25) and abs(last_ls[2]) > 35) else None
    diag_indices = [
        idx for idx, ls in enumerate(local_segs)
        if abs(ls[1]) > 10.0 and abs(ls[2]) > 10.0
    ]

    def _to_mm(val_u_or_v):
        raw_v = abs(val_u_or_v) * scale_ratio if use_scale else abs(val_u_or_v)
        return _snap_dim(raw_v)

    if left_perp and right_perp and len(local_segs) >= 3:
        lv = _to_mm(left_perp[2])
        rv = _to_mm(right_perp[2])
        if lv + rv >= int(L * 0.85):
            ratio_h = (L * 0.35) / max(1, lv + rv)
            lv = _snap_dim(lv * ratio_h)
            rv = _snap_dim(rv * ratio_h)
        mid = max(50, L - lv - rv)
        if diag_indices:
            h_inner = [ls for ls in local_segs[1:-1] if abs(ls[2]) < 5.0 and abs(ls[1]) > 40]
            if len(h_inner) >= 2:
                d_left = _to_mm(h_inner[0][1])
                e_step = _to_mm(local_segs[diag_indices[0]][0])
                f_right = max(50, mid - d_left - e_step)
                return (
                    "u_crank_u",
                    {"D": lv, "E": d_left, "F": e_step, "G": f_right, "H": rv},
                    {"E": "bottom", "F": "top", "G": "top"},
                    f"Thanh uốn 5 đoạn: {lv}+{d_left}+{e_step}+{f_right}+{rv}",
                )
        if left_perp[2] < 0:
            return ("u_down", {"D": lv, "F": mid, "H": rv}, {"F": "bottom"}, f"Thanh móc U úp: {lv}+{mid}+{rv}")
        return ("u_up", {"D": lv, "F": mid, "H": rv}, {"F": "top"}, f"Thanh móc U ngửa: {lv}+{mid}+{rv}")

    if right_perp and not left_perp:
        rv = _to_mm(right_perp[2])
        if rv >= int(L * 0.8):
            rv = _snap_dim(L * 0.2)
        horiz = max(50, L - rv)
        if right_perp[2] < 0:
            return ("l_right_down", {"F": horiz, "H": rv}, {"F": "bottom"}, f"Móc L phải xuống: {horiz}+{rv}")
        return ("l_right_up", {"F": horiz, "H": rv}, {"F": "top"}, f"Móc L phải lên: {horiz}+{rv}")

    if left_perp and not right_perp:
        lv = _to_mm(left_perp[2])
        if lv >= int(L * 0.8):
            lv = _snap_dim(L * 0.2)
        horiz = max(50, L - lv)
        if diag_indices:
            h_after = [ls for ls in local_segs[1:] if abs(ls[2]) < 5.0 and abs(ls[1]) > 40]
            if len(h_after) >= 2:
                d_left = _to_mm(h_after[0][1])
                e_step = _to_mm(local_segs[diag_indices[0]][0])
                f_right = max(50, horiz - d_left - e_step)
                return (
                    "crank_hook",
                    {"D": lv, "E": d_left, "F": e_step, "G": f_right},
                    {"E": "top", "F": "bottom", "G": "top"},
                    f"Nhấn cổ chai có móc L: {lv}+{d_left}+{e_step}+{f_right}",
                )
        if left_perp[2] < 0:
            return ("l_left_down", {"D": lv, "F": horiz}, {"F": "bottom"}, f"Móc L trái xuống: {lv}+{horiz}")
        return ("l_left_up", {"D": lv, "F": horiz}, {"F": "top"}, f"Móc L trái lên: {lv}+{horiz}")

    if diag_indices:
        h_segs = [ls for ls in local_segs if abs(ls[2]) < 5.0 and abs(ls[1]) > 40]
        if len(diag_indices) >= 2 and len(h_segs) >= 3:
            d_left = _to_mm(h_segs[0][1])
            e_step = _to_mm(local_segs[diag_indices[0]][0])
            f_mid = _to_mm(h_segs[1][1])
            g_right = max(50, L - d_left - e_step - f_mid)
            return (
                "crank_both",
                {"D": d_left, "E": e_step, "F": f_mid, "G": g_right},
                {"E": "bottom", "F": "top", "G": "top"},
                f"Nhấn cổ chai 2 đầu: {d_left}+{e_step}+{f_mid}+{g_right}",
            )
        if len(h_segs) >= 2:
            d_left = _to_mm(h_segs[0][1])
            e_step = _to_mm(local_segs[diag_indices[0]][0])
            f_right = max(50, L - d_left - e_step)
            return (
                "crank",
                {"E": d_left, "F": e_step, "G": f_right},
                {"E": "top", "F": "bottom", "G": "top"},
                f"Thanh nhấn cổ chai: {d_left}+{e_step}+{f_right}",
            )
        ang_first = _seg_mm(segs[0][0])
        ang_rem = max(50, L - ang_first)
        return ("l_left_up", {"D": ang_first, "F": ang_rem}, {"F": "top"}, f"Đường bẻ/móc: {ang_first}+{ang_rem}")

    return ("straight", {"F": L}, {"F": "top"}, f"Thanh thẳng: {L}")


# ==============================================================================
# 1C. TÌM KIẾM ĐỐI TƯỢNG NGƯỢC CHIỀU (REVERSE SPATIAL MATCHING)
# ==============================================================================
def reverse_match_nearest_anchor(target_x: float, target_y: float, candidates, max_radius: float = 85000.0):
    if not candidates:
        return None
    in_radius = [c for c in candidates if math.hypot(c["x"] - target_x, c["y"] - target_y) <= max_radius]
    pool = in_radius if in_radius else candidates
    upper_pool = [c for c in pool if c["y"] >= target_y - 12000]
    if upper_pool:
        return min(
            upper_pool,
            key=lambda c: math.hypot(c["x"] - target_x, c["y"] - target_y)
            + 0.35 * max(0.0, c["y"] - target_y),
        )
    return min(pool, key=lambda c: math.hypot(c["x"] - target_x, c["y"] - target_y))


def reverse_find_nearest_polyline(anchor_x: float, anchor_y: float, polylines_list, max_dist: float = 1200.0):
    """
    Tìm ngược từ callout / ghi chú thép (x, y) tới đường vẽ (polyline/line) gần nhất:
      1) Ưu tiên các đường nằm trên layer thép/đai (`thep`, `steel`, `stirrup`, `rebar`, `dai`, `la.tc`, `rbar`, `strp`).
      2) Nếu không có, dò đường vẽ bất kỳ (loại trừ layer bê tông/nét mảnh/dim) nằm sát bên cạnh.
    """
    rebar_kw = ("thep", "steel", "stirrup", "rebar", "dai", "la.tc", "rbar", "strp")
    skip_kw = ("be tong", "betong", "netmanh", "dim", "khung", "grid", "truc", "hatch")
    rebar_layers = [
        p for p in (polylines_list or [])
        if any(k in str(p.get("layer", "")).lower() for k in rebar_kw)
    ]
    non_skip = [
        p for p in (polylines_list or [])
        if not any(sk in str(p.get("layer", "")).lower() for sk in skip_kw)
    ]
    for pool, rad in ((rebar_layers, max_dist), (non_skip, max_dist * 0.7), (polylines_list or [], max_dist * 0.45)):
        best_poly = None
        best_d = rad
        for p in pool:
            pts = p.get("pts") or []
            if len(pts) < 2:
                continue
            d = pt_to_poly_dist(anchor_x, anchor_y, pts)
            if d < best_d:
                best_d = d
                best_poly = p
        if best_poly is not None:
            return best_poly, best_d
    return None, max_dist


def _find_nearby_circle_mark(x: float, y: float, texts_list, circles_list=None, max_dist: float = 2200.0) -> str:
    """
    Tìm nhãn ký hiệu (như '1m', '2m', '3', '3'', 'A3', 'Đ1'...) nằm trong hoặc sát đường tròn (CIRCLE)
    gần vị trí ghi chú/callout cốt thép (x, y).
    """
    c_list = circles_list if circles_list is not None else (globals().get("LAST_DXF_CIRCLES") or [])
    if not texts_list:
        return ""

    mark_cands = []
    for t in texts_list:
        raw_t = _first_line(t.get("text", "")).strip()
        if not raw_t or len(raw_t) > 10:
            continue
        if re.search(r"(?:Ø|ø|L\s*=|DẦM|MÓNG|CỘT|SÀN|VÁCH|TẦNG|MẶT)", raw_t, re.IGNORECASE):
            continue
        # Cho phép cả dấu nháy đơn (3', 1') và chữ cái/số ngắn gọn
        if re.match(r"^[A-Za-zÀ-ỹ0-9._'\-]{1,8}$", raw_t):
            mark_cands.append((raw_t, float(t.get("x", 0.0)), float(t.get("y", 0.0))))

    if not mark_cands:
        return ""

    best_mark = ""
    best_score = float("inf")

    for m_txt, tx, ty in mark_cands:
        d_to_item = math.hypot(tx - x, ty - y)
        if d_to_item > max_dist:
            continue
        in_circle = False
        for cr in c_list:
            rad = max(float(cr.get("r", 0.0) or 0.0), 120.0)
            if math.hypot(tx - cr["cx"], ty - cr["cy"]) <= rad * 1.65 and math.hypot(cr["cx"] - x, cr["cy"] - y) <= max_dist * 1.1:
                in_circle = True
                break
        # Ưu tiên rõ rệt text nằm trong vòng tròn gần nhất (ví dụ 1m, 3', A3 nằm sát chân dòng ghi chú)
        score = d_to_item * (0.25 if in_circle else 1.2)
        if score < best_score:
            best_score = score
            best_mark = m_txt

    return best_mark


def parse_dxf_components(dxf_path: str):
    """
    Hợp nhất cả 4 nguồn dữ liệu trong cùng một bản vẽ DXF (không loại trừ lẫn nhau):
      1) Bảng thống kê BTKT dạng block dangXX
      2) Triển khai TKT chuẩn KATA (kata_block_TD + CHU_THICH/CONG_THUC/SH + polyline thép)
      3) Hệ block HBC_DETAIL ([SH] cntØdia/L=len) + HBC_BLOCK1 + nhãn KCS_TEXT/KCS_SOTHEP_TEXT
      4) Hệ block DCE (Dce_KhtThepDai2: DKVAKC, SH, VITRI + DCE_Dim / DCE_ThepDai)
      5) Ghi chú thép dạng TEXT/MTEXT rời ngoài KATA
    """
    global LAST_ALL_ENTITIES
    inserts, polylines, texts, all_entities = read_dxf_entities(dxf_path)
    LAST_ALL_ENTITIES = all_entities

    def _get_att_ci(att_dict, *keys):
        for k_want in keys:
            for k_act, v_act in att_dict.items():
                if k_act.strip().upper() == k_want.upper() and str(v_act).strip():
                    return str(v_act).strip()
        return ""

    def sh_sort_key(sh):
        s = str(sh).strip()
        m = re.match(r"^(\d+)(?:\.(\d+))?(?:([A-Za-zÀ-ỹ]+)(\d+)?)?([A-Za-zÀ-ỹ']*)$", s)
        if m:
            return (0, int(m.group(1)), int(m.group(2) or 0), (m.group(3) or "").upper(), int(m.group(4) or 0), m.group(5) or "")
        return (1, 9999, 0, s.upper(), 0, "")

    def natural_title_key(raw_title):
        code_part = raw_title.split("(")[0].strip()
        tokens = re.split(r"(\d+)", code_part.upper())
        return [(0, int(tok), "") if tok.isdigit() else (1, 0, tok) for tok in tokens if tok]

    def pos_note(pos, stype, spacing):
        pos_map = {
            "B1": "Thép dưới lớp 1", "B2": "Thép dưới lớp 2",
            "T1": "Thép trên lớp 1", "T2": "Thép trên lớp 2", "T3": "Thép trên lớp 3",
        }
        base = pos_map.get(pos, "")
        if not base:
            if stype == "stirrup":
                base = f"Đai kín{f' a{spacing}' if spacing else ''}"
            elif stype == "c_tie":
                base = f"Đai C / giằng{f' a{spacing}' if spacing else ''}"
            else:
                base = "Thép giá / cấu tạo"
        return base

    sec_pat = re.compile(r"^\d+[a-zA-Z]?[-–]\d+[a-zA-Z]?$")
    sl_pat = re.compile(r"SL\s*=\s*(\d+)", re.IGNORECASE)

    # 1. Nếu bản vẽ là bảng thống kê BTKT block dangXX thuần túy
    dang_blocks = [ins for ins in inserts if re.match(r"^dang\d+[a-zA-Z]?$", ins["name"], re.IGNORECASE)]
    rebar_callouts = [ins for ins in inserts if "SH" in ins["attribs"] and "CHU_THICH" in ins["attribs"]]
    if dang_blocks and not rebar_callouts:
        comp_labels = sorted(
            [t for t in texts if t["text"] and not _first_line(t["text"]).startswith("BẢNG")],
            key=lambda z: -z["y"],
        )
        comp_groups = defaultdict(list)
        for db in sorted(dang_blocks, key=lambda z: -z["y"]):
            attrs = db["attribs"]
            sh = attrs.get("SH", "").strip()
            dk_str = re.sub(r"[^\d]", "", attrs.get("DK", ""))
            cd_str = re.sub(r"[^\d]", "", attrs.get("CD1T", ""))
            sck_str = re.sub(r"[^\d]", "", attrs.get("SCK", "1"))
            st1_str = re.sub(r"[^\d]", "", attrs.get("ST1CK", "1"))
            if not (sh and dk_str and cd_str):
                continue
            dia = int(dk_str)
            L = int(cd_str)
            sl = int(sck_str) if sck_str else 1
            cnt = int(st1_str) if st1_str else 1

            above_lbls = [t for t in comp_labels if t["y"] >= db["y"] - 200 and abs(t["x"] - db["x"]) < 15000]
            comp_name = _first_line(above_lbls[-1].get("text", "")) if above_lbls else os.path.splitext(os.path.basename(dxf_path))[0]

            bname_orig = db["name"].strip()
            bname = bname_orig.lower()
            kata_key = next((k for k in KATA_SHAPES_LIB.keys() if k.lower() == bname), None)
            if "05" in bname:
                b_val = int(re.sub(r"[^\d]", "", attrs.get("L1", "200")) or 200)
                h_val = int(re.sub(r"[^\d]", "", attrs.get("L2", "300")) or 300)
                rem = max(0, L - 2 * (b_val + h_val))
                stype, dims, vmap = "stirrup", {"D": h_val, "E": b_val, "G": rem // 2, "H": rem - rem // 2}, {"E": "bottom", "G": "top"}
            elif "03" in bname:
                l1 = int(re.sub(r"[^\d]", "", attrs.get("L1", "150")) or 150)
                stype, dims, vmap = "l_left_up", {"D": l1, "F": max(0, L - l1)}, {"F": "top"}
            elif "04" in bname:
                l1 = int(re.sub(r"[^\d]", "", attrs.get("L1", "150")) or 150)
                l3 = int(re.sub(r"[^\d]", "", attrs.get("L3", str(l1))) or l1)
                stype, dims, vmap = "u_down", {"D": l1, "F": max(0, L - l1 - l3), "H": l3}, {"F": "bottom"}
            elif kata_key:
                stype, dims, vmap = kata_key, {"F": L}, {"F": "top"}
            else:
                stype, dims, vmap = "straight", {"F": L}, {"F": "top"}

            comp_groups[(comp_name, sl)].append({
                "sh": sh, "dia": dia, "L": L, "cnt_per_ck": cnt,
                "stype": stype, "dims": dims, "vmap": vmap,
                "note": f"Block {db['name']} (L={L}mm)",
            })

        components = []
        for (cname, sl), items in comp_groups.items():
            components.append({
                "disp_name": f"{cname} (SL={sl})",
                "beam_code": cname.split("(")[0].strip(),
                "sl": sl,
                "items": items,
            })
        return components

    # Thu thập toàn bộ tiêu đề dầm/cấu kiện từ kata_block_TD và TEXT/MTEXT (loại trừ text kích thước đơn thuần như d1-29(80x55) không có SL)
    beam_tds = [
        ins for ins in inserts
        if ("kata_block_TD" in ins["name"] or "SECTDET1" in ins["attribs"])
        and ins["attribs"].get("SECTDET1", "").strip()
        and not sec_pat.match(ins["attribs"].get("SECTDET1", "").strip())
    ]

    text_beam_pat = re.compile(
        r"^(?:DẦM\s+|MÓNG\s+|CỘT\s+|VÁCH\s+|SÀN\s+|LÁNH\s+TÔ\s+|PHÀO\s+)?"
        r"(?P<code>(?:D|DP|DN|DM|DC|M|C|V|S|LT|P)\s*\d+(?:[-.]\d+)?[A-Za-z]?)"
        r"(?:\s*\((?P<meta>[^)]*(?:SL|L)\s*=[^)]*)\))?",
        re.IGNORECASE,
    )
    for t in texts:
        raw_t = _first_line(t.get("text", ""))
        if not raw_t or sec_pat.match(raw_t):
            continue
        up_t = raw_t.upper()
        has_sl_tag = bool(sl_pat.search(raw_t))
        m_tb = text_beam_pat.match(raw_t)
        is_struct_title = (
            has_sl_tag
            or (m_tb and (m_tb.group("meta") or any(k in up_t for k in ("DẦM", "MÓNG", "CỘT", "VÁCH", "SÀN", "MẶT CẮT"))))
        )
        if is_struct_title and not re.search(r"(?:Ø|ø|L\s*=\s*\d{3,})", raw_t):
            norm_title = re.sub(r"\s*\(\d+/\d+\)\s*$", "", raw_t).strip()
            if not any(math.hypot(b["x"] - t["x"], b["y"] - t["y"]) < 1500 and b["attribs"].get("SECTDET1") == norm_title for b in beam_tds):
                beam_tds.append({
                    "name": "TEXT_TITLE",
                    "x": t["x"],
                    "y": t["y"],
                    "layer": t["layer"],
                    "attribs": {"SECTDET1": norm_title},
                })

    # Thu thập thêm tiêu đề cấu kiện chuẩn DCE (Dce_KhTenDam, Dce_KhTenNhip, Dce_KhMatCat, DCE_BlockBeam2, DCE_Name)
    _dce_title_placeholders = {"", "SECTION 1", "TENDAM", "TENNHIP", "TENMATCAT", "MARK", "DCE_COLUMN", "CIRCLE"}
    for ins in inserts:
        bn_up = ins["name"].strip().upper()
        dce_ttl = ""
        if bn_up in ("DCE_KHTENDAM", "DCE_KHTENNHIP", "DCE_KHMATCAT"):
            dce_ttl = _get_att_ci(ins["attribs"], "TENDAM", "TENNHIP", "TENMATCAT")
        elif bn_up == "DCE_BLOCKBEAM2" or (bn_up.startswith("*U") and _get_att_ci(ins["attribs"], "MARK") and _get_att_ci(ins["attribs"], "SIZE")):
            mk_v = _get_att_ci(ins["attribs"], "MARK")
            n_v = _get_att_ci(ins["attribs"], "N")
            if mk_v and mk_v.upper() not in _dce_title_placeholders:
                m_n = re.search(r"\d+", n_v)
                n_int = int(m_n.group(0)) if m_n else 1
                dce_ttl = f"{mk_v} (SL={n_int})" if (n_int > 1 and not sl_pat.search(mk_v)) else mk_v
        elif bn_up == "DCE_NAME":
            dce_ttl = _get_att_ci(ins["attribs"], "MARK")
        dce_ttl = _first_line(dce_ttl).strip()
        if dce_ttl and dce_ttl.upper() not in _dce_title_placeholders and not sec_pat.match(dce_ttl):
            if not any(math.hypot(b["x"] - ins["x"], b["y"] - ins["y"]) < 1200 and b["attribs"].get("SECTDET1") == dce_ttl for b in beam_tds):
                beam_tds.append({
                    "name": ins["name"],
                    "x": ins["x"],
                    "y": ins["y"],
                    "layer": ins["layer"],
                    "attribs": {"SECTDET1": dce_ttl},
                })

    if not beam_tds:
        beam_tds = [{"x": 0.0, "y": 1e9, "attribs": {"SECTDET1": os.path.splitext(os.path.basename(dxf_path))[0]}}]

    def assign_beam_spatial(cx, cy, max_radius=85000):
        matched = reverse_match_nearest_anchor(cx, cy, beam_tds, max_radius=max_radius)
        return matched if matched is not None else beam_tds[0]

    # Bộ chứa hợp nhất tất cả các cấu kiện từ cả 3 loại thuộc tính
    merged_beams = {}  # key: disp_name -> {'disp_name', 'beam_code', 'sl', 'items', 'sort_key'}

    def _add_item_to_beam(raw_title, item_dict, source_tag=""):
        all_sls = [int(v) for v in sl_pat.findall(raw_title)]
        m_sl = bool(all_sls)
        sl_val = sum(all_sls) if all_sls else 1
        base_disp = raw_title if m_sl else f"{raw_title} (SL=1*)"
        disp_name = f"{base_disp} [{source_tag}]" if source_tag else base_disp
        beam_code = raw_title.split("(")[0].strip()
        if disp_name not in merged_beams:
            merged_beams[disp_name] = {
                "disp_name": disp_name,
                "beam_code": beam_code,
                "sl": sl_val,
                "items": [],
                "sort_key": natural_title_key(raw_title),
            }
        merged_beams[disp_name]["items"].append(item_dict)

    # ==========================================================================
    # NHÓM 1: KATA (CHU_THICH + CONG_THUC + SH + kata_block_KHTCT + polyline)
    # ==========================================================================
    khtct_callouts = [ins for ins in inserts if "kata_block_KHTCT" in ins["name"]]
    pat_kata = re.compile(r"^(?P<cnt>\d+)Ø(?P<dia>\d+)(?:a(?P<spacing>\d+))?\s+L=(?P<len>\d+)(?:-(?P<pos>[A-Za-z0-9]+))?$")

    for c in rebar_callouts:
        m = pat_kata.match(c["attribs"].get("CHU_THICH", "").strip())
        if not m:
            continue
        b = assign_beam_spatial(c["x"], c["y"])
        b_raw_name = b["attribs"]["SECTDET1"].strip()
        cnt = int(m.group("cnt"))
        dia = int(m.group("dia"))
        spacing = m.group("spacing") or ""
        L = int(m.group("len"))
        pos = m.group("pos") or ""
        cx, cy = c["x"], c["y"]

        near_k = [k for k in khtct_callouts if math.hypot(k["x"] - cx, k["y"] - cy) < 550]
        k_dict = {}
        for k in near_k:
            try:
                k_dict[k["attribs"].get("CONG_THUC", "")] = int(k["attribs"].get("CHU_THICH", "0"))
            except ValueError:
                pass

        best_p, _ = reverse_find_nearest_polyline(cx, cy, polylines, max_dist=900.0)
        shape_pts = None
        if best_p is not None:
            stype, dims, vmap, shape_desc = classify_rebar_1row(best_p["pts"], L, k_dict, best_p["layer"])
            shape_pts = normalize_poly_pts(best_p["pts"])
        else:
            stype, dims, vmap, shape_desc = ("straight", {"F": L}, {"F": "top"}, f"Thanh thẳng: {L}")

        note_str = f"[KATA] {pos_note(pos, stype, spacing)} ({shape_desc})" + (" [Thép cây 11,7m]" if L >= 11700 else "")
        sh_kata = (c["attribs"].get("SH") or "").strip() or _find_nearby_circle_mark(cx, cy, texts, globals().get("LAST_DXF_CIRCLES") or []) or "1"
        _add_item_to_beam(b_raw_name, {
            "sh": sh_kata, "dia": dia, "L": L, "cnt_per_ck": cnt,
            "stype": stype, "dims": dims, "vmap": vmap, "shape_pts": shape_pts,
            "note": note_str, "y": cy, "x": cx,
        }, source_tag="Loại 1 - KATA")

    # ==========================================================================
    # NHÓM 1B: BẢNG THỐNG KÊ THÉP KCS / VIETCAD (BLOCK TH.2, TH.3, TH.4, TH.6, TH.9, TH.14...)
    # Hỗ trợ đồng thời nhiều bảng trong 1 file (Cột, Dầm, Sàn, Móng...) kèm TENCK / SOLUONGCK
    # ==========================================================================
    th_pat = re.compile(r"^TH\.\d+[a-zA-Z]?$", re.IGNORECASE)
    th_blocks = [
        ins for ins in inserts
        if (th_pat.match(ins["name"]) or (
            _get_att_ci(ins["attribs"], "SH")
            and _get_att_ci(ins["attribs"], "DK")
            and _get_att_ci(ins["attribs"], "DAI")
            and (_get_att_ci(ins["attribs"], "SL1") or _get_att_ci(ins["attribs"], "SLA"))
        ))
        and _get_att_ci(ins["attribs"], "DK")
        and _get_att_ci(ins["attribs"], "DAI")
    ]
    if th_blocks:
        def _att_int(att_d, key_name, default=0):
            raw_v = _get_att_ci(att_d, key_name)
            if not raw_v:
                return default
            m_n = re.search(r"-?\d+(?:\.\d+)?", raw_v.replace(",", ""))
            return int(round(float(m_n.group(0)))) if m_n else default

        # Tách các bảng KCS theo cột X (mỗi bảng thẳng hàng theo X trong phạm vi ±450mm)
        th_tables = []
        for ins in sorted(th_blocks, key=lambda z: z["x"]):
            placed = False
            for tbl in th_tables:
                if abs(ins["x"] - tbl[0]["x"]) <= 450.0:
                    tbl.append(ins)
                    placed = True
                    break
            if not placed:
                th_tables.append([ins])

        tenck_blocks = [ins for ins in inserts if _get_att_ci(ins["attribs"], "TENCK")]
        subtotal_kw = re.compile(r"(?:tổng\s*hợp|tổng\s*cộng|cộng\s*thép)", re.IGNORECASE)
        hdr_skip_kw = re.compile(
            r"^(?:BẢNG\s+THỐNG\s+KÊ|TÊN|CẤU|KIỆN|STT|HÌNH\s+DẠNG|ĐƯỜNG|KÍNH|CHIỀU\s+DÀI|THANH|SỐ\s+LƯỢNG|TỔNG|TRỌNG\s+LƯỢNG|1\s*CK|T\.\s*BỘ|\(mm\)|\(m\)|\(kG\))$",
            re.IGNORECASE,
        )
        sl_kcs_pat = re.compile(r"(?:SỐ\s*LƯỢNG|SL)\s*[:=]\s*(\d+)", re.IGNORECASE)

        kcs_comp_seq = 0
        for tbl_rows in sorted(th_tables, key=lambda t: (-max(r["y"] for r in t), min(r["x"] for r in t))):
            tbl_rows.sort(key=lambda z: -z["y"])
            table_x = sum(r["x"] for r in tbl_rows) / len(tbl_rows)

            tbl_subtotals = [
                t for t in texts
                if (table_x - 350.0) <= t["x"] <= (table_x + 1500.0)
                and subtotal_kw.search(_first_line(t.get("text", "")))
            ]
            tbl_tenck = [
                b for b in tenck_blocks
                if (table_x - 600.0) <= b["x"] <= (table_x + 350.0)
            ]

            # Chia các dòng TH.* trong cùng cột X thành từng cấu kiện
            groups = [[tbl_rows[0]]]
            for r_cur in tbl_rows[1:]:
                r_prev = groups[-1][-1]
                dy = r_prev["y"] - r_cur["y"]
                has_sub_between = any(r_cur["y"] < st["y"] < r_prev["y"] for st in tbl_subtotals)
                has_tenck_between = any(r_cur["y"] < tb["y"] <= r_prev["y"] + 15.0 for tb in tbl_tenck)
                if has_sub_between or has_tenck_between or dy > 220.0:
                    groups.append([r_cur])
                else:
                    groups[-1].append(r_cur)

            for grp in groups:
                kcs_comp_seq += 1
                y_max = grp[0]["y"]
                y_min = grp[-1]["y"]
                y_mid = (y_max + y_min) / 2.0

                comp_title = ""
                sl_explicit = 0

                # Ưu tiên 1: Block khung cấu kiện có thuộc tính TENCK / SOLUONGCK (vd: Sàn S1)
                matched_tb = None
                for tb in tbl_tenck:
                    tc_coord = tb.get("attrib_coords", {}).get("TENCK")
                    tc_y = tc_coord[1] if tc_coord else tb["y"]
                    if (y_max - 25.0 <= tb["y"] <= y_max + 260.0) or (y_min - 150.0 <= tc_y <= y_max + 150.0):
                        matched_tb = tb
                        break
                if matched_tb is not None:
                    comp_title = _get_att_ci(matched_tb["attribs"], "TENCK")
                    sol_s = _get_att_ci(matched_tb["attribs"], "SOLUONGCK", "SLCK", "SL")
                    m_sol = re.search(r"(\d+)", sol_s)
                    if m_sol:
                        sl_explicit = max(1, int(m_sol.group(1)))

                # Ưu tiên 2: Nhãn TEXT ở cột trái TÊN CẤU KIỆN (vd: C-1 (TẦNG 1), (DẦM: DM1), (SỐ LƯỢNG: 8))
                if not comp_title:
                    left_txts = [
                        t for t in texts
                        if (table_x - 420.0) <= t["x"] <= (table_x + 60.0)
                        and (y_min - 85.0) <= t["y"] <= (y_max + 90.0)
                    ]
                    name_cands = []
                    for lt in left_txts:
                        s_ln = _first_line(lt.get("text", "")).strip()
                        if not s_ln or hdr_skip_kw.match(s_ln) or subtotal_kw.search(s_ln):
                            continue
                        m_slk = sl_kcs_pat.search(s_ln)
                        if m_slk:
                            sl_explicit = max(1, int(m_slk.group(1)))
                            # Nếu chuỗi chỉ chứa mỗi (SỐ LƯỢNG: N) thì không lấy làm tên cấu kiện
                            cleaned_rem = sl_kcs_pat.sub("", s_ln).strip(" ()-–:|")
                            if cleaned_rem:
                                name_cands.append((abs(lt["y"] - y_mid), cleaned_rem))
                        else:
                            # Bỏ ngoặc đơn bao toàn bộ như "(DẦM: DM1)" -> "DẦM: DM1", giữ nguyên "C-1 (TẦNG 1)"
                            c_nm = s_ln[1:-1].strip() if (s_ln.startswith("(") and s_ln.endswith(")") and s_ln.count("(") == 1) else s_ln
                            name_cands.append((abs(lt["y"] - y_mid), c_nm))
                    if name_cands:
                        name_cands.sort(key=lambda z: z[0])
                        comp_title = name_cands[0][1]

                if not comp_title:
                    comp_title = f"Cấu kiện KCS #{kcs_comp_seq}"

                # Suy luận SL cấu kiện từ (SỐ LƯỢNG: N) hoặc tỷ số SLA / SL1 của các dòng
                sl_ratios = []
                for row_ins in grp:
                    sl1_r = _att_int(row_ins["attribs"], "SL1", 0)
                    sla_r = _att_int(row_ins["attribs"], "SLA", 0)
                    if sl1_r > 0 and sla_r >= sl1_r and (sla_r % sl1_r == 0):
                        sl_ratios.append(sla_r // sl1_r)
                sl_ck = sl_explicit if sl_explicit > 0 else (Counter(sl_ratios).most_common(1)[0][0] if sl_ratios else 1)

                raw_title_kcs = comp_title if sl_pat.search(comp_title) else f"{comp_title} (SL={sl_ck})"

                for row_ins in grp:
                    att = row_ins["attribs"]
                    sh_v = (_get_att_ci(att, "SH") or "1").strip()
                    dia_v = _att_int(att, "DK", 0)
                    L_v = _att_int(att, "DAI", 0)
                    if dia_v <= 0 or L_v <= 0:
                        continue
                    sl1_v = max(1, _att_int(att, "SL1", 1))
                    sla_v = _att_int(att, "SLA", sl1_v * sl_ck)
                    cnt_1ck = (sla_v // sl_ck) if (sla_v > 0 and sl_ck > 0 and sla_v % sl_ck == 0) else sl1_v

                    l1_v = _att_int(att, "L1", 0)
                    l2_v = _att_int(att, "L2", 0)
                    l3_v = _att_int(att, "L3", 0)
                    l4_v = _att_int(att, "L4", 0)
                    m_v = _att_int(att, "M", 0)
                    b_up = row_ins["name"].strip().upper()

                    extra_note_parts = []
                    if b_up == "TH.2":
                        stype, dims, vmap = "straight", {"F": L_v}, {"F": "top"}
                        if l2_v > 0 and L_v > l2_v:
                            extra_note_parts.append(f"L2={l2_v:,}+nối {L_v - l2_v:,}")
                    elif b_up in ("TH.3", "TH.4"):
                        stype = b_up if b_up in KCS_TH_SHAPES_LIB else "c_tie"
                        if m_v > 0 and 2 * m_v < L_v:
                            body_l = L_v - 2 * m_v
                            dims, vmap = {"D": m_v, "F": body_l, "H": m_v}, {"F": "top"}
                            extra_note_parts.append(f"Móc 180°: {m_v}+{body_l}+{m_v}")
                        else:
                            dims, vmap = {"F": L_v}, {"F": "top"}
                    elif b_up == "TH.6":
                        stype = "l_left_down"
                        if l1_v > 0 and l1_v < L_v:
                            dims, vmap = {"D": l1_v, "F": L_v - l1_v}, {"F": "bottom"}
                            extra_note_parts.append(f"Móc L: {l1_v}+{L_v - l1_v}")
                        else:
                            dims, vmap = {"F": L_v}, {"F": "bottom"}
                    elif b_up == "TH.9":
                        stype = "u_down"
                        if l1_v > 0 and l3_v > 0 and (l1_v + l3_v) < L_v:
                            mid_l = L_v - l1_v - l3_v
                            dims, vmap = {"D": l1_v, "F": mid_l, "H": l3_v}, {"F": "bottom"}
                            extra_note_parts.append(f"Mũ/U: {l1_v}+{mid_l}+{l3_v}")
                        else:
                            dims, vmap = {"F": L_v}, {"F": "bottom"}
                    elif b_up == "TH.14":
                        if l1_v > 0 and l2_v > 0 and 2 * (l1_v + l2_v) <= L_v:
                            rem_h = L_v - 2 * (l1_v + l2_v)
                            g_h = m_v if (m_v > 0 and m_v <= rem_h) else (rem_h // 2)
                            h_h = rem_h - g_h
                            stype = "stirrup"
                            dims = {"D": l1_v, "E": l2_v, "G": g_h, "H": h_h}
                            vmap = {"E": "bottom", "G": "top"}
                            extra_note_parts.append(f"Đai kín {l1_v}×{l2_v}, móc {g_h}/{h_h}")
                        else:
                            stype, dims, vmap = "straight", {"F": L_v}, {"F": "top"}
                    else:
                        stype = b_up if b_up in KCS_TH_SHAPES_LIB else "straight"
                        vmap = {"F": "top"}
                        if l1_v > 0 and l2_v > 0 and l3_v > 0 and (l1_v + l2_v + l3_v == L_v):
                            dims = {"D": l1_v, "F": l2_v, "H": l3_v}
                        elif l1_v > 0 and l2_v > 0 and (l1_v + l2_v == L_v):
                            dims = {"D": l1_v, "F": l2_v}
                        elif l1_v > 0 and l2_v > 0 and l3_v > 0 and l4_v > 0 and (l1_v + l2_v + l3_v + l4_v == L_v):
                            dims = {"D": l1_v, "E": l2_v, "G": l3_v, "H": l4_v}
                        else:
                            dims = {"F": L_v}
                            raw_parts = [f"{k}={v}" for k, v in (("L1", l1_v), ("L2", l2_v), ("L3", l3_v), ("L4", l4_v), ("M", m_v)) if v > 0]
                            if raw_parts:
                                extra_note_parts.append(", ".join(raw_parts))

                    note_kcs = f"[KCS {b_up}] " + ("; ".join(extra_note_parts) if extra_note_parts else f"L={L_v:,}mm")
                    _add_item_to_beam(raw_title_kcs, {
                        "sh": sh_v, "dia": dia_v, "L": L_v, "cnt_per_ck": cnt_1ck,
                        "stype": stype, "dims": dims, "vmap": vmap,
                        "note": note_kcs, "y": row_ins["y"], "x": row_ins["x"],
                    }, source_tag="")

    # ==========================================================================
    # NHÓM 1C: BẢNG THỐNG KÊ CỐT THÉP DCE (BLOCK TK1..TK44, TK*R1, TK4DV, TK8A/B,
    # TK11A, TK12B, TK15A, TK27A/B, TKTUnknown + TenCauKien + TKTitle/TKTitleE)
    # ==========================================================================
    def _dce_att_int(att_d, *keys, default=0):
        for k in keys:
            raw_v = _get_att_ci(att_d, k)
            if not raw_v:
                continue
            m_n = re.search(r"-?\d+(?:\.\d+)?", raw_v.replace(",", ""))
            if m_n:
                return int(round(float(m_n.group(0))))
        return default

    tk_pat = re.compile(r"^TK(?:\d+(?:R\d+|DV|[A-Z])?|TUnknown)$", re.IGNORECASE)
    dce_tk_blocks = []
    for ins in inserts:
        att = ins["attribs"]
        is_tk_name = bool(tk_pat.match(ins["name"].strip()))
        is_tk_duck = (
            bool(_get_att_ci(att, "SH"))
            and bool(_get_att_ci(att, "DK"))
            and bool(_get_att_ci(att, "SUML"))
            and (bool(_get_att_ci(att, "SL")) or bool(_get_att_ci(att, "TSL")))
            and not bool(_get_att_ci(att, "DAI"))
        )
        if not (is_tk_name or is_tk_duck):
            continue
        # Bỏ qua các block mẫu chưa điền số liệu (vd: Form 5.dwg có sumL='sumL', SL='SL')
        dia_chk = _dce_att_int(att, "DK", default=0)
        len_chk = _dce_att_int(att, "SUML", "L", default=0)
        sl_chk = _dce_att_int(att, "SL", default=0)
        tsl_chk = _dce_att_int(att, "TSL", default=0)
        if dia_chk > 0 and len_chk > 0 and (sl_chk > 0 or tsl_chk > 0):
            dce_tk_blocks.append(ins)

    if dce_tk_blocks:
        # Tách các bảng DCE theo cột X (mỗi bảng DCE chuẩn rộng 192.5 * scale)
        tk_tables = []
        for ins in sorted(dce_tk_blocks, key=lambda z: z["x"]):
            sc_i = max(0.1, float(ins.get("xscale", 1.0) or 1.0))
            tol_x = max(20.0, 25.0 * sc_i)
            placed = False
            for tbl in tk_tables:
                if abs(ins["x"] - tbl[0]["x"]) <= tol_x:
                    tbl.append(ins)
                    placed = True
                    break
            if not placed:
                tk_tables.append([ins])

        _tenck_ph = {"", "TÊN CẤU KIỆN", "TENCAUKIEN", "TEN CAU KIEN"}
        dce_tenck_blocks = [
            ins for ins in inserts
            if (ins["name"].strip().upper() == "TENCAUKIEN" or _get_att_ci(ins["attribs"], "TENCAUKIEN"))
            and _get_att_ci(ins["attribs"], "TENCAUKIEN").strip().upper() not in _tenck_ph
        ]
        subtotal_dce_kw = re.compile(r"(?:tổng\s*hợp|tổng\s*cộng|cộng\s*thép|sub\s*total|total\s*weight)", re.IGNORECASE)
        hdr_dce_skip_kw = re.compile(
            r"^(?:BẢNG\s+THỐNG\s+KÊ|SUMMARY\s+QUANTITY|TÊN|CẤU|KIỆN|HOST|BAR|SH|HÌNH\s+DẠNG|ĐƯỜNG|KÍNH|CHIỀU\s+DÀI|SỐ\s+LƯỢNG|TỔNG|KHỐI\s+LƯỢNG|\(mm\)|\(m\)|\(kg\))$",
            re.IGNORECASE,
        )
        sl_dce_txt_pat = re.compile(r"(?:SỐ\s*LƯỢNG|SL|S\.L)\s*[:=]\s*(\d+)", re.IGNORECASE)

        dce_comp_seq = 0
        for tbl_rows in sorted(tk_tables, key=lambda t: (-max(r["y"] for r in t), min(r["x"] for r in t))):
            tbl_rows.sort(key=lambda z: -z["y"])
            table_x = sum(r["x"] for r in tbl_rows) / len(tbl_rows)
            y_tbl_max = tbl_rows[0]["y"]
            y_tbl_min = tbl_rows[-1]["y"]

            # Ước lượng tỷ lệ bảng từ xscale và khoảng cách bước dòng thực tế (chuẩn DCE = 8.0 * scale)
            xscales = sorted(max(0.1, float(r.get("xscale", 1.0) or 1.0)) for r in tbl_rows)
            sc_tbl = xscales[len(xscales) // 2]
            pos_dys = sorted(
                tbl_rows[k]["y"] - tbl_rows[k + 1]["y"]
                for k in range(len(tbl_rows) - 1)
                if (tbl_rows[k]["y"] - tbl_rows[k + 1]["y"]) > 1e-3
            )
            med_dy = pos_dys[len(pos_dys) // 2] if pos_dys else (8.0 * sc_tbl)
            if sc_tbl <= 1.01 and med_dy > 12.0:
                sc_tbl = med_dy / 8.0
            row_step = max(8.0 * sc_tbl, med_dy)

            tbl_subtotals = [
                t for t in texts
                if (table_x - 25.0 * sc_tbl) <= t["x"] <= (table_x + 210.0 * sc_tbl)
                and subtotal_dce_kw.search(_first_line(t.get("text", "")))
            ]
            tbl_tenck = sorted([
                b for b in dce_tenck_blocks
                if (table_x - 35.0 * sc_tbl) <= b["x"] <= (table_x + 50.0 * sc_tbl)
                and (y_tbl_min - 4.0 * row_step) <= b["y"] <= (y_tbl_max + 4.0 * row_step)
            ], key=lambda z: -z["y"])

            def _nearest_dce_tc(row_y):
                if not tbl_tenck:
                    return None
                return min(tbl_tenck, key=lambda tb: abs(tb["y"] - row_y))

            # Chia các dòng TK* trong bảng thành từng cấu kiện
            groups = [[tbl_rows[0]]]
            for r_cur in tbl_rows[1:]:
                r_prev = groups[-1][-1]
                dy = r_prev["y"] - r_cur["y"]
                has_sub_between = any(r_cur["y"] < st["y"] < r_prev["y"] for st in tbl_subtotals)
                sh_prev_s = (_get_att_ci(r_prev["attribs"], "SH") or "").strip()
                sh_cur_s = (_get_att_ci(r_cur["attribs"], "SH") or "").strip()
                sh_reset = bool(
                    len(tbl_tenck) >= 2
                    and sh_cur_s
                    and sh_prev_s
                    and sh_sort_key(sh_cur_s) < sh_sort_key(sh_prev_s)
                    and any(tb["y"] <= r_cur["y"] + row_step * 0.6 for tb in tbl_tenck)
                )
                tc_switch = bool(len(tbl_tenck) >= 2 and (_nearest_dce_tc(r_cur["y"]) is not _nearest_dce_tc(r_prev["y"])))
                if has_sub_between or dy > row_step * 2.15 or sh_reset or tc_switch:
                    groups.append([r_cur])
                else:
                    groups[-1].append(r_cur)

            for grp in groups:
                dce_comp_seq += 1
                y_max = grp[0]["y"]
                y_min = grp[-1]["y"]
                y_mid = (y_max + y_min) / 2.0

                comp_title = ""
                sl_explicit = 0

                # Ưu tiên 1: Block TenCauKien nằm cùng vùng dọc với nhóm dòng TK*
                cand_tcs = [
                    tb for tb in tbl_tenck
                    if (y_min - 2.0 * row_step) <= tb["y"] <= (y_max + 2.5 * row_step)
                ]
                if cand_tcs:
                    matched_tc = min(cand_tcs, key=lambda tb: abs(tb["y"] - y_mid))
                    comp_title = _first_line(_get_att_ci(matched_tc["attribs"], "TENCAUKIEN")).strip()
                    sl_explicit = _dce_att_int(matched_tc["attribs"], "SOCAUKIEN", "SLCK", "SL", default=0)

                # Ưu tiên 2: Nhãn TEXT ở cột trái (0..15*scale)
                if not comp_title:
                    left_txts = [
                        t for t in texts
                        if (table_x - 30.0 * sc_tbl) <= t["x"] <= (table_x + 25.0 * sc_tbl)
                        and (y_min - 1.5 * row_step) <= t["y"] <= (y_max + 2.0 * row_step)
                    ]
                    name_cands = []
                    for lt in left_txts:
                        s_ln = _first_line(lt.get("text", "")).strip()
                        if not s_ln or hdr_dce_skip_kw.match(s_ln) or subtotal_dce_kw.search(s_ln):
                            continue
                        m_sld = sl_dce_txt_pat.search(s_ln)
                        if m_sld:
                            sl_explicit = max(1, int(m_sld.group(1)))
                            cleaned_rem = sl_dce_txt_pat.sub("", s_ln).strip(" ()-–:|")
                            if cleaned_rem:
                                name_cands.append((abs(lt["y"] - y_mid), cleaned_rem))
                        else:
                            c_nm = s_ln[1:-1].strip() if (s_ln.startswith("(") and s_ln.endswith(")") and s_ln.count("(") == 1) else s_ln
                            name_cands.append((abs(lt["y"] - y_mid), c_nm))
                    if name_cands:
                        name_cands.sort(key=lambda z: z[0])
                        comp_title = name_cands[0][1]

                if not comp_title:
                    comp_title = f"Cấu kiện DCE #{dce_comp_seq}"

                # Xác định SL cấu kiện từ SOCAUKIEN / SKC / tỷ số TSL / SL
                skc_vals = [v for r in grp for v in (_dce_att_int(r["attribs"], "SKC", default=0),) if v > 0]
                tsl_ratios = []
                for row_ins in grp:
                    sl1_r = _dce_att_int(row_ins["attribs"], "SL", default=0)
                    tsl_r = _dce_att_int(row_ins["attribs"], "TSL", default=0)
                    if sl1_r > 0 and tsl_r >= sl1_r and (tsl_r % sl1_r == 0):
                        tsl_ratios.append(tsl_r // sl1_r)
                if sl_explicit > 0:
                    sl_ck = sl_explicit
                elif skc_vals:
                    sl_ck = Counter(skc_vals).most_common(1)[0][0]
                elif tsl_ratios:
                    sl_ck = Counter(tsl_ratios).most_common(1)[0][0]
                else:
                    sl_ck = 1

                raw_title_dce = comp_title if sl_pat.search(comp_title) else f"{comp_title} (SL={sl_ck})"

                for row_ins in grp:
                    att = row_ins["attribs"]
                    sh_v = (_get_att_ci(att, "SH") or "1").strip()
                    dia_v = _dce_att_int(att, "DK", default=0)
                    L_v = _dce_att_int(att, "SUML", "L", default=0)
                    if dia_v <= 0 or L_v <= 0:
                        continue
                    sl1_v = _dce_att_int(att, "SL", default=0)
                    skc_v = _dce_att_int(att, "SKC", default=0)
                    tsl_v = _dce_att_int(att, "TSL", default=0)
                    if sl1_v > 0 and (skc_v == sl_ck or skc_v == 0):
                        cnt_1ck = sl1_v
                    elif tsl_v > 0 and sl_ck > 0 and tsl_v % sl_ck == 0:
                        cnt_1ck = tsl_v // sl_ck
                    else:
                        cnt_1ck = max(1, sl1_v or tsl_v)

                    l_v = _dce_att_int(att, "L", default=0)
                    l1_v = _dce_att_int(att, "L1", default=0)
                    l2_v = _dce_att_int(att, "L2", default=0)
                    l3_v = _dce_att_int(att, "L3", default=0)
                    l4_v = _dce_att_int(att, "L4", default=0)
                    l5_v = _dce_att_int(att, "L5", default=0)
                    l6_v = _dce_att_int(att, "L6", default=0)
                    m_v = _dce_att_int(att, "M", default=0)
                    m1_v = _dce_att_int(att, "M1", default=0)
                    m2_v = _dce_att_int(att, "M2", default=0)
                    d_v = _dce_att_int(att, "D", default=0)
                    x_v = _dce_att_int(att, "X", default=0)
                    b_up = row_ins["name"].strip().upper()

                    extra_note_parts = []
                    if b_up == "TK1":
                        stype, dims, vmap = "straight", {"F": L_v}, {"F": "top"}
                    elif b_up == "TK2":
                        stype, vmap = "l_left_down", {"F": "bottom"}
                        if 0 < l1_v < L_v:
                            dims = {"D": l1_v, "F": L_v - l1_v}
                            extra_note_parts.append(f"Móc L trái xuống: {l1_v}+{L_v - l1_v}")
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK3":
                        stype, vmap = "l_right_down", {"F": "bottom"}
                        if 0 < l2_v < L_v:
                            dims = {"F": L_v - l2_v, "H": l2_v}
                            extra_note_parts.append(f"Móc L phải xuống: {L_v - l2_v}+{l2_v}")
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK4":
                        stype, vmap = "u_down", {"F": "bottom"}
                        if l1_v > 0 and l3_v > 0 and (l1_v + l3_v) < L_v:
                            mid_l = L_v - l1_v - l3_v
                            dims = {"D": l1_v, "F": mid_l, "H": l3_v}
                            extra_note_parts.append(f"Chữ U xuống: {l1_v}+{mid_l}+{l3_v}")
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK5":
                        stype, vmap = "l_left_up", {"F": "top"}
                        if 0 < l1_v < L_v:
                            dims = {"D": l1_v, "F": L_v - l1_v}
                            extra_note_parts.append(f"Móc L trái lên: {l1_v}+{L_v - l1_v}")
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK6":
                        stype, vmap = "l_right_up", {"F": "top"}
                        if 0 < l2_v < L_v:
                            dims = {"F": L_v - l2_v, "H": l2_v}
                            extra_note_parts.append(f"Móc L phải lên: {L_v - l2_v}+{l2_v}")
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK7":
                        stype, vmap = "u_up", {"F": "top"}
                        if l1_v > 0 and l3_v > 0 and (l1_v + l3_v) < L_v:
                            mid_l = L_v - l1_v - l3_v
                            dims = {"D": l1_v, "F": mid_l, "H": l3_v}
                            extra_note_parts.append(f"Chữ U lên: {l1_v}+{mid_l}+{l3_v}")
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK8":
                        stype = "TK8" if "TK8" in DCE_TK_SHAPES_LIB else "c_tie"
                        vmap = {"F": "top"}
                        if m1_v > 0 and m2_v > 0 and (m1_v + m2_v) < L_v:
                            body_l = L_v - m1_v - m2_v
                            dims = {"D": m1_v, "F": body_l, "H": m2_v}
                            extra_note_parts.append(f"Móc 2 đầu: {m1_v}+{body_l}+{m2_v}")
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK8A":
                        stype, vmap = "hook_135_90", {"F": "top"}
                        if m_v > 0 and l2_v > 0 and (m_v + l2_v) < L_v:
                            dims = {"D": m_v, "F": L_v - m_v - l2_v, "H": l2_v}
                            extra_note_parts.append(f"Đai móc 135°-90°: {m_v}+{L_v - m_v - l2_v}+{l2_v}")
                        elif m_v > 0 and m_v < L_v:
                            dims = {"D": m_v, "F": L_v - m_v}
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK8B":
                        stype, vmap = "c_tie", {"F": "top"}
                        if m1_v > 0 and m2_v > 0 and (m1_v + m2_v) < L_v:
                            dims = {"D": m1_v, "F": L_v - m1_v - m2_v, "H": m2_v}
                            extra_note_parts.append(f"Đai C 135°-135°: {m1_v}+{L_v - m1_v - m2_v}+{m2_v}")
                        else:
                            dims = {"F": L_v}
                    elif b_up == "TK9":
                        if l1_v > 0 and l2_v > 0 and 2 * (l1_v + l2_v) <= L_v:
                            rem_h = L_v - 2 * (l1_v + l2_v)
                            g_h = m_v if (m_v > 0 and m_v <= rem_h) else (rem_h // 2)
                            h_h = rem_h - g_h
                            stype = "stirrup"
                            dims = {"D": l1_v, "E": l2_v, "G": g_h, "H": h_h}
                            vmap = {"E": "bottom", "G": "top"}
                            extra_note_parts.append(f"Đai kín {l1_v}×{l2_v}, móc {g_h}/{h_h}")
                        else:
                            stype = "TK9" if "TK9" in DCE_TK_SHAPES_LIB else "straight"
                            dims, vmap = {"F": L_v}, {"F": "top"}
                    else:
                        stype = b_up if b_up in DCE_TK_SHAPES_LIB else "straight"
                        vmap = {"F": "top"}
                        segs_pos = [v for v in (l1_v, l2_v, l3_v, l4_v, l5_v) if v > 0]
                        if len(segs_pos) == 2 and sum(segs_pos) == L_v:
                            dims = {"D": segs_pos[0], "F": segs_pos[1]}
                        elif len(segs_pos) == 3 and sum(segs_pos) == L_v:
                            dims = {"D": segs_pos[0], "F": segs_pos[1], "H": segs_pos[2]}
                        elif len(segs_pos) == 4 and sum(segs_pos) == L_v:
                            dims = {"D": segs_pos[0], "E": segs_pos[1], "G": segs_pos[2], "H": segs_pos[3]}
                        elif len(segs_pos) == 5 and sum(segs_pos) == L_v:
                            dims = {"D": segs_pos[0], "E": segs_pos[1], "F": segs_pos[2], "G": segs_pos[3], "H": segs_pos[4]}
                        elif m1_v > 0 and m2_v > 0 and len(segs_pos) in (1, 2, 3) and (m1_v + sum(segs_pos) + m2_v == L_v):
                            comb = [m1_v] + segs_pos + [m2_v]
                            keys_c = ["D", "F", "H"] if len(comb) == 3 else (["D", "E", "G", "H"] if len(comb) == 4 else ["D", "E", "F", "G", "H"])
                            dims = dict(zip(keys_c, comb))
                        else:
                            dims = {"F": L_v}
                            raw_parts = [
                                f"{k}={v}" for k, v in (
                                    ("L", l_v), ("L1", l1_v), ("L2", l2_v), ("L3", l3_v),
                                    ("L4", l4_v), ("L5", l5_v), ("L6", l6_v),
                                    ("M", m_v), ("M1", m1_v), ("M2", m2_v), ("D", d_v), ("X", x_v),
                                )
                                if v > 0 and not (k == "L" and v == L_v)
                            ]
                            if raw_parts:
                                extra_note_parts.append(", ".join(raw_parts))

                    note_dce = f"[DCE {b_up}] " + ("; ".join(extra_note_parts) if extra_note_parts else f"L={L_v:,}mm")
                    _add_item_to_beam(raw_title_dce, {
                        "sh": sh_v, "dia": dia_v, "L": L_v, "cnt_per_ck": cnt_1ck,
                        "stype": stype, "dims": dims, "vmap": vmap,
                        "note": note_dce, "y": row_ins["y"], "x": row_ins["x"],
                    }, source_tag="")

    # ==========================================================================
    # NHÓM 2: HBC_DETAIL ([SH] cntØdia/L=len) + HBC_BLOCK1 + KCS_TEXT/SOTHEP
    # ==========================================================================
    det_pat = re.compile(
        r"^(?:\[(?P<sh>[^\]]+)\]\s*)?(?:(?P<grp>\d+)\s*[x×*]\s*)?(?:(?P<cnt>\d+)\s*[x×*]?\s*)?Ø\s*(?P<dia>\d+)(?:\s*a\s*(?P<sp>\d+))?\s*[/,;:\-]?\s*L\s*=\s*(?P<len>\d+)(?:\s*[-/]\s*(?P<pos>[A-Za-z0-9]+))?",
        re.IGNORECASE,
    )
    stir_pat = re.compile(r"^(?:(?P<cnt>\d+)\s*[x×*]?\s*)?Ø\s*(?P<dia>\d+)\s*a\s*(?P<sp>\d+)$", re.IGNORECASE)

    hbc_details = []
    hbc_blocks1 = []
    for ins in inserts:
        gh_val = _get_att_ci(ins["attribs"], "GHICHU", "NOTE", "CHU_THICH", "TEXT", "NOIDUNG", "KIHIEU")
        if not gh_val and "CHU_THICH" not in ins["attribs"]:
            for av in ins["attribs"].values():
                av_s = str(av or "").strip()
                if av_s and det_pat.match(av_s):
                    gh_val = av_s
                    break
        kh_val = _get_att_ci(ins["attribs"], "KIHIEU_THEP", "DKKC1", "THEP")
        if ins["name"].upper() == "HBC_DETAIL" or (gh_val and det_pat.match(gh_val) and not ("SH" in ins["attribs"] and "CHU_THICH" in ins["attribs"])):
            if gh_val:
                hbc_details.append((ins, gh_val))
        elif ins["name"].upper() == "HBC_BLOCK1" or (kh_val and stir_pat.match(kh_val)):
            if kh_val:
                hbc_blocks1.append((ins, kh_val))

    if hbc_details:
        sh_texts = [t for t in texts if "SOTHEP" in t["layer"].upper() or t["layer"] == "KCS_SOTHEP_TEXT"]
        call_texts = [t for t in texts if ("KCS_TEXT" in t["layer"].upper() or "THEP" in t["layer"].upper()) and ("Ø" in t["text"] or "ø" in t["text"].lower())]

        stir_b, stir_h = 740, 500
        for p in polylines:
            if len(p["pts"]) == 12 and any(k in p["layer"].lower() for k in ("dai", "stirrup")):
                bpts = p["pts"][2:10]
                bx = round((max(pt[0] for pt in bpts) - min(pt[0] for pt in bpts)) / 5.0) * 5
                bh = round((max(pt[1] for pt in bpts) - min(pt[1] for pt in bpts)) / 5.0) * 5
                if 100 <= bx <= 2000 and 100 <= bh <= 2000:
                    stir_b, stir_h = bx, bh
                    break
        L_stir_hbc = 2 * (stir_b + stir_h) + 100 + 100

        hbc_regions = []
        for idx_hd, (hd, gh) in enumerate(hbc_details, start=1):
            m_d = det_pat.match(gh)
            if not m_d:
                continue
            b_obj = assign_beam_spatial(hd["x"], hd["y"], max_radius=35000)
            b_title = b_obj["attribs"]["SECTDET1"].strip()
            hbc_regions.append((hd["x"], hd["y"], b_title))

            sh_c = (
                m_d.group("sh")
                or _get_att_ci(hd["attribs"], "SH", "SHT", "SHT1")
                or _find_nearby_circle_mark(hd["x"], hd["y"], texts, globals().get("LAST_DXF_CIRCLES") or [])
                or f"H{idx_hd}"
            ).strip()
            grp_c = int(m_d.group("grp")) if m_d.group("grp") else 1
            raw_cnt_c = int(m_d.group("cnt")) if m_d.group("cnt") else 1
            cnt_c = grp_c * raw_cnt_c
            sp_c = m_d.group("sp") or ""
            dia_c = int(m_d.group("dia"))
            L_c = int(m_d.group("len"))
            best_p_hbc, _ = reverse_find_nearest_polyline(hd["x"], hd["y"], polylines, max_dist=1200.0)
            shape_pts_hbc = None
            if best_p_hbc is not None:
                stype, dims, vmap, sdesc = classify_rebar_1row(best_p_hbc["pts"], L_c, {}, best_p_hbc["layer"])
                shape_pts_hbc = normalize_poly_pts(best_p_hbc["pts"])
            elif L_c >= 11700 or "." in sh_c:
                stype, dims, vmap, sdesc = "straight", {"F": L_c}, {"F": "top"}, f"Thanh thẳng L={L_c}mm"
            else:
                hook_l = 250
                stype, dims, vmap, sdesc = "l_left_up", {"D": hook_l, "F": max(50, L_c - hook_l)}, {"F": "top"}, f"Thanh có móc {hook_l}+{L_c - hook_l}mm"
            m_num = re.match(r"\d+", sh_c)
            if sp_c:
                pos_txt = f"Thép đai / giằng a{sp_c}" + (f" ({grp_c}×{raw_cnt_c})" if grp_c > 1 else "")
            else:
                pos_txt = ("Thép gia cường / nối" if ("." in sh_c or (m_num and int(m_num.group(0)) >= 6)) else "Thép chủ dầm") + (f" ({grp_c}×{raw_cnt_c})" if grp_c > 1 else "")
            note_s = f"[HBC_DETAIL] {pos_txt} ({sdesc})" + (" [Cây chuẩn 11,7m]" if L_c >= 11700 else "")
            _add_item_to_beam(b_title, {
                "sh": sh_c, "dia": dia_c, "L": L_c, "cnt_per_ck": cnt_c,
                "stype": stype, "dims": dims, "vmap": vmap, "shape_pts": shape_pts_hbc,
                "note": note_s, "y": hd["y"], "x": hd["x"],
            }, source_tag="Loại 2 - HBC_DETAIL")

        # Gắn thép đai KCS_TEXT và HBC_BLOCK1 về đúng vùng dầm HBC gần nhất
        for ct in call_texts:
            m_sc = stir_pat.match(ct["text"].strip())
            if not m_sc or not hbc_regions:
                continue
            nearest_reg = min(hbc_regions, key=lambda rg: math.hypot(ct["x"] - rg[0], ct["y"] - rg[1]))
            if math.hypot(ct["x"] - nearest_reg[0], ct["y"] - nearest_reg[1]) > 25000:
                continue
            b_title = nearest_reg[2]
            best_sh = min(sh_texts, key=lambda st: math.hypot(ct["x"] - st["x"], ct["y"] - st["y"]), default=None)
            sh_c = best_sh["text"].strip() if (best_sh and math.hypot(ct["x"] - best_sh["x"], ct["y"] - best_sh["y"]) < 600) else "10"
            cnt_c = int(m_sc.group("cnt")) if m_sc.group("cnt") else 1
            dia_c, sp_c = int(m_sc.group("dia")), int(m_sc.group("sp"))
            _add_item_to_beam(b_title, {
                "sh": sh_c, "dia": dia_c, "L": L_stir_hbc, "cnt_per_ck": cnt_c,
                "stype": "stirrup", "dims": {"D": stir_h, "E": stir_b, "G": 100, "H": 100},
                "vmap": {"E": "bottom", "G": "top"},
                "note": f"[HBC/KCS] Thép đai Ø{dia_c}a{sp_c} ({stir_h}×{stir_b}, móc 100/100)", "y": ct["y"], "x": ct["x"],
            }, source_tag="Loại 2 - HBC_DETAIL")

        for hb, kh in hbc_blocks1:
            m_hb = stir_pat.match(kh)
            if not m_hb or not hbc_regions:
                continue
            nearest_reg = min(hbc_regions, key=lambda rg: math.hypot(hb["x"] - rg[0], hb["y"] - rg[1]))
            if math.hypot(hb["x"] - nearest_reg[0], hb["y"] - nearest_reg[1]) > 25000:
                continue
            b_title = nearest_reg[2]
            cnt_c = int(m_hb.group("cnt")) if m_hb.group("cnt") else 1
            dia_c, sp_c = int(m_hb.group("dia")), int(m_hb.group("sp"))
            sh_hb = _get_att_ci(hb["attribs"], "SHT1", "SH", "SHT") or "10"
            _add_item_to_beam(b_title, {
                "sh": sh_hb, "dia": dia_c, "L": L_stir_hbc, "cnt_per_ck": cnt_c,
                "stype": "stirrup", "dims": {"D": stir_h, "E": stir_b, "G": 100, "H": 100},
                "vmap": {"E": "bottom", "G": "top"},
                "note": f"[HBC_BLOCK1] Thép đai tăng cường Ø{dia_c}a{sp_c}", "y": hb["y"], "x": hb["x"],
            }, source_tag="Loại 2 - HBC_DETAIL")

    # ==========================================================================
    # NHÓM 3: DCE CALLOUTS (9 block chuẩn DCE + dynamic *Uxxx có DKVAKC + SH/SHT)
    # Dce_KhtThepDai, Dce_KhtThepDai2, Dce_KhtThepLop1Phai, Dce_KhtThepLop1Trai,
    # Dce_KhtMcThepChu, Dce_KhtMcThepTangCuong, Dce_KhtMcThepTangCuongLoai2,
    # Dce_KhThepSan, DCE_Slab
    # ==========================================================================
    _DCE_CALLOUT_BLOCKS = {
        "DCE_KHTTHEPDAI", "DCE_KHTTHEPDAI2",
        "DCE_KHTTHEPLOP1PHAI", "DCE_KHTTHEPLOP1TRAI",
        "DCE_KHTMCTHEPCHU", "DCE_KHTMCTHEPTANGCUONG", "DCE_KHTMCTHEPTANGCUONGLOAI2",
        "DCE_KHTHEPSAN", "DCE_SLAB",
    }
    dce_items_raw = [
        ins for ins in inserts
        if ins["name"].strip().upper() in _DCE_CALLOUT_BLOCKS
        or (
            _get_att_ci(ins["attribs"], "DKVAKC")
            and (
                "DCE" in ins["name"].upper()
                or (ins["name"].startswith("*U") and bool(_get_att_ci(ins["attribs"], "SH", "SHT", "SH2")))
            )
        )
    ]
    if dce_items_raw:
        dce_long_pat = re.compile(
            r"^(?:(?P<grp>\d+)\s*[x×*]\s*)?(?:(?P<cnt>\d+)\s*[x×*]?\s*)?(?:Ø|(?<![A-Za-z])D)\s*(?P<dia>\d+)(?:\s*a\s*(?P<sp>\d+))?\s*(?:\(\s*L\s*=\s*(?P<len1>\d+)\s*\)|[/,;:\-\s]+L\s*=\s*(?P<len2>\d+))$",
            re.IGNORECASE,
        )
        dce_stir_pat = re.compile(
            r"^(?:(?P<grp>\d+)\s*[x×*]\s*)?(?:(?P<cnt>\d+)\s*[x×*]?\s*)?(?:Ø|(?<![A-Za-z])D)\s*(?P<dia>\d+)\s*a\s*(?P<sp>\d+)$",
            re.IGNORECASE,
        )

        b_dce, h_dce = 250, 550
        found_poly_h = False
        for p in polylines:
            if "DCE_THEPDAI" in p["layer"].upper() and len(p["pts"]) >= 2:
                ys = [pt[1] for pt in p["pts"]]
                h_cand = round((max(ys) - min(ys)) / 5.0) * 5
                if 200 <= h_cand <= 1500:
                    h_dce = h_cand
                    found_poly_h = True
                    break
        if not found_poly_h and dce_items_raw:
            avg_x = sum(z["x"] for z in dce_items_raw) / len(dce_items_raw)
            avg_y = sum(z["y"] for z in dce_items_raw) / len(dce_items_raw)
            meas_cands = []
            for et, ly, xx, yy, info_s in all_entities:
                if et == "DIMENSION" and math.hypot(xx - avg_x, yy - avg_y) < 30000:
                    m_val = re.search(r"([\d.]+)", info_s)
                    if m_val:
                        val_f = float(m_val.group(1))
                        if 200 <= val_f <= 1500:
                            meas_cands.append(round(val_f))
            if len(meas_cands) >= 2:
                meas_cands.sort()
                b_dce = max(150, meas_cands[0] - 50)
                h_dce = max(200, meas_cands[-1] - 50)
        L_stir_dce = 2 * (b_dce + h_dce) + 100 + 100

        # Kiểm tra xem bản vẽ có thép dọc DCE (có L=) hoặc polyline DCE_ThepDai thật không
        # (chống phát sinh dữ liệu rác khi mở file template trống như Form 5.dwg)
        has_dce_context = found_poly_h or any(
            dce_long_pat.match(_get_att_ci(it["attribs"], "DKVAKC"))
            or dce_long_pat.match(_get_att_ci(it["attribs"], "DKVAKC2"))
            for it in dce_items_raw
        )

        # Lấy tên trục đầu và trục cuối từ Dce_KhTenTruc / Dce_TenTruc nếu không có text tiêu đề dầm riêng
        truc_ins = sorted(
            [ins for ins in inserts if ins["name"].strip().upper() in ("DCE_KHTENTRUC", "DCE_TENTRUC")],
            key=lambda z: z["x"],
        )
        if len(truc_ins) >= 2:
            t1 = _get_att_ci(truc_ins[0]["attribs"], "TRUC")
            t2 = _get_att_ci(truc_ins[-1]["attribs"], "TRUC")
            default_dce_title = f"Dầm DCE Trục {t1}÷{t2} (SL=1)"
        else:
            default_dce_title = "Dầm DCE (SL=1)"

        ys_dce = [ins["y"] for ins in dce_items_raw]
        y_mid_dce = (max(ys_dce) + min(ys_dce)) / 2.0

        for ins in dce_items_raw:
            sh_raw = (_get_att_ci(ins["attribs"], "SH", "SHT", "SH2") or "1").strip()
            sh_c = "1" if sh_raw.upper() == "NN" else sh_raw
            vitri_txt = _get_att_ci(ins["attribs"], "VITRI")
            dk_pairs = []
            dk1 = _get_att_ci(ins["attribs"], "DKVAKC")
            if dk1:
                dk_pairs.append((dk1, sh_c))
            dk2 = _get_att_ci(ins["attribs"], "DKVAKC2")
            if dk2 and dk2 != dk1:
                sh2_raw = (_get_att_ci(ins["attribs"], "SH2") or f"{sh_c}.2").strip()
                dk_pairs.append((dk2, f"{sh_c}.2" if sh2_raw.upper() == "NN" else sh2_raw))

            for dk_txt, sh_use in dk_pairs:
                m_l = dce_long_pat.match(dk_txt)
                m_s = dce_stir_pat.match(dk_txt)
                if not (m_l or m_s):
                    continue

                # Kiểm tra xem có tiêu đề dầm thực sự nằm ngay trong khung DCE (< 20.000mm) không
                local_dce_titles = sorted(
                    [b for b in beam_tds if math.hypot(b["x"] - ins["x"], b["y"] - ins["y"]) < 20000],
                    key=lambda b: math.hypot(b["x"] - ins["x"], b["y"] - ins["y"]),
                )
                b_title = local_dce_titles[0]["attribs"]["SECTDET1"].strip() if local_dce_titles else default_dce_title

                if m_l:
                    grp_c = int(m_l.group("grp")) if m_l.group("grp") else 1
                    raw_cnt = int(m_l.group("cnt")) if m_l.group("cnt") else 1
                    cnt_c = grp_c * raw_cnt
                    dia_c = int(m_l.group("dia"))
                    sp_c = m_l.group("sp") or ""
                    L_c = int(m_l.group("len1") or m_l.group("len2"))
                    best_p_dce, _ = reverse_find_nearest_polyline(ins["x"], ins["y"], polylines, max_dist=1200.0)
                    shape_pts_dce = None
                    if best_p_dce is not None:
                        stype, dims, vmap, sdesc = classify_rebar_1row(best_p_dce["pts"], L_c, {}, best_p_dce["layer"])
                        shape_pts_dce = normalize_poly_pts(best_p_dce["pts"])
                    elif L_c >= 11700 or sh_use.startswith(("1.2", "1.3", "2.2", "2.3", "3")) or sp_c:
                        stype, dims, vmap, sdesc = "straight", {"F": L_c}, {"F": "top"}, f"Thanh thẳng L={L_c}mm"
                    else:
                        hook_l = 410 if ins["y"] > y_mid_dce else 290
                        stype, dims, vmap, sdesc = "l_left_up", {"D": hook_l, "F": max(50, L_c - hook_l)}, {"F": "top"}, f"Thanh có móc {hook_l}+{L_c - hook_l}mm"
                    if sp_c or ins["name"].strip().upper() in ("DCE_KHTHEPSAN", "DCE_SLAB"):
                        layer_pos = f"Thép sàn/rải a{sp_c}" if sp_c else "Thép sàn"
                    else:
                        layer_pos = vitri_txt or ("Thép lớp trên" if ins["y"] > y_mid_dce else "Thép lớp dưới")
                    _add_item_to_beam(b_title, {
                        "sh": sh_use, "dia": dia_c, "L": L_c, "cnt_per_ck": cnt_c,
                        "stype": stype, "dims": dims, "vmap": vmap, "shape_pts": shape_pts_dce,
                        "note": f"[DCE] {layer_pos} ({sdesc})" + (" [Cây 11,7m]" if L_c >= 11700 else ""),
                        "y": ins["y"], "x": ins["x"],
                    }, source_tag="Loại 3 - DCE")
                elif m_s:
                    # Chỉ xuất thép đai không có L= khi có số thanh tường minh hoặc có ngữ cảnh dầm DCE thật
                    if not (m_s.group("cnt") or has_dce_context):
                        continue
                    grp_c = int(m_s.group("grp")) if m_s.group("grp") else 1
                    raw_cnt = int(m_s.group("cnt")) if m_s.group("cnt") else 1
                    cnt_c = grp_c * raw_cnt
                    dia_c, sp_c = int(m_s.group("dia")), int(m_s.group("sp"))
                    _add_item_to_beam(b_title, {
                        "sh": sh_use, "dia": dia_c, "L": L_stir_dce, "cnt_per_ck": cnt_c,
                        "stype": "stirrup", "dims": {"D": h_dce, "E": b_dce, "G": 100, "H": 100},
                        "vmap": {"E": "bottom", "G": "top"},
                        "note": f"[DCE] Thép đai Ø{dia_c}a{sp_c} ({h_dce}×{b_dce}, móc 100/100)",
                        "y": ins["y"], "x": ins["x"],
                    }, source_tag="Loại 3 - DCE")

    # ==========================================================================
    # NHÓM 4: GHI CHÚ THÉP DẠNG TEXT / MTEXT RỜI NGOÀI KATA
    # ==========================================================================
    free_rebar_pat = re.compile(
        r"(?:\[(?P<sh>[^\]]+)\]\s*)?(?:(?P<grp>\d+)\s*[x×*]\s*)?(?:(?P<cnt>\d+)\s*[x×*]?\s*)?Ø\s*(?P<dia>\d+)(?:\s*a\s*(?P<spacing>\d+))?[^\n\r]*?L\s*=\s*(?P<len>\d+)(?:-(?P<pos>[A-Za-z0-9]+))?",
        re.IGNORECASE,
    )
    seen_coords = {(round(c["x"], 1), round(c["y"], 1), c["attribs"].get("CHU_THICH", "")) for c in rebar_callouts}
    for idx_t, t in enumerate(texts, start=1):
        key_c = (round(t["x"], 1), round(t["y"], 1), t["text"])
        if key_c in seen_coords:
            continue
        m_free = free_rebar_pat.search(t["text"])
        if m_free:
            b = assign_beam_spatial(t["x"], t["y"])
            b_raw_name = b["attribs"]["SECTDET1"].strip()
            sh_free = (
                m_free.group("sh")
                or _find_nearby_circle_mark(t["x"], t["y"], texts, globals().get("LAST_DXF_CIRCLES") or [])
                or f"T{idx_t}"
            ).strip()
            grp_f = int(m_free.group("grp")) if m_free.group("grp") else 1
            raw_cnt_f = int(m_free.group("cnt")) if m_free.group("cnt") else 1
            cnt = grp_f * raw_cnt_f
            dia = int(m_free.group("dia"))
            spacing = m_free.group("spacing") or ""
            L = int(m_free.group("len"))
            pos = m_free.group("pos") or ""
            best_p, _ = reverse_find_nearest_polyline(t["x"], t["y"], polylines, max_dist=1200.0)
            shape_pts_free = None
            if best_p is not None:
                stype, dims, vmap, shape_desc = classify_rebar_1row(best_p["pts"], L, {}, best_p["layer"])
                shape_pts_free = normalize_poly_pts(best_p["pts"])
            else:
                stype, dims, vmap, shape_desc = ("straight", {"F": L}, {"F": "top"}, f"Thanh thẳng: {L}")
            grp_tag = f" ({grp_f}×{raw_cnt_f})" if grp_f > 1 else ""
            _add_item_to_beam(b_raw_name, {
                "sh": sh_free, "dia": dia, "L": L, "cnt_per_ck": cnt,
                "stype": stype, "dims": dims, "vmap": vmap, "shape_pts": shape_pts_free,
                "note": f"{pos_note(pos, stype, spacing)}{grp_tag} ({shape_desc}) [TEXT rời]",
                "y": t["y"], "x": t["x"],
            })

    # Sắp xếp danh sách cấu kiện theo thứ tự kỹ thuật tự nhiên & số hiệu thanh bên trong từng cấu kiện
    components = []
    for comp in sorted(merged_beams.values(), key=lambda z: (z["sort_key"], z["disp_name"])):
        if not comp["items"]:
            continue
        comp["items"].sort(key=lambda it: (sh_sort_key(it["sh"]), -it["y"], it["x"]))
        components.append({
            "disp_name": comp["disp_name"],
            "beam_code": comp["beam_code"],
            "sl": comp["sl"],
            "items": comp["items"],
        })
    return components


# ==============================================================================
# 2A. THƯ VIỆN 83 HÌNH DẠNG KATA CHUẨN TRÍCH XUẤT TRỰC TIẾP TỪ Iso_kata.dxf
# ==============================================================================
import json as _json_kata
KATA_SHAPES_LIB = _json_kata.loads(r'''{"dang01":[[[0.0,0.5],[1.0,0.5]]],"dang02":[[[0.083,1.0],[0.0,1.0],[0.0,0.0],[1.0,0.0],[1.0,1.0],[0.917,1.0]]],"dang02a":[[[0.081,0.445],[0.0,0.445],[0.0,0.0],[0.968,0.0],[1.0,0.222],[1.0,1.0]]],"dang03":[[[0.0,0.0],[0.0,1.0],[1.0,1.0]]],"dang04":[[[0.0,0.0],[0.0,1.0],[1.0,1.0],[1.0,0.0]]],"dang05":[[[0.143,0.0],[0.143,1.0],[1.0,1.0],[1.0,0.286],[0.0,0.286]]],"dang06":[[[0.0,1.0],[0.2,1.0],[0.413,0.0],[0.587,0.0],[0.8,1.0],[1.0,1.0]]],"dang07":[[[0.0,1.0],[0.333,0.0],[1.0,0.0]]],"dang08":[[[1.0,0.0],[0.667,1.0],[0.0,1.0],[0.0,0.0]]],"dang08a":[[[1.0,1.0],[0.667,0.5],[0.0,0.5],[0.0,0.0]]],"dang09":[[[0.083,1.0],[0.0,1.0],[0.0,0.5],[1.0,0.5],[1.0,0.0],[0.917,0.0]]],"dang09a":[[[0.109,1.0],[0.031,1.0]],[[0.031,1.0],[0.019,0.987],[0.009,0.951],[0.002,0.897],[0.0,0.833],[0.002,0.77],[0.009,0.715],[0.019,0.679],[0.031,0.667]],[[0.031,0.667],[0.969,0.667]],[[1.0,0.5],[0.999,0.533],[0.998,0.564],[0.995,0.593],[0.991,0.618],[0.986,0.639],[0.981,0.654],[0.975,0.663],[0.969,0.667]],[[1.0,0.5],[1.0,0.0]]],"dang10":[[[0.0,1.0],[0.333,1.0],[0.667,0.0],[1.0,0.0]]],"dang11":[[[1.0,0.0],[1.0,0.5],[0.524,1.0],[0.0,1.0],[0.0,0.5]]],"dang12":[[[1.0,0.0],[0.739,0.0],[0.348,1.0],[0.0,1.0],[0.0,0.432]]],"dang12a":[[[1.0,1.0],[0.739,1.0],[0.348,0.362],[0.0,0.362],[0.0,0.0]]],"dang13":[[[0.0,0.3],[0.0,1.0],[0.2,1.0],[0.413,0.0],[0.587,0.0],[0.8,1.0],[1.0,1.0]]],"dang13a":[[[0.0,0.0],[0.0,0.412],[0.2,0.412],[0.413,1.0],[0.587,1.0],[0.8,0.412],[1.0,0.412]]],"dang14":[[[1.0,0.0],[1.0,0.5],[0.524,1.0],[0.0,0.5],[0.0,0.0]]],"dang15":[[[1.0,1.0],[0.75,0.0],[0.25,0.0],[0.0,1.0]]],"dang16":[[[0.888,0.88],[0.888,1.0],[1.0,1.0],[1.0,0.74],[0.0,0.74],[0.0,0.26],[1.0,0.26],[1.0,0.0],[0.888,0.0],[0.888,0.12]]],"dang17":[[[1.0,1.0],[1.0,0.701],[0.0,0.701],[0.0,0.299],[1.0,0.299],[1.0,0.0]]],"dang18":[[[0.0,1.0],[0.0,0.5],[1.0,0.5],[1.0,0.0]]],"dang19":[[[1.0,0.5],[0.962,0.691],[0.854,0.854],[0.691,0.962],[0.5,1.0],[0.309,0.962],[0.146,0.854],[0.038,0.691],[0.0,0.5],[0.038,0.309],[0.146,0.146],[0.309,0.038],[0.5,0.0],[0.691,0.038],[0.854,0.146],[0.962,0.309],[1.0,0.5]],[[0.143,0.546],[0.155,0.629]],[[0.155,0.629],[0.154,0.655],[0.143,0.679],[0.123,0.696],[0.099,0.705],[0.072,0.704],[0.049,0.692],[0.031,0.673],[0.022,0.648]],[[0.143,0.454],[0.155,0.371]],[[0.022,0.352],[0.031,0.327],[0.049,0.308],[0.072,0.296],[0.099,0.295],[0.123,0.304],[0.143,0.321],[0.154,0.345],[0.155,0.371]]],"dang20":[[[1.0,0.633],[0.0,0.633],[0.0,0.0],[0.187,0.0],[0.187,1.0]]],"dang21":[[[1.0,0.0],[1.0,0.532],[0.581,0.532],[0.413,1.0],[0.0,1.0],[0.0,0.468]]],"dang22":[[[0.088,0.892],[0.014,1.0],[0.0,0.647],[0.073,0.539],[0.411,0.0],[0.925,0.0],[1.0,0.0]]],"dang23":[[[0.076,0.599],[0.0,0.599],[0.0,1.0],[0.076,1.0],[0.322,1.0],[0.678,0.0],[0.924,0.0],[1.0,0.0],[1.0,0.401],[0.924,0.401]]],"dang23a":[[[0.076,1.0],[0.0,1.0],[0.0,0.714],[0.322,0.714],[0.678,0.0],[0.924,0.0],[1.0,0.0],[1.0,0.286],[0.924,0.286]]],"dang24":[[[0.059,0.5],[0.059,0.0],[0.0,0.0],[0.0,1.0],[1.0,1.0]]],"dang24a":[[[0.091,0.244],[0.05,0.0],[0.0,0.124],[0.0,1.0],[1.0,1.0]]],"dang25":[[[0.059,0.5],[0.059,0.0],[0.0,0.0],[0.0,1.0],[1.0,1.0],[1.0,0.6],[0.926,0.6]]],"dang26":[[[0.059,0.5],[0.059,0.0],[0.0,0.0],[0.0,1.0],[0.074,1.0],[0.342,1.0],[0.688,0.003],[0.926,0.003],[1.0,0.003],[1.0,0.403],[0.926,0.403]],[[0.059,0.5],[0.059,0.0],[0.0,0.0],[0.0,1.0],[0.074,1.0],[0.342,1.0],[0.688,0.003],[0.926,0.003],[1.0,0.003],[1.0,0.403],[0.926,0.403]]],"dang27":[[[0.923,0.882],[0.966,1.0],[1.0,0.727],[0.735,0.0],[0.265,0.0],[0.0,0.727],[0.034,1.0],[0.077,0.882]]],"dang28":[[[0.913,0.906],[0.986,1.0],[1.0,0.692],[0.5,0.0],[0.0,0.692],[0.014,1.0],[0.087,0.906]]],"dang29":[[[0.471,0.349],[0.586,0.254],[0.559,0.0],[0.0,0.461],[0.0,1.0],[1.0,1.0],[1.0,0.735],[0.88,0.735]]],"dang30":[[[0.471,0.349],[0.586,0.254],[0.559,0.0],[0.444,0.095]],[[0.559,0.0],[0.0,0.461],[0.0,1.0],[1.0,1.0],[1.0,0.535],[1.0,0.205],[0.904,0.205],[0.904,0.535]]],"dang31":[[[0.941,0.5],[0.941,0.0],[1.0,0.0],[1.0,1.0],[0.0,1.0],[0.0,0.0],[0.059,0.0],[0.059,0.5]]],"dang32":[[[1.0,0.0],[1.0,1.0],[0.0,1.0],[0.0,0.0],[0.059,0.0],[0.059,0.5]]],"dang33":[[[0.713,0.414],[0.789,0.414],[0.789,0.0],[0.0,0.0],[0.0,1.0],[1.0,1.0],[1.0,0.586],[0.924,0.586]]],"dang34":[[[1.0,0.0],[0.0,0.0],[0.0,1.0],[1.0,1.0],[1.0,0.0]],[[0.938,0.793],[0.902,0.793]],[[0.902,1.0],[0.896,0.992],[0.891,0.97],[0.888,0.936],[0.887,0.896],[0.888,0.857],[0.891,0.823],[0.896,0.801],[0.902,0.793]],[[0.97,0.639],[0.97,0.38]],[[0.97,0.38],[0.972,0.34],[0.975,0.307],[0.98,0.284],[0.985,0.277],[0.991,0.284],[0.996,0.307],[0.999,0.34],[1.0,0.38]]],"dang35":[[[1.0,0.436],[1.0,1.0],[0.367,1.0],[0.367,0.0],[0.667,0.0],[0.667,0.872],[0.0,0.872],[0.0,0.308]]],"dang35a":[[[1.0,0.436],[1.0,1.0],[0.0,1.0],[0.0,0.0],[0.951,0.0],[0.951,0.872],[0.052,0.872],[0.052,0.308]]],"dang36":[[[0.962,0.174],[1.0,0.174],[1.0,0.0],[0.363,0.0],[0.363,1.0],[0.666,1.0],[0.666,0.128],[0.0,0.128],[0.0,0.302],[0.038,0.302]]],"dang37":[[[0.0,0.0],[0.356,0.325],[0.356,1.0],[0.643,0.856],[0.643,0.181],[1.0,0.508]]],"dang38":[[[0.076,0.069],[0.0,0.069],[0.0,1.0],[1.0,0.0],[1.0,0.931],[0.924,0.931]]],"dang39":[[[0.473,0.833],[0.428,0.833]],[[0.428,1.0],[0.421,0.994],[0.415,0.976],[0.411,0.949],[0.41,0.917],[0.411,0.885],[0.415,0.858],[0.421,0.84],[0.428,0.833]],[[0.108,1.0],[0.067,0.962],[0.032,0.854],[0.008,0.691],[0.0,0.5],[0.008,0.309],[0.032,0.146],[0.067,0.038],[0.108,0.0]],[[0.892,0.0],[0.933,0.038],[0.968,0.146],[0.992,0.309],[1.0,0.5],[0.992,0.691],[0.968,0.854],[0.933,0.962],[0.892,1.0]],[[0.108,1.0],[0.892,1.0]],[[0.108,0.0],[0.892,0.0]],[[0.527,0.833],[0.572,0.833]],[[0.572,0.833],[0.579,0.84],[0.585,0.858],[0.589,0.885],[0.59,0.917],[0.589,0.949],[0.585,0.976],[0.579,0.994],[0.572,1.0]]],"dang40":[[[0.146,1.0],[0.122,1.0]],[[0.268,1.0],[0.244,1.0]],[[0.024,1.0],[0.0,1.0]],[[0.39,1.0],[0.366,1.0]],[[0.512,1.0],[0.488,1.0]],[[0.634,1.0],[0.61,1.0]],[[0.756,1.0],[0.732,1.0]],[[0.878,1.0],[0.854,1.0]],[[1.0,1.0],[0.976,1.0]],[[0.063,0.24],[0.063,0.0]],[[0.211,0.24],[0.211,0.0]]],"dang41":[[[1.0,0.0],[0.0,0.0],[0.0,1.0],[1.0,1.0]]],"dang42":[[[0.817,0.0],[0.0,0.0],[0.0,1.0],[1.0,1.0]]],"dang43":[[[0.0,0.3],[0.0,1.0],[0.2,1.0],[0.413,0.0],[0.587,0.0],[0.8,1.0],[1.0,1.0],[1.0,0.3]]],"dang43a":[[[0.0,0.0],[0.0,0.412],[0.2,0.412],[0.413,1.0],[0.587,1.0],[0.8,0.412],[1.0,0.412],[1.0,0.0]]],"dang44":[[[0.0,1.0],[0.275,1.0],[0.435,0.0],[0.565,0.0],[0.725,1.0],[1.0,1.0]]],"dang45":[[[0.0,0.0],[0.0,1.0],[0.511,1.0],[0.689,0.167],[1.0,0.167]],[[0.0,0.0],[0.139,0.0]]],"dang45a":[[[0.0,0.0],[0.0,0.667],[0.511,0.667],[0.689,1.0],[1.0,1.0]],[[0.0,0.0],[0.139,0.0]]],"dang46":[[[0.221,1.0],[0.0,1.0],[0.0,0.0],[1.0,0.0],[1.0,1.0],[0.779,1.0]]],"dang47":[[[0.0,1.0],[0.187,1.0],[0.188,0.0],[0.812,0.0],[0.812,1.0],[1.0,1.0]]],"dang48":[[[0.0,1.0],[0.368,1.0],[0.368,0.0],[1.0,0.0],[1.0,0.999]]],"dang49":[[[0.24,0.609],[0.322,1.0],[0.589,1.0],[0.738,0.0],[1.0,0.0]],[[0.0,0.609],[0.24,0.609]]],"dang49a":[[[0.24,1.0],[0.322,0.71],[0.589,0.71],[0.738,0.0],[1.0,0.0]],[[0.0,1.0],[0.24,1.0]]],"dang50":[[[0.221,1.0],[0.0,1.0],[0.0,0.0],[1.0,0.0],[1.0,1.0]]],"dang51":[[[0.0,0.083],[0.0,1.0],[0.172,1.0],[0.356,0.167],[0.643,0.167],[0.742,0.0],[1.0,0.0]]],"dang51a":[[[0.0,0.0],[0.0,0.412],[0.171,0.412],[0.354,1.0],[0.64,1.0],[0.743,0.792],[1.0,0.792]]],"dang52":[[[0.083,1.0],[0.0,1.0],[0.0,0.0],[1.0,0.0]]],"dang53":[[[0.122,0.0],[0.122,1.0],[0.571,1.0],[0.727,0.167],[1.0,0.167]],[[0.0,0.0],[0.122,0.0]]],"dang53a":[[[0.122,0.0],[0.122,0.667],[0.571,0.667],[0.727,1.0],[1.0,1.0]],[[0.0,0.0],[0.122,0.0]]],"dang54":[[[1.0,0.0],[0.763,0.0],[0.407,1.0],[0.0,1.0],[0.091,0.432]]],"dang55":[[[0.063,0.542],[0.0,1.0],[0.276,1.0],[0.437,0.167],[0.688,0.167],[0.774,0.0],[1.0,0.0]]],"dang56":[[[0.0,0.317],[0.0,0.683],[0.26,1.0],[0.74,1.0],[1.0,0.683],[1.0,0.317]],[[0.0,0.683],[0.0,0.317],[0.26,0.0],[0.74,0.0],[1.0,0.317],[1.0,0.683]],[[0.74,1.0],[0.649,0.903]],[[0.74,1.0],[0.811,0.811]]],"dang57":[[[0.0,0.5],[0.26,1.0],[0.74,1.0],[1.0,0.5]],[[0.74,1.0],[0.649,0.847]],[[0.74,1.0],[0.811,0.702]],[[0.0,0.5],[0.26,0.0],[0.74,0.0],[1.0,0.5]]],"dang58":[[[0.792,0.0],[0.0,0.0],[0.139,1.0],[1.0,1.0]]],"dang59":[[[0.942,1.0],[0.942,0.0],[0.0,0.0],[0.143,0.734],[1.0,0.734]]],"dang60":[[[0.197,1.0],[0.0,1.0],[0.0,0.0],[0.733,0.0],[0.733,1.0],[1.0,1.0]]],"dang61":[[[0.0,0.0],[0.0,0.778],[0.217,0.778],[0.283,1.0],[0.467,1.0],[0.533,0.778],[0.717,0.778],[0.783,1.0],[1.0,1.0],[1.0,0.0]]],"dang62":[[[0.0,0.0],[0.0,0.778],[0.217,0.778],[0.283,1.0],[0.467,1.0],[0.533,0.778],[0.717,0.778],[0.783,1.0],[1.0,1.0]]],"dang62a":[[[0.0,0.0],[0.0,1.0],[0.217,1.0],[0.283,0.778],[0.467,0.778],[0.533,1.0],[0.717,1.0],[0.783,0.778],[1.0,0.778]]],"dang63":[[[0.0,0.0],[0.217,0.0],[0.283,1.0],[0.467,1.0],[0.533,0.0],[0.717,0.0],[0.783,1.0],[1.0,1.0]]],"dang64":[[[0.705,0.0],[1.0,0.0],[1.0,1.0],[0.0,1.0],[0.0,0.167],[0.059,0.167],[0.059,0.583]]],"dang65":[[[0.0,0.0],[0.0,1.0],[0.172,1.0],[0.356,0.091],[0.643,0.091],[0.742,0.273],[1.0,0.273]]],"dang65a":[[[0.0,0.0],[0.0,0.341],[0.171,0.341],[0.354,0.828],[0.64,0.828],[0.743,1.0],[1.0,1.0]]],"dang66":[[[0.221,1.0],[0.0,1.0],[0.0,0.0],[1.0,0.0],[1.0,1.0],[0.779,1.0],[0.779,0.167]]],"dang67":[[[0.0,0.5],[1.0,0.5]]],"dangCoupler":[[[0.0,0.0],[1.0,0.0],[1.0,1.0],[0.0,1.0],[0.0,0.0]]]}''')

# Thư viện 65 hình dạng KCS / VietCAD chuẩn (TH.2 .. TH.70) trích xuất từ Mau MBCK Dam, San.dwg
KCS_TH_SHAPES_LIB = _json_kata.loads(r'''{"TH.2":[[[0.0,0.5],[1.0,0.5]]],"TH.3":[[[0.065,1.0],[0.018,1.0]],[[0.018,1.0],[0.01,0.946]],[[0.01,0.946],[0.002,0.746]],[[0.002,0.746],[0.0,0.5]],[[0.0,0.5],[0.001,0.325]],[[0.001,0.325],[0.005,0.166]],[[0.005,0.166],[0.009,0.073]],[[0.009,0.073],[0.018,0.0]],[[0.018,0.0],[0.043,0.0]],[[0.043,0.0],[0.982,0.0]],[[0.982,0.0],[0.993,0.106]],[[0.993,0.106],[0.998,0.277]],[[0.998,0.277],[1.0,0.5]],[[1.0,0.5],[0.999,0.657]],[[0.999,0.657],[0.994,0.877]],[[0.994,0.877],[0.987,0.984]],[[0.987,0.984],[0.982,1.0]],[[0.982,1.0],[0.935,1.0]]],"TH.4":[[[0.924,1.0],[0.979,1.0]],[[0.979,1.0],[0.989,0.943]],[[0.989,0.943],[0.995,0.821]],[[0.995,0.821],[0.998,0.701]],[[0.998,0.701],[1.0,0.58]],[[1.0,0.58],[1.0,0.5]],[[1.0,0.5],[0.999,0.355]],[[0.999,0.355],[0.997,0.233]],[[0.997,0.233],[0.993,0.136]],[[0.993,0.136],[0.988,0.053]],[[0.988,0.053],[0.984,0.013]],[[0.984,0.013],[0.979,0.0]],[[0.979,0.0],[0.962,0.0]],[[0.962,0.0],[0.021,0.0]],[[0.021,0.0],[0.015,0.022]],[[0.015,0.022],[0.01,0.067]],[[0.01,0.067],[0.007,0.118]],[[0.007,0.118],[0.005,0.183]],[[0.005,0.183],[0.003,0.243]],[[0.003,0.243],[0.001,0.33]],[[0.001,0.33],[0.0,0.5]],[[0.0,0.5],[0.0,0.569]],[[0.0,0.569],[0.001,0.659]],[[0.001,0.659],[0.002,0.736]],[[0.002,0.736],[0.005,0.812]],[[0.005,0.812],[0.006,0.862]],[[0.006,0.862],[0.009,0.918]],[[0.009,0.918],[0.014,0.973]],[[0.014,0.973],[0.021,1.0]],[[0.021,1.0],[0.024,1.0]],[[0.024,1.0],[0.03,1.0]],[[0.03,1.0],[0.076,1.0]]],"TH.6":[[[1.0,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.0]]],"TH.7":[[[1.0,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.13]],[[0.0,0.13],[0.002,0.069]],[[0.002,0.069],[0.007,0.029]],[[0.007,0.029],[0.011,0.011]],[[0.011,0.011],[0.015,0.001]],[[0.015,0.001],[0.019,0.0]],[[0.019,0.0],[0.022,0.004]],[[0.022,0.004],[0.027,0.02]],[[0.027,0.02],[0.033,0.056]],[[0.033,0.056],[0.035,0.09]],[[0.035,0.09],[0.036,0.13]],[[0.036,0.13],[0.036,0.478]]],"TH.8":[[[0.935,0.739],[0.982,0.739]],[[0.982,0.739],[0.991,0.756]],[[0.991,0.756],[0.996,0.79]],[[0.996,0.79],[0.999,0.822]],[[0.999,0.822],[1.0,0.855]],[[1.0,0.855],[1.0,0.878]],[[1.0,0.878],[0.999,0.913]],[[0.999,0.913],[0.996,0.952]],[[0.996,0.952],[0.992,0.977]],[[0.992,0.977],[0.987,0.994]],[[0.987,0.994],[0.982,1.0]],[[0.982,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.13]],[[0.0,0.13],[0.002,0.075]],[[0.002,0.075],[0.003,0.057]],[[0.003,0.057],[0.006,0.034]],[[0.006,0.034],[0.008,0.021]],[[0.008,0.021],[0.013,0.005]],[[0.013,0.005],[0.016,0.005]],[[0.016,0.005],[0.02,0.0]],[[0.02,0.0],[0.024,0.007]],[[0.024,0.007],[0.027,0.017]],[[0.027,0.017],[0.03,0.032]],[[0.03,0.032],[0.031,0.045]],[[0.031,0.045],[0.033,0.058]],[[0.033,0.058],[0.034,0.081]],[[0.034,0.081],[0.035,0.105]],[[0.035,0.105],[0.036,0.126]],[[0.036,0.126],[0.036,0.478]]],"TH.9":[[[1.0,0.0],[1.0,1.0]],[[1.0,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.0]]],"TH.11":[[[1.0,0.13],[1.0,1.0]],[[1.0,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.13]],[[0.0,0.13],[0.001,0.094]],[[0.001,0.094],[0.002,0.068]],[[0.002,0.068],[0.004,0.052]],[[0.004,0.052],[0.005,0.04]],[[0.005,0.04],[0.006,0.03]],[[0.006,0.03],[0.009,0.017]],[[0.009,0.017],[0.012,0.008]],[[0.012,0.008],[0.016,0.002]],[[0.016,0.002],[0.019,0.0]],[[0.019,0.0],[0.024,0.008]],[[0.024,0.008],[0.029,0.026]],[[0.029,0.026],[0.031,0.042]],[[0.031,0.042],[0.034,0.071]],[[0.034,0.071],[0.035,0.091]],[[0.035,0.091],[0.036,0.121]],[[0.036,0.121],[0.036,0.151]],[[0.036,0.151],[0.036,0.478]]],"TH.12":[[[0.964,0.478],[0.964,0.13]],[[0.964,0.13],[0.966,0.068]],[[0.966,0.068],[0.97,0.036]],[[0.97,0.036],[0.974,0.013]],[[0.974,0.013],[0.978,0.004]],[[0.978,0.004],[0.982,0.0]],[[0.982,0.0],[0.985,0.002]],[[0.985,0.002],[0.988,0.008]],[[0.988,0.008],[0.991,0.018]],[[0.991,0.018],[0.995,0.041]],[[0.995,0.041],[0.997,0.058]],[[0.997,0.058],[0.998,0.078]],[[0.998,0.078],[0.999,0.091]],[[0.999,0.091],[1.0,0.117]],[[1.0,0.117],[1.0,0.13]],[[1.0,0.13],[1.0,1.0]],[[1.0,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.13]],[[0.0,0.13],[0.002,0.074]],[[0.002,0.074],[0.004,0.046]],[[0.004,0.046],[0.007,0.029]],[[0.007,0.029],[0.01,0.013]],[[0.01,0.013],[0.014,0.003]],[[0.014,0.003],[0.016,0.001]],[[0.016,0.001],[0.019,0.001]],[[0.019,0.001],[0.021,0.003]],[[0.021,0.003],[0.024,0.007]],[[0.024,0.007],[0.026,0.013]],[[0.026,0.013],[0.027,0.019]],[[0.027,0.019],[0.029,0.029]],[[0.029,0.029],[0.03,0.038]],[[0.03,0.038],[0.034,0.072]],[[0.034,0.072],[0.035,0.101]],[[0.035,0.101],[0.036,0.121]],[[0.036,0.121],[0.036,0.14]],[[0.036,0.14],[0.036,0.478]]],"TH.13":[[[0.925,0.7],[0.98,0.7]],[[0.98,0.7],[0.988,0.713]],[[0.988,0.713],[0.996,0.756]],[[0.996,0.756],[0.999,0.811]],[[0.999,0.811],[1.0,0.85]],[[1.0,0.85],[0.999,0.903]],[[0.999,0.903],[0.995,0.95]],[[0.995,0.95],[0.989,0.983]],[[0.989,0.983],[0.98,1.0]],[[0.98,1.0],[0.971,1.0]],[[0.971,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.0]],[[0.0,0.0],[0.98,0.0]],[[0.98,0.0],[0.986,0.007]],[[0.986,0.007],[0.993,0.034]],[[0.993,0.034],[0.996,0.063]],[[0.996,0.063],[0.999,0.097]],[[0.999,0.097],[1.0,0.127]],[[1.0,0.127],[1.0,0.15]],[[1.0,0.15],[0.999,0.189]],[[0.999,0.189],[0.997,0.226]],[[0.997,0.226],[0.995,0.252]],[[0.995,0.252],[0.991,0.276]],[[0.991,0.276],[0.985,0.295]],[[0.985,0.295],[0.98,0.3]],[[0.98,0.3],[0.971,0.3]],[[0.971,0.3],[0.925,0.3]]],"TH.14":[[[0.948,1.0],[0.948,0.0]],[[0.948,0.0],[0.0,0.0]],[[0.0,0.0],[0.0,0.714]],[[0.0,0.714],[1.0,0.714]]],"TH.15":[[[0.985,0.593],[0.983,0.675],[0.978,0.751],[0.97,0.816],[0.96,0.865],[0.948,0.895],[0.935,0.904]],[[0.958,0.729],[0.0,0.729]],[[0.0,0.0],[0.958,0.0]],[[0.0,0.0],[0.0,0.729]],[[0.958,0.182],[1.0,0.182]],[[0.985,0.182],[0.985,0.593]],[[0.876,0.51],[0.853,0.51]],[[0.853,0.729],[0.847,0.722],[0.842,0.703],[0.838,0.674],[0.836,0.638],[0.836,0.601],[0.838,0.565],[0.842,0.536],[0.847,0.517],[0.853,0.51]],[[0.853,0.729],[0.958,0.729]],[[0.958,0.729],[0.958,0.292]],[[0.923,0.292],[0.924,0.254],[0.927,0.221],[0.932,0.197],[0.938,0.184],[0.943,0.184],[0.949,0.197],[0.954,0.221],[0.957,0.254],[0.958,0.292]],[[0.923,0.292],[0.923,0.437]],[[0.958,0.0],[0.958,0.729]],[[0.836,0.904],[0.935,0.904]],[[0.836,0.729],[0.836,1.0]]],"TH.16":[[[0.938,0.74],[0.888,0.814],[0.826,0.878],[0.753,0.93],[0.672,0.969],[0.586,0.992],[0.496,1.0]],[[0.496,1.0],[0.324,0.97],[0.172,0.883],[0.06,0.75],[0.0,0.587],[0.0,0.413],[0.06,0.25],[0.172,0.117],[0.324,0.03],[0.496,0.0]],[[0.823,0.322],[0.816,0.301],[0.817,0.279],[0.825,0.257],[0.84,0.241],[0.86,0.23],[0.882,0.226],[0.905,0.231],[0.924,0.242],[0.938,0.26]],[[0.496,0.0],[0.586,0.008],[0.672,0.031],[0.753,0.07],[0.826,0.122],[0.888,0.186],[0.938,0.26]],[[0.938,0.74],[0.924,0.758],[0.905,0.769],[0.882,0.774],[0.86,0.77],[0.84,0.759],[0.825,0.743],[0.817,0.721],[0.816,0.699],[0.823,0.678]],[[0.886,0.564],[0.823,0.678]],[[0.823,0.322],[0.886,0.436]],[[0.938,0.26],[0.972,0.336],[0.993,0.417],[1.0,0.5],[0.993,0.583],[0.972,0.664],[0.938,0.74]],[[0.938,0.26],[0.972,0.336],[0.993,0.417],[1.0,0.5],[0.993,0.583],[0.972,0.664],[0.938,0.74]]],"TH.17":[[[0.575,1.0],[1.0,0.0]],[[0.0,0.0],[0.0,1.0]],[[0.0,1.0],[0.575,1.0]]],"TH.18":[[[1.0,0.0],[0.31,0.0]],[[0.31,0.0],[0.0,1.0]]],"TH.19":[[[1.0,0.0],[0.31,0.0]],[[0.026,0.988],[0.02,1.0],[0.014,0.998],[0.008,0.981],[0.003,0.954],[0.001,0.917],[0.0,0.877],[0.001,0.837],[0.005,0.803],[0.01,0.779]],[[0.31,0.0],[0.01,0.779]],[[0.026,0.988],[0.068,0.849]]],"TH.20":[[[0.982,0.0],[0.31,0.0]],[[0.31,0.0],[0.01,0.779]],[[0.026,0.988],[0.02,1.0],[0.014,0.998],[0.008,0.981],[0.003,0.954],[0.001,0.917],[0.0,0.877],[0.001,0.837],[0.005,0.803],[0.01,0.779]],[[0.026,0.988],[0.068,0.849]],[[0.982,0.0],[0.989,0.007],[0.994,0.027],[0.998,0.058],[1.0,0.097],[1.0,0.137],[0.998,0.175],[0.994,0.206],[0.989,0.227],[0.982,0.234]],[[0.935,0.234],[0.982,0.234]]],"TH.21":[[[0.381,1.0],[0.619,0.0]],[[0.619,0.0],[1.0,0.0]],[[0.0,1.0],[0.381,1.0]]],"TH.22":[[[1.0,1.0],[0.862,1.0]],[[0.334,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.252]],[[0.491,0.0],[0.334,1.0]],[[0.862,1.0],[0.705,0.0]],[[0.705,0.0],[0.491,0.0]]],"TH.23":[[[0.381,1.0],[0.619,0.0]],[[0.018,1.0],[0.381,1.0]],[[0.018,1.0],[0.011,0.991],[0.006,0.965],[0.002,0.925],[0.0,0.876],[0.0,0.824],[0.002,0.775],[0.006,0.735],[0.011,0.709],[0.018,0.7]],[[0.065,0.7],[0.018,0.7]],[[0.619,0.0],[0.982,0.0]],[[0.982,0.3],[0.935,0.3]],[[0.982,0.0],[0.989,0.009],[0.994,0.035],[0.998,0.075],[1.0,0.124],[1.0,0.176],[0.998,0.225],[0.994,0.265],[0.989,0.291],[0.982,0.3]]],"TH.24":[[[0.0,0.089],[0.0,0.578]],[[1.0,0.0],[1.0,0.49]],[[0.0,0.578],[0.5,1.0]],[[1.0,0.49],[0.5,1.0]]],"TH.25":[[[0.619,0.0],[1.0,0.0]],[[0.0,1.0],[0.381,1.0]],[[0.0,0.0],[0.0,1.0]],[[0.381,1.0],[0.619,0.0]]],"TH.26":[[[0.619,0.129],[0.982,0.129]],[[0.0,1.0],[0.381,1.0]],[[0.036,0.477],[0.036,0.129]],[[0.0,0.129],[0.0,1.0]],[[0.0,0.129],[0.001,0.084],[0.004,0.045],[0.009,0.016],[0.015,0.0],[0.021,0.0],[0.027,0.016],[0.032,0.045],[0.035,0.084],[0.036,0.129]],[[0.381,1.0],[0.619,0.129]],[[0.982,0.129],[0.989,0.137],[0.994,0.159],[0.998,0.194],[1.0,0.237],[1.0,0.282],[0.998,0.325],[0.994,0.36],[0.989,0.382],[0.982,0.39]],[[0.982,0.39],[0.935,0.39]]],"TH.27":[[[0.929,0.869],[0.969,0.981]],[[0.996,0.819],[0.714,0.0]],[[0.268,0.0],[0.01,0.585]],[[0.714,0.0],[0.268,0.0]],[[0.026,0.77],[0.071,0.659]],[[0.026,0.77],[0.02,0.781],[0.014,0.779],[0.008,0.765],[0.004,0.74],[0.001,0.708],[0.0,0.672],[0.001,0.637],[0.005,0.607],[0.01,0.585]],[[0.996,0.819],[0.999,0.854],[1.0,0.894],[0.998,0.932],[0.995,0.965],[0.989,0.989],[0.983,1.0],[0.976,0.997],[0.969,0.981]]],"TH.28":[[[1.0,1.0],[0.791,1.0]],[[0.791,1.0],[0.634,0.0]],[[0.372,0.0],[0.215,1.0]],[[0.634,0.0],[0.372,0.0]],[[0.215,1.0],[0.0,1.0]]],"TH.29":[[[0.987,0.873],[0.5,0.0]],[[0.5,0.0],[0.013,0.873]],[[0.077,0.978],[0.064,0.993],[0.049,1.0],[0.034,0.998],[0.019,0.987],[0.008,0.969],[0.001,0.945],[0.0,0.919],[0.004,0.894],[0.013,0.873]],[[0.077,0.978],[0.149,0.857]],[[0.851,0.857],[0.923,0.978]],[[0.987,0.873],[0.996,0.894],[1.0,0.919],[0.999,0.945],[0.992,0.969],[0.981,0.987],[0.966,0.998],[0.951,1.0],[0.936,0.993],[0.923,0.978]]],"TH.30":[[[0.953,0.0],[0.953,1.0]],[[0.306,0.09],[0.612,0.5]],[[0.0,0.5],[0.306,0.09]],[[0.768,0.09],[1.0,0.09]],[[0.982,0.035],[0.924,0.146]],[[0.768,0.91],[1.0,0.91]],[[0.327,0.773],[0.336,0.79],[0.341,0.812],[0.341,0.835],[0.338,0.858],[0.331,0.877],[0.32,0.89],[0.308,0.895],[0.296,0.892],[0.285,0.882]],[[0.327,0.882],[0.316,0.892],[0.304,0.895],[0.292,0.89],[0.282,0.877],[0.275,0.858],[0.271,0.835],[0.272,0.812],[0.277,0.79],[0.285,0.773]],[[0.252,0.665],[0.327,0.773]],[[0.285,0.882],[0.0,0.5]],[[0.285,0.773],[0.36,0.665]],[[0.612,0.5],[0.327,0.882]],[[0.982,0.854],[0.924,0.965]]],"TH.31":[[[0.958,0.879],[0.973,0.882],[0.986,0.893],[0.995,0.909],[1.0,0.929],[1.0,0.95],[0.995,0.97],[0.986,0.986],[0.973,0.996],[0.958,1.0]],[[0.0,1.0],[0.0,0.564]],[[0.0,0.564],[0.711,0.007]],[[0.711,0.007],[0.725,0.0],[0.74,0.001],[0.753,0.008],[0.764,0.022],[0.771,0.041],[0.773,0.061],[0.771,0.082],[0.763,0.1],[0.751,0.113]],[[0.751,0.113],[0.653,0.191]],[[0.846,0.879],[0.958,0.879]],[[0.958,1.0],[0.0,1.0]]],"TH.32":[[[0.0,0.564],[0.742,0.007]],[[0.784,0.113],[0.681,0.191]],[[0.742,0.007],[0.756,0.0],[0.772,0.001],[0.786,0.008],[0.797,0.022],[0.805,0.041],[0.807,0.061],[0.804,0.082],[0.796,0.1],[0.784,0.113]],[[1.0,1.0],[0.0,1.0]],[[0.0,1.0],[0.0,0.564]],[[0.912,0.757],[0.912,0.596]],[[0.912,0.596],[0.915,0.575],[0.922,0.557],[0.934,0.543],[0.948,0.536],[0.964,0.536],[0.978,0.543],[0.99,0.557],[0.997,0.575],[1.0,0.596]],[[1.0,0.596],[1.0,1.0]]],"TH.33":[[[1.0,0.646],[1.0,0.955]],[[0.298,0.354],[1.0,0.354]],[[0.298,0.646],[1.0,0.646]],[[0.298,0.646],[0.269,0.628],[0.245,0.594],[0.229,0.55],[0.224,0.5],[0.229,0.45],[0.245,0.406],[0.269,0.372],[0.298,0.354]],[[0.224,0.5],[0.153,0.547]],[[0.224,0.5],[0.153,0.453]],[[0.224,0.5],[0.0,0.5]],[[0.942,0.045],[0.942,0.167]],[[1.0,0.354],[1.0,0.045]],[[0.942,0.045],[0.944,0.029],[0.949,0.016],[0.957,0.005],[0.966,0.0],[0.976,0.0],[0.986,0.005],[0.993,0.016],[0.998,0.029],[1.0,0.045]],[[0.942,0.955],[0.942,0.833]],[[1.0,0.955],[0.998,0.971],[0.993,0.984],[0.986,0.995],[0.976,1.0],[0.966,1.0],[0.957,0.995],[0.949,0.984],[0.944,0.971],[0.942,0.955]]],"TH.34":[[[0.417,0.867],[1.0,0.867]],[[0.0,1.0],[0.583,1.0]],[[0.0,0.333],[0.0,1.0]],[[0.583,1.0],[0.583,0.0]],[[0.583,0.0],[0.417,0.0]],[[0.417,0.0],[0.417,0.867]],[[1.0,0.867],[1.0,0.2]]],"TH.35":[[[0.417,0.0],[0.982,0.0]],[[0.018,0.167],[0.583,0.167]],[[0.065,0.417],[0.018,0.417]],[[0.018,0.417],[0.011,0.409],[0.006,0.387],[0.002,0.354],[0.0,0.313],[0.0,0.27],[0.002,0.229],[0.006,0.196],[0.011,0.174],[0.018,0.167]],[[0.583,0.167],[0.583,1.0]],[[0.583,1.0],[0.417,1.0]],[[0.417,1.0],[0.417,0.0]],[[0.982,0.25],[0.935,0.25]],[[0.982,0.0],[0.989,0.008],[0.994,0.029],[0.998,0.062],[1.0,0.103],[1.0,0.147],[0.998,0.188],[0.994,0.221],[0.989,0.242],[0.982,0.25]]],"TH.36":[[[0.15,0.068],[0.0,0.068]],[[0.579,0.068],[0.0,0.068]],[[0.0,0.068],[0.059,0.246]],[[0.0,0.068],[0.288,0.932]],[[0.957,0.0],[0.957,1.0]],[[0.288,0.932],[0.579,0.068]],[[0.787,0.068],[1.0,0.068]],[[0.059,0.246],[0.071,0.186]],[[0.15,0.068],[0.122,0.117]],[[0.984,0.026],[0.931,0.11]],[[0.787,0.932],[1.0,0.932]],[[0.984,0.89],[0.931,0.974]]],"TH.37":[[[0.0,1.0],[0.51,1.0]],[[0.0,0.51],[0.0,1.0]],[[1.0,0.0],[1.0,0.49]],[[1.0,0.49],[0.51,1.0]]],"TH.38":[[[0.311,0.316],[0.0,0.0]],[[0.689,0.031],[0.689,0.716]],[[1.0,0.347],[0.689,0.031]],[[0.311,0.316],[0.311,1.0]],[[0.689,0.716],[0.311,1.0]]],"TH.39":[[[0.762,0.0],[0.238,0.0]],[[0.0,1.0],[0.238,0.0]],[[1.0,1.0],[0.762,0.0]]],"TH.40":[[[0.0,0.5],[1.0,0.5]],[[0.0,0.5],[0.0,0.0]],[[1.0,1.0],[1.0,0.5]]],"TH.41":[[[1.0,0.661],[1.0,1.0]],[[0.298,0.661],[1.0,0.661]],[[0.298,0.339],[1.0,0.339]],[[0.224,0.5],[0.0,0.5]],[[0.224,0.5],[0.153,0.449]],[[0.224,0.5],[0.153,0.551]],[[0.298,0.661],[0.269,0.64],[0.245,0.603],[0.229,0.555],[0.224,0.5],[0.229,0.445],[0.245,0.397],[0.269,0.36],[0.298,0.339]],[[1.0,0.339],[1.0,0.0]]],"TH.42":[[[0.763,0.0],[0.687,0.541],[0.597,0.883],[0.5,1.0],[0.403,0.883],[0.313,0.541],[0.237,0.0]],[[0.0,0.0],[0.237,0.0]],[[1.0,0.0],[0.763,0.0]]],"TH.43":[[[0.763,0.51],[0.683,0.777],[0.594,0.944],[0.5,1.0],[0.406,0.944],[0.317,0.777],[0.237,0.51]],[[0.0,0.51],[0.237,0.51]],[[0.0,0.51],[0.0,0.0]],[[1.0,0.51],[1.0,0.0]],[[1.0,0.51],[0.763,0.51]]],"TH.44":[[[0.0,0.814],[0.0,0.95]],[[0.051,0.95],[0.051,0.05]],[[1.0,0.391],[0.0,0.391]],[[0.0,0.391],[0.0,0.05]],[[0.0,0.05],[0.002,0.033],[0.006,0.017],[0.013,0.006],[0.021,0.0],[0.03,0.0],[0.038,0.006],[0.045,0.017],[0.049,0.033],[0.051,0.05]],[[1.0,0.052],[1.0,0.391]],[[0.051,0.95],[0.049,0.967],[0.045,0.983],[0.038,0.994],[0.03,1.0],[0.021,1.0],[0.013,0.994],[0.006,0.983],[0.002,0.967],[0.0,0.95]]],"TH.45":[[[0.0,1.0],[0.329,1.0]],[[1.0,0.359],[0.127,0.359]],[[0.127,0.0],[0.329,0.0]],[[0.127,0.359],[0.127,0.0]],[[0.329,1.0],[0.329,0.0]],[[1.0,0.002],[1.0,0.359]]],"TH.46":[[[0.329,1.0],[0.329,0.0]],[[0.0,1.0],[0.0,0.641]],[[0.127,0.0],[0.329,0.0]],[[1.0,0.359],[0.127,0.359]],[[0.127,0.359],[0.127,0.0]],[[1.0,0.002],[1.0,0.359]],[[0.0,1.0],[0.329,1.0]]],"TH.47":[[[0.0,0.592],[0.522,0.592]],[[0.0,0.0],[0.0,0.592]],[[0.522,0.592],[1.0,1.0]]],"TH.48":[[[0.0,0.571],[0.389,0.0]],[[0.0,0.571],[0.0,1.0]],[[0.389,0.0],[1.0,0.0]]],"TH.49":[[[0.0,0.571],[0.382,0.0]],[[0.983,0.0],[0.989,0.006],[0.994,0.025],[0.998,0.054],[1.0,0.089],[1.0,0.126],[0.998,0.161],[0.994,0.189],[0.989,0.208],[0.983,0.214]],[[0.382,0.0],[0.983,0.0]],[[0.983,0.214],[0.936,0.214]],[[0.0,0.571],[0.0,1.0]]],"TH.50":[[[0.304,0.395],[0.62,0.0]],[[0.304,0.395],[0.304,1.0]],[[0.62,0.0],[1.0,0.0]],[[0.0,1.0],[0.304,1.0]]],"TH.51":[[[0.0,1.0],[0.304,1.0]],[[0.304,0.403],[0.304,1.0]],[[0.982,0.211],[0.935,0.211]],[[0.304,0.403],[0.62,0.014]],[[0.982,0.0],[0.989,0.006],[0.994,0.025],[0.998,0.053],[1.0,0.087],[1.0,0.124],[0.998,0.158],[0.994,0.187],[0.989,0.205],[0.982,0.211]],[[0.62,0.014],[0.982,0.0]]],"TH.52":[[[0.018,0.789],[0.065,0.789]],[[0.018,1.0],[0.011,0.994],[0.006,0.975],[0.002,0.947],[0.0,0.913],[0.0,0.876],[0.002,0.842],[0.006,0.813],[0.011,0.795],[0.018,0.789]],[[0.982,0.211],[0.935,0.211]],[[0.304,0.403],[0.62,0.014]],[[0.304,0.403],[0.304,1.0]],[[0.982,0.0],[0.989,0.006],[0.994,0.025],[0.998,0.053],[1.0,0.087],[1.0,0.124],[0.998,0.158],[0.994,0.187],[0.989,0.205],[0.982,0.211]],[[0.62,0.014],[0.982,0.0]],[[0.304,1.0],[0.018,1.0]]],"TH.53":[[[0.0,1.0],[0.237,1.0]],[[0.0,0.0],[1.0,0.0]],[[0.0,0.0],[0.0,1.0]]],"TH.54":[[[0.0,1.0],[0.238,1.0]],[[0.0,0.0],[0.982,0.0]],[[0.0,0.0],[0.0,1.0]],[[0.982,0.25],[0.935,0.25]],[[0.982,0.0],[0.989,0.008],[0.994,0.029],[0.998,0.063],[1.0,0.103],[1.0,0.147],[0.998,0.188],[0.994,0.221],[0.989,0.242],[0.982,0.25]]],"TH.55":[[[0.0,1.0],[0.432,1.0]],[[0.432,0.25],[1.0,0.0]],[[0.432,0.25],[0.432,1.0]]],"TH.56":[[[0.018,0.8],[0.432,0.8]],[[0.018,1.0],[0.011,0.994],[0.006,0.977],[0.002,0.95],[0.0,0.917],[0.0,0.883],[0.002,0.85],[0.006,0.823],[0.011,0.806],[0.018,0.8]],[[0.432,0.2],[1.0,0.0]],[[0.432,0.2],[0.432,0.8]],[[0.018,1.0],[0.065,1.0]]],"TH.57":[[[0.0,1.0],[0.432,1.0]],[[0.983,0.25],[0.936,0.27]],[[0.981,0.0],[0.987,0.005],[0.993,0.024],[0.997,0.056],[1.0,0.095],[1.0,0.139],[0.998,0.18],[0.995,0.215],[0.989,0.239],[0.983,0.25]],[[0.432,0.25],[0.981,0.0]],[[0.432,0.25],[0.432,1.0]]],"TH.58":[[[0.018,0.8],[0.432,0.8]],[[0.018,1.0],[0.011,0.994],[0.006,0.977],[0.002,0.95],[0.0,0.917],[0.0,0.883],[0.002,0.85],[0.006,0.823],[0.011,0.806],[0.018,0.8]],[[0.432,0.2],[0.432,0.8]],[[0.983,0.2],[0.936,0.216]],[[0.432,0.2],[0.981,0.0]],[[0.981,0.0],[0.987,0.004],[0.993,0.019],[0.997,0.044],[1.0,0.076],[1.0,0.111],[0.998,0.144],[0.995,0.172],[0.989,0.191],[0.983,0.2]],[[0.018,1.0],[0.065,1.0]]],"TH.59":[[[0.0,1.0],[0.717,1.0]],[[0.717,1.0],[1.0,0.0]]],"TH.60":[[[0.0,1.0],[0.717,0.0]],[[0.717,0.0],[1.0,0.0]]],"TH.61":[[[0.0,0.0],[1.0,0.424]],[[1.0,0.424],[1.0,1.0]]],"TH.62":[[[0.0,0.783],[0.488,0.783]],[[0.488,0.783],[1.0,0.0]],[[1.0,0.0],[1.0,1.0]]],"TH.63":[[[0.0,0.0],[1.0,0.424]],[[0.0,0.0],[0.0,0.576]],[[1.0,0.424],[1.0,1.0]]],"TH.64":[[[0.0,0.284],[0.484,0.284]],[[0.484,0.284],[0.989,1.0]],[[1.0,0.0],[0.989,1.0]]],"TH.65":[[[1.0,0.331],[1.0,1.0]],[[0.429,0.331],[0.429,1.0]],[[0.429,1.0],[1.0,1.0]],[[0.0,0.0],[0.429,0.331]]],"TH.66":[[[0.02,0.0],[0.432,0.331]],[[0.016,0.247],[0.01,0.235],[0.005,0.209],[0.001,0.173],[0.0,0.131],[0.001,0.088],[0.003,0.05],[0.008,0.02],[0.014,0.003],[0.02,0.0]],[[0.016,0.247],[0.063,0.284]],[[0.432,1.0],[1.0,1.0]],[[0.432,0.331],[0.432,1.0]],[[1.0,0.331],[1.0,1.0]]],"TH.67":[[[1.0,0.0],[0.917,1.0],[0.833,0.0],[0.75,1.0],[0.667,0.0],[0.583,1.0],[0.5,0.0],[0.417,1.0],[0.333,0.0],[0.25,1.0],[0.167,0.0],[0.083,1.0],[0.0,0.0]]],"TH.70":[[[0.125,1.0],[0.875,1.0]],[[0.125,0.0],[0.125,1.0]],[[0.875,1.0],[0.875,0.0]],[[1.0,0.0],[0.875,0.0]],[[0.125,0.0],[0.0,0.0]]]}''')

# Thư viện 59 hình dạng DCE chuẩn (TK1 .. TK44 và biến thể) trích xuất từ Form 5.dwg
DCE_TK_SHAPES_LIB = _json_kata.loads(r'''{"TK1":[[[0.0,0.5],[1.0,0.5]]],"TK1R1":[[[0.0,0.0],[0.443,0.0],[0.557,1.0],[1.0,1.0]]],"TK2":[[[0.0,0.0],[0.0,1.0],[1.0,1.0]]],"TK2R1":[[[0.0,0.0],[0.0,1.0],[0.435,1.0],[0.565,0.889],[1.0,0.889]]],"TK3":[[[1.0,0.0],[1.0,1.0],[0.0,1.0]]],"TK3R1":[[[0.0,1.0],[0.437,1.0],[0.563,0.889],[1.0,0.889],[1.0,0.0]]],"TK4":[[[0.0,0.0],[0.0,1.0],[1.0,1.0],[1.0,0.0]]],"TK4DV":[[[1.0,0.0],[0.0,0.0],[0.0,1.0],[0.5,1.0]]],"TK4R1":[[[0.0,0.307],[0.0,1.0],[0.386,1.0],[0.568,0.616],[1.0,0.616],[1.0,0.0]]],"TK5":[[[0.0,1.0],[0.0,0.0],[1.0,0.0]]],"TK5R1":[[[0.0,1.0],[0.0,0.0],[0.438,0.0],[0.562,0.111],[1.0,0.111]]],"TK6":[[[0.0,0.0],[1.0,0.0]],[[1.0,1.0],[1.0,0.0]]],"TK6R1":[[[0.0,0.0],[0.44,0.0],[0.56,0.111],[1.0,0.111],[1.0,1.0]]],"TK7":[[[0.0,1.0],[0.0,0.0],[1.0,0.0],[1.0,1.0]]],"TK7R1":[[[0.0,0.693],[0.0,0.0],[0.386,0.0],[0.568,0.384],[1.0,0.384],[1.0,1.0]]],"TK8":[[[0.093,1.0],[0.0,1.0],[0.0,0.0],[1.0,0.0],[1.0,1.0],[0.907,1.0]]],"TK8A":[[[0.032,1.0],[0.02,0.984],[0.009,0.94],[0.002,0.874],[0.0,0.795],[0.002,0.717],[0.009,0.651]],[[0.032,1.0],[1.0,1.0]],[[1.0,0.0],[1.0,1.0]],[[0.009,0.651],[0.066,0.29]]],"TK8B":[[[0.031,1.0],[0.019,0.978],[0.009,0.916],[0.002,0.822],[0.0,0.712],[0.002,0.602],[0.009,0.508]],[[0.031,1.0],[0.969,1.0]],[[0.009,0.508],[0.064,0.0]],[[0.991,0.508],[0.998,0.602],[1.0,0.712],[0.998,0.822],[0.991,0.916],[0.981,0.978],[0.969,1.0]],[[0.991,0.508],[0.936,0.0]]],"TK9":[[[0.09,0.0],[0.09,1.0],[1.0,1.0],[1.0,0.276],[0.0,0.276]]],"TK10":[[[1.0,1.0],[0.83,1.0],[0.656,0.0],[0.344,0.0],[0.17,1.0],[0.0,1.0]]],"TK11":[[[1.0,0.0],[0.546,0.0],[0.299,1.0],[0.0,1.0]]],"TK11A":[[[1.0,0.0],[0.684,1.0]],[[0.684,1.0],[0.0,1.0]]],"TK12":[[[1.0,0.0],[0.538,1.0],[0.0,1.0],[0.0,0.018]]],"TK12B":[[[1.0,1.0],[0.614,0.434]],[[0.614,0.434],[0.0,0.434]],[[0.0,0.434],[0.0,0.0]]],"TK13":[[[0.107,1.0],[0.0,1.0],[0.0,0.5],[1.0,0.5],[1.0,0.0],[0.893,0.0]]],"TK14":[[[1.0,0.0],[1.0,0.462],[0.508,1.0],[0.0,1.0],[0.0,0.135]]],"TK15":[[[1.0,0.0],[0.739,0.0],[0.369,1.0],[0.0,1.0],[0.0,0.018]]],"TK15A":[[[1.0,1.0],[0.739,1.0]],[[0.739,1.0],[0.369,0.386]],[[0.369,0.386],[0.0,0.386]],[[0.0,0.386],[0.0,0.0]]],"TK16":[[[1.0,1.0],[0.83,1.0],[0.656,0.0],[0.344,0.0],[0.17,1.0],[0.0,1.0],[0.0,0.0]]],"TK17":[[[1.0,1.0],[1.0,0.5],[0.0,0.5],[0.0,0.0]]],"TK18":[[[0.0,0.0],[0.0,0.667],[0.5,1.0],[1.0,0.667],[1.0,0.0]]],"TK19":[[[1.0,1.0],[0.771,0.0],[0.229,0.0],[0.0,1.0]]],"TK20":[[[0.958,0.88],[0.958,1.0],[1.0,1.0],[1.0,0.74],[0.0,0.74],[0.0,0.26],[1.0,0.26],[1.0,0.0],[0.958,0.0],[0.958,0.12]]],"TK21":[[[1.0,1.0],[1.0,0.725],[0.0,0.725],[0.0,0.275],[1.0,0.275],[1.0,0.0]]],"TK22":[[[1.0,0.0],[1.0,1.0],[0.844,1.0],[0.639,0.0],[0.361,0.0],[0.201,1.0],[0.0,1.0],[0.0,0.0]]],"TK23":[[[1.0,0.5],[0.976,0.655],[0.905,0.794],[0.794,0.905],[0.655,0.976],[0.5,1.0],[0.345,0.976],[0.206,0.905],[0.095,0.794],[0.024,0.655],[0.0,0.5],[0.024,0.345],[0.095,0.206],[0.206,0.095],[0.345,0.024],[0.5,0.0],[0.655,0.024],[0.794,0.095],[0.905,0.206],[0.976,0.345],[1.0,0.5]],[[0.143,0.546],[0.155,0.629],[0.022,0.648]],[[0.022,0.352],[0.155,0.371],[0.143,0.454]]],"TK24":[[[0.34,0.0],[0.34,1.0],[1.0,1.0],[1.0,0.4],[0.0,0.4]]],"TK25":[[[0.0,0.0],[0.0,1.0],[1.0,1.0],[1.0,0.0],[0.0,0.0]],[[0.175,0.0],[0.146,0.101]],[[0.029,0.507],[0.0,0.609]]],"TK26":[[[0.886,0.395],[0.974,0.395],[1.0,0.198],[1.0,0.198],[0.974,0.0],[0.516,0.0],[0.021,0.611],[0.0,0.842],[0.0,0.842],[0.03,1.0],[0.117,0.892]]],"TK27":[[[1.0,0.0],[0.464,0.0],[0.019,0.611],[0.0,0.842],[0.0,0.842],[0.027,1.0],[0.105,0.892]]],"TK27A":[[[0.111,0.591],[0.031,0.591]],[[0.031,1.0],[0.017,0.98],[0.006,0.923],[0.0,0.841],[0.0,0.75],[0.006,0.668],[0.017,0.611],[0.031,0.591]],[[0.031,1.0],[1.0,1.0]],[[1.0,0.0],[1.0,1.0]]],"TK27B":[[[0.111,0.0],[0.031,0.0]],[[0.031,0.351],[0.017,0.333],[0.006,0.285],[0.0,0.214],[0.0,0.136],[0.006,0.066],[0.017,0.017],[0.031,0.0]],[[0.031,0.351],[1.0,0.351]],[[1.0,1.0],[1.0,0.351]]],"TK28":[[[0.912,0.375],[0.978,0.375],[1.0,0.188],[1.0,0.188],[0.978,0.0],[0.628,0.0],[0.364,1.0],[0.022,1.0],[0.0,0.812],[0.0,0.812],[0.022,0.625],[0.086,0.625]]],"TK29":[[[1.0,1.0],[0.0,1.0],[0.0,0.135],[0.025,0.0],[0.05,0.135],[0.05,0.418]]],"TK30":[[[0.904,0.705],[0.975,0.705],[1.0,0.853],[1.0,0.853],[0.975,1.0],[0.0,1.0],[0.0,0.066],[0.003,0.0],[0.05,0.066],[0.05,0.374]]],"TK31":[[[0.924,0.411],[0.977,0.411],[1.0,0.282],[1.0,0.282],[0.977,0.152],[0.692,0.152],[0.402,1.0],[0.0,1.0],[0.0,0.129],[0.023,0.0],[0.023,0.0],[0.045,0.129],[0.045,0.431]]],"TK32":[[[0.904,0.84],[0.968,1.0],[1.0,0.911],[1.0,0.911],[0.986,0.706],[0.704,0.0],[0.296,0.0],[0.014,0.706],[0.0,0.911],[0.0,0.911],[0.032,1.0],[0.096,0.84]]],"TK33":[[[0.901,0.905],[0.971,1.0],[1.0,0.881],[1.0,0.881],[0.981,0.697],[0.511,0.0],[0.019,0.697],[0.0,0.881],[0.0,0.881],[0.029,1.0],[0.099,0.905]]],"TK34":[[[0.888,0.753],[0.972,0.753],[1.0,0.877],[1.0,0.877],[0.972,1.0],[0.0,1.0],[0.0,0.424],[0.621,0.0],[0.655,0.086],[0.655,0.086],[0.635,0.238],[0.553,0.294]]],"TK35":[[[0.949,0.424],[0.949,0.137],[0.975,0.013],[0.975,0.013],[1.0,0.137],[1.0,1.0],[0.0,1.0],[0.0,0.424],[0.49,0.0],[0.521,0.086],[0.521,0.086],[0.503,0.238],[0.428,0.294]]],"TK36":[[[0.045,0.556],[0.045,0.167],[0.023,0.0],[0.023,0.0],[0.0,0.167],[0.0,1.0],[1.0,1.0],[1.0,0.167],[0.977,0.0],[0.977,0.0],[0.955,0.167],[0.955,0.556]]],"TK37":[[[0.046,0.556],[0.046,0.167],[0.023,0.0],[0.023,0.0],[0.0,0.167],[0.0,1.0],[1.0,1.0],[1.0,0.0]]],"TK38":[[[0.894,0.7],[0.973,0.7],[1.0,0.85],[1.0,0.85],[0.973,1.0],[0.0,1.0],[0.0,0.0],[0.699,0.0],[0.726,0.15],[0.726,0.15],[0.699,0.3],[0.62,0.3]]],"TK39":[[[1.0,0.364],[1.0,1.0],[0.357,1.0],[0.357,0.0],[0.615,0.0],[0.615,0.818],[0.0,0.818],[0.0,0.158]]],"TK40":[[[0.913,0.3],[0.978,0.3],[1.0,0.15],[1.0,0.15],[0.978,0.0],[0.332,0.0],[0.332,1.0],[0.592,1.0],[0.592,0.1],[0.022,0.1],[0.0,0.25],[0.0,0.25],[0.022,0.4],[0.08,0.4]]],"TK41":[[[1.0,0.654],[0.639,0.275],[0.639,0.755],[0.361,1.0],[0.361,0.379],[0.0,0.0]]],"TK42":[[[0.028,0.986],[0.008,0.794],[0.0,0.572],[0.006,0.352],[0.025,0.167],[0.054,0.043],[0.089,0.0],[0.125,0.043],[0.156,0.167],[0.178,0.352],[0.188,0.572],[0.184,0.794],[0.166,0.986]],[[0.166,0.986],[0.144,0.986]],[[0.142,0.972],[0.126,0.776],[0.123,0.553],[0.134,0.335],[0.156,0.154],[0.188,0.036],[0.224,0.0],[0.259,0.051],[0.287,0.18],[0.305,0.369],[0.31,0.591],[0.302,0.812],[0.28,1.0]],[[0.282,0.986],[0.26,0.986]],[[0.05,0.986],[0.028,0.986]],[[0.26,0.986],[0.24,0.794],[0.232,0.572],[0.238,0.352],[0.257,0.167],[0.286,0.043],[0.321,0.0],[0.357,0.043],[0.388,0.167],[0.41,0.352],[0.42,0.572],[0.416,0.794],[0.398,0.986]],[[0.398,0.986],[0.376,0.986]],[[0.376,0.986],[0.356,0.794],[0.348,0.572],[0.354,0.352],[0.373,0.167],[0.402,0.043],[0.437,0.0],[0.473,0.043],[0.504,0.167],[0.526,0.352],[0.536,0.572],[0.532,0.794],[0.514,0.986]],[[0.514,0.986],[0.492,0.986]],[[0.492,0.986],[0.472,0.794],[0.464,0.572],[0.47,0.352],[0.489,0.167],[0.518,0.043],[0.553,0.0],[0.589,0.043],[0.62,0.167],[0.642,0.352],[0.652,0.572],[0.648,0.794],[0.63,0.986]],[[0.63,0.986],[0.608,0.986]],[[0.608,0.986],[0.588,0.794],[0.58,0.572],[0.586,0.352],[0.605,0.167],[0.634,0.043],[0.669,0.0],[0.705,0.043],[0.736,0.167],[0.758,0.352],[0.768,0.572],[0.764,0.794],[0.746,0.986]],[[0.746,0.986],[0.724,0.986]],[[0.724,0.986],[0.704,0.794],[0.696,0.572],[0.702,0.352],[0.721,0.167],[0.75,0.043],[0.785,0.0],[0.821,0.043],[0.852,0.167],[0.874,0.352],[0.884,0.572],[0.88,0.794],[0.862,0.986]],[[0.862,0.986],[0.84,0.986]],[[0.84,0.986],[0.82,0.794],[0.812,0.572],[0.818,0.352],[0.837,0.167],[0.866,0.043],[0.901,0.0],[0.937,0.043],[0.968,0.167],[0.99,0.352],[1.0,0.572],[0.996,0.794],[0.979,0.986]],[[0.979,0.986],[0.956,0.986]]],"TK43":[[[0.896,0.375],[0.978,0.375],[1.0,0.188],[1.0,0.188],[0.978,0.0],[0.478,0.0],[0.478,1.0],[0.022,1.0],[0.0,0.812],[0.0,0.812],[0.022,0.625],[0.104,0.625]]],"TK44":[[[0.898,0.461],[0.978,0.461],[1.0,0.299],[1.0,0.299],[0.978,0.138],[0.469,0.138],[0.469,1.0],[0.0,1.0],[0.0,0.162],[0.022,0.0],[0.044,0.162],[0.044,0.539]]]}''')

# ==============================================================================
# 2. VẼ HÌNH DẠNG CỐT THÉP 1:1 KHÔNG CHỮ (IN-MEMORY PNG QUA io.BytesIO)
# ==============================================================================
import io

def arc_pts(cx, cy, r, a1_deg, a2_deg, n=12):
    angs = np.linspace(math.radians(a1_deg), math.radians(a2_deg), n)
    return cx + r * np.cos(angs), cy + r * np.sin(angs)


def render_shape_bytes(stype: str, custom_pts=None) -> io.BytesIO:
    fig = plt.figure(figsize=(140.0 / 72.0, 26.0 / 72.0), dpi=300)
    fig.patch.set_alpha(0.0)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 140)
    ax.set_ylim(0, 26)
    ax.set_aspect("equal")
    ax.axis("off")

    kw = dict(color="#1E293B", linewidth=1.35, solid_capstyle="round", solid_joinstyle="round")
    r = 3.0

    if stype == "straight":
        ax.plot([6, 134], [5.5, 5.5], **kw)
    elif stype == "l_left_up":
        ax.plot([8, 8], [23.0, 4.0 + r], **kw)
        ax.plot(*arc_pts(8 + r, 4.0 + r, r, 180, 270), **kw)
        ax.plot([8 + r, 134], [4.0, 4.0], **kw)
    elif stype == "l_right_up":
        ax.plot([6, 132 - r], [4.0, 4.0], **kw)
        ax.plot(*arc_pts(132 - r, 4.0 + r, r, -90, 0), **kw)
        ax.plot([132, 132], [4.0 + r, 23.0], **kw)
    elif stype == "l_left_down":
        ax.plot([8, 8], [3.0, 22.0 - r], **kw)
        ax.plot(*arc_pts(8 + r, 22.0 - r, r, 180, 90), **kw)
        ax.plot([8 + r, 134], [22.0, 22.0], **kw)
    elif stype == "l_right_down":
        ax.plot([6, 132 - r], [22.0, 22.0], **kw)
        ax.plot(*arc_pts(132 - r, 22.0 - r, r, 90, 0), **kw)
        ax.plot([132, 132], [22.0 - r, 3.0], **kw)
    elif stype == "u_up":
        ax.plot([6, 6], [23.0, 4.5 + r], **kw)
        ax.plot(*arc_pts(6 + r, 4.5 + r, r, 180, 270), **kw)
        ax.plot([6 + r, 134 - r], [4.5, 4.5], **kw)
        ax.plot(*arc_pts(134 - r, 4.5 + r, r, -90, 0), **kw)
        ax.plot([134, 134], [4.5 + r, 23.0], **kw)
    elif stype == "u_down":
        ax.plot([6, 6], [3.0, 21.5 - r], **kw)
        ax.plot(*arc_pts(6 + r, 21.5 - r, r, 180, 90), **kw)
        ax.plot([6 + r, 134 - r], [21.5, 21.5], **kw)
        ax.plot(*arc_pts(134 - r, 21.5 - r, r, 90, 0), **kw)
        ax.plot([134, 134], [21.5 - r, 3.0], **kw)
    elif stype == "c_tie":
        ax.plot([15, 7], [13.5, 20.5], **kw)
        ax.plot(*arc_pts(9.5, 20.5, 2.5, 145, 90), **kw)
        ax.plot([9.5, 130.5], [23.0, 23.0], **kw)
        ax.plot(*arc_pts(130.5, 20.5, 2.5, 90, 35), **kw)
        ax.plot([133, 125], [20.5, 13.5], **kw)
    elif stype == "crank":
        ax.plot([4, 48], [15.5, 15.5], **kw)
        ax.plot([48, 60], [15.5, 10.5], **kw)
        ax.plot([60, 136], [10.5, 10.5], **kw)
    elif stype == "crank_both":
        ax.plot([4, 34], [15.5, 15.5], **kw)
        ax.plot([34, 44], [15.5, 10.5], **kw)
        ax.plot([44, 96], [10.5, 10.5], **kw)
        ax.plot([96, 106], [10.5, 15.5], **kw)
        ax.plot([106, 136], [15.5, 15.5], **kw)
    elif stype == "hook_135_90":
        ax.plot([15, 7], [13.5, 20.5], **kw)
        ax.plot(*arc_pts(9.5, 20.5, 2.5, 145, 90), **kw)
        ax.plot([9.5, 132 - r], [23.0, 23.0], **kw)
        ax.plot(*arc_pts(132 - r, 23.0 - r, r, 90, 0), **kw)
        ax.plot([132, 132], [23.0 - r, 3.0], **kw)
    elif stype == "crank_hook":
        ax.plot([6, 6], [3.5, 17.5 - 2.5], **kw)
        ax.plot(*arc_pts(8.5, 17.5 - 2.5, 2.5, 180, 90), **kw)
        ax.plot([8.5, 50], [17.5, 17.5], **kw)
        ax.plot([50, 62], [17.5, 10.0], **kw)
        ax.plot([62, 136], [10.0, 10.0], **kw)
    elif stype == "u_crank_u":
        ax.plot([6, 6], [3.5, 15.5], **kw)
        ax.plot([6, 46], [15.5, 15.5], **kw)
        ax.plot([46, 56], [15.5, 10.5], **kw)
        ax.plot([56, 134], [10.5, 10.5], **kw)
        ax.plot([134, 134], [10.5, 22.5], **kw)
    elif stype == "stirrup":
        x0, x1, y0, y1 = 4.0, 108.0, 7.8, 17.2
        rs = 2.6
        ax.plot([x0 + rs, 136.0], [y1, y1], **kw)
        ax.plot(*arc_pts(x0 + rs, y1 - rs, rs, 90, 180), **kw)
        ax.plot([x0, x0], [y1 - rs, y0 + rs], **kw)
        ax.plot(*arc_pts(x0 + rs, y0 + rs, rs, 180, 270), **kw)
        ax.plot([x0 + rs, x1 - rs], [y0, y0], **kw)
        ax.plot(*arc_pts(x1 - rs, y0 + rs, rs, -90, 0), **kw)
        ax.plot([x1, x1], [y0 + rs, 24.5], **kw)

    elif stype in KATA_SHAPES_LIB:
        for stroke in KATA_SHAPES_LIB[stype]:
            xs_k = [6.0 + p[0] * 128.0 for p in stroke]
            ys_k = [3.5 + p[1] * 19.0 for p in stroke]
            ax.plot(xs_k, ys_k, **kw)
    elif stype in KCS_TH_SHAPES_LIB:
        for stroke in KCS_TH_SHAPES_LIB[stype]:
            xs_k = [6.0 + p[0] * 128.0 for p in stroke]
            ys_k = [3.5 + p[1] * 19.0 for p in stroke]
            ax.plot(xs_k, ys_k, **kw)
    elif stype in DCE_TK_SHAPES_LIB:
        for stroke in DCE_TK_SHAPES_LIB[stype]:
            xs_d = [6.0 + p[0] * 128.0 for p in stroke]
            ys_d = [3.5 + p[1] * 19.0 for p in stroke]
            ax.plot(xs_d, ys_d, **kw)
    elif custom_pts and len(custom_pts) >= 2:
        xs_c = [6.0 + p[0] * 128.0 for p in custom_pts]
        ys_c = [3.5 + p[1] * 19.0 for p in custom_pts]
        ax.plot(xs_c, ys_c, **kw)
    else:
        ax.plot([6, 134], [5.5, 5.5], **kw)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=300, transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf


def render_cutting_bar_bytes(
    donor_len: int,
    cut_segments,
    rem_mm: int,
    reuse_min_mm: int = 1000,
    is_coil: bool = False,
) -> io.BytesIO:
    """
    Vẽ sơ đồ thanh cắt tỷ lệ có màu (PNG trong suốt) để chèn vào Sheet 4:
      - Đoạn cắt thành phẩm: xanh dương / xanh ngọc xen kẽ kèm kích thước (mm)
      - Đoạn dư lưu kho (>= reuse_min_mm): vàng cam (#F59E0B)
      - Đầu mẩu hao hụt (< reuse_min_mm): đỏ san hô (#EF4444)
    """
    from matplotlib.patches import Rectangle

    fig = plt.figure(figsize=(220 / 72.0, 24 / 72.0), dpi=180)
    ax = fig.add_axes([0.01, 0.08, 0.98, 0.84])
    total_len = max(1, int(donor_len or 0))
    ax.set_xlim(0, total_len)
    ax.set_ylim(0, 1.0)
    ax.axis("off")

    if is_coil:
        ax.add_patch(Rectangle((0, 0.12), total_len, 0.76, facecolor="#0284C7", edgecolor="#0F172A", linewidth=0.8))
        ax.text(
            total_len * 0.5, 0.5, f"Thép cuộn nắn cắt · L = {total_len:,} mm",
            ha="center", va="center", color="#FFFFFF", fontsize=6.5, fontweight="bold",
        )
    else:
        seg_colors = ["#2563EB", "#0D9488", "#4F46E5", "#0284C7", "#059669"]
        cur_x = 0.0
        for idx_s, seg_l in enumerate(cut_segments or []):
            sl = max(0, int(seg_l or 0))
            if sl <= 0:
                continue
            col_c = seg_colors[idx_s % len(seg_colors)]
            ax.add_patch(Rectangle((cur_x, 0.12), sl, 0.76, facecolor=col_c, edgecolor="#FFFFFF", linewidth=0.9))
            ratio = sl / float(total_len)
            if ratio >= 0.11:
                ax.text(cur_x + sl * 0.5, 0.5, f"{sl:,}", ha="center", va="center", color="#FFFFFF", fontsize=6.2, fontweight="bold")
            elif ratio >= 0.065:
                ax.text(cur_x + sl * 0.5, 0.5, f"{sl/1000:.1f}m", ha="center", va="center", color="#FFFFFF", fontsize=5.2, fontweight="bold")
            cur_x += sl

        rem_val = max(0, int(rem_mm or 0))
        if rem_val > 0:
            rem_w = min(rem_val, max(0.0, total_len - cur_x))
            if rem_w > 0:
                is_reuse = rem_val >= int(reuse_min_mm or 1000)
                fc = "#F59E0B" if is_reuse else "#EF4444"
                tc = "#0F172A" if is_reuse else "#FFFFFF"
                ax.add_patch(Rectangle((cur_x, 0.12), rem_w, 0.76, facecolor=fc, edgecolor="#FFFFFF", linewidth=0.9))
                ratio_r = rem_w / float(total_len)
                if ratio_r >= 0.18:
                    lbl_r = f"Dư {rem_val:,}" if is_reuse else f"HH {rem_val:,}"
                    ax.text(cur_x + rem_w * 0.5, 0.5, lbl_r, ha="center", va="center", color=tc, fontsize=5.4, fontweight="bold")
                elif ratio_r >= 0.095:
                    ax.text(cur_x + rem_w * 0.5, 0.5, f"{rem_val:,}", ha="center", va="center", color=tc, fontsize=5.2, fontweight="bold")
                elif ratio_r >= 0.065:
                    ax.text(cur_x + rem_w * 0.5, 0.5, f"{rem_val/1000:.1f}m", ha="center", va="center", color=tc, fontsize=4.6, fontweight="bold")

        ax.add_patch(Rectangle((0, 0.12), total_len, 0.76, facecolor="none", edgecolor="#1E293B", linewidth=0.85))

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=180, transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf


# ==============================================================================
# 3. THUẬT TOÁN TỔ HỢP CẮT - TẬN DỤNG ĐOẠN DƯ, TÁCH THÉP CUỘN & NỐI THÉP > 11.7m
# ==============================================================================
STANDARD_TCVN_DIAS = {6, 8, 10, 12, 14, 16, 18, 20, 22, 25, 28, 32, 36, 40}
SHAPE_CHOICES = [
    "straight", "l_left_up", "l_right_up", "l_left_down", "l_right_down",
    "u_up", "u_down", "c_tie", "crank", "crank_both",
    "hook_135_90", "crank_hook", "u_crank_u", "stirrup",
] + sorted(KATA_SHAPES_LIB.keys()) + sorted(
    KCS_TH_SHAPES_LIB.keys(), key=lambda s: int(re.search(r"\d+", s).group(0))
) + sorted(
    DCE_TK_SHAPES_LIB.keys(),
    key=lambda s: (int(re.search(r"\d+", s).group(0)), s) if re.search(r"\d+", s) else (9999, s),
)


def split_oversize_rebar(L_mm: int, dia_mm: int, stock_mm: int = 11700, splice_mode: str = "lap_40d"):
    """
    Chia thanh dài vượt chiều dài cây gốc `stock_mm` thành các đoạn cắt thực tế.
    - splice_mode == "lap_40d": nối chồng 40d
    - splice_mode == "lap_30d": nối chồng 30d
    - splice_mode == "coupler": nối Coupler (0d)
    - splice_mode == "skip": không đưa vào bảng cắt
    Trả về (list_segments_mm, n_splices, total_lap_added_mm).
    """
    if L_mm <= stock_mm:
        return [L_mm], 0, 0
    if splice_mode == "skip":
        return [], 0, 0

    if splice_mode == "lap_30d":
        lap_mm = int(math.ceil((30 * dia_mm) / 5.0) * 5)
    elif splice_mode == "coupler":
        lap_mm = 0
    else:  # default lap_40d
        lap_mm = int(math.ceil((40 * dia_mm) / 5.0) * 5)

    # Đảm bảo lap_mm luôn nhỏ hơn stock_mm để vòng lặp hội tụ
    lap_mm = min(lap_mm, max(0, stock_mm - 500))
    segs = []
    rem = L_mm
    splices = 0
    while rem > stock_mm:
        segs.append(stock_mm)
        splices += 1
        rem = rem - stock_mm + lap_mm
    if rem > 0:
        segs.append(rem)
    return segs, splices, splices * lap_mm


def optimize_cutting_explicit_sequential_reuse(
    items_by_dia,
    stock_mm: int = 11700,
    reuse_min_mm: int = 1000,
    separate_coil: bool = True,
    coil_max_dia: int = 8,
    coil_waste_pct: float = 1.5,
    splice_mode: str = "lap_40d",
    warehouse_remnants=None,
    warehouse_tracker: dict = None,
):
    summary_rows = []
    pattern_rows = []

    # Chuẩn hóa kho phôi dư đầu vào (nếu có) theo từng đường kính Ø
    wh_by_dia = defaultdict(list)
    for idx_w, w_item in enumerate(warehouse_remnants or []):
        try:
            wd = int(w_item.get("dia", 0) or 0)
            wl = int(w_item.get("len_mm", 0) or 0)
            wq = int(w_item.get("qty", 0) or 0)
            wc = str(w_item.get("code", "") or f"KHO-Ø{wd}-{idx_w+1:02d}").strip()
            ws = str(w_item.get("source", "") or "Kho đợt trước").strip()
            if wd > 0 and wl > 0 and wq > 0:
                wh_by_dia[wd].append({"code": wc, "dia": wd, "len_mm": wl, "qty": wq, "source": ws})
        except Exception:
            continue

    tracker_used = []
    tracker_remaining_old = []
    tracker_new_remnants = []
    processed_dias = set()

    for d_val in sorted(items_by_dia.keys()):
        processed_dias.add(d_val)
        raw_list = items_by_dia[d_val]
        is_coil = bool(separate_coil and d_val <= coil_max_dia)

        # ---- NHÁNH A: THÉP CUỘN (Ø6, Ø8) — NẮN CẮT LIÊN TỤC KHÔNG ÉP CÂY 11.7M ----
        if is_coil:
            # Bảo toàn phôi kho nếu lỡ có mục Ø cuộn
            for w_it in wh_by_dia.get(d_val, []):
                tracker_remaining_old.append(dict(w_it))

            coil_groups = Counter()
            coil_detail_map = defaultdict(list)
            total_coil_bars = 0
            total_coil_m = 0.0
            for L_mm, qty, bcode, sh in raw_list:
                if L_mm <= 0 or qty <= 0:
                    continue
                coil_groups[L_mm] += qty
                coil_detail_map[L_mm].append(f"{qty}×{L_mm:,}[{bcode}:{sh}]")
                total_coil_bars += qty
                total_coil_m += (L_mm * qty) / 1000.0

            coil_stock_m = round(total_coil_m * (1.0 + coil_waste_pct / 100.0), 2)
            coil_scrap_m = round(max(0.0, coil_stock_m - total_coil_m), 2)

            summary_rows.append({
                "dia": d_val,
                "is_coil": True,
                "coil_waste_pct": coil_waste_pct,
                "stock_bars": 0,
                "stock_m": coil_stock_m,
                "warehouse_used_bars": 0,
                "warehouse_used_m": 0.0,
                "finished_m": total_coil_m,
                "finished_bars": total_coil_bars,
                "extra_splice_bars": 0,
                "extra_splice_m": 0.0,
                "reused_offcut_m": 0.0,
                "net_reusable_m": 0.0,
                "net_scrap_m": coil_scrap_m,
            })

            for idx_c, (L_mm, qty_tot) in enumerate(sorted(coil_groups.items(), key=lambda x: (-x[1], -x[0])), start=1):
                pa_id = f"CUỘN-Ø{d_val}-{idx_c:02d}"
                det_str = " + ".join(coil_detail_map[L_mm][:6])
                if len(coil_detail_map[L_mm]) > 6:
                    det_str += f" (+{len(coil_detail_map[L_mm]) - 6} mục)"
                pattern_rows.append({
                    "pa_id": pa_id,
                    "dia": d_val,
                    "is_coil": True,
                    "source_label": f"Thép cuộn Ø{d_val} (nắn cắt liên tục)",
                    "donor_len": L_mm,
                    "n_bars": qty_tot,
                    "pieces_per_bar": 1,
                    "unconsumed_bars": 0,
                    "cut_lengths": f"1×{L_mm:,} (cuộn)",
                    "cut_segments": [L_mm],
                    "cut_detail": det_str,
                    "rem_mm": 0,
                    "is_highlight": False,
                    "is_warehouse_remnant": False,
                    "is_warehouse_input": False,
                    "status": f"Thép cuộn nắn cắt (hao hụt chuẩn {coil_waste_pct:.1f}%)",
                })
            continue

        # ---- NHÁNH B: THÉP CÂY (Ø10+) — ƯU TIÊN KHO PHÔI DƯ -> NỐI > 11.7M -> TỔ HỢP TẬN DỤNG ĐOẠN DƯ ----
        pieces = []
        extra_splice_bars = 0
        extra_splice_m = 0.0
        skipped_bars = 0

        for L_mm, qty, bcode, sh in raw_list:
            if L_mm <= 0 or qty <= 0:
                continue
            if L_mm > stock_mm:
                segs, n_sp, lap_tot = split_oversize_rebar(L_mm, d_val, stock_mm=stock_mm, splice_mode=splice_mode)
                if not segs:
                    skipped_bars += qty
                    continue
                extra_splice_bars += n_sp * qty
                extra_splice_m += (lap_tot * qty) / 1000.0
                sp_tag = "coupler" if splice_mode == "coupler" else ("nối30d" if splice_mode == "lap_30d" else "nối40d")
                for seg_i, seg_l in enumerate(segs, start=1):
                    pieces.extend([(seg_l, bcode, f"{sh}({sp_tag}#{seg_i})")] * qty)
            else:
                pieces.extend([(L_mm, bcode, sh)] * qty)

        pieces.sort(key=lambda x: -x[0])

        # ---- BƯỚC 0: ƯU TIÊN CẮT TỪ KHO PHÔI DƯ TỒN ĐỢT TRƯỚC (BEST-FIT) ----
        wh_bins = []
        for w_it in sorted(wh_by_dia.get(d_val, []), key=lambda x: -x["len_mm"]):
            for _ in range(w_it["qty"]):
                wh_bins.append({
                    "wh_code": w_it["code"],
                    "wh_source": w_it["source"],
                    "donor_len": w_it["len_mm"],
                    "rem": w_it["len_mm"],
                    "cuts": Counter(),
                })

        remaining_pieces = []
        if wh_bins:
            for L_mm, bcode, sh in pieces:
                best_w = -1
                best_w_rem = 10**9
                for idx_wb, wb_item in enumerate(wh_bins):
                    if wb_item["rem"] >= L_mm and (wb_item["rem"] - L_mm) < best_w_rem:
                        best_w_rem = wb_item["rem"] - L_mm
                        best_w = idx_wb
                if best_w >= 0:
                    wh_bins[best_w]["rem"] -= L_mm
                    wh_bins[best_w]["cuts"][(L_mm, bcode, sh)] += 1
                else:
                    remaining_pieces.append((L_mm, bcode, sh))
        else:
            remaining_pieces = pieces

        wh_groups = Counter()
        wh_meta = {}
        unused_wh_counter = Counter()
        used_wh_counter = Counter()
        for wb_item in wh_bins:
            if len(wb_item["cuts"]) > 0:
                sig = tuple((l, bc, s, q) for (l, bc, s), q in sorted(wb_item["cuts"].items(), key=lambda x: (-x[0][0], x[0][1], x[0][2])))
                key = (wb_item["wh_code"], wb_item["donor_len"], sig)
                wh_groups[key] += 1
                wh_meta[key] = (wb_item["rem"], wb_item["wh_source"])
                used_wh_counter[(wb_item["wh_code"], d_val, wb_item["donor_len"], wb_item["wh_source"])] += 1
            else:
                unused_wh_counter[(wb_item["wh_code"], d_val, wb_item["donor_len"], wb_item["wh_source"])] += 1

        for (wc, wd, wl, ws), cnt in sorted(used_wh_counter.items(), key=lambda x: (-x[0][2], x[0][0])):
            tracker_used.append({"code": wc, "dia": wd, "len_mm": wl, "qty": cnt, "source": ws})
        for (wc, wd, wl, ws), cnt in sorted(unused_wh_counter.items(), key=lambda x: (-x[0][2], x[0][0])):
            tracker_remaining_old.append({"code": wc, "dia": wd, "len_mm": wl, "qty": cnt, "source": ws})

        wh_pa_records = []
        for idx_wh, ((wh_code, donor_len, sig), cnt) in enumerate(sorted(wh_groups.items(), key=lambda x: (-x[1], -x[0][1])), start=1):
            final_rem, _ = wh_meta[(wh_code, donor_len, sig)]
            wh_pa_records.append({
                "pa_id": f"KHO-Ø{d_val}-{idx_wh:02d}",
                "dia": d_val,
                "donor_len": donor_len,
                "n_bars": cnt,
                "sig": sig,
                "rem_mm": final_rem,
                "reused_count": 0,
                "child_pas": set(),
                "is_offcut_source": True,
                "is_warehouse_input": True,
                "parent_pa": wh_code,
            })

        # ---- BƯỚC 1 & 2: CẮT PHẦN CÒN LẠI TRÊN CÂY PHÔI MỚI 11.7M + TẬN DỤNG ĐOẠN DƯ NỘI BỘ ----
        primary_pieces = [p for p in remaining_pieces if p[0] > 3000]
        secondary_pieces = [p for p in remaining_pieces if p[0] <= 3000]

        if not primary_pieces and secondary_pieces:
            max_l = secondary_pieces[0][0]
            min_l = secondary_pieces[-1][0]
            if max_l > min_l:
                thresh = (max_l + min_l) / 2.0
                primary_pieces = [p for p in secondary_pieces if p[0] > thresh]
                secondary_pieces = [p for p in secondary_pieces if p[0] <= thresh]

        stage1_bins = []
        for L_mm, bcode, sh in primary_pieces:
            best_idx = -1
            best_rem = stock_mm + 1
            for idx_b, b in enumerate(stage1_bins):
                if b["rem"] >= L_mm and (b["rem"] - L_mm) < best_rem:
                    best_rem = b["rem"] - L_mm
                    best_idx = idx_b
            if best_idx >= 0:
                stage1_bins[best_idx]["rem"] -= L_mm
                stage1_bins[best_idx]["cuts"][(L_mm, bcode, sh)] += 1
            else:
                stage1_bins.append({
                    "donor_len": stock_mm,
                    "rem": stock_mm - L_mm,
                    "cuts": Counter({(L_mm, bcode, sh): 1}),
                })

        s1_groups = Counter()
        s1_rem = {}
        for b in stage1_bins:
            sig = tuple((l, bc, s, q) for (l, bc, s), q in sorted(b["cuts"].items(), key=lambda x: (-x[0][0], x[0][1], x[0][2])))
            s1_groups[sig] += 1
            s1_rem[sig] = b["rem"]

        s1_sorted = sorted(s1_groups.items(), key=lambda x: (-x[1], -sum(k[0] * k[3] for k in x[0])))

        offcut_bins = []
        s1_pa_records = []
        for idx_s1, (sig, cnt) in enumerate(s1_sorted, start=1):
            pa_id = f"Ø{d_val}-{idx_s1:02d}"
            rem_mm = s1_rem[sig]
            rec = {
                "pa_id": pa_id,
                "dia": d_val,
                "donor_len": stock_mm,
                "n_bars": cnt,
                "sig": sig,
                "rem_mm": rem_mm,
                "reused_count": 0,
                "child_pas": set(),
                "is_offcut_source": False,
                "is_warehouse_input": False,
                "parent_pa": None,
            }
            s1_pa_records.append(rec)
            if rem_mm >= reuse_min_mm:
                for _ in range(cnt):
                    offcut_bins.append({
                        "parent_rec": rec,
                        "donor_len": rem_mm,
                        "rem": rem_mm,
                        "cuts": Counter(),
                    })

        new_s2_bins = []
        for L_mm, bcode, sh in secondary_pieces:
            best_o = -1
            best_o_rem = stock_mm + 1
            for idx_o, ob in enumerate(offcut_bins):
                if ob["rem"] >= L_mm and (ob["rem"] - L_mm) < best_o_rem:
                    best_o_rem = ob["rem"] - L_mm
                    best_o = idx_o
            if best_o >= 0:
                offcut_bins[best_o]["rem"] -= L_mm
                offcut_bins[best_o]["cuts"][(L_mm, bcode, sh)] += 1
                continue

            best_n = -1
            best_n_rem = stock_mm + 1
            for idx_n, nb in enumerate(new_s2_bins):
                if nb["rem"] >= L_mm and (nb["rem"] - L_mm) < best_n_rem:
                    best_n_rem = nb["rem"] - L_mm
                    best_n = idx_n
            if best_n >= 0:
                new_s2_bins[best_n]["rem"] -= L_mm
                new_s2_bins[best_n]["cuts"][(L_mm, bcode, sh)] += 1
            else:
                new_s2_bins.append({
                    "donor_len": stock_mm,
                    "rem": stock_mm - L_mm,
                    "cuts": Counter({(L_mm, bcode, sh): 1}),
                })

        used_offcuts = [ob for ob in offcut_bins if len(ob["cuts"]) > 0]
        reuse_groups = Counter()
        reuse_meta = {}
        for ob in used_offcuts:
            sig = tuple((l, bc, s, q) for (l, bc, s), q in sorted(ob["cuts"].items(), key=lambda x: (-x[0][0], x[0][1], x[0][2])))
            key = (ob["parent_rec"]["pa_id"], ob["donor_len"], sig)
            reuse_groups[key] += 1
            reuse_meta[key] = (ob["parent_rec"], ob["rem"])
            ob["parent_rec"]["reused_count"] += 1

        s2_new_groups = Counter()
        s2_new_rem = {}
        for nb in new_s2_bins:
            sig = tuple((l, bc, s, q) for (l, bc, s), q in sorted(nb["cuts"].items(), key=lambda x: (-x[0][0], x[0][1], x[0][2])))
            s2_new_groups[sig] += 1
            s2_new_rem[sig] = nb["rem"]

        next_idx = len(s1_pa_records) + 1
        reuse_pa_records = []
        for (parent_id, donor_len, sig), cnt in sorted(reuse_groups.items(), key=lambda x: (-x[1], -x[0][1])):
            parent_rec, final_rem = reuse_meta[(parent_id, donor_len, sig)]
            pa_id = f"Ø{d_val}-{next_idx:02d}"
            next_idx += 1
            parent_rec["child_pas"].add(pa_id)
            reuse_pa_records.append({
                "pa_id": pa_id,
                "dia": d_val,
                "donor_len": donor_len,
                "n_bars": cnt,
                "sig": sig,
                "rem_mm": final_rem,
                "reused_count": 0,
                "child_pas": set(),
                "is_offcut_source": True,
                "is_warehouse_input": False,
                "parent_pa": parent_id,
            })

        s2_new_records = []
        for sig, cnt in sorted(s2_new_groups.items(), key=lambda x: (-x[1], -sum(k[0] * k[3] for k in x[0]))):
            pa_id = f"Ø{d_val}-{next_idx:02d}"
            next_idx += 1
            s2_new_records.append({
                "pa_id": pa_id,
                "dia": d_val,
                "donor_len": stock_mm,
                "n_bars": cnt,
                "sig": sig,
                "rem_mm": s2_new_rem[sig],
                "reused_count": 0,
                "child_pas": set(),
                "is_offcut_source": False,
                "is_warehouse_input": False,
                "parent_pa": None,
            })

        all_recs = wh_pa_records + s1_pa_records + reuse_pa_records + s2_new_records

        stock_bars_total = sum(r["n_bars"] for r in all_recs if not r["is_offcut_source"])
        stock_m_new = stock_bars_total * stock_mm / 1000.0
        warehouse_used_bars = sum(r["n_bars"] for r in wh_pa_records)
        warehouse_used_m = sum(r["donor_len"] * r["n_bars"] for r in wh_pa_records) / 1000.0
        stock_m_total = stock_m_new + warehouse_used_m
        finished_m_total = sum(sum(l * q for l, _, _, q in r["sig"]) * r["n_bars"] for r in all_recs) / 1000.0
        finished_bars_total = sum(sum(q for _, _, _, q in r["sig"]) * r["n_bars"] for r in all_recs)
        reused_internal_m = sum(sum(l * q for l, _, _, q in r["sig"]) * r["n_bars"] for r in reuse_pa_records) / 1000.0
        reused_wh_finished_m = sum(sum(l * q for l, _, _, q in r["sig"]) * r["n_bars"] for r in wh_pa_records) / 1000.0
        reused_offcut_m_total = reused_internal_m + reused_wh_finished_m

        net_reusable_m = 0.0
        net_scrap_m = 0.0
        for r in all_recs:
            unconsumed_bars = r["n_bars"] - r["reused_count"]
            if unconsumed_bars > 0:
                if r["rem_mm"] >= reuse_min_mm:
                    net_reusable_m += unconsumed_bars * r["rem_mm"] / 1000.0
                else:
                    net_scrap_m += unconsumed_bars * r["rem_mm"] / 1000.0

        summary_rows.append({
            "dia": d_val,
            "is_coil": False,
            "coil_waste_pct": 0.0,
            "stock_bars": stock_bars_total,
            "stock_m": stock_m_total,
            "warehouse_used_bars": warehouse_used_bars,
            "warehouse_used_m": warehouse_used_m,
            "finished_m": finished_m_total,
            "finished_bars": finished_bars_total,
            "extra_splice_bars": extra_splice_bars - skipped_bars,
            "extra_splice_m": extra_splice_m,
            "reused_offcut_m": reused_offcut_m_total,
            "net_reusable_m": net_reusable_m,
            "net_scrap_m": net_scrap_m,
        })

        for r in all_recs:
            cut_lengths_str = " + ".join(f"{q}×{l:,}" if q > 1 else f"{l:,}" for l, _, _, q in r["sig"])
            cut_segments = []
            for l, _, _, q in r["sig"]:
                cut_segments.extend([l] * q)
            cut_detail_str = " + ".join(f"{q}×{l:,}[{bc}:{s}]" if q > 1 else f"{l:,}[{bc}:{s}]" for l, bc, s, q in r["sig"])
            pieces_per_bar = sum(q for _, _, _, q in r["sig"])

            if r.get("is_warehouse_input"):
                source_label = f"Kho phôi tồn {r['parent_pa']} ({r['donor_len']:,}mm)"
            elif r["is_offcut_source"]:
                source_label = f"Phôi dư {r['parent_pa']} ({r['donor_len']:,}mm)"
            else:
                source_label = f"Cây gốc {stock_mm:,}mm"

            if r.get("is_warehouse_input"):
                if r["rem_mm"] >= reuse_min_mm:
                    status = f"Cắt từ Kho cũ {r['parent_pa']} (dư lại {r['rem_mm']:,}mm -> lưu kho tiếp)"
                elif r["rem_mm"] == 0:
                    status = f"Cắt hết 100% từ Kho cũ {r['parent_pa']}"
                else:
                    status = f"Cắt từ Kho cũ {r['parent_pa']} (đầu mẩu {r['rem_mm']:,}mm)"
            elif r["reused_count"] > 0:
                children_str = ", ".join(sorted(r["child_pas"]))
                if r["reused_count"] == r["n_bars"]:
                    status = f"Đã tận dụng toàn bộ {r['reused_count']} đoạn dư -> {children_str}"
                else:
                    status = f"Đã tận dụng {r['reused_count']}/{r['n_bars']} đoạn dư -> {children_str}"
            elif r["is_offcut_source"]:
                status = f"Tận dụng từ {r['parent_pa']} (dư cuối {r['rem_mm']:,}mm)"
            elif r["rem_mm"] >= reuse_min_mm:
                status = f"Dư {r['rem_mm']:,}mm ≥ {reuse_min_mm:,}mm -> Lưu kho tận dụng tiếp"
            elif r["rem_mm"] == 0:
                status = "Cắt hết 100% (dư 0mm)"
            else:
                status = f"Đầu mẩu hao hụt (< {reuse_min_mm:,}mm)"

            unconsumed_bars = r["n_bars"] - r["reused_count"]
            is_wh_rem = (unconsumed_bars > 0 and r["rem_mm"] >= reuse_min_mm)
            if is_wh_rem:
                tracker_new_remnants.append({
                    "code": f"PD-{r['pa_id']}",
                    "dia": d_val,
                    "len_mm": r["rem_mm"],
                    "qty": unconsumed_bars,
                    "source": f"Dư từ {r['pa_id']} ({cut_lengths_str})",
                })

            pattern_rows.append({
                "pa_id": r["pa_id"],
                "dia": d_val,
                "is_coil": False,
                "source_label": source_label,
                "donor_len": r["donor_len"],
                "n_bars": r["n_bars"],
                "pieces_per_bar": pieces_per_bar,
                "unconsumed_bars": unconsumed_bars,
                "cut_lengths": cut_lengths_str,
                "cut_segments": cut_segments,
                "cut_detail": cut_detail_str,
                "rem_mm": r["rem_mm"],
                "is_highlight": (r["reused_count"] > 0 or r["is_offcut_source"] or r["rem_mm"] >= reuse_min_mm),
                "is_warehouse_remnant": is_wh_rem,
                "is_warehouse_input": bool(r.get("is_warehouse_input")),
                "status": status,
            })

    # Bảo toàn phôi kho của các đường kính Ø không xuất hiện trong đợt cắt này
    for wd, w_list in sorted(wh_by_dia.items()):
        if wd not in processed_dias:
            for w_it in w_list:
                tracker_remaining_old.append(dict(w_it))

    if isinstance(warehouse_tracker, dict):
        warehouse_tracker.clear()
        warehouse_tracker["used"] = tracker_used
        warehouse_tracker["remaining_old"] = tracker_remaining_old
        warehouse_tracker["new_remnants"] = tracker_new_remnants
        warehouse_tracker["merged_next"] = _merge_warehouse_items(tracker_remaining_old + tracker_new_remnants)
        warehouse_tracker["reuse_min_mm"] = reuse_min_mm

    return summary_rows, pattern_rows


def _merge_warehouse_items(items: list) -> list:
    """Gộp các phôi dư cùng (Ø, chiều dài mm) để kho gọn gàng khi lưu qua nhiều đợt."""
    merged = {}
    order = []
    for it in items or []:
        try:
            d_v = int(it.get("dia", 0) or 0)
            l_v = int(it.get("len_mm", 0) or 0)
            q_v = int(it.get("qty", 0) or 0)
            if d_v <= 0 or l_v <= 0 or q_v <= 0:
                continue
            code = str(it.get("code", "") or f"PD-Ø{d_v}").strip()
            src = str(it.get("source", "") or "").strip()
            key = (d_v, l_v)
            if key not in merged:
                merged[key] = {"code": code, "dia": d_v, "len_mm": l_v, "qty": q_v, "source": src}
                order.append(key)
            else:
                merged[key]["qty"] += q_v
                if src and src not in merged[key]["source"]:
                    merged[key]["source"] = (merged[key]["source"] + "; " + src).strip("; ")[:120]
        except Exception:
            continue
    res = [merged[k] for k in order]
    res.sort(key=lambda x: (x["dia"], -x["len_mm"]))
    return res


# ==============================================================================
# 3B. TIỆN ÍCH QS NÂNG CAO: CẢNH BÁO TỰ ĐỘNG, NHẬP EXCEL, ZOOM AUTOCAD, SO SÁNH REV
# ==============================================================================
def detect_rebar_warnings(components, stock_mm: int = 11700):
    """
    Quét tự động toàn bộ bảng thép (không tốn token AI) để phát hiện:
      - L <= 0 hoặc Ø ngoài chuẩn TCVN (mức 'err')
      - Trùng số hiệu (SH) trong cùng cấu kiện nhưng lệch Ø hoặc L (mức 'err')
      - L > stock_mm (mức 'warn' - cần nối chồng/coupler)
      - Tọa độ (X, Y) = (0, 0) (mức 'warn' - chưa có tọa độ zoom CAD)
    Trả về dict: {(comp_idx, item_idx): (level, msg_str)} với level in ("err", "warn").
    """
    warnings_map = {}
    for c_idx, comp in enumerate(components or []):
        sh_specs = defaultdict(set)
        for it in comp.get("items", []):
            sh_k = str(it.get("sh", "")).strip().upper()
            if sh_k:
                sh_specs[sh_k].add((int(it.get("dia", 0) or 0), int(it.get("L", 0) or 0)))

        for i_idx, it in enumerate(comp.get("items", [])):
            errs = []
            warns = []
            dia = int(it.get("dia", 0) or 0)
            L_mm = int(it.get("L", 0) or 0)
            x_v = float(it.get("x", 0.0) or 0.0)
            y_v = float(it.get("y", 0.0) or 0.0)
            sh_k = str(it.get("sh", "")).strip().upper()

            if L_mm <= 0:
                errs.append("L≤0")
            if dia not in STANDARD_TCVN_DIAS:
                errs.append(f"Ø{dia} lạ")
            if sh_k and len(sh_specs[sh_k]) > 1:
                errs.append("Trùng SH lệch Ø/L")
            if L_mm > stock_mm and dia > 8:
                warns.append(f"L>{stock_mm:,} (cần nối)")
            if abs(x_v) < 1e-6 and abs(y_v) < 1e-6:
                warns.append("Thiếu tọa độ")

            if errs:
                warnings_map[(c_idx, i_idx)] = ("err", "; ".join(errs + warns))
            elif warns:
                warnings_map[(c_idx, i_idx)] = ("warn", "; ".join(warns))
    return warnings_map


def parse_dims_string(dims_str: str, fallback_L: int = 0):
    """Chuyển chuỗi 'D=350 + F=6720 + H=350' hoặc '350+6720+350' về dict {'D':350,...}."""
    s = (dims_str or "").strip()
    if not s:
        return {"F": fallback_L} if fallback_L > 0 else {}
    pairs = re.findall(r"([DEFGH])\s*=\s*(\d+)", s.upper())
    if pairs:
        return {k: int(v) for k, v in pairs if int(v) > 0}
    nums = [int(x) for x in re.findall(r"\d+", s) if int(x) > 0]
    if not nums:
        return {"F": fallback_L} if fallback_L > 0 else {}
    if len(nums) == 1:
        return {"F": nums[0]}
    if len(nums) == 2:
        return {"D": nums[0], "F": nums[1]}
    if len(nums) == 3:
        return {"D": nums[0], "F": nums[1], "H": nums[2]}
    if len(nums) == 4:
        return {"D": nums[0], "E": nums[1], "G": nums[2], "H": nums[3]}
    return {k: v for k, v in zip(["D", "E", "F", "G", "H"], nums[:5])}


def calc_length_from_dims(stype: str, dims: dict, fallback_L: int = 0) -> int:
    if not dims:
        return fallback_L
    if stype == "stirrup":
        d_v = int(dims.get("D", 0) or 0)
        e_v = int(dims.get("E", 0) or 0)
        g_v = int(dims.get("G", 0) or 0)
        h_v = int(dims.get("H", 0) or 0)
        calc = 2 * (d_v + e_v) + g_v + h_v
        return calc if calc > 0 else fallback_L
    calc = sum(int(v or 0) for v in dims.values())
    return calc if calc > 0 else fallback_L


def import_excel_components(xlsx_path: str):
    """
    Nạp ngược file Excel thống kê thép (.xlsx) để kiểm tra và chạy lại tổ hợp cắt.
    Hỗ trợ trực tiếp file xuất từ app này (sheet `Thong ke thep`) hoặc bảng Excel QS phổ biến.
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["Thong ke thep"] if "Thong ke thep" in wb.sheetnames else wb.active

    def _to_int(v, default=0):
        if v is None:
            return default
        if isinstance(v, (int, float)):
            return int(round(v))
        m = re.search(r"-?\d+(?:\.\d+)?", str(v).replace(",", ""))
        return int(round(float(m.group(0)))) if m else default

    def _to_float(v, default=0.0):
        if v is None:
            return default
        if isinstance(v, (int, float)):
            return float(v)
        m = re.search(r"-?\d+(?:\.\d+)?", str(v).replace(",", ""))
        return float(m.group(0)) if m else default

    # Nhận diện mẫu chuẩn của app (`Thong ke thep`: A4='Cấu kiện', I4='Đường kính', J4='Chiều dài')
    a4 = str(ws["A4"].value or "").strip().lower()
    i4 = str(ws["I4"].value or "").strip().lower()
    is_app_template = ("cấu kiện" in a4 or "cau kien" in a4) and ("đường" in i4 or "duong" in i4 or "ø" in i4)

    grouped = {}
    order_keys = []

    if is_app_template:
        last_comp = ""
        last_beam = ""
        for r in range(6, ws.max_row + 1):
            a_val = str(ws.cell(r, 1).value or "").strip()
            if a_val.upper().startswith("TỔNG CỘNG") or a_val.upper().startswith("TONG CONG"):
                break
            b_val = str(ws.cell(r, 2).value or "").strip()
            sh_val = str(ws.cell(r, 3).value or "").strip()
            dia_val = _to_int(ws.cell(r, 9).value, 0)
            if not sh_val and dia_val <= 0:
                continue
            if a_val:
                last_comp = a_val
            if b_val:
                last_beam = b_val
            comp_name = last_comp or os.path.splitext(os.path.basename(xlsx_path))[0]
            beam_code = last_beam or comp_name.split("(")[0].strip()

            dims = {}
            for col_i, let in zip(range(4, 9), ["D", "E", "F", "G", "H"]):
                dv = _to_int(ws.cell(r, col_i).value, 0)
                if dv > 0:
                    dims[let] = dv

            note_val = str(ws.cell(r, 16).value or "").strip()
            is_stir = ("đai kín" in note_val.lower() or "dai kin" in note_val.lower() or "stirrup" in note_val.lower()
                       or (set(dims.keys()) == {"D", "E", "G", "H"}))
            stype = "stirrup" if is_stir else (
                "u_up" if set(dims.keys()) == {"D", "F", "H"} else (
                    "l_left_up" if set(dims.keys()) == {"D", "F"} else (
                        "l_right_up" if set(dims.keys()) == {"F", "H"} else "straight"
                    )
                )
            )
            L_val = _to_int(ws.cell(r, 10).value, 0)
            if L_val <= 0:
                L_val = calc_length_from_dims(stype, dims, 0)
            if not dims and L_val > 0:
                dims = {"F": L_val}

            sl_ck = max(1, _to_int(ws.cell(r, 11).value, 1))
            cnt_1ck = max(1, _to_int(ws.cell(r, 12).value, 1))
            x_v = _to_float(ws.cell(r, 17).value, 0.0)
            y_v = _to_float(ws.cell(r, 18).value, 0.0)

            gkey = (comp_name, sl_ck)
            if gkey not in grouped:
                grouped[gkey] = {"disp_name": comp_name, "beam_code": beam_code, "sl": sl_ck, "items": []}
                order_keys.append(gkey)
            grouped[gkey]["items"].append({
                "sh": sh_val or str(len(grouped[gkey]["items"]) + 1),
                "dia": dia_val,
                "L": L_val,
                "cnt_per_ck": cnt_1ck,
                "stype": stype,
                "dims": dims,
                "vmap": {"E": "bottom", "G": "top"} if stype == "stirrup" else {"F": "top"},
                "note": note_val or "[Nhập Excel]",
                "x": x_v,
                "y": y_v,
            })
    else:
        # Tự dò dòng tiêu đề trong bảng Excel QS tổng quát
        hdr_row = 1
        col_map = {}
        for r in range(1, min(15, ws.max_row + 1)):
            row_txts = [str(ws.cell(r, c).value or "").strip().lower() for c in range(1, min(25, ws.max_column + 1))]
            joined = " | ".join(row_txts)
            if ("đường kính" in joined or "duong kinh" in joined or "ø" in joined) and ("chiều dài" in joined or "chieu dai" in joined or "l (mm)" in joined):
                hdr_row = r
                for c_idx, tx in enumerate(row_txts, start=1):
                    if "cấu kiện" in tx or "cau kien" in tx:
                        col_map.setdefault("comp", c_idx)
                    elif "nhóm" in tx or "nhom" in tx or "tên dầm" in tx:
                        col_map.setdefault("beam", c_idx)
                    elif "số hiệu" in tx or "so hieu" in tx or tx == "sh":
                        col_map.setdefault("sh", c_idx)
                    elif "đường kính" in tx or "duong kinh" in tx or tx in ("ø", "dk", "phi"):
                        col_map.setdefault("dia", c_idx)
                    elif ("chiều dài" in tx or "chieu dai" in tx or "l (mm)" in tx) and "tổng" not in tx and "tong" not in tx:
                        col_map.setdefault("L", c_idx)
                    elif "sl ck" in tx or "số cấu kiện" in tx or "so cau kien" in tx:
                        col_map.setdefault("sl_ck", c_idx)
                    elif "sl 1 ck" in tx or "một ck" in tx or "mot ck" in tx or "sl/ck" in tx:
                        col_map.setdefault("cnt", c_idx)
                    elif "ghi chú" in tx or "ghi chu" in tx:
                        col_map.setdefault("note", c_idx)
                    elif tx in ("x", "tọa độ x", "toa do x"):
                        col_map.setdefault("x", c_idx)
                    elif tx in ("y", "tọa độ y", "toa do y"):
                        col_map.setdefault("y", c_idx)
                break

        if "dia" not in col_map or "L" not in col_map:
            raise ValueError("Không nhận diện được cột Đường kính (Ø) và Chiều dài (L) trong file Excel.")

        last_comp = os.path.splitext(os.path.basename(xlsx_path))[0]
        for r in range(hdr_row + 1, ws.max_row + 1):
            c_txt = str(ws.cell(r, col_map["comp"]).value or "").strip() if "comp" in col_map else ""
            if c_txt.upper().startswith("TỔNG") or c_txt.upper().startswith("TONG"):
                break
            dia_val = _to_int(ws.cell(r, col_map["dia"]).value, 0)
            L_val = _to_int(ws.cell(r, col_map["L"]).value, 0)
            if dia_val <= 0 or L_val <= 0:
                continue
            if c_txt:
                last_comp = c_txt
            b_code = (str(ws.cell(r, col_map["beam"]).value or "").strip() if "beam" in col_map else "") or last_comp.split("(")[0].strip()
            sh_val = str(ws.cell(r, col_map["sh"]).value or "").strip() if "sh" in col_map else str(r - hdr_row)
            sl_ck = max(1, _to_int(ws.cell(r, col_map["sl_ck"]).value, 1)) if "sl_ck" in col_map else 1
            cnt_1ck = max(1, _to_int(ws.cell(r, col_map["cnt"]).value, 1)) if "cnt" in col_map else 1
            note_val = str(ws.cell(r, col_map["note"]).value or "").strip() if "note" in col_map else "[Nhập Excel]"
            x_v = _to_float(ws.cell(r, col_map["x"]).value, 0.0) if "x" in col_map else 0.0
            y_v = _to_float(ws.cell(r, col_map["y"]).value, 0.0) if "y" in col_map else 0.0

            gkey = (last_comp, sl_ck)
            if gkey not in grouped:
                grouped[gkey] = {"disp_name": last_comp, "beam_code": b_code, "sl": sl_ck, "items": []}
                order_keys.append(gkey)
            grouped[gkey]["items"].append({
                "sh": sh_val or "1",
                "dia": dia_val,
                "L": L_val,
                "cnt_per_ck": cnt_1ck,
                "stype": "straight",
                "dims": {"F": L_val},
                "vmap": {"F": "top"},
                "note": note_val,
                "x": x_v,
                "y": y_v,
            })

    return [grouped[k] for k in order_keys if grouped[k]["items"]]


def zoom_autocad_live(x: float, y: float, zoom_h: float = 1750.0):
    """
    Kết nối trực tiếp AutoCAD đang mở trên Windows (COM/ActiveX qua pywin32 hoặc PowerShell)
    để phóng tới đúng tọa độ (x, y). Nếu không có AutoCAD đang mở, trả về False để fallback clipboard.
    """
    cmd_str = f"_ZOOM _C {x:.1f},{y:.1f} {zoom_h:.0f} "
    if not sys.platform.startswith("win"):
        return False, "Hệ điều hành không phải Windows — đã copy lệnh Zoom vào clipboard."

    # Cách 1: Dùng pywin32 nếu có cài sẵn
    try:
        import win32com.client  # type: ignore
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
        acad.Visible = True
        doc = acad.ActiveDocument
        doc.SendCommand(cmd_str)
        return True, f"Đã Zoom thẳng AutoCAD tới ({x:.1f}, {y:.1f}) qua COM!"
    except Exception:
        pass

    # Cách 2: PowerShell COM ActiveX (không cần cài thêm thư viện ngoài trên Windows)
    ps_script = (
        "$ErrorActionPreference='Stop';"
        "$acad=[Runtime.InteropServices.Marshal]::GetActiveObject('AutoCAD.Application');"
        "$acad.Visible=$true;"
        f"$acad.ActiveDocument.SendCommand('{cmd_str}');"
    )
    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps_script],
            capture_output=True, text=True, timeout=6
        )
        if res.returncode == 0:
            return True, f"Đã Zoom thẳng AutoCAD tới ({x:.1f}, {y:.1f})!"
        return False, "Chưa phát hiện cửa sổ AutoCAD đang mở — đã copy lệnh Zoom vào clipboard."
    except Exception:
        return False, "Không kết nối được AutoCAD Live — đã copy lệnh Zoom vào clipboard."


def compare_rebar_revisions(old_components, new_components):
    """
    So sánh khối lượng cốt thép giữa 2 phiên bản bản vẽ (Rev cũ vs Rev mới)
    theo từng Cấu kiện và theo từng Đường kính Ø.
    """
    def _agg(comps):
        by_ck = defaultdict(lambda: {"bars": 0, "m": 0.0, "kg": 0.0})
        by_dia = defaultdict(lambda: {"bars": 0, "m": 0.0, "kg": 0.0})
        for c in comps or []:
            ck_key = str(c.get("beam_code") or c.get("disp_name") or "").strip()
            sl_ck = int(c.get("sl", 1) or 1)
            for it in c.get("items", []):
                dia = int(it.get("dia", 0) or 0)
                L_mm = int(it.get("L", 0) or 0)
                cnt = int(it.get("cnt_per_ck", 1) or 1)
                bars = sl_ck * cnt
                m_val = L_mm * bars / 1000.0
                kg_val = m_val * (math.pi * (dia ** 2) / 4.0 * 0.00785)
                by_ck[ck_key]["bars"] += bars
                by_ck[ck_key]["m"] += m_val
                by_ck[ck_key]["kg"] += kg_val
                by_dia[dia]["bars"] += bars
                by_dia[dia]["m"] += m_val
                by_dia[dia]["kg"] += kg_val
        return by_ck, by_dia

    old_ck, old_dia = _agg(old_components)
    new_ck, new_dia = _agg(new_components)

    ck_rows = []
    for ck in sorted(set(old_ck.keys()) | set(new_ck.keys())):
        o = old_ck.get(ck, {"bars": 0, "m": 0.0, "kg": 0.0})
        n = new_ck.get(ck, {"bars": 0, "m": 0.0, "kg": 0.0})
        d_bars = n["bars"] - o["bars"]
        d_m = n["m"] - o["m"]
        d_kg = n["kg"] - o["kg"]
        pct = (d_kg / o["kg"] * 100.0) if o["kg"] > 1e-6 else (100.0 if n["kg"] > 1e-6 else 0.0)
        if o["kg"] == 0 and n["kg"] > 0:
            st = "Mới thêm"
        elif n["kg"] == 0 and o["kg"] > 0:
            st = "Đã xóa"
        elif abs(d_kg) < 0.01:
            st = "Không đổi"
        elif d_kg > 0:
            st = "Tăng KL"
        else:
            st = "Giảm KL"
        ck_rows.append({
            "ck": ck,
            "old_bars": o["bars"], "new_bars": n["bars"], "diff_bars": d_bars,
            "old_m": round(o["m"], 2), "new_m": round(n["m"], 2), "diff_m": round(d_m, 2),
            "old_kg": round(o["kg"], 2), "new_kg": round(n["kg"], 2), "diff_kg": round(d_kg, 2),
            "pct": round(pct, 1), "status": st,
        })

    dia_rows = []
    for d_val in sorted(set(old_dia.keys()) | set(new_dia.keys())):
        o = old_dia.get(d_val, {"bars": 0, "m": 0.0, "kg": 0.0})
        n = new_dia.get(d_val, {"bars": 0, "m": 0.0, "kg": 0.0})
        d_kg = n["kg"] - o["kg"]
        pct = (d_kg / o["kg"] * 100.0) if o["kg"] > 1e-6 else (100.0 if n["kg"] > 1e-6 else 0.0)
        dia_rows.append({
            "dia": d_val,
            "old_bars": o["bars"], "new_bars": n["bars"], "diff_bars": n["bars"] - o["bars"],
            "old_m": round(o["m"], 2), "new_m": round(n["m"], 2), "diff_m": round(n["m"] - o["m"], 2),
            "old_kg": round(o["kg"], 2), "new_kg": round(n["kg"], 2), "diff_kg": round(d_kg, 2),
            "pct": round(pct, 1),
        })
    return ck_rows, dia_rows


def export_rev_comparison_xlsx(old_comps, new_comps, old_label: str, new_label: str, out_xlsx: str):
    ck_rows, dia_rows = compare_rebar_revisions(old_comps, new_comps)
    wb = openpyxl.Workbook()
    ws_ck = wb.active
    ws_ck.title = "So sanh Cau kien"
    ws_dia = wb.create_sheet("So sanh Duong kinh")

    FONT_NAME = "Times New Roman"
    navy = PatternFill("solid", fgColor="1B365D")
    tot_f = PatternFill("solid", fgColor="E2E8F0")
    inc_f = PatternFill("solid", fgColor="FEF3C7")
    dec_f = PatternFill("solid", fgColor="DCFCE7")
    f_title = Font(name=FONT_NAME, size=13, bold=True, color="1B365D")
    f_hdr = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
    f_data = Font(name=FONT_NAME, size=10, color="0F172A")
    f_tot = Font(name=FONT_NAME, size=10, bold=True, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    brd = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Sheet 1: So sánh Cấu kiện
    ws_ck.merge_cells("A1:K1")
    ws_ck["A1"] = f"BÁO CÁO SO SÁNH KHỐI LƯỢNG THÉP (REV CŨ vs REV MỚI)"
    ws_ck["A1"].font = f_title
    ws_ck.merge_cells("A2:K2")
    ws_ck["A2"] = f"Rev cũ: {os.path.basename(old_label)}  |  Rev mới: {os.path.basename(new_label)}"
    ws_ck["A2"].font = Font(name=FONT_NAME, size=10, italic=True, color="334155")

    hdrs = ["STT", "Cấu kiện", "SL thanh cũ", "SL thanh mới", "Δ Thanh", "Dài cũ (m)", "Dài mới (m)", "KL cũ (kg)", "KL mới (kg)", "Δ KL (kg)", "Trạng thái"]
    ws_ck.row_dimensions[4].height = 24
    for ci, ht in enumerate(hdrs, 1):
        c = ws_ck.cell(4, ci, ht)
        c.font, c.fill, c.border = f_hdr, navy, brd
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    r_start = 5
    for idx_r, row in enumerate(ck_rows, start=1):
        r = r_start + idx_r - 1
        ws_ck.cell(r, 1, idx_r)
        ws_ck.cell(r, 2, row["ck"])
        ws_ck.cell(r, 3, row["old_bars"]).number_format = "#,##0"
        ws_ck.cell(r, 4, row["new_bars"]).number_format = "#,##0"
        ws_ck.cell(r, 5, f"=D{r}-C{r}").number_format = "+#,##0;-#,##0;0"
        ws_ck.cell(r, 6, row["old_m"]).number_format = "#,##0.00"
        ws_ck.cell(r, 7, row["new_m"]).number_format = "#,##0.00"
        ws_ck.cell(r, 8, row["old_kg"]).number_format = "#,##0.00"
        ws_ck.cell(r, 9, row["new_kg"]).number_format = "#,##0.00"
        ws_ck.cell(r, 10, f"=I{r}-H{r}").number_format = "+#,##0.00;-#,##0.00;0.00"
        ws_ck.cell(r, 11, row["status"])
        row_fill = inc_f if row["diff_kg"] > 0.01 else (dec_f if row["diff_kg"] < -0.01 else None)
        for ci in range(1, 12):
            cell = ws_ck.cell(r, ci)
            cell.font, cell.border = f_data, brd
            if row_fill:
                cell.fill = row_fill
            cell.alignment = Alignment(horizontal="left" if ci == 2 else ("right" if ci >= 3 and ci <= 10 else "center"), vertical="center")

    r_end = max(r_start, r_start + len(ck_rows) - 1)
    r_tot = r_end + 1
    ws_ck.merge_cells(f"A{r_tot}:B{r_tot}")
    ws_ck[f"A{r_tot}"] = "TỔNG CỘNG"
    for ci, fmt in [(3, "#,##0"), (4, "#,##0"), (5, "+#,##0;-#,##0;0"), (6, "#,##0.00"), (7, "#,##0.00"), (8, "#,##0.00"), (9, "#,##0.00"), (10, "+#,##0.00;-#,##0.00;0.00")]:
        cl = get_column_letter(ci)
        ws_ck[f"{cl}{r_tot}"] = f"=SUM({cl}{r_start}:{cl}{r_end})"
        ws_ck[f"{cl}{r_tot}"].number_format = fmt
    for ci in range(1, 12):
        cell = ws_ck.cell(r_tot, ci)
        cell.font, cell.fill, cell.border = f_tot, tot_f, brd
    for ci, wv in enumerate([7, 24, 13, 13, 12, 14, 14, 15, 15, 15, 14], 1):
        ws_ck.column_dimensions[get_column_letter(ci)].width = wv

    # Sheet 2: So sánh Đường kính + Biểu đồ
    ws_dia.merge_cells("A1:I1")
    ws_dia["A1"] = "SO SÁNH TỔNG KHỐI LƯỢNG THEO ĐƯỜNG KÍNH Ø (REV CŨ vs REV MỚI)"
    ws_dia["A1"].font = f_title
    d_hdrs = ["Đường kính Ø (mm)", "SL thanh cũ", "SL thanh mới", "Δ Thanh", "Dài cũ (m)", "Dài mới (m)", "KL cũ (kg)", "KL mới (kg)", "Δ KL (kg)"]
    ws_dia.row_dimensions[3].height = 24
    for ci, ht in enumerate(d_hdrs, 1):
        c = ws_dia.cell(3, ci, ht)
        c.font, c.fill, c.border = f_hdr, navy, brd
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    d_start = 4
    for idx_d, dr in enumerate(dia_rows):
        r = d_start + idx_d
        ws_dia.cell(r, 1, dr["dia"]).number_format = "0"
        ws_dia.cell(r, 2, dr["old_bars"]).number_format = "#,##0"
        ws_dia.cell(r, 3, dr["new_bars"]).number_format = "#,##0"
        ws_dia.cell(r, 4, f"=C{r}-B{r}").number_format = "+#,##0;-#,##0;0"
        ws_dia.cell(r, 5, dr["old_m"]).number_format = "#,##0.00"
        ws_dia.cell(r, 6, dr["new_m"]).number_format = "#,##0.00"
        ws_dia.cell(r, 7, dr["old_kg"]).number_format = "#,##0.00"
        ws_dia.cell(r, 8, dr["new_kg"]).number_format = "#,##0.00"
        ws_dia.cell(r, 9, f"=H{r}-G{r}").number_format = "+#,##0.00;-#,##0.00;0.00"
        for ci in range(1, 10):
            cell = ws_dia.cell(r, ci)
            cell.font, cell.border = f_data, brd
            cell.alignment = Alignment(horizontal="center" if ci == 1 else "right", vertical="center")

    d_end = max(d_start, d_start + len(dia_rows) - 1)
    d_tot = d_end + 1
    ws_dia.cell(d_tot, 1, "TỔNG")
    for ci, fmt in [(2, "#,##0"), (3, "#,##0"), (4, "+#,##0;-#,##0;0"), (5, "#,##0.00"), (6, "#,##0.00"), (7, "#,##0.00"), (8, "#,##0.00"), (9, "+#,##0.00;-#,##0.00;0.00")]:
        cl = get_column_letter(ci)
        ws_dia[f"{cl}{d_tot}"] = f"=SUM({cl}{d_start}:{cl}{d_end})"
        ws_dia[f"{cl}{d_tot}"].number_format = fmt
    for ci in range(1, 10):
        cell = ws_dia.cell(d_tot, ci)
        cell.font, cell.fill, cell.border = f_tot, tot_f, brd
    for ci, wv in enumerate([16, 13, 13, 12, 14, 14, 15, 15, 15], 1):
        ws_dia.column_dimensions[get_column_letter(ci)].width = wv

    if dia_rows:
        ch = BarChart()
        ch.type = "col"
        ch.style = 10
        ch.title = "So sánh khối lượng thép Rev cũ vs Rev mới theo đường kính (kg)"
        ch.y_axis.title = "Trọng lượng (kg)"
        ch.x_axis.title = "Ø (mm)"
        ch.add_data(Reference(ws_dia, min_col=7, max_col=8, min_row=3, max_row=d_end), titles_from_data=True)
        ch.set_categories(Reference(ws_dia, min_col=1, min_row=d_start, max_row=d_end))
        ch.width = 22.0
        ch.height = 9.0
        ws_dia.add_chart(ch, f"A{d_tot + 2}")

    wb.save(out_xlsx)
    return out_xlsx


# ==============================================================================
# 2G. ĐỌC & SOÁT LỖI ONLINE BẰNG GEMINI API KEY (XOAY VÒNG MULTI-KEY + GỢI Ý SỬA 1 CHẠM)
# ==============================================================================
DEFAULT_GEMINI_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
    "gemini-3.0-flash",
    "gemini-3.0-pro",
    "gemini-2.5-flash-lite",
    "gemini-2.5-pro",
]


def _get_ai_config_path() -> str:
    base = os.path.dirname(os.path.abspath(sys.argv[0] if getattr(sys, "frozen", False) else __file__))
    return os.path.join(base, "ai_config.json")


def _normalize_key_list(primary_key: str, extra_keys=None):
    out = []
    raw_items = [primary_key or ""]
    if isinstance(extra_keys, str):
        raw_items.extend(re.split(r"[\r\n,;]+", extra_keys))
    elif isinstance(extra_keys, list):
        for ek in extra_keys:
            raw_items.extend(re.split(r"[\r\n,;]+", str(ek or "")))
    for k in raw_items:
        ks = k.strip()
        if ks and ks not in out:
            out.append(ks)
    return out


def load_ai_config() -> dict:
    import json
    env_k = os.environ.get("GEMINI_API_KEY", "").strip()
    cfg = {
        "provider": "gemini",
        "api_key": env_k,
        "api_keys": [env_k] if env_k else [],
        "model": "gemini-3.0-flash",
        "thinking_level": "high",
        "models_cache": list(DEFAULT_GEMINI_MODELS),
        "openai_api_key": os.environ.get("OPENAI_API_KEY", "").strip(),
        "openai_model": "gpt-4o-mini",
        "claude_api_key": os.environ.get("ANTHROPIC_API_KEY", "").strip(),
        "claude_model": "claude-sonnet-4-5-20250929",
        "mode": "offline",
        "fast_mode": True,
        "extra_prompt": "Kiểm tra thật kỹ nhé",
    }
    p = _get_ai_config_path()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                for k in cfg:
                    if k in saved and saved[k] is not None:
                        cfg[k] = saved[k]
        except Exception:
            pass
    if cfg.get("provider") not in ("gemini", "openai", "claude"):
        cfg["provider"] = "gemini"
    cfg["api_keys"] = _normalize_key_list(cfg.get("api_key", ""), cfg.get("api_keys", []))
    cfg["api_key"] = cfg["api_keys"][0] if cfg["api_keys"] else ""
    cfg["openai_api_key"] = str(cfg.get("openai_api_key") or "").strip()
    cfg["claude_api_key"] = str(cfg.get("claude_api_key") or "").strip()
    if cfg.get("thinking_level") not in ("low", "medium", "high"):
        cfg["thinking_level"] = "high"
    if not isinstance(cfg.get("models_cache"), list) or not cfg["models_cache"]:
        cfg["models_cache"] = list(DEFAULT_GEMINI_MODELS)
    return cfg


def save_ai_config(cfg: dict):
    import json
    p = _get_ai_config_path()
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _model_sort_key(name: str):
    n = name.lower()
    m_ver = re.search(r"gemini-(\d+(?:\.\d+)?)", n)
    ver_num = float(m_ver.group(1)) if m_ver else 0.0
    is_lite = 1 if "lite" in n else 0
    is_flash = 1 if "flash" in n else 0
    is_exp = 1 if any(k in n for k in ("exp", "preview", "thinking", "vision", "audio", "tts")) else 0
    return (-ver_num, is_exp, -is_flash, -is_lite, n)


def fetch_available_gemini_models(api_key: str, timeout: int = 25):
    import json
    import urllib.request
    import urllib.error

    clean_key = (api_key or "").strip()
    if not clean_key:
        raise ValueError("Chưa nhập Gemini API Key.")

    url = f"https://generativelanguage.googleapis.com/v1beta/models?key={clean_key}&pageSize=100"
    req = urllib.request.Request(url, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8", errors="ignore"))
    except urllib.error.HTTPError as he:
        err_detail = he.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Không tải được DS Model (HTTP {he.code}): {err_detail[:300]}")
    except Exception as exc:
        raise RuntimeError(f"Lỗi kết nối khi tải DS Model: {exc}")

    models = []
    skip_words = ("embedding", "aqa", "imagen", "veo", "tts", "audio", "robotics", "computer-use")
    for item in data.get("models") or []:
        methods = item.get("supportedGenerationMethods") or []
        if "generateContent" not in methods:
            continue
        raw_name = str(item.get("name") or "")
        short_name = raw_name.replace("models/", "").strip()
        low = short_name.lower()
        if not low.startswith("gemini"):
            continue
        if any(sw in low for sw in skip_words):
            continue
        if short_name not in models:
            models.append(short_name)

    models.sort(key=_model_sort_key)
    return models


def call_gemini_text_api(
    api_key: str,
    prompt_text: str,
    model: str = "gemini-3.0-flash",
    timeout: int = 45,
    auto_fallback: bool = False,
    backup_keys=None,
    log_fn=None,
) -> str:
    """
    Gọi Gemini API với cơ chế kép:
      1) Xoay vòng nhiều API Key tự động khi gặp HTTP 429 (hết quota) hoặc 403.
      2) Tự động tìm model khả dụng khác khi gặp HTTP 404 (model ngừng hỗ trợ) hoặc 429.
    """
    import json
    import urllib.request
    import urllib.error

    keys_pool = _normalize_key_list(api_key, backup_keys)
    if not keys_pool:
        raise ValueError("Chưa cấu hình Gemini API Key. Hãy bấm nút '⚙ Phiên AI / Key' để nhập Key.")

    def _invoke_once(key_use: str, mdl_name: str) -> str:
        mdl_clean = mdl_name.replace("models/", "").strip()
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{mdl_clean}:generateContent?key={key_use}"
        payload = {
            "contents": [{"parts": [{"text": prompt_text}]}],
            "generationConfig": {"temperature": 0.15},
        }
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body_raw = resp.read().decode("utf-8", errors="ignore")
            data = json.loads(body_raw)
            cands = data.get("candidates") or []
            if cands:
                parts = (cands[0].get("content") or {}).get("parts") or []
                return "\n".join(p.get("text", "") for p in parts if p.get("text")).strip()
            return ""

    mdl = (model or "gemini-3.0-flash").replace("models/", "").strip()
    last_err = None

    # Bước 1: Thử lần lượt từng API Key trên model đang chọn
    for idx_k, k_cur in enumerate(keys_pool, start=1):
        try:
            return _invoke_once(k_cur, mdl)
        except urllib.error.HTTPError as he:
            err_detail = he.read().decode("utf-8", errors="ignore")
            last_err = RuntimeError(f"Lỗi Gemini API (HTTP {he.code}): {err_detail[:380]}")
            if he.code in (429, 403) and idx_k < len(keys_pool):
                if log_fn:
                    log_fn(f"[AI Online] Key #{idx_k} báo HTTP {he.code} -> Tự xoay sang Key #{idx_k + 1}...")
                continue
            if he.code == 404:
                break
        except Exception as exc:
            last_err = RuntimeError(f"Lỗi kết nối mạng / Gemini API: {exc}")
            if idx_k < len(keys_pool):
                continue

    # Bước 2: Nếu bật auto_fallback, thử đổi model khả dụng trên danh sách key
    if auto_fallback:
        if log_fn:
            log_fn(f"[AI Online] Model '{mdl}' không khả dụng/quá tải. Đang tự tìm model rảnh...")
        for idx_k, k_cur in enumerate(keys_pool, start=1):
            try:
                avail = fetch_available_gemini_models(k_cur, timeout=20)
            except Exception:
                continue
            for cand_m in avail:
                if cand_m == mdl:
                    continue
                try:
                    out_txt = _invoke_once(k_cur, cand_m)
                    cfg_now = load_ai_config()
                    cfg_now["model"] = cand_m
                    cfg_now["models_cache"] = avail[:30]
                    save_ai_config(cfg_now)
                    if log_fn:
                        log_fn(f"[AI Online] Đã tự động chuyển sang model khả dụng: {cand_m} (Key #{idx_k})")
                    return out_txt
                except Exception:
                    continue

    raise last_err if last_err else RuntimeError("Không gọi được Gemini API.")


def test_gemini_api_key(api_key: str, model: str = "gemini-3.0-flash", backup_keys=None) -> str:
    reply = call_gemini_text_api(
        api_key, "Trả lời ngắn gọn đúng 2 chữ: OK",
        model=model, timeout=20, auto_fallback=False, backup_keys=backup_keys
    )
    return reply or "OK"


def find_free_working_gemini_model(api_key: str, candidate_models=None, backup_keys=None, progress_fn=None):
    keys_pool = _normalize_key_list(api_key, backup_keys)
    if not keys_pool:
        raise ValueError("Chưa nhập Gemini API Key.")

    if progress_fn:
        progress_fn(f"Đang tải danh sách model từ Google AI Studio ({len(keys_pool)} key)...")
    live_models = fetch_available_gemini_models(keys_pool[0], timeout=25)
    pool = list(live_models)
    for cm in (candidate_models or []):
        if cm and cm not in pool:
            pool.append(cm)

    if not pool:
        raise RuntimeError("API Key hợp lệ nhưng không tìm thấy model Gemini nào hỗ trợ generateContent.")

    tried_errors = []
    for idx_m, m_name in enumerate(pool[:15], start=1):
        if progress_fn:
            progress_fn(f"Đang thử model ({idx_m}/{min(len(pool), 15)}): {m_name} ...")
        try:
            ans = test_gemini_api_key(keys_pool[0], model=m_name, backup_keys=keys_pool[1:])
            return m_name, live_models, f"OK ({ans})"
        except Exception as exc:
            msg = str(exc)
            short_err = "429 Hết quota" if "429" in msg else ("404 Không khả dụng" if "404" in msg else msg[:80])
            tried_errors.append(f"{m_name}: {short_err}")
            continue

    raise RuntimeError("Không tìm thấy model nào rảnh lúc này:\n" + "\n".join(tried_errors[:6]))


def _extract_ai_suggested_fixes(raw_text: str):
    """Tách phần báo cáo đọc cho người và mảng JSON `suggested_fixes` (nếu AI trả về)."""
    import json
    fixes = []
    clean_text = raw_text or ""
    m_block = re.search(r"```json\s*([\s\S]*?)```", raw_text or "", re.IGNORECASE)
    if m_block:
        try:
            parsed = json.loads(m_block.group(1).strip())
            if isinstance(parsed, dict) and isinstance(parsed.get("suggested_fixes"), list):
                fixes = parsed["suggested_fixes"]
            elif isinstance(parsed, list):
                fixes = parsed
            clean_text = (raw_text[:m_block.start()] + raw_text[m_block.end():]).strip()
        except Exception:
            pass
    return clean_text, fixes


def call_openai_text_api(api_key: str, prompt_text: str, model: str = "gpt-4o-mini", timeout: int = 50) -> str:
    import json, urllib.request, urllib.error
    k = (api_key or "").strip()
    if not k:
        raise ValueError("Chưa nhập OpenAI (ChatGPT) API Key.")
    payload = {
        "model": (model or "gpt-4o-mini").strip(),
        "messages": [{"role": "user", "content": prompt_text}],
        "temperature": 0.15,
    }
    req = urllib.request.Request(
        "https://api.openai.com/v1/chat/completions",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Authorization": f"Bearer {k}", "Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8", errors="ignore"))
            choices = data.get("choices") or []
            if choices:
                return str((choices[0].get("message") or {}).get("content") or "").strip()
            return ""
    except urllib.error.HTTPError as he:
        err_detail = he.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Lỗi ChatGPT / OpenAI API (HTTP {he.code}): {err_detail[:350]}")
    except Exception as exc:
        raise RuntimeError(f"Lỗi kết nối OpenAI API: {exc}")


def call_claude_text_api(api_key: str, prompt_text: str, model: str = "claude-sonnet-4-5-20250929", timeout: int = 50) -> str:
    import json, urllib.request, urllib.error
    k = (api_key or "").strip()
    if not k:
        raise ValueError("Chưa nhập Anthropic (Claude) API Key.")
    payload = {
        "model": (model or "claude-sonnet-4-5-20250929").strip(),
        "max_tokens": 2048,
        "temperature": 0.15,
        "messages": [{"role": "user", "content": prompt_text}],
    }
    req = urllib.request.Request(
        "https://api.anthropic.com/v1/messages",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "x-api-key": k,
            "anthropic-version": "2023-06-01",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8", errors="ignore"))
            parts = [b.get("text", "") for b in (data.get("content") or []) if b.get("type") == "text"]
            return "\n".join(parts).strip()
    except urllib.error.HTTPError as he:
        err_detail = he.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Lỗi Claude / Anthropic API (HTTP {he.code}): {err_detail[:350]}")
    except Exception as exc:
        raise RuntimeError(f"Lỗi kết nối Claude API: {exc}")


def call_ai_text_api(provider: str, api_key: str, prompt_text: str, model: str = "", timeout: int = 50, backup_keys=None, log_fn=None) -> str:
    p = (provider or "gemini").strip().lower()
    if p == "openai":
        return call_openai_text_api(api_key, prompt_text, model=model or "gpt-4o-mini", timeout=timeout)
    if p == "claude":
        return call_claude_text_api(api_key, prompt_text, model=model or "claude-sonnet-4-5-20250929", timeout=timeout)
    return call_gemini_text_api(
        api_key, prompt_text, model=model or "gemini-3.0-flash",
        timeout=timeout, auto_fallback=True, backup_keys=backup_keys, log_fn=log_fn
    )


def analyze_dxf_online_with_key(
    api_key: str,
    dxf_path: str,
    components,
    extra_prompt: str = "",
    fast_mode: bool = True,
    model: str = "gemini-3.0-flash",
    thinking_level: str = "high",
    backup_keys=None,
    log_fn=print,
    provider: str = "gemini",
):
    """
    Rà soát online bảng thống kê cốt thép bằng Gemini API.
    Trả về tuple `(clean_report_text, suggested_fixes_list, row_lookup_dict)` để hỗ trợ áp dụng gợi ý 1 chạm.
    """
    lvl = (thinking_level or "high").lower()
    if fast_mode and lvl == "low":
        max_comps, max_items = 15, 10
    elif fast_mode:
        max_comps, max_items = 25, 15
    elif lvl == "high":
        max_comps, max_items = 80, 40
    else:
        max_comps, max_items = 50, 25

    row_lookup = {}
    summary_lines = []
    rid_counter = 0
    for c_idx, c in enumerate((components or [])[:max_comps]):
        sl_ck = int(c.get("sl", 1) or 1)
        item_parts = []
        for i_idx, it in enumerate(c.get("items", [])[:max_items]):
            rid_counter += 1
            rid = f"R{rid_counter:03d}"
            row_lookup[rid] = (c_idx, i_idx)
            item_parts.append(
                f"[{rid}] SH={it.get('sh')} Ø{it.get('dia')} L={it.get('L')} SL1={it.get('cnt_per_ck')} ({it.get('stype','')}) XY=({it.get('x',0):.0f},{it.get('y',0):.0f})"
            )
        summary_lines.append(f"- Cấu kiện '{c.get('disp_name')}' (SL_CK={sl_ck}): " + "; ".join(item_parts))

    extra_note = f"\nYêu cầu bổ sung của người dùng: {extra_prompt.strip()}" if (extra_prompt or "").strip() else ""
    if lvl == "low" or fast_mode:
        detail_hint = "Trả lời ngắn gọn tối đa 6 gạch đầu dòng trọng tâm về các lỗi hoặc điểm bất thường."
    elif lvl == "medium":
        detail_hint = "Rà soát theo nhóm cấu kiện: trùng SH, thanh L > 11700mm, tọa độ (0,0), bất thường số lượng và đường kính."
    else:
        detail_hint = (
            "Phân tích kỹ sâu theo từng cấu kiện: trùng ký hiệu, thanh L > 11700mm, thiếu tọa độ (0,0), "
            "bất thường hình dạng/đường kính/số lượng, sai SL_CK so với tên cấu kiện và rủi ro sai khối lượng QS."
        )

    fix_schema = (
        "\n\nNếu có đề xuất sửa trực tiếp rõ ràng (như sai sl_ck so với tên dầm, xóa dòng trùng, sửa đường kính/chiều dài/ghi chú), "
        "hãy thêm ở cuối phản hồi đúng 1 khối ```json ... ``` theo mẫu:\n"
        '```json\n{"suggested_fixes": [{"row_id": "R001", "action": "update", "field": "sl_ck", "new_value": 2, "reason": "Lý do ngắn gọn"}]}\n```\n'
        "Các action hợp lệ: 'update' (field thuộc: disp_name, sl_ck, sh, dia, L, cnt_per_ck, note) hoặc 'delete'. Nếu không cần sửa dòng nào thì để mảng rỗng []."
    )

    prompt_text = (
        f"Bạn là kỹ sư QS kết cấu bê tông cốt thép. Hãy soát lỗi bảng thống kê thép đọc từ bản vẽ "
        f"'{os.path.basename(dxf_path)}' ({len(components or [])} cấu kiện) dưới đây.{extra_note}\n"
        f"{detail_hint}{fix_schema}\n\n"
        + "\n".join(summary_lines)
    )

    raw_out = call_ai_text_api(
        provider=provider, api_key=api_key, prompt_text=prompt_text,
        model=model, timeout=50, backup_keys=backup_keys, log_fn=log_fn
    )
    clean_text, fixes = _extract_ai_suggested_fixes(raw_out)
    if clean_text:
        log_fn(f"[AI Online - {provider.upper()} / {model}] Kết quả rà soát ({len(fixes)} gợi ý sửa 1 chạm):")
        for ln in clean_text.splitlines():
            if ln.strip():
                log_fn(f"  {ln.strip()}")
    else:
        log_fn(f"[AI Online - {model}] Kết nối thành công nhưng không có nội dung phản hồi.")
    return clean_text, fixes, row_lookup


def ai_online_supplement_from_cad_texts(
    api_key: str,
    dxf_path: str,
    components,
    extra_prompt: str = "",
    fast_mode: bool = True,
    model: str = "gemini-3.0-flash",
    thinking_level: str = "high",
    backup_keys=None,
    log_fn=print,
    provider: str = "gemini",
):
    import json

    raw_ents = globals().get("LAST_ALL_ENTITIES") or []
    candidate_texts = []
    rebar_hint = re.compile(r"(?:Ø|ø|%%c|L\s*=|\d+d\d+|a\d{2,3})", re.IGNORECASE)
    for et, ly, xx, yy, txt in raw_ents:
        if et in ("TEXT", "MTEXT", "INSERT") and txt and rebar_hint.search(str(txt)):
            candidate_texts.append(f"[{ly}] ({xx},{yy}) {str(txt)[:110]}")

    limit_raw = 35 if fast_mode else 90
    raw_block = "\n".join(candidate_texts[:limit_raw])
    parsed_cnt = sum(len(c.get("items", [])) for c in (components or []))

    if parsed_cnt == 0 and candidate_texts:
        log_fn(f"[AI Online] Parser offline chưa nhận được block chuẩn, đang dùng {model} đọc trực tiếp {min(len(candidate_texts), limit_raw)} ghi chú CAD...")
        extract_prompt = (
            "Bạn là kỹ sư QS đọc bản vẽ AutoCAD DXF. Từ các ghi chú text + tọa độ (X,Y) dưới đây, "
            "hãy trích xuất danh sách cốt thép thành JSON mảng thuần túy (KHÔNG giải thích ngoài JSON) theo cấu trúc:\n"
            '[{"disp_name":"Tên cấu kiện (SL=1)","beam_code":"Mã CK","sl":1,"items":[{"sh":"1","dia":16,"L":4500,"cnt_per_ck":2,"stype":"straight","dims":{"F":4500},"note":"Ghi chú","x":0.0,"y":0.0}]}]\n'
            f"Yêu cầu phụ: {extra_prompt}\n\nDữ liệu CAD:\n{raw_block}"
        )
        raw_reply = call_ai_text_api(
            provider=provider, api_key=api_key, prompt_text=extract_prompt,
            model=model, timeout=55, backup_keys=backup_keys, log_fn=log_fn
        )
        m_json = re.search(r"\[[\s\S]*\]", raw_reply)
        if m_json:
            try:
                ai_comps = json.loads(m_json.group(0))
                if isinstance(ai_comps, list) and ai_comps:
                    for c in ai_comps:
                        for it in c.get("items", []):
                            it.setdefault("vmap", {"F": "top"})
                            it.setdefault("dims", {"F": int(it.get("L", 0) or 0)})
                            it.setdefault("stype", "straight")
                            it["note"] = f"[AI Online] {it.get('note', '')}".strip()
                    log_fn(f"[AI Online] Đã trích xuất bổ sung {len(ai_comps)} cấu kiện từ ghi chú CAD!")
                    return ai_comps, "", [], {}
            except Exception as exc:
                log_fn(f"[AI Online] Không parse được JSON bổ sung: {exc}")

    report, fixes, row_lookup = analyze_dxf_online_with_key(
        api_key=api_key,
        dxf_path=dxf_path,
        components=components,
        extra_prompt=extra_prompt,
        fast_mode=fast_mode,
        model=model,
        thinking_level=thinking_level,
        backup_keys=backup_keys,
        log_fn=log_fn,
        provider=provider,
    )
    return components, report, fixes, row_lookup


# ==============================================================================
# 2H. TỰ ĐỘNG CẬP NHẬT TỪ GITHUB (AUTO-UPDATE KHÔNG CẦN TẢI TAY)
# ==============================================================================
def _get_app_base_dir() -> str:
    return os.path.dirname(os.path.abspath(sys.argv[0] if getattr(sys, "frozen", False) else __file__))


def _get_update_config_path() -> str:
    return os.path.join(_get_app_base_dir(), "update_config.json")


def normalize_github_repo(raw_repo: str) -> str:
    """Chuẩn hóa 'https://github.com/user/repo.git' hoặc 'user/repo' thành 'user/repo'."""
    s = (raw_repo or "").strip()
    if not s:
        return ""
    s = re.sub(r"^https?://(?:www\.)?github\.com/", "", s, flags=re.IGNORECASE)
    s = s.strip("/")
    parts = [p for p in s.split("/") if p]
    if len(parts) >= 2:
        owner = parts[0].strip()
        repo = re.sub(r"\.git$", "", parts[1].strip(), flags=re.IGNORECASE)
        return f"{owner}/{repo}"
    return s


def parse_version_tuple(v_str: str):
    nums = [int(x) for x in re.findall(r"\d+", str(v_str or ""))]
    return tuple(nums) if nums else (0,)


def is_newer_version(remote_ver: str, current_ver: str = APP_VERSION) -> bool:
    rt = parse_version_tuple(remote_ver)
    ct = parse_version_tuple(current_ver)
    max_len = max(len(rt), len(ct))
    rt = rt + (0,) * (max_len - len(rt))
    ct = ct + (0,) * (max_len - len(ct))
    return rt > ct


def load_update_config() -> dict:
    import json
    cfg = {
        "github_repo": "duongtrai1993-lgtm/TKT-CAD",
        "github_branch": "main",
        "github_file": "app_thong_ke_thep.py",
        "github_token": "",
        "auto_check_update": True,
    }
    p = _get_update_config_path()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                for k in cfg:
                    if k in saved and saved[k] is not None:
                        cfg[k] = saved[k]
        except Exception:
            pass
    cfg["github_repo"] = normalize_github_repo(cfg.get("github_repo", "")) or "duongtrai1993-lgtm/TKT-CAD"
    cfg["github_branch"] = (cfg.get("github_branch") or "main").strip()
    cfg["github_file"] = (cfg.get("github_file") or "app_thong_ke_thep.py").strip().lstrip("/")
    cfg["github_token"] = (cfg.get("github_token") or "").strip()
    cfg["auto_check_update"] = bool(cfg.get("auto_check_update", True))
    return cfg


def save_update_config(cfg: dict):
    import json
    p = _get_update_config_path()
    try:
        clean = {
            "github_repo": normalize_github_repo(cfg.get("github_repo", "")),
            "github_branch": (cfg.get("github_branch") or "main").strip(),
            "github_file": (cfg.get("github_file") or "app_thong_ke_thep.py").strip().lstrip("/"),
            "github_token": (cfg.get("github_token") or "").strip(),
            "auto_check_update": bool(cfg.get("auto_check_update", True)),
        }
        with open(p, "w", encoding="utf-8") as f:
            json.dump(clean, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _github_http_get(url: str, token: str = "", timeout: int = 20, extra_headers=None) -> bytes:
    import time
    import urllib.request

    sep = "&" if "?" in url else "?"
    full_url = f"{url}{sep}_ts={int(time.time())}"
    headers = {
        "User-Agent": f"ThongKeThepCADPRO/{APP_VERSION}",
        "Cache-Control": "no-cache",
    }
    if token:
        headers["Authorization"] = f"token {token}"
    if extra_headers:
        headers.update(extra_headers)
    req = urllib.request.Request(full_url, headers=headers, method="GET")
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _fetch_github_repo_file(repo: str, branch: str, file_path: str, token: str = "", timeout: int = 20) -> bytes:
    """
    Tải file từ GitHub (hỗ trợ cả Public repo qua raw.githubusercontent.com
    và Private repo qua GitHub Contents API với Personal Access Token).
    """
    import urllib.error

    rel_path = file_path.strip().lstrip("/")
    raw_url = f"https://raw.githubusercontent.com/{repo}/{branch}/{rel_path}"
    try:
        return _github_http_get(raw_url, token=token, timeout=timeout)
    except urllib.error.HTTPError as he:
        if token and he.code in (401, 403, 404):
            api_url = f"https://api.github.com/repos/{repo}/contents/{rel_path}?ref={branch}"
            return _github_http_get(
                api_url,
                token=token,
                timeout=timeout,
                extra_headers={"Accept": "application/vnd.github.v3.raw"},
            )
        raise


def check_github_update(cfg: dict = None, timeout: int = 20) -> dict:
    """
    Kiểm tra bản cập nhật mới từ kho GitHub:
      - Cách 1 (Ưu tiên): Đọc file `version.json` trên GitHub (chứa version, changelog, download_url, exe_url).
      - Cách 2 (Tự động dự phòng): Nếu chưa tạo `version.json`, tự đọc trực tiếp `APP_VERSION`
        từ file `app_thong_ke_thep.py` trên GitHub!
    """
    import json
    import urllib.error

    c = dict(cfg or load_update_config())
    repo = normalize_github_repo(c.get("github_repo", ""))
    branch = (c.get("github_branch") or "main").strip()
    file_path = (c.get("github_file") or "app_thong_ke_thep.py").strip().lstrip("/")
    token = (c.get("github_token") or "").strip()

    if not repo or "/" not in repo:
        raise ValueError("Chưa nhập đúng tên kho GitHub (dạng: ten_tai_khoan/ten_repo).")

    # Bước 1: Thử đọc version.json (cùng thư mục với file_path hoặc gốc repo)
    dir_prefix = os.path.dirname(file_path).strip("/")
    ver_candidates = [f"{dir_prefix}/version.json" if dir_prefix else "version.json"]
    if "version.json" not in ver_candidates:
        ver_candidates.append("version.json")

    for vp in ver_candidates:
        try:
            raw_v = _fetch_github_repo_file(repo, branch, vp, token=token, timeout=timeout)
            meta = json.loads(raw_v.decode("utf-8", errors="ignore"))
            if isinstance(meta, dict) and meta.get("version"):
                remote_ver = str(meta["version"]).strip()
                dl_url = str(meta.get("download_url") or "").strip()
                if not dl_url:
                    dl_url = f"https://raw.githubusercontent.com/{repo}/{branch}/{file_path}"
                return {
                    "current_version": APP_VERSION,
                    "remote_version": remote_ver,
                    "has_update": is_newer_version(remote_ver, APP_VERSION),
                    "changelog": str(meta.get("changelog") or "").strip(),
                    "download_url": dl_url,
                    "exe_url": str(meta.get("exe_url") or "").strip(),
                    "source": vp,
                    "prefetched_code": None,
                }
        except urllib.error.HTTPError as he:
            if he.code == 404:
                continue
            raise RuntimeError(f"GitHub báo lỗi HTTP {he.code} khi kiểm tra {vp}. Kiểm tra lại tên repo / nhánh / Token.")
        except json.JSONDecodeError:
            continue

    # Bước 2: Dự phòng — tải trực tiếp file .py trên GitHub và đọc APP_VERSION
    try:
        py_bytes = _fetch_github_repo_file(repo, branch, file_path, token=token, timeout=timeout)
    except urllib.error.HTTPError as he:
        raise RuntimeError(
            f"Không tìm thấy '{file_path}' trên GitHub ({repo}, nhánh '{branch}') — HTTP {he.code}.\n"
            "Hãy kiểm tra lại tên kho, nhánh (main/master), đường dẫn file hoặc nhập Token nếu repo là Private."
        )
    except Exception as exc:
        raise RuntimeError(f"Lỗi kết nối GitHub: {exc}")

    py_text = py_bytes.decode("utf-8", errors="ignore")
    m_ver = re.search(r'^APP_VERSION\s*=\s*["\']([^"\']+)["\']', py_text, re.MULTILINE)
    if not m_ver:
        m_ver = re.search(r"CAD\s+PRO\s+v(\d+(?:\.\d+)+)", py_text, re.IGNORECASE)
    remote_ver = m_ver.group(1).strip() if m_ver else "0.0"

    return {
        "current_version": APP_VERSION,
        "remote_version": remote_ver,
        "has_update": is_newer_version(remote_ver, APP_VERSION),
        "changelog": f"Đọc phiên bản trực tiếp từ {file_path} (nhánh {branch}).",
        "download_url": f"https://raw.githubusercontent.com/{repo}/{branch}/{file_path}",
        "exe_url": "",
        "source": file_path,
        "prefetched_code": py_bytes,
    }


def apply_github_update(update_info: dict, cfg: dict = None, log_fn=print):
    """
    Tải & áp dụng bản cập nhật an toàn:
      - Chế độ .py: kiểm tra cú pháp bằng `compile()`, sao lưu `.bak`, ghi đè nguyên tử, giữ nguyên `ai_config.json` & `update_config.json`.
      - Chế độ .exe: tải `exe_url` (nếu có) và tạo script `.bat` tự hoán đổi sau khi đóng App.
    Trả về `(mode, target_path, helper_bat_path)`.
    """
    c = dict(cfg or load_update_config())
    repo = normalize_github_repo(c.get("github_repo", ""))
    branch = (c.get("github_branch") or "main").strip()
    file_path = (c.get("github_file") or "app_thong_ke_thep.py").strip().lstrip("/")
    token = (c.get("github_token") or "").strip()

    is_frozen = bool(getattr(sys, "frozen", False))
    if is_frozen:
        exe_url = (update_info or {}).get("exe_url", "").strip()
        if not exe_url:
            try:
                fresh = check_github_update(c, timeout=20)
                exe_url = (fresh or {}).get("exe_url", "").strip()
            except Exception:
                pass
        if not exe_url:
            raise RuntimeError(
                "App đang chạy ở dạng file đóng gói (.EXE) và version.json chưa khai báo 'exe_url'.\n"
                "Mẹo: Hãy chạy App bằng 'CHAY_APP_THONG_KE_THEP.bat' để tự cập nhật file .py siêu nhẹ (~300 KB) trong 1 giây, "
                "hoặc thêm đường dẫn 'exe_url' của GitHub Release vào version.json."
            )
        cur_exe = os.path.abspath(sys.executable)
        new_exe = cur_exe + ".new"
        bak_exe = cur_exe + ".bak"
        log_fn(f"[Auto-Update] Đang tải bản .EXE mới từ {exe_url} ...")
        exe_bytes = _github_http_get(exe_url, token=token, timeout=300)
        if len(exe_bytes) < 500_000:
            raise RuntimeError("File .EXE tải về quá nhỏ hoặc không hợp lệ — đã hủy cập nhật để bảo vệ App.")
        with open(new_exe, "wb") as f:
            f.write(exe_bytes)
        swap_bat = os.path.join(_get_app_base_dir(), "_apply_exe_update.bat")
        bat_body = (
            "@echo off\r\n"
            "chcp 65001 >nul\r\n"
            "timeout /t 3 /nobreak >nul\r\n"
            f'if exist "{bak_exe}" del /f /q "{bak_exe}"\r\n'
            f'move /y "{cur_exe}" "{bak_exe}" >nul\r\n'
            f'move /y "{new_exe}" "{cur_exe}" >nul\r\n'
            f'start "" "{cur_exe}"\r\n'
            'del "%~f0"\r\n'
        )
        with open(swap_bat, "w", encoding="utf-8") as bf:
            bf.write(bat_body)
        return ("exe", cur_exe, swap_bat)

    # Chế độ chạy .py (Python / CHAY_APP_THONG_KE_THEP.bat)
    py_bytes = (update_info or {}).get("prefetched_code")
    if not py_bytes:
        dl_url = (update_info or {}).get("download_url", "").strip()
        log_fn(f"[Auto-Update] Đang tải bản v{(update_info or {}).get('remote_version', '?')} từ GitHub...")
        if dl_url and "raw.githubusercontent.com" not in dl_url:
            py_bytes = _github_http_get(dl_url, token=token, timeout=35)
        else:
            py_bytes = _fetch_github_repo_file(repo, branch, file_path, token=token, timeout=35)

    try:
        new_code = py_bytes.decode("utf-8")
    except UnicodeDecodeError:
        raise RuntimeError("File tải về không đúng mã hóa UTF-8 Python — đã hủy cập nhật.")

    if "class RebarApp" not in new_code or "def parse_dxf_components" not in new_code:
        raise RuntimeError("Nội dung tải về không phải mã nguồn App Thống Kê Thép hợp lệ — đã hủy cập nhật.")

    # Kiểm tra biên dịch cú pháp trước khi ghi đè
    try:
        compile(new_code, "app_thong_ke_thep_update.py", "exec")
    except SyntaxError as se:
        raise RuntimeError(f"Bản mới trên GitHub có lỗi cú pháp Python (dòng {se.lineno}): {se.msg}. Đã hủy cập nhật!")

    target_py = os.path.abspath(__file__)
    bak_py = target_py + ".bak"
    tmp_py = target_py + ".tmp_update"

    shutil.copy2(target_py, bak_py)
    with open(tmp_py, "wb") as tf:
        tf.write(py_bytes)
    os.replace(tmp_py, target_py)
    log_fn(f"[Auto-Update] Đã sao lưu bản cũ tại '{os.path.basename(bak_py)}' và cập nhật xong '{os.path.basename(target_py)}'!")
    return ("py", target_py, "")


def rollback_previous_version() -> str:
    """Khôi phục bản sao lưu `.bak` gần nhất trong trường hợp cần quay lại phiên bản cũ."""
    target = os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__)
    bak = target + ".bak"
    if not os.path.exists(bak):
        raise FileNotFoundError("Chưa có file sao lưu (.bak) nào để khôi phục.")
    if getattr(sys, "frozen", False):
        raise RuntimeError("Với bản .EXE, hãy đóng App rồi đổi tên file .exe.bak thành .exe.")
    with open(bak, "r", encoding="utf-8") as bf:
        old_src = bf.read()
    compile(old_src, bak, "exec")
    tmp = target + ".tmp_rollback"
    shutil.copy2(bak, tmp)
    os.replace(tmp, target)
    return target


def write_sample_version_json(out_dir: str, cfg: dict = None) -> str:
    import json
    c = dict(cfg or load_update_config())
    repo = normalize_github_repo(c.get("github_repo", "")) or "TEN_TAI_KHOAN/TEN_REPO"
    branch = (c.get("github_branch") or "main").strip()
    fpath = (c.get("github_file") or "app_thong_ke_thep.py").strip().lstrip("/")
    payload = {
        "version": APP_VERSION,
        "download_url": f"https://raw.githubusercontent.com/{repo}/{branch}/{fpath}",
        "exe_url": "",
        "changelog": f"Phiên bản v{APP_VERSION}: Tích hợp tự động cập nhật từ GitHub, full phím tắt & sort sao xuất vậy.",
    }
    out_p = os.path.join(out_dir, "version.json")
    with open(out_p, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    return out_p


# ==============================================================================
# 4. XUẤT WORKBOOK EXCEL 4 SHEET CHUẨN QS
# ==============================================================================

# ==============================================================================
# 1B. TỰ ĐỘNG CHUYỂN .DWG -> .DXF QUA ODA FILE CONVERTER
# ==============================================================================
import shutil
import subprocess

def find_oda_converter() -> str:
    env_p = os.environ.get("ODA_FILE_CONVERTER", "").strip()
    if env_p and os.path.exists(env_p):
        return env_p

    candidates = [
        r"C:\Program Files\ODA\ODAFileConverter\ODAFileConverter.exe",
        r"C:\Program Files (x86)\ODA\ODAFileConverter\ODAFileConverter.exe",
        r"C:\Program Files\ODAFileConverter\ODAFileConverter.exe",
        "/usr/bin/ODAFileConverter",
        "/usr/local/bin/ODAFileConverter",
        "/Applications/ODAFileConverter.app/Contents/MacOS/ODAFileConverter",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c

    # Quét nhanh các thư mục ODA dưới Program Files trên Windows
    for base_dir in (r"C:\Program Files", r"C:\Program Files (x86)"):
        if os.path.isdir(base_dir):
            try:
                for root_d, _, files_d in os.walk(base_dir):
                    for fn in files_d:
                        if fn.lower() == "odafileconverter.exe":
                            return os.path.join(root_d, fn)
            except Exception:
                pass
    return ""


def convert_dwg_to_dxf(dwg_path: str, out_version: str = "ACAD2018", log_fn=print) -> str:
    """
    Chuyển đổi file .dwg sang .dxf bằng ODAFileConverter.
    Trả về đường dẫn file .dxf tạo ra.
    """
    if dwg_path.lower().endswith(".dxf"):
        return dwg_path

    oda_exe = find_oda_converter()
    if not oda_exe:
        raise RuntimeError(
            "Không tìm thấy ODAFileConverter.exe trên máy.\n"
            "Vui lòng cài ODA File Converter miễn phí hoặc lưu file sang .DXF trong AutoCAD."
        )

    tmp_in = tempfile.mkdtemp(prefix="oda_in_")
    tmp_out = tempfile.mkdtemp(prefix="oda_out_")
    stem = os.path.splitext(os.path.basename(dwg_path))[0]
    shutil.copy2(dwg_path, os.path.join(tmp_in, os.path.basename(dwg_path)))

    log_fn(f"Đang chuyển .DWG -> .DXF ({os.path.basename(dwg_path)}) qua ODA File Converter...")
    cmd = [
        oda_exe,
        tmp_in,
        tmp_out,
        out_version,
        "DXF",
        "0",  # Recurse folders = 0
        "1",  # Audit = 1
    ]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(f"ODA File Converter báo lỗi (mã {res.returncode}): {res.stderr.strip()}")

    dxf_candidate = os.path.join(tmp_out, f"{stem}.dxf")
    if not os.path.exists(dxf_candidate):
        for fn in os.listdir(tmp_out):
            if fn.lower().endswith(".dxf"):
                dxf_candidate = os.path.join(tmp_out, fn)
                break

    if not os.path.exists(dxf_candidate):
        raise RuntimeError("Không tìm thấy file .DXF sau khi chạy ODA File Converter.")

    return dxf_candidate


def ensure_dxf_inputs(file_paths, log_fn=print):
    resolved = []
    for fp in file_paths:
        if fp.lower().endswith(".dwg"):
            resolved.append(convert_dwg_to_dxf(fp, log_fn=log_fn))
        else:
            resolved.append(fp)
    return resolved



# ==============================================================================
# 2B. LIÊN KẾT / GỘP THANH THEO SỐ KÝ HIỆU (SH) TRONG CÙNG CẤU KIỆN
# ==============================================================================
def link_rebar_by_sh(components, mode: str = "link_all"):
    """
    Liên kết các thanh thép có cùng số ký hiệu (SH) trong cùng cấu kiện:
      - mode == "none": giữ nguyên từng callout / vị trí bóc tách riêng lẻ.
      - mode == "link_all": liên kết tất cả các thanh có cùng SH trong cùng 1 cấu kiện,
        cộng dồn số thanh 'Một ck' (cnt_per_ck), giữ kích thước/hình dạng đầy đủ nhất,
        và ghi rõ các vị trí/chi tiết đã liên kết vào cột Ghi chú (P).
    """
    if not components or mode == "none":
        return components

    linked_components = []
    for comp in components:
        c_copy = dict(comp)
        items = list(comp.get("items", []))
        by_sh = {}
        order_sh = []

        for it in items:
            sh_key = str(it.get("sh", "")).strip().upper()
            if sh_key not in by_sh:
                by_sh[sh_key] = [it]
                order_sh.append(sh_key)
            else:
                by_sh[sh_key].append(it)

        merged_items = []
        for sk in order_sh:
            group = by_sh[sk]
            if len(group) == 1:
                merged_items.append(group[0])
                continue

            # Chọn đại diện có nhiều kích thước/hình dạng rõ nhất
            best_rep = max(
                group,
                key=lambda x: (
                    0 if x.get("stype") == "straight" else 1,
                    len(x.get("dims", {})),
                    x.get("L", 0),
                ),
            )
            rep = dict(best_rep)
            rep["dims"] = dict(best_rep.get("dims", {}))
            rep["vmap"] = dict(best_rep.get("vmap", {}))

            # Nếu đại diện thiếu kích thước (ví dụ chỉ có F=L) nhưng thanh cùng SH khác có dims chi tiết, bổ sung
            for g_it in group:
                if len(g_it.get("dims", {})) > len(rep["dims"]) and g_it.get("stype") != "straight":
                    rep["stype"] = g_it["stype"]
                    rep["dims"] = dict(g_it["dims"])
                    rep["vmap"] = dict(g_it.get("vmap", {}))
                    break

            total_cnt_1ck = sum(int(g_it.get("cnt_per_ck", 1) or 1) for g_it in group)
            rep["cnt_per_ck"] = total_cnt_1ck

            notes_unique = []
            for g_it in group:
                nt = str(g_it.get("note", "")).strip()
                if nt and nt not in notes_unique:
                    notes_unique.append(nt)
            base_note = str(rep.get("note", "")).strip()
            extra_notes = [n for n in notes_unique if n != base_note]
            link_tag = f"[Đã liên kết {len(group)} vị trí cùng SH '{group[0].get('sh', sk)}']"
            if extra_notes:
                rep["note"] = f"{base_note} | {link_tag}: {'; '.join(extra_notes[:2])}"
            else:
                rep["note"] = f"{base_note} {link_tag}".strip()

            merged_items.append(rep)

        c_copy["items"] = merged_items
        linked_components.append(c_copy)

    return linked_components



# ==============================================================================
# 2C. TRA CỨU NGƯỢC THANH THEO SỐ KÝ HIỆU (SH) & CẤU KIỆN
# ==============================================================================
def find_rebar_by_sh_and_component(components, sh_query: str, comp_query: str = ""):
    """
    Tìm ngược tất cả các dòng/thanh thép khớp với số ký hiệu (SH) và cấu kiện
    (ví dụ: tìm thanh số '1' ở 'dầm A').
    Trả về danh sách các bản ghi khớp để hiển thị hoặc trích xuất nhanh.
    """
    q_sh = str(sh_query or "").strip().upper()
    q_comp = str(comp_query or "").strip().upper()
    matches = []

    for comp in components or []:
        disp_n = str(comp.get("disp_name", ""))
        b_code = str(comp.get("beam_code", ""))
        sl_ck = int(comp.get("sl", 1) or 1)

        if q_comp:
            if q_comp not in disp_n.upper() and q_comp not in b_code.upper():
                continue

        for it in comp.get("items", []):
            sh_val = str(it.get("sh", "")).strip()
            if q_sh and sh_val.upper() != q_sh:
                continue
            cnt_1ck = int(it.get("cnt_per_ck", 1) or 1)
            tot_bars = sl_ck * cnt_1ck
            L_mm = int(it.get("L", 0) or 0)
            dia_mm = int(it.get("dia", 0) or 0)
            tot_m = L_mm * tot_bars / 1000.0
            tot_kg = tot_m * (math.pi * (dia_mm ** 2) / 4.0 * 0.00785)
            matches.append({
                "component": disp_n,
                "beam_code": b_code,
                "sh": sh_val,
                "stype": it.get("stype", ""),
                "dims": it.get("dims", {}),
                "dia": dia_mm,
                "L": L_mm,
                "sl_ck": sl_ck,
                "cnt_per_ck": cnt_1ck,
                "tot_bars": tot_bars,
                "tot_m": round(tot_m, 2),
                "tot_kg": round(tot_kg, 2),
                "note": it.get("note", ""),
                "x": it.get("x", 0.0),
                "y": it.get("y", 0.0),
            })

    return matches


def _get_project_info_path() -> str:
    return os.path.join(_get_app_base_dir(), "project_info.json")


def load_project_info() -> dict:
    import json
    cfg = {
        "company": "",
        "project": "",
        "item": "",
        "prepared_by": "",
        "checked_by": "",
        "approved_by": "",
        "logo_path": "",
    }
    p = _get_project_info_path()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                for k in cfg:
                    if k in saved and saved[k] is not None:
                        cfg[k] = str(saved[k]).strip()
        except Exception:
            pass
    return cfg


def save_project_info(cfg: dict):
    import json
    p = _get_project_info_path()
    try:
        clean = {k: str(cfg.get(k, "") or "").strip() for k in ("company", "project", "item", "prepared_by", "checked_by", "approved_by", "logo_path")}
        with open(p, "w", encoding="utf-8") as f:
            json.dump(clean, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


LAST_EXPORT_WAREHOUSE_SNAPSHOT = {
    "used": [],
    "remaining_old": [],
    "new_remnants": [],
    "merged_next": [],
    "reuse_min_mm": 1000,
}


def _get_warehouse_path() -> str:
    return os.path.join(_get_app_base_dir(), "kho_phoi_du.json")


def load_warehouse_remnants() -> list:
    import json
    p = _get_warehouse_path()
    if not os.path.exists(p):
        return []
    try:
        with open(p, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if not isinstance(raw, list):
            return []
        res = []
        for idx, it in enumerate(raw):
            if not isinstance(it, dict):
                continue
            d_v = int(it.get("dia", 0) or 0)
            l_v = int(it.get("len_mm", 0) or 0)
            q_v = int(it.get("qty", 0) or 0)
            if d_v > 0 and l_v > 0 and q_v > 0:
                res.append({
                    "code": str(it.get("code", "") or f"PD-Ø{d_v}-{idx+1:02d}").strip(),
                    "dia": d_v,
                    "len_mm": l_v,
                    "qty": q_v,
                    "source": str(it.get("source", "") or "Kho lưu").strip(),
                })
        return res
    except Exception:
        return []


def save_warehouse_remnants(items: list):
    import json
    p = _get_warehouse_path()
    clean = []
    for idx, it in enumerate(items or []):
        try:
            d_v = int(it.get("dia", 0) or 0)
            l_v = int(it.get("len_mm", 0) or 0)
            q_v = int(it.get("qty", 0) or 0)
            if d_v > 0 and l_v > 0 and q_v > 0:
                clean.append({
                    "code": str(it.get("code", "") or f"PD-Ø{d_v}-{idx+1:02d}").strip(),
                    "dia": d_v,
                    "len_mm": l_v,
                    "qty": q_v,
                    "source": str(it.get("source", "") or "").strip(),
                })
        except Exception:
            continue
    with open(p, "w", encoding="utf-8") as f:
        json.dump(clean, f, ensure_ascii=False, indent=2)


def _get_cost_concrete_path() -> str:
    return os.path.join(_get_app_base_dir(), "cost_concrete_config.json")


def load_cost_concrete_config() -> dict:
    import json
    cfg = {
        "coil_price": 16500,
        "bar_price": 16800,
        "labor_price": 4500,
        "min_ratio": 50,
        "max_ratio": 220,
        "concrete_vols": {},
    }
    p = _get_cost_concrete_path()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                for k in ("coil_price", "bar_price", "labor_price", "min_ratio", "max_ratio"):
                    if k in saved and saved[k] is not None:
                        cfg[k] = max(0, int(round(float(saved[k]))))
                if isinstance(saved.get("concrete_vols"), dict):
                    cfg["concrete_vols"] = {
                        str(k): max(0.0, float(v))
                        for k, v in saved["concrete_vols"].items()
                        if v is not None
                    }
        except Exception:
            pass
    return cfg


def save_cost_concrete_config(cfg: dict):
    import json
    p = _get_cost_concrete_path()
    try:
        clean = {
            "coil_price": max(0, int(round(float(cfg.get("coil_price", 16500) or 0)))),
            "bar_price": max(0, int(round(float(cfg.get("bar_price", 16800) or 0)))),
            "labor_price": max(0, int(round(float(cfg.get("labor_price", 4500) or 0)))),
            "min_ratio": max(0, int(round(float(cfg.get("min_ratio", 50) or 0)))),
            "max_ratio": max(1, int(round(float(cfg.get("max_ratio", 220) or 220)))),
            "concrete_vols": {
                str(k): round(max(0.0, float(v)), 3)
                for k, v in (cfg.get("concrete_vols") or {}).items()
                if float(v or 0.0) > 0
            },
        }
        with open(p, "w", encoding="utf-8") as f:
            json.dump(clean, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _make_excel_logo_bytes(logo_path: str, max_h_px: int = 44):
    if not logo_path or not os.path.exists(logo_path):
        return None
    try:
        from PIL import Image as PILImage
        im = PILImage.open(logo_path).convert("RGBA")
        w, h = im.size
        if h <= 0 or w <= 0:
            return None
        scale = max_h_px / float(h)
        nw = max(16, min(180, int(round(w * scale))))
        nh = max(16, int(round(h * scale)))
        im = im.resize((nw, nh), PILImage.Resampling.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, format="PNG")
        buf.seek(0)
        return buf.getvalue(), nw, nh
    except Exception:
        return None


def _write_excel_sign_block(ws, start_row: int, proj: dict, cols_tuple, font_name: str = "Times New Roman"):
    prep = (proj.get("prepared_by") or "").strip()
    chk = (proj.get("checked_by") or "").strip()
    appv = (proj.get("approved_by") or "").strip()
    if not (prep or chk or appv):
        return
    c1, c2, c3 = cols_tuple
    f_lbl = Font(name=font_name, size=10, bold=True, color="1B365D")
    f_sub = Font(name=font_name, size=9, italic=True, color="64748B")
    f_nam = Font(name=font_name, size=10, bold=True, color="0F172A")
    for col_rng, role_txt, name_txt in [
        (c1, "NGƯỜI LẬP BẢNG", prep),
        (c2, "KIỂM TRA / CHỦ TRÌ", chk),
        (c3, "PHÊ DUYỆT", appv),
    ]:
        c_start, c_end = col_rng
        ws.merge_cells(f"{c_start}{start_row}:{c_end}{start_row}")
        ws.merge_cells(f"{c_start}{start_row+1}:{c_end}{start_row+1}")
        ws.merge_cells(f"{c_start}{start_row+5}:{c_end}{start_row+5}")
        ws[f"{c_start}{start_row}"] = role_txt
        ws[f"{c_start}{start_row}"].font = f_lbl
        ws[f"{c_start}{start_row}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{c_start}{start_row+1}"] = "(Ký, ghi rõ họ tên)"
        ws[f"{c_start}{start_row+1}"].font = f_sub
        ws[f"{c_start}{start_row+1}"].alignment = Alignment(horizontal="center", vertical="center")
        if name_txt:
            ws[f"{c_start}{start_row+5}"] = name_txt
            ws[f"{c_start}{start_row+5}"].font = f_nam
            ws[f"{c_start}{start_row+5}"].alignment = Alignment(horizontal="center", vertical="center")


def export_components_to_workbook(components, source_label: str, out_xlsx_path: str, stock_mm: int = 11700, reuse_min_mm: int = 1000, separate_coil: bool = True, coil_waste_pct: float = 1.5, splice_mode: str = 'lap_40d', ordered_rows=None, project_info: dict = None, warehouse_remnants=None, cost_cfg: dict = None, log_fn=print):
    if ordered_rows is not None:
        flat_rows = list(ordered_rows)
        if not flat_rows:
            raise ValueError("Không có dữ liệu cấu kiện / thanh thép nào để xuất Excel.")
        # Tạo danh sách cấu kiện duy nhất theo thứ tự xuất hiện đầu tiên (giữ SUMIF Sheet 2 không bị trùng dòng)
        uniq_map = {}
        uniq_order = []
        for c_meta, it in flat_rows:
            dn = c_meta["disp_name"]
            if dn not in uniq_map:
                uniq_map[dn] = {
                    "disp_name": dn,
                    "beam_code": c_meta["beam_code"],
                    "sl": c_meta["sl"],
                    "items": [],
                }
                uniq_order.append(dn)
            uniq_map[dn]["items"].append(it)
        components = [uniq_map[dn] for dn in uniq_order]
        use_row_zebra = True
    else:
        if not components:
            raise ValueError("Không có dữ liệu cấu kiện / thanh thép nào để xuất Excel.")
        flat_rows = [(c, it) for c in components for it in c["items"]]
        use_row_zebra = False

    total_items_cnt = len(flat_rows)
    log_fn(f"Đã bóc tách {len(components)} cấu kiện ({total_items_cnt} đầu mục thép). Đang vẽ hình dạng thép 1:1...")

    shape_types_used = sorted(set(it["stype"] for _, it in flat_rows))
    shape_pngs = {st: render_shape_bytes(st).getvalue() for st in shape_types_used}

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Thong ke thep"
    ws2 = wb.create_sheet("Tong hop & Bieu do")
    ws_cut = wb.create_sheet("To hop cat - Phoi thep")
    ws_shop = wb.create_sheet("Phieu cat bai & Kho phoi du")
    ws_cost = wb.create_sheet("Du toan & Ham luong")

    FONT_NAME = "Times New Roman"
    navy_fill = PatternFill("solid", fgColor="1B365D")
    sub_navy_fill = PatternFill("solid", fgColor="2B4C7E")
    zebra_even = PatternFill("solid", fgColor="F1F5F9")
    zebra_odd = PatternFill("solid", fgColor="FFFFFF")
    total_fill = PatternFill("solid", fgColor="E2E8F0")
    reuse_fill = PatternFill("solid", fgColor="ECFDF5")
    ok_fill = PatternFill("solid", fgColor="DCFCE7")

    f_title = Font(name=FONT_NAME, size=14, bold=True, color="1B365D")
    f_subtitle = Font(name=FONT_NAME, size=10, italic=True, color="334155")
    f_hdr = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
    f_comp = Font(name=FONT_NAME, size=9.5, bold=False, color="0F172A")
    f_beam = Font(name=FONT_NAME, size=9.5, bold=True, color="1B365D")
    f_data = Font(name=FONT_NAME, size=10, bold=False, color="0F172A")
    f_dim = Font(name=FONT_NAME, size=9, bold=True, color="1E293B")
    f_note = Font(name=FONT_NAME, size=9, bold=False, color="334155")
    f_total = Font(name=FONT_NAME, size=10, bold=True, color="0F172A")
    f_ok = Font(name=FONT_NAME, size=10, bold=True, color="166534")

    thin_grey = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color="1B365D")
    item_sep = Side(style="thin", color="1E293B")
    double_bot = Side(style="double", color="1B365D")
    no_side = Side(style=None)

    b_hdr = Border(left=thin_grey, right=thin_grey, top=med_navy, bottom=med_navy)
    b_total = Border(left=thin_grey, right=thin_grey, top=med_navy, bottom=double_bot)

    proj = project_info if isinstance(project_info, dict) else load_project_info()
    p_comp = (proj.get("company") or "").strip()
    p_proj = (proj.get("project") or "").strip()
    p_item = (proj.get("item") or "").strip()
    logo_pack = _make_excel_logo_bytes(proj.get("logo_path", ""))

    base_name = os.path.splitext(os.path.basename(source_label))[0]
    title_suffix = " — ".join(x for x in (p_proj, p_item) if x) or base_name
    meta_prefix = (f"Đơn vị: {p_comp} | " if p_comp else "") + (f"Dự án: {p_proj} | " if p_proj else "") + (f"Hạng mục: {p_item} | " if p_item else "")

    ws1.merge_cells("A1:R1")
    ws1["A1"] = f"BẢNG THỐNG KÊ CỐT THÉP — {title_suffix}"
    ws1["A1"].font = f_title
    ws1["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[1].height = 24

    ws1.merge_cells("A2:R2")
    ws1["A2"] = f"{meta_prefix}Nguồn: {os.path.basename(source_label)} | {len(components)} cấu kiện ({total_items_cnt} đầu mục) | Cột A không gộp ô (SUMIF)"
    ws1["A2"].font = f_subtitle
    ws1["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[2].height = 18
    if logo_pack:
        l_bytes, lw, lh = logo_pack
        l_img = OpenpyxlImage(io.BytesIO(l_bytes))
        l_img.anchor = OneCellAnchor(_from=AnchorMarker(col=16, colOff=0, row=0, rowOff=12700), ext=XDRPositiveSize2D(cx=lw * 9525, cy=lh * 9525))
        ws1.add_image(l_img)
    ws1.row_dimensions[3].height = 8

    ws1.row_dimensions[4].height = 18
    ws1.row_dimensions[5].height = 18

    headers_merged = [
        ("A4:A5", "A4", "Cấu kiện"),
        ("B4:B5", "B4", "Tên\ndầm / CK"),
        ("C4:C5", "C4", "Số\nhiệu"),
        ("D4:H5", "D4", "Hình dạng cốt thép\n(nhập kích thước mm)"),
        ("I4:I5", "I4", "Đường\nkính\n(mm)"),
        ("J4:J5", "J4", "Chiều\ndài\n(mm)"),
        ("K4:K5", "K4", "Số\ncấu\nkiện"),
        ("L4:M4", "L4", "Số thanh"),
        ("N4:N5", "N4", "Tổng chiều\ndài (m)"),
        ("O4:O5", "O4", "Tổng trọng\nlượng (kg)"),
        ("P4:P5", "P4", "Ghi chú"),
        ("Q4:Q5", "Q4", "Tọa độ\nX"),
        ("R4:R5", "R4", "Tọa độ\nY"),
    ]
    for rng, top_cell, text_val in headers_merged:
        ws1.merge_cells(rng)
        ws1[top_cell] = text_val

    ws1["L5"] = "Một ck"
    ws1["M5"] = "Toàn bộ"

    for r in (4, 5):
        for col_idx in range(1, 19):
            cell = ws1.cell(row=r, column=col_idx)
            cell.font = f_hdr
            cell.fill = sub_navy_fill if (r == 5 and col_idx in (12, 13)) else navy_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = b_hdr

    col_widths = {
        1: 28.0, 2: 14.5, 3: 8.0, 4: 4.5, 5: 10.0, 6: 10.0, 7: 7.5, 8: 4.5,
        9: 10.0, 10: 11.0, 11: 8.5, 12: 9.5, 13: 10.0, 14: 13.5, 15: 14.5, 16: 38.0,
        17: 13.0, 18: 13.0
    }
    for c_idx, w in col_widths.items():
        ws1.column_dimensions[get_column_letter(c_idx)].width = w

    start_data_row = 6
    curr_row = start_data_row
    items_by_dia = defaultdict(list)

    comp_idx_lookup = {c["disp_name"]: idx_c for idx_c, c in enumerate(components)}
    for row_seq_idx, (comp, item) in enumerate(flat_rows):
        comp_idx = comp_idx_lookup.get(comp["disp_name"], 0)
        fill_row = (zebra_even if (row_seq_idx % 2 == 1) else zebra_odd) if use_row_zebra else (zebra_even if (comp_idx % 2 == 1) else zebra_odd)
        if True:
            r = curr_row
            ws1.row_dimensions[r].height = 30

            ws1[f"A{r}"] = comp["disp_name"]
            ws1[f"B{r}"] = comp["beam_code"]
            ws1[f"C{r}"] = item["sh"]

            stype = item["stype"]
            dims = item["dims"]
            vmap = item["vmap"]
            for col_let in ["D", "E", "F", "G", "H"]:
                if col_let in dims:
                    ws1[f"{col_let}{r}"] = dims[col_let]
                    ws1[f"{col_let}{r}"].number_format = "#,##0"

            ws1[f"I{r}"] = item["dia"]
            ws1[f"I{r}"].number_format = "0"

            if stype == "stirrup":
                ws1[f"J{r}"] = f"=2*(D{r}+E{r})+G{r}+H{r}"
            else:
                ws1[f"J{r}"] = f"=SUM(D{r}:H{r})"
            ws1[f"J{r}"].number_format = "#,##0"

            ws1[f"K{r}"] = comp["sl"]
            ws1[f"L{r}"] = item["cnt_per_ck"]
            ws1[f"M{r}"] = f"=K{r}*L{r}"
            ws1[f"N{r}"] = f"=J{r}*M{r}/1000"
            ws1[f"O{r}"] = f"=N{r}*PI()*(I{r}^2)/4*0.00785"
            ws1[f"P{r}"] = item["note"]
            ws1[f"Q{r}"] = round(float(item.get("x", 0.0) or 0.0), 1)
            ws1[f"Q{r}"].number_format = "0.0"
            ws1[f"R{r}"] = round(float(item.get("y", 0.0) or 0.0), 1)
            ws1[f"R{r}"].number_format = "0.0"

            items_by_dia[item["dia"]].append((item["L"], comp["sl"] * item["cnt_per_ck"], comp["beam_code"], item["sh"]))

            for col_let in ["K", "L", "M"]:
                ws1[f"{col_let}{r}"].number_format = "#,##0"
            ws1[f"N{r}"].number_format = "#,##0.00"
            ws1[f"O{r}"].number_format = "#,##0.00"

            ws1[f"A{r}"].font = f_comp
            ws1[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center")
            ws1[f"B{r}"].font = f_beam
            ws1[f"B{r}"].alignment = Alignment(horizontal="center", vertical="center")
            ws1[f"C{r}"].font = Font(name=FONT_NAME, size=10, bold=True, color="0F172A")
            ws1[f"C{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws1[f"D{r}"].font = f_dim
            ws1[f"D{r}"].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
            ws1[f"H{r}"].font = f_dim
            ws1[f"H{r}"].alignment = Alignment(horizontal="center", vertical="center", text_rotation=180)
            for col_let in ["E", "F", "G"]:
                ws1[f"{col_let}{r}"].font = f_dim
                ws1[f"{col_let}{r}"].alignment = Alignment(horizontal="center", vertical=vmap.get(col_let, "top"))

            for col_let in ["I", "J", "K", "L", "M"]:
                ws1[f"{col_let}{r}"].font = f_data
                ws1[f"{col_let}{r}"].alignment = Alignment(horizontal="center", vertical="center")
            for col_let in ["N", "O"]:
                ws1[f"{col_let}{r}"].font = f_data
                ws1[f"{col_let}{r}"].alignment = Alignment(horizontal="right", vertical="center")
            ws1[f"P{r}"].font = f_note
            ws1[f"P{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            ws1[f"Q{r}"].font = f_note
            ws1[f"Q{r}"].alignment = Alignment(horizontal="right", vertical="center")
            ws1[f"R{r}"].font = f_note
            ws1[f"R{r}"].alignment = Alignment(horizontal="right", vertical="center")
            for cc in range(1, 19):
                cell = ws1.cell(row=r, column=cc)
                cell.fill = fill_row
                if 4 <= cc <= 8:
                    l_b = thin_grey if cc == 4 else no_side
                    r_b = thin_grey if cc == 8 else no_side
                    cell.border = Border(left=l_b, right=r_b, top=item_sep, bottom=item_sep)
                else:
                    cell.border = Border(left=thin_grey, right=thin_grey, top=item_sep, bottom=item_sep)

            img = OpenpyxlImage(io.BytesIO(shape_pngs[stype]))
            marker = AnchorMarker(col=4, colOff=25400, row=r - 1, rowOff=25400)
            size = XDRPositiveSize2D(cx=1778000, cy=330200)
            img.anchor = OneCellAnchor(_from=marker, ext=size)
            ws1.add_image(img)
            curr_row += 1

    end_data_row = curr_row - 1

    tot_row = curr_row
    ws1.row_dimensions[tot_row].height = 22
    ws1.merge_cells(f"A{tot_row}:L{tot_row}")
    ws1[f"A{tot_row}"] = f"TỔNG CỘNG TOÀN BỘ {len(components)} CẤU KIỆN ({total_items_cnt} ĐẦU MỤC THÉP)"
    ws1[f"M{tot_row}"] = f"=SUM(M{start_data_row}:M{end_data_row})"
    ws1[f"N{tot_row}"] = f"=SUM(N{start_data_row}:N{end_data_row})"
    ws1[f"O{tot_row}"] = f"=SUM(O{start_data_row}:O{end_data_row})"
    ws1[f"P{tot_row}"] = "Trọng lượng riêng thép = 7.850 kg/m³"

    ws1[f"M{tot_row}"].number_format = "#,##0"
    ws1[f"N{tot_row}"].number_format = "#,##0.00"
    ws1[f"O{tot_row}"].number_format = "#,##0.00"
    for cc in range(1, 19):
        cell = ws1.cell(row=tot_row, column=cc)
        cell.font = f_total
        cell.fill = total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc in (14, 15) else ("left" if cc == 16 else "center"), vertical="center")

    _write_excel_sign_block(ws1, tot_row + 2, proj, (("A", "D"), ("H", "L"), ("N", "P")), font_name=FONT_NAME)

    dias_used = sorted(items_by_dia.keys())
    ws1.freeze_panes = "A6"
    ws1.print_title_rows = "4:5"
    ws1.page_setup.orientation = ws1.ORIENTATION_LANDSCAPE
    ws1.page_setup.paperSize = ws1.PAPERSIZE_A4
    ws1.sheet_properties.pageSetUpPr.fitToPage = True
    ws1.page_setup.fitToWidth = 1
    ws1.page_setup.fitToHeight = 0

    tcvn_unit = {6: 0.222, 8: 0.395, 10: 0.617, 12: 0.888, 14: 1.208, 16: 1.578, 18: 1.998, 20: 2.466, 22: 2.984, 25: 3.853, 28: 4.834, 32: 6.313, 36: 7.990, 40: 9.865}
    ws2.merge_cells("A1:I1")
    ws2["A1"] = f"BẢNG TỔNG HỢP KHỐI LƯỢNG CỐT THÉP & BIỂU ĐỒ PHÂN BỔ — {title_suffix}"
    ws2["A1"].font = f_title
    ws2["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws2.row_dimensions[1].height = 24

    ws2.merge_cells("A2:I2")
    ws2["A2"] = f"{meta_prefix}Nguồn: {os.path.basename(source_label)} | Dùng SUMIF chuẩn trên cột Cấu kiện (A) và cột Đường kính (I)"
    ws2["A2"].font = f_subtitle
    ws2["A2"].alignment = Alignment(horizontal="left", vertical="center")
    if logo_pack:
        l_bytes, lw, lh = logo_pack
        l_img2 = OpenpyxlImage(io.BytesIO(l_bytes))
        l_img2.anchor = OneCellAnchor(_from=AnchorMarker(col=8, colOff=0, row=0, rowOff=12700), ext=XDRPositiveSize2D(cx=lw * 9525, cy=lh * 9525))
        ws2.add_image(l_img2)
    ws2.row_dimensions[2].height = 18

    ws2["A4"] = "1. TỔNG HỢP THEO ĐƯỜNG KÍNH CỐT THÉP (SUMIF)"
    ws2["A4"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws2.row_dimensions[4].height = 20

    t1_headers = ["Đường kính\nØ (mm)", "Phân loại thép", "Tổng số\nthanh", "Tổng chiều\ndài (m)", "Đơn trọng\n7850 (kg/m)", "Trọng lượng\n7850 (kg)", "Đơn trọng\nTCVN (kg/m)", "Trọng lượng\nTCVN (kg)", "Tỷ trọng\n(%)"]
    ws2.row_dimensions[5].height = 26
    for idx_h, h_txt in enumerate(t1_headers, start=1):
        c = ws2.cell(row=5, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr

    t1_start = 6
    t1_end = t1_start + len(dias_used) - 1
    t1_tot = t1_end + 1
    for idx_d, d_val in enumerate(dias_used):
        r = t1_start + idx_d
        ws2.row_dimensions[r].height = 19
        zf = zebra_even if (idx_d % 2 == 1) else zebra_odd
        ws2.cell(row=r, column=1, value=d_val).number_format = "0"
        ws2.cell(row=r, column=2, value="Thép tròn trơn CB240-T" if d_val < 10 else "Thép vằn CB400-V / CB500-V")
        ws2.cell(row=r, column=3, value=f"=SUMIF('Thong ke thep'!$I${start_data_row}:$I${end_data_row}, A{r}, 'Thong ke thep'!$M${start_data_row}:$M${end_data_row})").number_format = "#,##0"
        ws2.cell(row=r, column=4, value=f"=SUMIF('Thong ke thep'!$I${start_data_row}:$I${end_data_row}, A{r}, 'Thong ke thep'!$N${start_data_row}:$N${end_data_row})").number_format = "#,##0.00"
        ws2.cell(row=r, column=5, value=f"=PI()*(A{r}^2)/4*0.00785").number_format = "0.000"
        ws2.cell(row=r, column=6, value=f"=SUMIF('Thong ke thep'!$I${start_data_row}:$I${end_data_row}, A{r}, 'Thong ke thep'!$O${start_data_row}:$O${end_data_row})").number_format = "#,##0.00"
        ws2.cell(row=r, column=7, value=tcvn_unit.get(d_val, round(math.pi * (d_val ** 2) / 4 * 0.00785, 3))).number_format = "0.000"
        ws2.cell(row=r, column=8, value=f"=D{r}*G{r}").number_format = "#,##0.00"
        ws2.cell(row=r, column=9, value=f"=F{r}/$F${t1_tot}").number_format = "0.0%"
        for cc in range(1, 10):
            cell = ws2.cell(row=r, column=cc)
            cell.font = f_data
            cell.fill = zf
            cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
            cell.alignment = Alignment(horizontal="right" if cc in (4, 6, 8) else ("left" if cc == 2 else "center"), vertical="center")

    ws2.row_dimensions[t1_tot].height = 21
    ws2.merge_cells(f"A{t1_tot}:B{t1_tot}")
    ws2[f"A{t1_tot}"] = "TỔNG CỘNG"
    ws2[f"C{t1_tot}"] = f"=SUM(C{t1_start}:C{t1_end})"
    ws2[f"D{t1_tot}"] = f"=SUM(D{t1_start}:D{t1_end})"
    ws2[f"F{t1_tot}"] = f"=SUM(F{t1_start}:F{t1_end})"
    ws2[f"H{t1_tot}"] = f"=SUM(H{t1_start}:H{t1_end})"
    ws2[f"I{t1_tot}"] = f"=SUM(I{t1_start}:I{t1_end})"
    for col_c, fmt in [(3, "#,##0"), (4, "#,##0.00"), (6, "#,##0.00"), (8, "#,##0.00"), (9, "0.0%")]:
        ws2.cell(row=t1_tot, column=col_c).number_format = fmt
    for cc in range(1, 10):
        cell = ws2.cell(row=t1_tot, column=cc)
        cell.font = f_total
        cell.fill = total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc in (4, 6, 8) else "center", vertical="center")

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Biểu đồ tổng trọng lượng thép theo đường kính (kg)"
    chart.y_axis.title = "Trọng lượng (kg)"
    chart.x_axis.title = "Đường kính (mm)"
    chart.legend = None
    data_ref = Reference(ws2, min_col=6, min_row=5, max_row=t1_end)
    cats_ref = Reference(ws2, min_col=1, min_row=t1_start, max_row=t1_end)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 22.0
    chart.height = 8.5
    ws2.add_chart(chart, f"A{t1_tot + 2}")

    t2_title_row = t1_tot + 19
    ws2[f"A{t2_title_row}"] = f"2. TỔNG HỢP KHỐI LƯỢNG THEO TỪNG CẤU KIỆN ({len(components)} CẤU KIỆN — HÀM SUMIF)"
    ws2[f"A{t2_title_row}"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws2.row_dimensions[t2_title_row].height = 20

    t2_hdr_row = t2_title_row + 1
    ws2.row_dimensions[t2_hdr_row].height = 24
    t2_headers = ["STT", "Cấu kiện", "Số cấu kiện\n(SL)", "Số đầu mục\nthép", "Tổng số\nthanh", "Tổng chiều\ndài (m)", "Tổng trọng\nlượng (kg)", "TL 1 cấu\nkiện (kg)", "Tỷ trọng\n(%)"]
    for idx_h, h_txt in enumerate(t2_headers, start=1):
        c = ws2.cell(row=t2_hdr_row, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr

    t2_start = t2_hdr_row + 1
    t2_end = t2_start + len(components) - 1
    t2_tot = t2_end + 1
    for idx_c, comp in enumerate(components):
        r = t2_start + idx_c
        ws2.row_dimensions[r].height = 18
        zf = zebra_even if (idx_c % 2 == 1) else zebra_odd
        ws2.cell(row=r, column=1, value=idx_c + 1).number_format = "0"
        ws2.cell(row=r, column=2, value=comp["disp_name"])
        ws2.cell(row=r, column=3, value=comp["sl"]).number_format = "#,##0"
        ws2.cell(row=r, column=4, value=len(comp["items"])).number_format = "#,##0"
        ws2.cell(row=r, column=5, value=f"=SUMIF('Thong ke thep'!$A${start_data_row}:$A${end_data_row}, B{r}, 'Thong ke thep'!$M${start_data_row}:$M${end_data_row})").number_format = "#,##0"
        ws2.cell(row=r, column=6, value=f"=SUMIF('Thong ke thep'!$A${start_data_row}:$A${end_data_row}, B{r}, 'Thong ke thep'!$N${start_data_row}:$N${end_data_row})").number_format = "#,##0.00"
        ws2.cell(row=r, column=7, value=f"=SUMIF('Thong ke thep'!$A${start_data_row}:$A${end_data_row}, B{r}, 'Thong ke thep'!$O${start_data_row}:$O${end_data_row})").number_format = "#,##0.00"
        ws2.cell(row=r, column=8, value=f"=G{r}/C{r}").number_format = "#,##0.00"
        ws2.cell(row=r, column=9, value=f"=G{r}/$G${t2_tot}").number_format = "0.0%"
        for cc in range(1, 10):
            cell = ws2.cell(row=r, column=cc)
            cell.font = f_data
            cell.fill = zf
            cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
            cell.alignment = Alignment(horizontal="right" if cc in (6, 7, 8) else ("left" if cc == 2 else "center"), vertical="center")

    ws2.row_dimensions[t2_tot].height = 21
    ws2.merge_cells(f"A{t2_tot}:B{t2_tot}")
    ws2[f"A{t2_tot}"] = f"TỔNG CỘNG {len(components)} CẤU KIỆN"
    ws2[f"C{t2_tot}"] = f"=SUM(C{t2_start}:C{t2_end})"
    ws2[f"D{t2_tot}"] = f"=SUM(D{t2_start}:D{t2_end})"
    ws2[f"E{t2_tot}"] = f"=SUM(E{t2_start}:E{t2_end})"
    ws2[f"F{t2_tot}"] = f"=SUM(F{t2_start}:F{t2_end})"
    ws2[f"G{t2_tot}"] = f"=SUM(G{t2_start}:G{t2_end})"
    ws2[f"I{t2_tot}"] = f"=SUM(I{t2_start}:I{t2_end})"
    for col_c, fmt in [(3, "#,##0"), (4, "#,##0"), (5, "#,##0"), (6, "#,##0.00"), (7, "#,##0.00"), (9, "0.0%")]:
        ws2.cell(row=t2_tot, column=col_c).number_format = fmt
    for cc in range(1, 10):
        cell = ws2.cell(row=t2_tot, column=cc)
        cell.font = f_total
        cell.fill = total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc in (6, 7) else "center", vertical="center")

    _write_excel_sign_block(ws2, t2_tot + 2, proj, (("A", "C"), ("D", "F"), ("G", "I")), font_name=FONT_NAME)

    ws2_widths = {1: 12, 2: 32, 3: 12, 4: 13, 5: 13, 6: 15, 7: 15, 8: 15, 9: 11}
    for c_idx, w in ws2_widths.items():
        ws2.column_dimensions[get_column_letter(c_idx)].width = w
    ws2.page_setup.orientation = ws2.ORIENTATION_LANDSCAPE
    ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
    ws2.sheet_properties.pageSetUpPr.fitToPage = True
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 0

    log_fn("Đang chạy thuật toán tối ưu tổ hợp cắt — ưu tiên Kho phôi dư, tách thép cuộn, xử lý nối >11,7m & tận dụng đoạn dư...")
    sum_rows, pat_rows = optimize_cutting_explicit_sequential_reuse(
        items_by_dia,
        stock_mm=stock_mm,
        reuse_min_mm=reuse_min_mm,
        separate_coil=separate_coil,
        coil_max_dia=8,
        coil_waste_pct=coil_waste_pct,
        splice_mode=splice_mode,
        warehouse_remnants=warehouse_remnants,
        warehouse_tracker=LAST_EXPORT_WAREHOUSE_SNAPSHOT,
    )
    LAST_EXPORT_WAREHOUSE_SNAPSHOT["used_existing_warehouse"] = bool(warehouse_remnants)

    tot_wh_bars = sum(int(ds.get("warehouse_used_bars", 0) or 0) for ds in sum_rows)
    tot_wh_m = sum(float(ds.get("warehouse_used_m", 0.0) or 0.0) for ds in sum_rows)
    wh_note_str = f" | Đã tận dụng Kho phôi cũ: {tot_wh_bars:,} đoạn ({tot_wh_m:,.2f} m)" if tot_wh_bars > 0 else ""

    splice_lbl_map = {"lap_40d": "Nối chồng 40d", "lap_30d": "Nối chồng 30d", "coupler": "Nối Coupler (0d)", "skip": "Tách riêng thanh > cây gốc"}
    coil_lbl = f"Tách thép cuộn ≤Ø8 (hao hụt {coil_waste_pct:.1f}%)" if separate_coil else "Gộp tất cả vào cây phôi"

    ws_cut.merge_cells("A1:O1")
    ws_cut["A1"] = f"BẢNG TỔ HỢP CẮT — TẬN DỤNG ĐOẠN DƯ & ĐỐI SOÁT KHÓA CHÉO — {title_suffix}"
    ws_cut["A1"].font = f_title
    ws_cut["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws_cut.row_dimensions[1].height = 24

    ws_cut.merge_cells("A2:O2")
    ws_cut["A2"] = (
        f"Phôi thép cây: {stock_mm:,} mm | Đoạn dư tận dụng: ≥ {reuse_min_mm:,} mm | "
        f"Xử lý thanh > {stock_mm:,} mm: {splice_lbl_map.get(splice_mode, splice_mode)} | {coil_lbl}{wh_note_str}"
    )
    ws_cut["A2"].font = f_subtitle
    ws_cut["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws_cut.row_dimensions[2].height = 18

    ws_cut["A4"] = "1. TỔNG HỢP TỔ HỢP CẮT — KHÓA CHÉO SỐ LIỆU VỚI BẢNG THỐNG KÊ THÉP (SHEET 1)"
    ws_cut["A4"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws_cut.row_dimensions[4].height = 20

    s3_t1_headers = [
        "Ø\n(mm)", "Số cây phôi\n11,7m cần mua", "Tổng chiều dài\nphôi / cuộn (m)", "Tổng thép\nthành phẩm (m)",
        "Đoạn dư đã tận\ndụng cắt tiếp (m)", "Đoạn dư còn lại\n≥ ngưỡng (m)", "Hao hụt cắt /\nnắn cuộn (m)",
        "Khối lượng\nphôi (kg)", "Khối lượng\nthành phẩm (kg)", "Khối lượng hao\nhụt (kg)",
        "Tỷ lệ hao\nhụt (%)", "SL thanh Sheet 1\n(SUMIF)", "SL đoạn đã cắt\n(SUMIF PA)",
        "Đoạn nối thêm\n(thanh >11,7m)", "Chênh lệch\nkhóa chéo"
    ]
    ws_cut.row_dimensions[5].height = 32
    for idx_h, h_txt in enumerate(s3_t1_headers, start=1):
        c = ws_cut.cell(row=5, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = sub_navy_fill if idx_h >= 12 else navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr

    s3_t1_start = 6
    s3_t1_end = max(s3_t1_start, s3_t1_start + len(sum_rows) - 1)
    s3_t1_tot = s3_t1_end + 1
    s3_t2_title = s3_t1_tot + 2
    s3_t2_hdr = s3_t2_title + 1
    s3_t2_start = s3_t2_hdr + 1
    s3_t2_end = max(s3_t2_start, s3_t2_start + len(pat_rows) - 1)
    s3_t2_tot = s3_t2_end + 1

    stock_m_per_bar = stock_mm / 1000.0
    coil_fill = PatternFill("solid", fgColor="EFF6FF")
    wh_in_fill = PatternFill("solid", fgColor="E0F2FE")
    for idx_d, ds in enumerate(sum_rows):
        r = s3_t1_start + idx_d
        ws_cut.row_dimensions[r].height = 19
        zf = coil_fill if ds.get("is_coil") else (zebra_even if (idx_d % 2 == 1) else zebra_odd)
        ws_cut.cell(row=r, column=1, value=ds["dia"]).number_format = "0"
        ws_cut.cell(row=r, column=2, value=ds["stock_bars"]).number_format = "#,##0"
        if ds.get("is_coil"):
            c_loss = float(ds.get("coil_waste_pct", 1.5)) / 100.0
            ws_cut.cell(row=r, column=3, value=f"=ROUND(D{r}*(1+{c_loss:.4f}), 2)").number_format = "#,##0.00"
        else:
            wh_m_val = round(float(ds.get("warehouse_used_m", 0.0) or 0.0), 2)
            if wh_m_val > 0:
                ws_cut.cell(row=r, column=3, value=f"=B{r}*{stock_m_per_bar}+{wh_m_val:.2f}").number_format = "#,##0.00"
            else:
                ws_cut.cell(row=r, column=3, value=f"=B{r}*{stock_m_per_bar}").number_format = "#,##0.00"
        ws_cut.cell(row=r, column=4, value=f"=SUMIF($B${s3_t2_start}:$B${s3_t2_end}, A{r}, $I${s3_t2_start}:$I${s3_t2_end})").number_format = "#,##0.00"
        ws_cut.cell(row=r, column=5, value=round(ds["reused_offcut_m"], 2)).number_format = "#,##0.00"
        ws_cut.cell(row=r, column=6, value=round(ds["net_reusable_m"], 2)).number_format = "#,##0.00"
        ws_cut.cell(row=r, column=7, value=f"=ROUND(C{r}-D{r}-F{r}, 2)").number_format = "#,##0.00"
        ws_cut.cell(row=r, column=8, value=f"=C{r}*PI()*(A{r}^2)/4*0.00785").number_format = "#,##0.00"
        ws_cut.cell(row=r, column=9, value=f"=D{r}*PI()*(A{r}^2)/4*0.00785").number_format = "#,##0.00"
        ws_cut.cell(row=r, column=10, value=f"=G{r}*PI()*(A{r}^2)/4*0.00785").number_format = "#,##0.00"
        ws_cut.cell(row=r, column=11, value=f"=IF(H{r}>0, J{r}/H{r}, 0)").number_format = "0.00%"
        ws_cut.cell(row=r, column=12, value=f"=SUMIF('Thong ke thep'!$I${start_data_row}:$I${end_data_row}, A{r}, 'Thong ke thep'!$M${start_data_row}:$M${end_data_row})").number_format = "#,##0"
        ws_cut.cell(row=r, column=13, value=f"=SUMIF($B${s3_t2_start}:$B${s3_t2_end}, A{r}, $E${s3_t2_start}:$E${s3_t2_end})").number_format = "#,##0"
        ws_cut.cell(row=r, column=14, value=int(ds.get("extra_splice_bars", 0))).number_format = "#,##0"
        ws_cut.cell(row=r, column=15, value=f"=M{r}-L{r}-N{r}").number_format = "#,##0"
        for cc in range(1, 16):
            cell = ws_cut.cell(row=r, column=cc)
            cell.font = f_ok if cc == 15 else f_data
            cell.fill = ok_fill if cc == 15 else zf
            cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
            cell.alignment = Alignment(horizontal="right" if cc in range(3, 15) else "center", vertical="center")

    ws_cut.row_dimensions[s3_t1_tot].height = 21
    ws_cut[f"A{s3_t1_tot}"] = "TỔNG"
    for col_i in (2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14, 15):
        col_l = get_column_letter(col_i)
        ws_cut[f"{col_l}{s3_t1_tot}"] = f"=SUM({col_l}{s3_t1_start}:{col_l}{s3_t1_end})"
    ws_cut[f"K{s3_t1_tot}"] = f"=IF(H{s3_t1_tot}>0, J{s3_t1_tot}/H{s3_t1_tot}, 0)"
    for col_c, fmt in [(2, "#,##0"), (3, "#,##0.00"), (4, "#,##0.00"), (5, "#,##0.00"), (6, "#,##0.00"),
                       (7, "#,##0.00"), (8, "#,##0.00"), (9, "#,##0.00"), (10, "#,##0.00"), (11, "0.00%"),
                       (12, "#,##0"), (13, "#,##0"), (14, "#,##0"), (15, "#,##0")]:
        ws_cut.cell(row=s3_t1_tot, column=col_c).number_format = fmt
    for cc in range(1, 16):
        cell = ws_cut.cell(row=s3_t1_tot, column=cc)
        cell.font = f_ok if cc == 15 else f_total
        cell.fill = ok_fill if cc == 15 else total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc in range(3, 15) else "center", vertical="center")

    ws_cut[f"A{s3_t2_title}"] = f"2. BẢNG HƯỚNG DẪN CHIỀU DÀI ĐOẠN CẮT & TẬN DỤNG ĐOẠN DƯ ({len(pat_rows)} PHƯƠNG ÁN)"
    ws_cut[f"A{s3_t2_title}"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws_cut.row_dimensions[s3_t2_title].height = 20

    ws_cut.row_dimensions[s3_t2_hdr].height = 26
    s3_t2_headers = [
        "Mã PA\ncắt", "Ø\n(mm)", "Nguồn phôi cắt\n(Cây gốc / Phôi dư / Cuộn)", "Số cây /\nđoạn cắt",
        "Tổng thanh\ncắt ra (thanh)", "Chiều dài các đoạn\ncắt trên 1 cây (mm)", "Chi tiết cấu kiện &\nsố hiệu thanh cắt",
        "Đoạn dư cuối\n1 cây (mm)", "Tổng chiều dài\nthành phẩm (m)", "Tổng đoạn dư\ncuối cùng (m)",
        "Khối lượng hao\nhụt (kg)", "Trạng thái tận dụng"
    ]
    for idx_h, h_txt in enumerate(s3_t2_headers, start=1):
        c = ws_cut.cell(row=s3_t2_hdr, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr

    for idx_p, pr in enumerate(pat_rows):
        r = s3_t2_start + idx_p
        ws_cut.row_dimensions[r].height = 19
        zf = coil_fill if pr.get("is_coil") else (wh_in_fill if pr.get("is_warehouse_input") else (reuse_fill if pr["is_highlight"] else (zebra_even if (idx_p % 2 == 1) else zebra_odd)))
        ws_cut.cell(row=r, column=1, value=pr["pa_id"])
        ws_cut.cell(row=r, column=2, value=pr["dia"]).number_format = "0"
        ws_cut.cell(row=r, column=3, value=pr["source_label"])
        ws_cut.cell(row=r, column=4, value=pr["n_bars"]).number_format = "#,##0"
        ws_cut.cell(row=r, column=5, value=f"=D{r}*{pr['pieces_per_bar']}").number_format = "#,##0"
        ws_cut.cell(row=r, column=6, value=pr["cut_lengths"])
        ws_cut.cell(row=r, column=7, value=pr["cut_detail"])
        ws_cut.cell(row=r, column=8, value=pr["rem_mm"]).number_format = "#,##0"
        donor_l = pr["donor_len"]
        ws_cut.cell(row=r, column=9, value=f"=D{r}*({donor_l}-H{r})/1000").number_format = "#,##0.00"
        uncons = pr["unconsumed_bars"]
        ws_cut.cell(row=r, column=10, value=f"={uncons}*H{r}/1000").number_format = "#,##0.00"
        ws_cut.cell(row=r, column=11, value=f"=IF(H{r}<{reuse_min_mm}, J{r}*PI()*(B{r}^2)/4*0.00785, 0)").number_format = "#,##0.00"
        ws_cut.cell(row=r, column=12, value=pr["status"])
        for cc in range(1, 13):
            cell = ws_cut.cell(row=r, column=cc)
            cell.font = f_data
            cell.fill = zf
            cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
            cell.alignment = Alignment(horizontal="left" if cc in (3, 6, 7, 12) else ("right" if cc in (9, 10, 11) else "center"), vertical="center")

    ws_cut.row_dimensions[s3_t2_tot].height = 21
    ws_cut.merge_cells(f"A{s3_t2_tot}:C{s3_t2_tot}")
    ws_cut[f"A{s3_t2_tot}"] = "TỔNG CỘNG"
    ws_cut[f"D{s3_t2_tot}"] = f"=SUM(D{s3_t2_start}:D{s3_t2_end})"
    ws_cut[f"E{s3_t2_tot}"] = f"=SUM(E{s3_t2_start}:E{s3_t2_end})"
    ws_cut[f"I{s3_t2_tot}"] = f"=SUM(I{s3_t2_start}:I{s3_t2_end})"
    ws_cut[f"J{s3_t2_tot}"] = f"=SUM(J{s3_t2_start}:J{s3_t2_end})"
    ws_cut[f"K{s3_t2_tot}"] = f"=SUM(K{s3_t2_start}:K{s3_t2_end})"
    for col_c, fmt in [(4, "#,##0"), (5, "#,##0"), (9, "#,##0.00"), (10, "#,##0.00"), (11, "#,##0.00")]:
        ws_cut.cell(row=s3_t2_tot, column=col_c).number_format = fmt
    for cc in range(1, 13):
        cell = ws_cut.cell(row=s3_t2_tot, column=cc)
        cell.font = f_total
        cell.fill = total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc in (9, 10, 11) else "center", vertical="center")

    s3_widths = {1: 11, 2: 12, 3: 26, 4: 13, 5: 13, 6: 25, 7: 36, 8: 13, 9: 15, 10: 15, 11: 15, 12: 34, 13: 13, 14: 13, 15: 12}
    for c_idx, w in s3_widths.items():
        ws_cut.column_dimensions[get_column_letter(c_idx)].width = w
    ws_cut.page_setup.orientation = ws_cut.ORIENTATION_LANDSCAPE
    ws_cut.page_setup.paperSize = ws_cut.PAPERSIZE_A4
    ws_cut.sheet_properties.pageSetUpPr.fitToPage = True
    ws_cut.page_setup.fitToWidth = 1
    ws_cut.page_setup.fitToHeight = 0

    # ---- SHEET 4: PHIẾU CẮT BÃI CÓ SƠ ĐỒ THANH CẮT MÀU & KHO PHÔI DƯ ----
    ws_shop.merge_cells("A1:J1")
    ws_shop["A1"] = f"PHIẾU GIAO CẮT THÉP TẠI BÃI & KHO PHÔI DƯ LUÂN CHUYỂN — {title_suffix}"
    ws_shop["A1"].font = f_title
    ws_shop["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws_shop.row_dimensions[1].height = 24

    ws_shop.merge_cells("A2:J2")
    ws_shop["A2"] = f"{meta_prefix}Phần A — Kho phôi dư ≥ {reuse_min_mm:,} mm lưu kho luân chuyển | Phần B — Phiếu lệnh cắt thép kèm Sơ đồ thanh cắt màu tỷ lệ{wh_note_str}"
    ws_shop["A2"].font = f_subtitle
    ws_shop["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws_shop.row_dimensions[2].height = 18

    rem_items = [pr for pr in pat_rows if pr["is_warehouse_remnant"]]
    ws_shop["A4"] = f"A. KHO PHÔI DƯ LUÂN CHUYỂN (ĐOẠN DƯ ≥ {reuse_min_mm:,} mm SẴN SÀNG CẤP CHO ĐỢT SAU — {len(rem_items)} MÃ PHÔI)"
    ws_shop["A4"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws_shop.row_dimensions[4].height = 20

    sh_a_hdr = 5
    ws_shop.row_dimensions[sh_a_hdr].height = 24
    sh_a_headers = ["STT", "Mã phôi dư", "Đường kính\nØ (mm)", "Chiều dài 1\nđoạn dư (mm)", "Số lượng\nđoạn dư", "Tổng chiều\ndài dư (m)", "Trọng lượng\nphôi dư (kg)", "Nguồn gốc cắt", "Ghi chú cấp phát đợt sau"]
    ws_shop.merge_cells(f"I{sh_a_hdr}:J{sh_a_hdr}")
    for idx_h, h_txt in enumerate(sh_a_headers, start=1):
        c = ws_shop.cell(row=sh_a_hdr, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = sub_navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr
    ws_shop.cell(row=sh_a_hdr, column=10).fill = sub_navy_fill
    ws_shop.cell(row=sh_a_hdr, column=10).border = b_hdr

    sh_a_start = 6
    if rem_items:
        for idx_r, pr in enumerate(rem_items):
            r = sh_a_start + idx_r
            ws_shop.row_dimensions[r].height = 19
            ws_shop.merge_cells(f"I{r}:J{r}")
            ws_shop.cell(row=r, column=1, value=idx_r + 1).number_format = "0"
            ws_shop.cell(row=r, column=2, value=f"PD-{pr['pa_id']}")
            ws_shop.cell(row=r, column=3, value=pr["dia"]).number_format = "0"
            ws_shop.cell(row=r, column=4, value=pr["rem_mm"]).number_format = "#,##0"
            ws_shop.cell(row=r, column=5, value=pr["unconsumed_bars"]).number_format = "#,##0"
            ws_shop.cell(row=r, column=6, value=f"=D{r}*E{r}/1000").number_format = "#,##0.00"
            ws_shop.cell(row=r, column=7, value=f"=F{r}*PI()*(C{r}^2)/4*0.00785").number_format = "#,##0.00"
            ws_shop.cell(row=r, column=8, value=f"Dư từ PA {pr['pa_id']} ({pr['cut_lengths']})")
            ws_shop.cell(row=r, column=9, value="Sẵn sàng cắt thép đai / thép cấu tạo / thanh ngắn đợt sau")
            for cc in range(1, 11):
                cell = ws_shop.cell(row=r, column=cc)
                cell.font = f_data
                cell.fill = reuse_fill
                cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
                cell.alignment = Alignment(horizontal="left" if cc in (8, 9) else ("right" if cc in (6, 7) else "center"), vertical="center")
        sh_a_end = sh_a_start + len(rem_items) - 1
    else:
        ws_shop.row_dimensions[sh_a_start].height = 19
        ws_shop.merge_cells(f"A{sh_a_start}:J{sh_a_start}")
        ws_shop[f"A{sh_a_start}"] = f"Không còn đoạn dư ≥ {reuse_min_mm:,} mm lưu kho (toàn bộ đoạn dư đã được tận dụng hết)."
        ws_shop[f"A{sh_a_start}"].font = f_data
        sh_a_end = sh_a_start

    sh_a_tot = sh_a_end + 1
    ws_shop.row_dimensions[sh_a_tot].height = 21
    ws_shop.merge_cells(f"A{sh_a_tot}:D{sh_a_tot}")
    ws_shop.merge_cells(f"I{sh_a_tot}:J{sh_a_tot}")
    ws_shop[f"A{sh_a_tot}"] = "TỔNG PHÔI DƯ LƯU KHO LUÂN CHUYỂN"
    if rem_items:
        ws_shop[f"E{sh_a_tot}"] = f"=SUM(E{sh_a_start}:E{sh_a_end})"
        ws_shop[f"F{sh_a_tot}"] = f"=SUM(F{sh_a_start}:F{sh_a_end})"
        ws_shop[f"G{sh_a_tot}"] = f"=SUM(G{sh_a_start}:G{sh_a_end})"
    else:
        ws_shop[f"E{sh_a_tot}"] = 0
        ws_shop[f"F{sh_a_tot}"] = 0
        ws_shop[f"G{sh_a_tot}"] = 0
    ws_shop[f"E{sh_a_tot}"].number_format = "#,##0"
    ws_shop[f"F{sh_a_tot}"].number_format = "#,##0.00"
    ws_shop[f"G{sh_a_tot}"].number_format = "#,##0.00"
    for cc in range(1, 11):
        cell = ws_shop.cell(row=sh_a_tot, column=cc)
        cell.font = f_total
        cell.fill = total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc in (6, 7) else "center", vertical="center")

    sh_b_title = sh_a_tot + 2
    ws_shop.merge_cells(f"A{sh_b_title}:J{sh_b_title}")
    ws_shop[f"A{sh_b_title}"] = (
        f"B. PHIẾU LỆNH CẮT THÉP NGOÀI BÃI GIA CÔNG ({len(pat_rows)} LỆNH CẮT)  —  "
        "Chú thích sơ đồ màu: [Xanh dương/Ngọc = Đoạn cắt]  [Vàng cam = Phôi dư lưu kho]  [Đỏ = Đầu mẩu hao hụt]"
    )
    ws_shop[f"A{sh_b_title}"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws_shop.row_dimensions[sh_b_title].height = 20

    sh_b_hdr = sh_b_title + 1
    ws_shop.row_dimensions[sh_b_hdr].height = 26
    sh_b_headers = [
        "Lệnh\ncắt", "Ø\n(mm)", "Lấy phôi từ", "SL cây /\nđoạn lấy",
        "Quy cách cắt trên mỗi cây (mm)", "Cấu kiện & Số hiệu nhận thép",
        "Đoạn dư\ncuối (mm)", "Xử lý đoạn dư", "Sơ đồ thanh cắt có màu\n(tỷ lệ trực quan)", "Tổ đội ký\nxác nhận"
    ]
    for idx_h, h_txt in enumerate(sh_b_headers, start=1):
        c = ws_shop.cell(row=sh_b_hdr, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr

    log_fn(f"Đang vẽ sơ đồ thanh cắt có màu cho {len(pat_rows)} lệnh cắt (Sheet 4)...")
    cut_bar_png_cache = {}
    sh_b_start = sh_b_hdr + 1
    for idx_p, pr in enumerate(pat_rows):
        r = sh_b_start + idx_p
        ws_shop.row_dimensions[r].height = 25.5
        zf = coil_fill if pr.get("is_coil") else (wh_in_fill if pr.get("is_warehouse_input") else (reuse_fill if pr["is_highlight"] else (zebra_even if (idx_p % 2 == 1) else zebra_odd)))
        ws_shop.cell(row=r, column=1, value=pr["pa_id"])
        ws_shop.cell(row=r, column=2, value=pr["dia"]).number_format = "0"
        ws_shop.cell(row=r, column=3, value=pr["source_label"])
        ws_shop.cell(row=r, column=4, value=pr["n_bars"]).number_format = "#,##0"
        ws_shop.cell(row=r, column=5, value=pr["cut_lengths"])
        ws_shop.cell(row=r, column=6, value=pr["cut_detail"])
        ws_shop.cell(row=r, column=7, value=pr["rem_mm"]).number_format = "#,##0"
        ws_shop.cell(row=r, column=8, value=pr["status"])
        ws_shop.cell(row=r, column=9, value="")
        ws_shop.cell(row=r, column=10, value="")
        for cc in range(1, 11):
            cell = ws_shop.cell(row=r, column=cc)
            cell.font = f_data
            cell.fill = zf
            cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
            cell.alignment = Alignment(horizontal="left" if cc in (3, 5, 6, 8) else "center", vertical="center")

        bar_key = (int(pr["donor_len"] or 0), tuple(pr.get("cut_segments") or []), int(pr["rem_mm"] or 0), int(reuse_min_mm), bool(pr.get("is_coil")))
        if bar_key not in cut_bar_png_cache:
            cut_bar_png_cache[bar_key] = render_cutting_bar_bytes(
                donor_len=bar_key[0], cut_segments=bar_key[1], rem_mm=bar_key[2], reuse_min_mm=bar_key[3], is_coil=bar_key[4]
            ).getvalue()
        img_bar = OpenpyxlImage(io.BytesIO(cut_bar_png_cache[bar_key]))
        img_bar.anchor = OneCellAnchor(
            _from=AnchorMarker(col=8, colOff=38100, row=r - 1, rowOff=38100),
            ext=XDRPositiveSize2D(cx=220 * 9525, cy=24 * 9525),
        )
        ws_shop.add_image(img_bar)

    shop_widths = {1: 11, 2: 8, 3: 24, 4: 11, 5: 25, 6: 34, 7: 11, 8: 30, 9: 33, 10: 14}
    for c_idx, w in shop_widths.items():
        ws_shop.column_dimensions[get_column_letter(c_idx)].width = w
    ws_shop.page_setup.orientation = ws_shop.ORIENTATION_LANDSCAPE
    ws_shop.page_setup.paperSize = ws_shop.PAPERSIZE_A4
    ws_shop.sheet_properties.pageSetUpPr.fitToPage = True
    ws_shop.page_setup.fitToWidth = 1
    ws_shop.page_setup.fitToHeight = 0

    # ---- SHEET 5: DỰ TOÁN CHI PHÍ THÉP & KIỂM SOÁT HÀM LƯỢNG (kg/m³) ----
    log_fn("Đang tạo Sheet 5 — Dự toán chi phí thép, tiết kiệm kho phôi & kiểm soát hàm lượng (kg/m³)...")
    ccfg = cost_cfg if isinstance(cost_cfg, dict) else load_cost_concrete_config()
    coil_price = int(ccfg.get("coil_price", 16500) or 0)
    bar_price = int(ccfg.get("bar_price", 16800) or 0)
    labor_price = int(ccfg.get("labor_price", 4500) or 0)
    min_ratio = int(ccfg.get("min_ratio", 50) or 50)
    max_ratio = int(ccfg.get("max_ratio", 220) or 220)
    conc_vols = ccfg.get("concrete_vols") or {}

    input_blue_fill = PatternFill("solid", fgColor="DBEAFE")
    kpi_fill = PatternFill("solid", fgColor="F8FAFC")
    kpi_green_fill = PatternFill("solid", fgColor="DCFCE7")
    kpi_amber_fill = PatternFill("solid", fgColor="FEF3C7")
    f_input = Font(name=FONT_NAME, size=10, bold=True, color="1D4ED8")
    f_kpi_lbl = Font(name=FONT_NAME, size=9, bold=True, color="475569")
    f_kpi_val = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")

    ws_cost.merge_cells("A1:K1")
    ws_cost["A1"] = f"DỰ TOÁN CHI PHÍ CỐT THÉP & KIỂM SOÁT HÀM LƯỢNG (kg/m³) — {title_suffix}"
    ws_cost["A1"].font = f_title
    ws_cost["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws_cost.row_dimensions[1].height = 24

    ws_cost.merge_cells("A2:K2")
    ws_cost["A2"] = f"{meta_prefix}Liên kết công thức tự động với Sheet 2 & Sheet 3 — Có thể sửa trực tiếp các ô màu xanh dương (đơn giá & thể tích bê tông)"
    ws_cost["A2"].font = f_subtitle
    ws_cost["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws_cost.row_dimensions[2].height = 18
    if logo_pack:
        l_bytes, lw, lh = logo_pack
        l_img5 = OpenpyxlImage(io.BytesIO(l_bytes))
        l_img5.anchor = OneCellAnchor(_from=AnchorMarker(col=9, colOff=0, row=0, rowOff=12700), ext=XDRPositiveSize2D(cx=lw * 9525, cy=lh * 9525))
        ws_cost.add_image(l_img5)

    ws_cost["A4"] = "0. THÔNG SỐ ĐƠN GIÁ & NGƯỠNG KIỂM SOÁT ĐẦU VÀO (SỬA TRỰC TIẾP TRÊN EXCEL)"
    ws_cost["A4"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws_cost.row_dimensions[4].height = 20

    ws_cost.row_dimensions[5].height = 22
    ws_cost.row_dimensions[6].height = 22
    param_blocks = [
        ("A", "B", "Đơn giá thép cuộn ≤Ø8\n(VNĐ/kg)", coil_price, "#,##0"),
        ("C", "D", "Đơn giá thép cây ≥Ø10\n(VNĐ/kg)", bar_price, "#,##0"),
        ("E", "F", "Nhân công GC & LĐ\n(VNĐ/kg)", labor_price, "#,##0"),
        ("G", "H", "Ngưỡng hàm lượng thấp\n(kg/m³)", min_ratio, "#,##0"),
        ("I", "J", "Ngưỡng hàm lượng cao\n(kg/m³)", max_ratio, "#,##0"),
    ]
    for c_st, c_en, p_lbl, p_val, p_fmt in param_blocks:
        ws_cost.merge_cells(f"{c_st}5:{c_en}5")
        ws_cost.merge_cells(f"{c_st}6:{c_en}6")
        ws_cost[f"{c_st}5"] = p_lbl
        ws_cost[f"{c_st}6"] = p_val
        ws_cost[f"{c_st}6"].number_format = p_fmt
        for c_let in (c_st, c_en):
            h_c = ws_cost[f"{c_let}5"]
            h_c.font = f_hdr
            h_c.fill = sub_navy_fill
            h_c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            h_c.border = b_hdr
            v_c = ws_cost[f"{c_let}6"]
            v_c.font = f_input
            v_c.fill = input_blue_fill
            v_c.alignment = Alignment(horizontal="center", vertical="center")
            v_c.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=med_navy)

    ws_cost["K5"] = "Đơn vị tiền"
    ws_cost["K5"].font = f_hdr
    ws_cost["K5"].fill = sub_navy_fill
    ws_cost["K5"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cost["K5"].border = b_hdr
    ws_cost["K6"] = "VNĐ"
    ws_cost["K6"].font = f_total
    ws_cost["K6"].fill = total_fill
    ws_cost["K6"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cost["K6"].border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=med_navy)

    # Bảng 1: Dự toán chi phí theo Ø
    ws_cost["A8"] = "1. DỰ TOÁN CHI PHÍ VẬT TƯ THÉP, NHÂN CÔNG & HAO HỤT THEO ĐƯỜNG KÍNH Ø"
    ws_cost["A8"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws_cost.row_dimensions[8].height = 20

    c1_hdr = 9
    ws_cost.row_dimensions[c1_hdr].height = 28
    c1_headers = [
        "Ø\n(mm)", "Chủng\nloại", "KL thành phẩm\n(kg)", "KL phôi cắt\n(kg)",
        "KL kho cũ\ntận dụng (kg)", "KL cần mua\nmới (kg)", "KL hao hụt\n(kg)",
        "Đơn giá VT\n(VNĐ/kg)", "Thành tiền mua\nthép mới (VNĐ)", "Chi phí nhân\ncông (VNĐ)", "Tổng chi phí\n(VNĐ)"
    ]
    for idx_h, h_txt in enumerate(c1_headers, start=1):
        c = ws_cost.cell(row=c1_hdr, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr

    c1_start = 10
    c1_end = max(c1_start, c1_start + len(sum_rows) - 1)
    c1_tot = c1_end + 1
    for idx_d, ds in enumerate(sum_rows):
        r = c1_start + idx_d
        s3_r = s3_t1_start + idx_d
        ws_cost.row_dimensions[r].height = 20
        zf = coil_fill if ds.get("is_coil") else (zebra_even if (idx_d % 2 == 1) else zebra_odd)
        wh_used_kg = round(float(ds.get("warehouse_used_m", 0.0) or 0.0) * math.pi * (ds["dia"] ** 2) / 4.0 * 0.00785, 2)

        ws_cost.cell(row=r, column=1, value=f"='To hop cat - Phoi thep'!A{s3_r}").number_format = "0"
        ws_cost.cell(row=r, column=2, value="Thép cuộn" if ds.get("is_coil") else "Thép cây")
        ws_cost.cell(row=r, column=3, value=f"='To hop cat - Phoi thep'!I{s3_r}").number_format = "#,##0.00"
        ws_cost.cell(row=r, column=4, value=f"='To hop cat - Phoi thep'!H{s3_r}").number_format = "#,##0.00"
        ws_cost.cell(row=r, column=5, value=wh_used_kg).number_format = "#,##0.00"
        ws_cost.cell(row=r, column=6, value=f"=MAX(0, D{r}-E{r})").number_format = "#,##0.00"
        ws_cost.cell(row=r, column=7, value=f"='To hop cat - Phoi thep'!J{s3_r}").number_format = "#,##0.00"
        ws_cost.cell(row=r, column=8, value=f'=IF(B{r}="Thép cuộn", $A$6, $C$6)').number_format = "#,##0"
        ws_cost.cell(row=r, column=9, value=f"=ROUND(F{r}*H{r}, 0)").number_format = "#,##0"
        ws_cost.cell(row=r, column=10, value=f"=ROUND(C{r}*$E$6, 0)").number_format = "#,##0"
        ws_cost.cell(row=r, column=11, value=f"=I{r}+J{r}").number_format = "#,##0"
        for cc in range(1, 12):
            cell = ws_cost.cell(row=r, column=cc)
            cell.font = f_total if cc == 11 else f_data
            cell.fill = zf
            cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
            cell.alignment = Alignment(horizontal="right" if cc >= 3 else "center", vertical="center")

    ws_cost.row_dimensions[c1_tot].height = 22
    ws_cost.merge_cells(f"A{c1_tot}:B{c1_tot}")
    ws_cost[f"A{c1_tot}"] = "TỔNG CỘNG"
    for col_i in (3, 4, 5, 6, 7, 9, 10, 11):
        col_l = get_column_letter(col_i)
        ws_cost[f"{col_l}{c1_tot}"] = f"=SUM({col_l}{c1_start}:{col_l}{c1_end})"
    ws_cost[f"H{c1_tot}"] = f"=IF(F{c1_tot}>0, ROUND(I{c1_tot}/F{c1_tot}, 0), 0)"
    for col_c, fmt in [(3, "#,##0.00"), (4, "#,##0.00"), (5, "#,##0.00"), (6, "#,##0.00"), (7, "#,##0.00"),
                       (8, "#,##0"), (9, "#,##0"), (10, "#,##0"), (11, "#,##0")]:
        ws_cost.cell(row=c1_tot, column=col_c).number_format = fmt
    for cc in range(1, 12):
        cell = ws_cost.cell(row=c1_tot, column=cc)
        cell.font = f_total
        cell.fill = total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc >= 3 else "center", vertical="center")

    # Thanh KPI tổng quan tài chính
    kpi_r = c1_tot + 2
    ws_cost.row_dimensions[kpi_r].height = 18
    ws_cost.row_dimensions[kpi_r + 1].height = 23
    kpi_specs = [
        ("A", "C", "TỔNG CHI PHÍ DỰ KIẾN (VNĐ)", f"=K{c1_tot}", "#,##0", kpi_fill),
        ("D", "F", "GIÁ TRỊ HAO HỤT CẮT (VNĐ)", f"=ROUND(SUMPRODUCT(G{c1_start}:G{c1_end}, H{c1_start}:H{c1_end}), 0)", "#,##0", kpi_amber_fill),
        ("G", "I", "TIẾT KIỆM NHỜ KHO PHÔI CŨ (VNĐ)", f"=ROUND(SUMPRODUCT(E{c1_start}:E{c1_end}, H{c1_start}:H{c1_end}), 0)", "#,##0", kpi_green_fill),
        ("J", "K", "ĐƠN GIÁ BQ / kg TP (VNĐ/kg)", f"=IF(C{c1_tot}>0, ROUND(K{c1_tot}/C{c1_tot}, 0), 0)", "#,##0", kpi_fill),
    ]
    for c_st, c_en, k_lbl, k_fml, k_fmt, k_bg in kpi_specs:
        ws_cost.merge_cells(f"{c_st}{kpi_r}:{c_en}{kpi_r}")
        ws_cost.merge_cells(f"{c_st}{kpi_r+1}:{c_en}{kpi_r+1}")
        ws_cost[f"{c_st}{kpi_r}"] = k_lbl
        ws_cost[f"{c_st}{kpi_r+1}"] = k_fml
        ws_cost[f"{c_st}{kpi_r+1}"].number_format = k_fmt
        s_col_i = openpyxl.utils.column_index_from_string(c_st)
        e_col_i = openpyxl.utils.column_index_from_string(c_en)
        for ci in range(s_col_i, e_col_i + 1):
            c_top = ws_cost.cell(row=kpi_r, column=ci)
            c_top.font = f_kpi_lbl
            c_top.fill = k_bg
            c_top.alignment = Alignment(horizontal="center", vertical="center")
            c_top.border = Border(left=thin_grey, right=thin_grey, top=med_navy)
            c_bot = ws_cost.cell(row=kpi_r + 1, column=ci)
            c_bot.font = f_kpi_val
            c_bot.fill = k_bg
            c_bot.alignment = Alignment(horizontal="center", vertical="center")
            c_bot.border = Border(left=thin_grey, right=thin_grey, bottom=med_navy)

    # Bảng 2: Kiểm soát hàm lượng cốt thép theo cấu kiện (kg/m³)
    c2_title = kpi_r + 3
    ws_cost[f"A{c2_title}"] = f"2. KIỂM SOÁT HÀM LƯỢNG CỐT THÉP THEO TỪNG CẤU KIỆN ({len(components)} CẤU KIỆN — kg/m³ BÊ TÔNG)"
    ws_cost[f"A{c2_title}"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws_cost.row_dimensions[c2_title].height = 20

    c2_hdr = c2_title + 1
    ws_cost.row_dimensions[c2_hdr].height = 28
    ws_cost.merge_cells(f"B{c2_hdr}:C{c2_hdr}")
    ws_cost.merge_cells(f"H{c2_hdr}:I{c2_hdr}")
    c2_hdr_map = {
        1: "STT", 2: "Cấu kiện", 4: "SL\ncấu kiện", 5: "Tổng KL\nthép (kg)",
        6: "Thể tích BT\n(m³) [Nhập]", 7: "Hàm lượng\n(kg/m³)", 8: "Đánh giá hàm lượng\n(so ngưỡng)",
        10: "Chi phí thép\nước tính (VNĐ)", 11: "Chi phí / 1m³ BT\n(VNĐ/m³)",
    }
    for col_i, h_txt in c2_hdr_map.items():
        ws_cost.cell(row=c2_hdr, column=col_i, value=h_txt)
    for cc in range(1, 12):
        cell = ws_cost.cell(row=c2_hdr, column=cc)
        cell.font = f_hdr
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = b_hdr

    c2_start = c2_hdr + 1
    c2_end = max(c2_start, c2_start + len(components) - 1)
    c2_tot = c2_end + 1
    for idx_c, comp in enumerate(components):
        r = c2_start + idx_c
        s2_r = t2_start + idx_c
        ws_cost.row_dimensions[r].height = 20
        zf = zebra_even if (idx_c % 2 == 1) else zebra_odd
        ws_cost.merge_cells(f"B{r}:C{r}")
        ws_cost.merge_cells(f"H{r}:I{r}")

        v_bt = float(conc_vols.get(comp["disp_name"], conc_vols.get(comp.get("beam_code", ""), 0.0)) or 0.0)
        ws_cost.cell(row=r, column=1, value=idx_c + 1).number_format = "0"
        ws_cost.cell(row=r, column=2, value=f"='Tong hop & Bieu do'!B{s2_r}")
        ws_cost.cell(row=r, column=4, value=f"='Tong hop & Bieu do'!C{s2_r}").number_format = "#,##0"
        ws_cost.cell(row=r, column=5, value=f"='Tong hop & Bieu do'!G{s2_r}").number_format = "#,##0.00"
        ws_cost.cell(row=r, column=6, value=round(v_bt, 3)).number_format = "#,##0.00"
        ws_cost.cell(row=r, column=7, value=f"=IF(F{r}>0, E{r}/F{r}, 0)").number_format = "#,##0.0"
        ws_cost.cell(row=r, column=8, value=f'=IF(F{r}<=0, "Nhập V bê tông (m³)", IF(G{r}>$I$6, "⚠ Cao (> ngưỡng)", IF(G{r}<$G$6, "⚠ Thấp (< ngưỡng)", "✓ Hợp lý")))')
        ws_cost.cell(row=r, column=10, value=f"=IF($C${c1_tot}>0, ROUND(E{r}*($K${c1_tot}/$C${c1_tot}), 0), 0)").number_format = "#,##0"
        ws_cost.cell(row=r, column=11, value=f"=IF(F{r}>0, ROUND(J{r}/F{r}, 0), 0)").number_format = "#,##0"

        for cc in range(1, 12):
            cell = ws_cost.cell(row=r, column=cc)
            cell.font = f_input if cc == 6 else (f_total if cc == 7 else f_data)
            cell.fill = input_blue_fill if cc == 6 else zf
            cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
            cell.alignment = Alignment(
                horizontal="left" if cc in (2, 3) else ("right" if cc in (5, 6, 7, 10, 11) else "center"),
                vertical="center",
            )

    ws_cost.row_dimensions[c2_tot].height = 22
    ws_cost.merge_cells(f"A{c2_tot}:C{c2_tot}")
    ws_cost.merge_cells(f"H{c2_tot}:I{c2_tot}")
    ws_cost[f"A{c2_tot}"] = f"TỔNG CỘNG / BÌNH QUÂN ({len(components)} CẤU KIỆN)"
    ws_cost[f"D{c2_tot}"] = f"=SUM(D{c2_start}:D{c2_end})"
    ws_cost[f"E{c2_tot}"] = f"=SUM(E{c2_start}:E{c2_end})"
    ws_cost[f"F{c2_tot}"] = f"=SUM(F{c2_start}:F{c2_end})"
    ws_cost[f"G{c2_tot}"] = f"=IF(F{c2_tot}>0, E{c2_tot}/F{c2_tot}, 0)"
    ws_cost[f"H{c2_tot}"] = f'=IF(F{c2_tot}<=0, "Chưa nhập tổng V bê tông", IF(G{c2_tot}>$I$6, "⚠ Hàm lượng TB cao", IF(G{c2_tot}<$G$6, "⚠ Hàm lượng TB thấp", "✓ Hàm lượng TB hợp lý")))'
    ws_cost[f"J{c2_tot}"] = f"=SUM(J{c2_start}:J{c2_end})"
    ws_cost[f"K{c2_tot}"] = f"=IF(F{c2_tot}>0, ROUND(J{c2_tot}/F{c2_tot}, 0), 0)"
    for col_c, fmt in [(4, "#,##0"), (5, "#,##0.00"), (6, "#,##0.00"), (7, "#,##0.0"), (10, "#,##0"), (11, "#,##0")]:
        ws_cost.cell(row=c2_tot, column=col_c).number_format = fmt
    for cc in range(1, 12):
        cell = ws_cost.cell(row=c2_tot, column=cc)
        cell.font = f_total
        cell.fill = total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc in (5, 6, 7, 10, 11) else "center", vertical="center")

    _write_excel_sign_block(ws_cost, c2_tot + 2, proj, (("A", "C"), ("D", "G"), ("H", "K")), font_name=FONT_NAME)

    cost_widths = {1: 10, 2: 14, 3: 15, 4: 14, 5: 15, 6: 15, 7: 14, 8: 15, 9: 18, 10: 18, 11: 18}
    for c_idx, w in cost_widths.items():
        ws_cost.column_dimensions[get_column_letter(c_idx)].width = w
    ws_cost.page_setup.orientation = ws_cost.ORIENTATION_LANDSCAPE
    ws_cost.page_setup.paperSize = ws_cost.PAPERSIZE_A4
    ws_cost.sheet_properties.pageSetUpPr.fitToPage = True
    ws_cost.page_setup.fitToWidth = 1
    ws_cost.page_setup.fitToHeight = 0

    wb.save(out_xlsx_path)
    log_fn(f"HOÀN TẤT! Đã xuất file Excel 5 Sheet: {out_xlsx_path}")


def export_rebar_workbook(dxf_path: str, out_xlsx_path: str, stock_mm: int = 11700, reuse_min_mm: int = 1000, link_mode: str = "link_all", separate_coil: bool = True, coil_waste_pct: float = 1.5, splice_mode: str = "lap_40d", warehouse_remnants=None, cost_cfg: dict = None, log_fn=print):
    if str(dxf_path).lower().endswith(".dwg"):
        dxf_path = convert_dwg_to_dxf(dxf_path, log_fn=log_fn)
    log_fn(f"Đang đọc bản vẽ DXF: {os.path.basename(dxf_path)} ...")
    components = parse_dxf_components(dxf_path)
    if not components:
        raise ValueError("Không tìm thấy dữ liệu cốt thép hợp lệ trong file DXF.")
    components = link_rebar_by_sh(components, mode=link_mode)
    return export_components_to_workbook(
        components,
        source_label=dxf_path,
        out_xlsx_path=out_xlsx_path,
        stock_mm=stock_mm,
        reuse_min_mm=reuse_min_mm,
        separate_coil=separate_coil,
        coil_waste_pct=coil_waste_pct,
        splice_mode=splice_mode,
        warehouse_remnants=warehouse_remnants,
        cost_cfg=cost_cfg,
        log_fn=log_fn,
    )

# ==============================================================================
# 5. GIAO DIỆN DESKTOP TKINTER (CHỌN FILE DXF -> XUẤT EXCEL 1 CLICK)
# ==============================================================================

def export_multiple_dxf_workbook(dxf_paths, out_xlsx_path: str, stock_mm: int = 11700, reuse_min_mm: int = 1000, link_mode: str = "link_all", separate_coil: bool = True, coil_waste_pct: float = 1.5, splice_mode: str = "lap_40d", warehouse_remnants=None, cost_cfg: dict = None, log_fn=print):
    if len(dxf_paths) == 1:
        return export_rebar_workbook(
            dxf_paths[0],
            out_xlsx_path,
            stock_mm=stock_mm,
            reuse_min_mm=reuse_min_mm,
            link_mode=link_mode,
            separate_coil=separate_coil,
            coil_waste_pct=coil_waste_pct,
            splice_mode=splice_mode,
            warehouse_remnants=warehouse_remnants,
            cost_cfg=cost_cfg,
            log_fn=log_fn,
        )

    all_components = []
    dxf_paths = ensure_dxf_inputs(dxf_paths, log_fn=log_fn)
    for p_dxf in dxf_paths:
        log_fn(f"Đang bóc tách file: {os.path.basename(p_dxf)} ...")
        comps = link_rebar_by_sh(parse_dxf_components(p_dxf), mode=link_mode)
        stem = os.path.splitext(os.path.basename(p_dxf))[0]
        for c in comps:
            c_copy = dict(c)
            c_copy["disp_name"] = f"{c['disp_name']} [{stem}]"
            all_components.append(c_copy)

    if not all_components:
        raise ValueError("Không tìm thấy dữ liệu cốt thép hợp lệ trong các file DXF đã chọn.")

    log_fn(f"Đã gộp {len(all_components)} cấu kiện từ {len(dxf_paths)} file bản vẽ. Đang xuất Excel 5 sheet...")
    return export_components_to_workbook(
        all_components,
        source_label=f"Tong_Hop_{len(dxf_paths)}_File_CAD.dxf",
        out_xlsx_path=out_xlsx_path,
        stock_mm=stock_mm,
        reuse_min_mm=reuse_min_mm,
        separate_coil=separate_coil,
        coil_waste_pct=coil_waste_pct,
        splice_mode=splice_mode,
        warehouse_remnants=warehouse_remnants,
        cost_cfg=cost_cfg,
        log_fn=log_fn,
    )


def draw_rebar_shape_on_canvas(canvas, stype: str, dims: dict, custom_pts=None):
    """Vẽ hình dạng uốn cốt thép 1:1 trực tiếp trên Tkinter Canvas kèm số kích thước từng đoạn."""
    canvas.delete("all")
    w = max(320, int(canvas.winfo_width() or 360))
    h = max(72, int(canvas.winfo_height() or 78))
    mx, my = 28, 16
    x0, x1 = mx, w - mx
    y_top, y_mid, y_bot = my + 6, h // 2, h - my - 4
    kw = dict(fill="#1E293B", width=3, capstyle="round", joinstyle="round")
    txt_kw = dict(fill="#0F172A", font=("Segoe UI", 8, "bold"))

    d_val = dims.get("D", "")
    e_val = dims.get("E", "")
    f_val = dims.get("F", "")
    g_val = dims.get("G", "")
    h_val = dims.get("H", "")

    if stype == "straight":
        canvas.create_line(x0, y_mid + 6, x1, y_mid + 6, **kw)
        if f_val:
            canvas.create_text((x0 + x1) // 2, y_mid - 7, text=f"{f_val:,}", **txt_kw)
    elif stype == "l_left_up":
        canvas.create_line(x0 + 18, y_top, x0 + 18, y_bot, x1, y_bot, **kw)
        if d_val:
            canvas.create_text(x0 + 2, (y_top + y_bot) // 2, text=f"{d_val}", anchor="e", **txt_kw)
        if f_val:
            canvas.create_text((x0 + 18 + x1) // 2, y_bot - 12, text=f"{f_val:,}", **txt_kw)
    elif stype == "l_right_up":
        canvas.create_line(x0, y_bot, x1 - 18, y_bot, x1 - 18, y_top, **kw)
        if f_val:
            canvas.create_text((x0 + x1 - 18) // 2, y_bot - 12, text=f"{f_val:,}", **txt_kw)
        if h_val:
            canvas.create_text(x1 - 2, (y_top + y_bot) // 2, text=f"{h_val}", anchor="w", **txt_kw)
    elif stype == "l_left_down":
        canvas.create_line(x0 + 18, y_bot, x0 + 18, y_top, x1, y_top, **kw)
        if d_val:
            canvas.create_text(x0 + 2, (y_top + y_bot) // 2, text=f"{d_val}", anchor="e", **txt_kw)
        if f_val:
            canvas.create_text((x0 + 18 + x1) // 2, y_top + 12, text=f"{f_val:,}", **txt_kw)
    elif stype == "l_right_down":
        canvas.create_line(x0, y_top, x1 - 18, y_top, x1 - 18, y_bot, **kw)
        if f_val:
            canvas.create_text((x0 + x1 - 18) // 2, y_top + 12, text=f"{f_val:,}", **txt_kw)
        if h_val:
            canvas.create_text(x1 - 2, (y_top + y_bot) // 2, text=f"{h_val}", anchor="w", **txt_kw)
    elif stype == "u_up":
        canvas.create_line(x0 + 18, y_top, x0 + 18, y_bot, x1 - 18, y_bot, x1 - 18, y_top, **kw)
        if d_val:
            canvas.create_text(x0 + 12, (y_top + y_bot) // 2, text=f"{d_val}", anchor="e", **txt_kw)
        if f_val:
            canvas.create_text((x0 + x1) // 2, y_bot - 12, text=f"{f_val:,}", **txt_kw)
        if h_val:
            canvas.create_text(x1 - 12, (y_top + y_bot) // 2, text=f"{h_val}", anchor="w", **txt_kw)
    elif stype == "u_down":
        canvas.create_line(x0 + 18, y_bot, x0 + 18, y_top, x1 - 18, y_top, x1 - 18, y_bot, **kw)
        if d_val:
            canvas.create_text(x0 + 12, (y_top + y_bot) // 2, text=f"{d_val}", anchor="e", **txt_kw)
        if f_val:
            canvas.create_text((x0 + x1) // 2, y_top + 12, text=f"{f_val:,}", **txt_kw)
        if h_val:
            canvas.create_text(x1 - 12, (y_top + y_bot) // 2, text=f"{h_val}", anchor="w", **txt_kw)
    elif stype == "c_tie":
        canvas.create_line(x0 + 30, y_mid + 10, x0 + 14, y_top, x1 - 14, y_top, x1 - 30, y_mid + 10, **kw)
        if d_val:
            canvas.create_text(x0 + 10, y_mid + 8, text=f"{d_val}", anchor="e", **txt_kw)
        if f_val:
            canvas.create_text((x0 + x1) // 2, y_top + 12, text=f"{f_val:,}", **txt_kw)
        if h_val:
            canvas.create_text(x1 - 10, y_mid + 8, text=f"{h_val}", anchor="w", **txt_kw)
    elif stype == "hook_135_90":
        canvas.create_line(x0 + 30, y_mid + 10, x0 + 14, y_top, x1 - 18, y_top, x1 - 18, y_bot, **kw)
        if d_val:
            canvas.create_text(x0 + 10, y_mid + 8, text=f"{d_val}", anchor="e", **txt_kw)
        if f_val:
            canvas.create_text((x0 + x1) // 2, y_top + 12, text=f"{f_val:,}", **txt_kw)
        if h_val:
            canvas.create_text(x1 - 12, (y_top + y_bot) // 2, text=f"{h_val}", anchor="w", **txt_kw)
    elif stype == "crank":
        m1 = x0 + (x1 - x0) * 0.36
        m2 = x0 + (x1 - x0) * 0.48
        canvas.create_line(x0, y_top + 8, m1, y_top + 8, m2, y_bot - 6, x1, y_bot - 6, **kw)
        if e_val:
            canvas.create_text((x0 + m1) // 2, y_top - 3, text=f"{e_val}", **txt_kw)
        if f_val:
            canvas.create_text((m1 + m2) // 2, y_bot + 5, text=f"{f_val}", **txt_kw)
        if g_val:
            canvas.create_text((m2 + x1) // 2, y_bot - 17, text=f"{g_val}", **txt_kw)
    elif stype == "crank_both":
        m1 = x0 + (x1 - x0) * 0.24
        m2 = x0 + (x1 - x0) * 0.32
        m3 = x0 + (x1 - x0) * 0.68
        m4 = x0 + (x1 - x0) * 0.76
        canvas.create_line(x0, y_top + 8, m1, y_top + 8, m2, y_bot - 6, m3, y_bot - 6, m4, y_top + 8, x1, y_top + 8, **kw)
        lbl = " + ".join(f"{k}={v}" for k, v in dims.items())
        canvas.create_text((x0 + x1) // 2, y_top - 3, text=lbl, **txt_kw)
    elif stype in ("crank_hook", "u_crank_u"):
        m1 = x0 + (x1 - x0) * 0.34
        m2 = x0 + (x1 - x0) * 0.44
        pts = [x0 + 14, y_bot, x0 + 14, y_top + 8, m1, y_top + 8, m2, y_bot - 8, x1 - 14, y_bot - 8]
        if stype == "u_crank_u":
            pts.extend([x1 - 14, y_top + 2])
        canvas.create_line(*pts, **kw)
        lbl = " + ".join(f"{k}={v}" for k, v in dims.items())
        canvas.create_text((x0 + x1) // 2, y_top - 3, text=lbl, **txt_kw)
    elif stype == "stirrup":
        bx0, bx1 = x0 + 60, x1 - 75
        by0, by1 = y_top + 6, y_bot - 4
        canvas.create_rectangle(bx0, by0, bx1, by1, outline="#1E293B", width=3)
        canvas.create_line(bx1, by0, bx1 + 26, by0, **kw)
        canvas.create_line(bx1, by0, bx1, by0 - 10, **kw)
        if d_val:
            canvas.create_text(bx0 - 8, (by0 + by1) // 2, text=f"{d_val}", anchor="e", **txt_kw)
        if e_val:
            canvas.create_text((bx0 + bx1) // 2, by1 + 9, text=f"{e_val}", **txt_kw)
        if g_val or h_val:
            canvas.create_text(bx1 + 30, by0, text=f"móc {g_val}/{h_val}", anchor="w", **txt_kw)
    elif stype in KATA_SHAPES_LIB:
        for stroke in KATA_SHAPES_LIB[stype]:
            flat = []
            for px, py in stroke:
                flat.extend([x0 + px * (x1 - x0), y_bot - py * (y_bot - y_top)])
            if len(flat) >= 4:
                canvas.create_line(*flat, **kw)
        lbl = " + ".join(f"{k}={v}" for k, v in dims.items())
        if lbl:
            canvas.create_text((x0 + x1) // 2, y_top - 4, text=lbl, **txt_kw)
    elif stype in KCS_TH_SHAPES_LIB:
        for stroke in KCS_TH_SHAPES_LIB[stype]:
            flat = []
            for px, py in stroke:
                flat.extend([x0 + px * (x1 - x0), y_bot - py * (y_bot - y_top)])
            if len(flat) >= 4:
                canvas.create_line(*flat, **kw)
        lbl = " + ".join(f"{k}={v}" for k, v in dims.items())
        if lbl:
            canvas.create_text((x0 + x1) // 2, y_top - 4, text=lbl, **txt_kw)
    elif stype in DCE_TK_SHAPES_LIB:
        for stroke in DCE_TK_SHAPES_LIB[stype]:
            flat = []
            for px, py in stroke:
                flat.extend([x0 + px * (x1 - x0), y_bot - py * (y_bot - y_top)])
            if len(flat) >= 4:
                canvas.create_line(*flat, **kw)
        lbl = " + ".join(f"{k}={v}" for k, v in dims.items())
        if lbl:
            canvas.create_text((x0 + x1) // 2, y_top - 4, text=lbl, **txt_kw)
    elif custom_pts and len(custom_pts) >= 2:
        flat = []
        for px, py in custom_pts:
            flat.extend([x0 + px * (x1 - x0), y_bot - py * (y_bot - y_top)])
        canvas.create_line(*flat, **kw)
        lbl = " + ".join(f"{k}={v}" for k, v in dims.items())
        if lbl:
            canvas.create_text((x0 + x1) // 2, y_top - 4, text=lbl, **txt_kw)
    else:
        canvas.create_line(x0, y_mid + 6, x1, y_mid + 6, **kw)


def _tree_sort_key(val_str: str, is_numeric: bool = False):
    """Khóa sắp xếp thông minh cho bảng Treeview: hỗ trợ số có dấu phẩy/Ø/% và chuỗi tự nhiên (1, 2, 10, D1a, D2b.1...)."""
    s = str(val_str or "").strip()
    if is_numeric:
        cleaned = s.replace("Ø", "").replace("ø", "").replace(",", "").replace("%", "").replace("+", "").strip()
        m_num = re.search(r"-?\d+(?:\.\d+)?", cleaned)
        if m_num:
            return (0, float(m_num.group(0)), "")
        return (1, 0.0, s.lower())
    if not s:
        return (1, [])
    tokens = re.split(r"(\d+)", s.lower())
    nat = [(0, int(tok), "") if tok.isdigit() else (1, 0, tok) for tok in tokens if tok]
    return (0, nat)


# ==============================================================================
# 6. GIAO DIỆN DESKTOP PYSIDE6 (SAAS PRO — ĐẦY ĐỦ CHỨC NĂNG & PHÍM TẮT)
# ==============================================================================
from PySide6.QtCore import Qt, QSize, Signal, QObject, QTimer
from PySide6.QtGui import (
    QColor, QFont, QIcon, QPixmap, QBrush, QPalette, QKeySequence, QShortcut, QAction
)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QLabel, QPushButton, QLineEdit, QComboBox, QCheckBox, QRadioButton, QButtonGroup,
    QFrame, QSplitter, QFileDialog, QMessageBox, QTextEdit, QDialog, QHeaderView,
    QTabWidget, QTableWidget, QTableWidgetItem, QTreeWidget, QTreeWidgetItem, QAbstractItemView, QInputDialog, QMenu
)


PYSIDE_QSS = """
QMainWindow, QWidget#MainBg, QDialog {
    background-color: #F8FAFC;
    font-family: "Segoe UI";
    color: #0F172A;
}
QLabel, QCheckBox, QRadioButton {
    color: #0F172A;
    font-size: 12px;
}
QFrame#TopBar {
    background-color: #0F172A;
    border-bottom: 1px solid #1E293B;
}
QFrame#TopBar QLabel, QFrame#TopBar QRadioButton, QFrame#TopBar QCheckBox {
    color: #E2E8F0;
}
QFrame#Card {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}
QFrame#StatusBar {
    background-color: #FFFFFF;
    border-top: 1px solid #E2E8F0;
}
QPushButton {
    background-color: #F1F5F9;
    color: #0F172A;
    border: 1px solid #CBD5E1;
    border-radius: 7px;
    padding: 5px 10px;
    font-size: 12px;
    font-weight: 600;
}
QPushButton:hover { background-color: #E2E8F0; }
QPushButton:disabled { background-color: #F1F5F9; color: #94A3B8; }
QPushButton#PrimaryBtn { background-color: #4F46E5; color: #FFFFFF; border: none; }
QPushButton#PrimaryBtn:hover { background-color: #4338CA; }
QPushButton#ExcelBtn { background-color: #16A34A; color: #FFFFFF; border: none; }
QPushButton#ExcelBtn:hover { background-color: #15803D; }
QPushButton#TealBtn { background-color: #0F766E; color: #FFFFFF; border: none; }
QPushButton#TealBtn:hover { background-color: #0D9488; }
QPushButton#DangerBtn { background-color: #DC2626; color: #FFFFFF; border: none; }
QPushButton#DangerBtn:hover { background-color: #B91C1C; }
QPushButton#DarkDangerBtn { background-color: #991B1B; color: #FFFFFF; border: none; }
QPushButton#DarkDangerBtn:hover { background-color: #7F1D1D; }
QPushButton#PurpleBtn { background-color: #7C3AED; color: #FFFFFF; border: none; }
QPushButton#PurpleBtn:hover { background-color: #6D28D9; }
QPushButton#AmberBtn { background-color: #D97706; color: #FFFFFF; border: none; }
QPushButton#AmberBtn:hover { background-color: #B45309; }
QPushButton#BlueBtn { background-color: #2563EB; color: #FFFFFF; border: none; }
QPushButton#BlueBtn:hover { background-color: #1D4ED8; }
QPushButton#TopDarkBtn { background-color: #334155; color: #FFFFFF; border: none; }
QPushButton#TopDarkBtn:hover { background-color: #475569; }
QPushButton#UpdateGreenBtn { background-color: #16A34A; color: #FFFFFF; border: none; }
QPushButton#UpdateGreenBtn:hover { background-color: #15803D; }
QLineEdit, QComboBox, QTextEdit {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 7px;
    padding: 4px 8px;
    font-size: 12px;
    color: #0F172A;
}
QLineEdit:focus, QComboBox:focus, QTextEdit:focus {
    border: 1px solid #4F46E5;
}
QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    color: #0F172A;
    selection-background-color: #DBEAFE;
    selection-color: #1E3A8A;
}
QTableWidget, QTreeWidget {
    background-color: #FFFFFF;
    color: #0F172A;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    gridline-color: #E2E8F0;
    font-size: 12px;
    outline: 0;
}
QTreeWidget::item {
    color: #0F172A;
    padding: 3px 2px;
}
QTableWidget::item:selected, QTreeWidget::item:selected {
    background-color: #DBEAFE;
    color: #1E3A8A;
}
QHeaderView::section {
    background-color: #1B365D;
    color: #FFFFFF;
    border: none;
    border-right: 1px solid #2B4C7E;
    padding: 6px 6px;
    font-weight: 700;
    font-size: 11px;
}
QTabWidget::pane {
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    background-color: #FFFFFF;
}
QTabBar::tab {
    background-color: #F1F5F9;
    color: #475569;
    padding: 7px 14px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 4px;
    font-weight: 600;
}
QTabBar::tab:selected {
    background-color: #FFFFFF;
    color: #4F46E5;
    border: 1px solid #E2E8F0;
    border-bottom: none;
}
"""


def apply_forced_light_palette(app: QApplication):
    app.setStyle("Fusion")
    pal = QPalette()
    pal.setColor(QPalette.Window, QColor("#F8FAFC"))
    pal.setColor(QPalette.WindowText, QColor("#0F172A"))
    pal.setColor(QPalette.Base, QColor("#FFFFFF"))
    pal.setColor(QPalette.AlternateBase, QColor("#F8FAFC"))
    pal.setColor(QPalette.Text, QColor("#0F172A"))
    pal.setColor(QPalette.Button, QColor("#F1F5F9"))
    pal.setColor(QPalette.ButtonText, QColor("#0F172A"))
    pal.setColor(QPalette.Highlight, QColor("#DBEAFE"))
    pal.setColor(QPalette.HighlightedText, QColor("#1E3A8A"))
    app.setPalette(pal)


class AppSignals(QObject):
    log = Signal(str)
    cad_loaded = Signal(list)
    cad_error = Signal(str)
    export_done = Signal(str)
    export_error = Signal(str)
    ai_report = Signal(str, str, list, dict)
    ai_error = Signal(str)
    ai_finished = Signal()
    update_found = Signal(dict)
    update_applied = Signal(str, str, str, str)
    update_error = Signal(str)


class LicenseDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Kích hoạt bản quyền — App Thống Kê Cốt Thép CAD PRO")
        self.setFixedSize(480, 410)
        self.activated_ok = False
        st_code, st_msg, _, mid = get_license_status()

        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 16)
        lay.setSpacing(10)

        t1 = QLabel("🔑 Kích hoạt bản quyền phần mềm")
        t1.setStyleSheet("font-size: 15px; font-weight: 700; color: #1B365D;")
        lay.addWidget(t1)

        st_col = "#15803D" if st_code == "activated" else ("#4F46E5" if st_code == "trial" else "#DC2626")
        lbl_st = QLabel(f"Trạng thái hiện tại: {st_msg}")
        lbl_st.setStyleSheet(f"font-weight: 700; color: {st_col};")
        lay.addWidget(lbl_st)

        c_mid = QFrame(); c_mid.setObjectName("Card")
        ml = QHBoxLayout(c_mid)
        ml.addWidget(QLabel("Mã máy của bạn:"))
        lbl_mid = QLabel(mid); lbl_mid.setStyleSheet("font-family: Consolas; font-size: 13px; font-weight: 700; color: #1B365D;")
        ml.addWidget(lbl_mid)
        ml.addStretch()
        b_cp = QPushButton("📋 Copy Mã máy")
        b_cp.setStyleSheet("background-color: #EEF2FF; color: #4F46E5; border: none;")
        b_cp.clicked.connect(lambda: (QApplication.clipboard().setText(mid), QMessageBox.information(self, "Đã copy", f"Đã copy Mã máy:\n{mid}\nHãy gửi mã này cho tác giả để nhận Key kích hoạt.")))
        ml.addWidget(b_cp)
        lay.addWidget(c_mid)

        c_ct = QFrame(); c_ct.setObjectName("Card")
        cl = QVBoxLayout(c_ct)
        cl.addWidget(QLabel(f"Tác giả: {AUTHOR_INFO['author']}  |  Zalo/SĐT: {AUTHOR_INFO['phone']}"))
        cl.addWidget(QLabel(f"Email: {AUTHOR_INFO['email']}"))
        lay.addWidget(c_ct)

        lay.addWidget(QLabel("Dán License Key vào ô dưới đây:"))
        self.e_key = QLineEdit()
        self.e_key.setPlaceholderText("TKTKEY-TKT-XXXX-XXXX-XXXX-...")
        lay.addWidget(self.e_key)

        bot = QHBoxLayout()
        bot.addStretch()
        b_act = QPushButton("✅ Kích hoạt ngay"); b_act.setObjectName("ExcelBtn"); b_act.clicked.connect(self._on_activate)
        b_cls = QPushButton("Đóng"); b_cls.clicked.connect(self.reject)
        bot.addWidget(b_act); bot.addWidget(b_cls)
        lay.addLayout(bot)

    def _on_activate(self):
        k_val = self.e_key.text().strip()
        ok, msg = verify_license_key(k_val)
        if not ok:
            QMessageBox.critical(self, "Key không hợp lệ", msg)
            return
        save_license_key(k_val)
        self.activated_ok = True
        QMessageBox.information(self, "Kích hoạt thành công!", f"{msg}\nCảm ơn bạn đã sử dụng phần mềm!")
        self.accept()


class ProjectInfoDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Thông tin Công ty / Dự án & Logo hồ sơ Excel")
        self.setFixedSize(560, 410)
        cfg = load_project_info()

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(8)
        lay.addWidget(QLabel("Thông tin này sẽ tự động hiển thị trên tiêu đề, khung ký tên và chèn Logo góc phải khi xuất Excel:"))

        g = QGridLayout()
        self.e_comp = QLineEdit(cfg.get("company", "")); self.e_comp.setPlaceholderText("VD: Công ty TNHH Xây dựng ABC")
        self.e_proj = QLineEdit(cfg.get("project", "")); self.e_proj.setPlaceholderText("VD: Chung cư Sunrise Tower")
        self.e_item = QLineEdit(cfg.get("item", "")); self.e_item.setPlaceholderText("VD: Kết cấu Dầm - Sàn tầng 3")
        self.e_prep = QLineEdit(cfg.get("prepared_by", "")); self.e_prep.setPlaceholderText("VD: KS. Nguyễn Văn A")
        self.e_chk = QLineEdit(cfg.get("checked_by", "")); self.e_chk.setPlaceholderText("VD: KS. Trần Văn B")
        self.e_appv = QLineEdit(cfg.get("approved_by", "")); self.e_appv.setPlaceholderText("VD: Giám đốc / CHT")
        self.e_logo = QLineEdit(cfg.get("logo_path", "")); self.e_logo.setPlaceholderText("Chọn file ảnh Logo (.png / .jpg) — để trống nếu không chèn")

        g.addWidget(QLabel("Tên Công ty / Đơn vị:"), 0, 0); g.addWidget(self.e_comp, 0, 1, 1, 2)
        g.addWidget(QLabel("Tên Dự án / Công trình:"), 1, 0); g.addWidget(self.e_proj, 1, 1, 1, 2)
        g.addWidget(QLabel("Hạng mục:"), 2, 0); g.addWidget(self.e_item, 2, 1, 1, 2)
        g.addWidget(QLabel("Người lập bảng:"), 3, 0); g.addWidget(self.e_prep, 3, 1, 1, 2)
        g.addWidget(QLabel("Kiểm tra / Chủ trì:"), 4, 0); g.addWidget(self.e_chk, 4, 1, 1, 2)
        g.addWidget(QLabel("Phê duyệt:"), 5, 0); g.addWidget(self.e_appv, 5, 1, 1, 2)
        g.addWidget(QLabel("Logo Công ty:"), 6, 0); g.addWidget(self.e_logo, 6, 1)
        b_pick = QPushButton("Chọn ảnh..."); b_pick.clicked.connect(self._pick_logo)
        g.addWidget(b_pick, 6, 2)
        lay.addLayout(g)

        self.logo_preview = QLabel("Chưa chọn Logo")
        self.logo_preview.setAlignment(Qt.AlignCenter)
        self.logo_preview.setFixedHeight(64)
        self.logo_preview.setStyleSheet("background-color: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px; color: #64748B;")
        lay.addWidget(self.logo_preview)
        self._refresh_logo_preview()

        bot = QHBoxLayout()
        b_clr = QPushButton("Xóa trắng"); b_clr.clicked.connect(self._clear_all)
        b_save = QPushButton("💾 Lưu thông tin"); b_save.setObjectName("ExcelBtn"); b_save.clicked.connect(self._save)
        b_cls = QPushButton("Đóng"); b_cls.clicked.connect(self.reject)
        bot.addWidget(b_clr); bot.addStretch(); bot.addWidget(b_save); bot.addWidget(b_cls)
        lay.addLayout(bot)

    def _pick_logo(self):
        p, _ = QFileDialog.getOpenFileName(self, "Chọn ảnh Logo Công ty", "", "Ảnh (*.png *.jpg *.jpeg *.bmp)")
        if p:
            self.e_logo.setText(p)
            self._refresh_logo_preview()

    def _refresh_logo_preview(self):
        p = self.e_logo.text().strip()
        if p and os.path.exists(p):
            pm = QPixmap(p)
            if not pm.isNull():
                self.logo_preview.setPixmap(pm.scaled(180, 54, Qt.KeepAspectRatio, Qt.SmoothTransformation))
                return
        self.logo_preview.clear()
        self.logo_preview.setText("Chưa chọn Logo")

    def _clear_all(self):
        for e in (self.e_comp, self.e_proj, self.e_item, self.e_prep, self.e_chk, self.e_appv, self.e_logo):
            e.clear()
        self._refresh_logo_preview()

    def _save(self):
        save_project_info({
            "company": self.e_comp.text().strip(),
            "project": self.e_proj.text().strip(),
            "item": self.e_item.text().strip(),
            "prepared_by": self.e_prep.text().strip(),
            "checked_by": self.e_chk.text().strip(),
            "approved_by": self.e_appv.text().strip(),
            "logo_path": self.e_logo.text().strip(),
        })
        QMessageBox.information(self, "Đã lưu", "Đã lưu thông tin Dự án / Công ty & Logo cho các lần xuất Excel!")
        self.accept()


class AboutDialog(QDialog):
    def __init__(self, parent=None, on_update_cb=None):
        super().__init__(parent)
        self.setWindowTitle("Giới thiệu")
        self.setFixedSize(450, 450)
        st_code, st_msg, _, mid = get_license_status()
        st_col = "#15803D" if st_code == "activated" else ("#4F46E5" if st_code == "trial" else "#DC2626")

        lay = QVBoxLayout(self)
        lay.setContentsMargins(22, 18, 22, 18)
        lay.setSpacing(10)

        top = QHBoxLayout()
        badge = QLabel("i")
        badge.setFixedSize(40, 40)
        badge.setAlignment(Qt.AlignCenter)
        badge.setStyleSheet("background-color: #EEF2FF; color: #4F46E5; border-radius: 20px; font-size: 17px; font-weight: 700;")
        top.addWidget(badge)
        tbox = QVBoxLayout()
        t1 = QLabel("App Thống Kê Cốt Thép CAD PRO")
        t1.setStyleSheet("font-size: 15px; font-weight: 700; color: #0F172A;")
        t2 = QLabel(f"Phiên bản {APP_VERSION} (PySide6)")
        t2.setStyleSheet("font-size: 12px; color: #64748B;")
        tbox.addWidget(t1)
        tbox.addWidget(t2)
        top.addLayout(tbox)
        top.addStretch()
        lay.addLayout(top)

        c1 = QFrame()
        c1.setObjectName("Card")
        c1_lay = QVBoxLayout(c1)
        rows_info = [
            ("Tác giả", AUTHOR_INFO["author"], "#0F172A"),
            ("Phiên bản", f"v{APP_VERSION}", "#0F172A"),
            ("Trạng thái", st_msg, st_col),
            ("Mã máy", mid, "#1B365D"),
        ]
        if not IS_FROZEN:
            rows_info.append(("Kho GitHub", "duongtrai1993-lgtm/TKT-CAD", "#4F46E5"))
        for k, v, col in rows_info:
            row = QHBoxLayout()
            lk = QLabel(k); lk.setStyleSheet("color: #64748B;")
            lv = QLabel(v); lv.setStyleSheet(f"color: {col}; font-weight: 700;")
            row.addWidget(lk); row.addStretch(); row.addWidget(lv)
            c1_lay.addLayout(row)
        lay.addWidget(c1)

        c2 = QFrame()
        c2.setObjectName("Card")
        c2_lay = QHBoxLayout(c2)
        c2_lay.addWidget(QLabel(f"Liên hệ: {AUTHOR_INFO['phone']}"))
        c2_lay.addStretch()
        btn_cp = QPushButton("Copy Mã máy")
        btn_cp.setStyleSheet("background-color: #EEF2FF; color: #4F46E5; border: none;")
        btn_cp.clicked.connect(lambda: QApplication.clipboard().setText(mid))
        c2_lay.addWidget(btn_cp)
        lay.addWidget(c2)

        lay.addStretch()
        bot = QHBoxLayout()
        btn_close = QPushButton("Đóng")
        btn_close.clicked.connect(self.accept)
        btn_lic = QPushButton("🔑 Kích hoạt Key")
        btn_lic.clicked.connect(lambda: (self.accept(), LicenseDialog(parent).exec()))
        btn_upd = QPushButton("Cập nhật / Phiên bản")
        btn_upd.setObjectName("PrimaryBtn")
        btn_upd.clicked.connect(lambda: (self.accept(), on_update_cb() if on_update_cb else None))
        bot.addWidget(btn_close)
        bot.addStretch()
        bot.addWidget(btn_lic)
        bot.addWidget(btn_upd)
        lay.addLayout(bot)


class ShortcutsDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Danh sách phím tắt nhanh — App Thống Kê Cốt Thép CAD PRO")
        self.resize(580, 520)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)

        lbl = QLabel("⌨ BẢNG PHÍM TẮT THAO TÁC NHANH (QS PRO)")
        lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #1B365D;")
        lay.addWidget(lbl)

        tbl = QTableWidget(0, 2)
        tbl.setHorizontalHeaderLabels(["Phím tắt", "Chức năng"])
        tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        tbl.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        tbl.setEditTriggers(QAbstractItemView.NoEditTriggers)
        tbl.verticalHeader().setVisible(False)

        shortcuts_data = [
            ("Ctrl + O", "Chọn 1 file CAD (.dwg / .dxf)"),
            ("Ctrl + Shift + O", "Chọn nhiều file CAD cùng lúc"),
            ("F5  hoặc  Ctrl + R", "Đọc lại bản vẽ CAD đang chọn"),
            ("Ctrl + E", "Xuất Excel (Toàn bộ — giữ đúng thứ tự đang sort)"),
            ("Ctrl + Shift + E", "Xuất Excel phần đang lọc"),
            ("Ctrl + S", "Lưu bảng check ra file JSON"),
            ("Ctrl + L", "Mở file JSON đã lưu"),
            ("Ctrl + I", "Nhập file Excel (.xlsx) để chạy lại tổ hợp cắt"),
            ("Ctrl + Shift + C", "Mở công cụ So sánh 2 phiên bản Rev"),
            ("Ctrl + F", "Nhảy nhanh vào ô Lọc Cấu kiện / Nhóm"),
            ("Ctrl + W", "Bật / tắt chỉ xem các dòng có cảnh báo"),
            ("Esc", "Xóa lọc & trả bảng về thứ tự mặc định"),
            ("Ctrl + 1  /  Ctrl + 2", "Chuyển nhanh giữa Tab 1 (Chi tiết) và Tab 2 (Tổng hợp)"),
            ("F2  hoặc  Enter (trên bảng)", "Sửa dòng thanh thép đang chọn"),
            ("Ctrl + N  hoặc  Insert", "Thêm dòng cốt thép mới"),
            ("Ctrl + D", "Nhân đôi dòng đang chọn"),
            ("Delete (trên bảng)", "Xóa các dòng đang chọn"),
            ("Ctrl + G", "Gộp các dòng trùng trong cùng cấu kiện"),
            ("Ctrl + Shift + N", "Đổi tên Cấu kiện đang chọn"),
            ("Ctrl + Shift + Q", "Đổi SL Cấu kiện đang chọn"),
            ("F3  hoặc  Ctrl + M", "Zoom thẳng AutoCAD Live tới tọa độ (X, Y)"),
            ("Ctrl + Shift + K", "Mở Kho phôi dư luân chuyển giữa các đợt"),
            ("Ctrl + Shift + P", "Mở cài đặt Đơn giá thép & Thể tích bê tông (kg/m³)"),
            ("F9", "Chạy AI Online soát lỗi bảng"),
            ("Ctrl + U", "Kiểm tra & tự động cập nhật bản mới từ GitHub"),
            ("F1", "Mở bảng hướng dẫn phím tắt này"),
        ]
        tbl.setRowCount(len(shortcuts_data))
        for r, (k, d) in enumerate(shortcuts_data):
            it1 = QTableWidgetItem(k); it1.setFont(QFont("Segoe UI", 9, QFont.Bold))
            it2 = QTableWidgetItem(d)
            tbl.setItem(r, 0, it1)
            tbl.setItem(r, 1, it2)
        lay.addWidget(tbl, 1)

        btn = QPushButton("Đóng (Esc)")
        btn.setObjectName("PrimaryBtn")
        btn.clicked.connect(self.accept)
        lay.addWidget(btn, alignment=Qt.AlignRight)


class ItemEditorDialog(QDialog):
    def __init__(self, parent_app, edit_ref=None):
        super().__init__(parent_app)
        self.parent_app = parent_app
        self.edit_ref = edit_ref
        self.is_edit = edit_ref is not None
        self.setWindowTitle("Sửa dòng cốt thép" if self.is_edit else "Thêm dòng cốt thép mới")
        self.setFixedSize(560, 460)

        if self.is_edit:
            c_idx, i_idx = edit_ref
            comp = parent_app._all_cad_components[c_idx]
            it = comp["items"][i_idx]
            init_ck = comp.get("disp_name", "")
            init_nhom = comp.get("beam_code", "")
            init_sl = int(comp.get("sl", 1) or 1)
            init_sh = str(it.get("sh", "1"))
            init_stype = str(it.get("stype", "straight"))
            init_dims = " + ".join(f"{k}={v}" for k, v in (it.get("dims") or {}).items())
            init_dia = int(it.get("dia", 16) or 16)
            init_L = int(it.get("L", 0) or 0)
            init_cnt = int(it.get("cnt_per_ck", 1) or 1)
            init_x = float(it.get("x", 0.0) or 0.0)
            init_y = float(it.get("y", 0.0) or 0.0)
            init_note = str(it.get("note", ""))
        else:
            sel_ref = parent_app._get_selected_row_ref()
            if sel_ref is not None:
                c_sel, _ = sel_ref
                base_c = parent_app._all_cad_components[c_sel]
                init_ck = base_c.get("disp_name", "D1 (SL=1)")
                init_nhom = base_c.get("beam_code", "D1")
                init_sl = int(base_c.get("sl", 1) or 1)
                init_sh = str(len(base_c.get("items", [])) + 1)
            else:
                init_ck, init_nhom, init_sl, init_sh = "D1 (SL=1)", "D1", 1, "1"
            init_stype, init_dims, init_dia, init_L, init_cnt = "straight", "F=4000", 16, 4000, 2
            init_x, init_y, init_note = 0.0, 0.0, "Nhập tay"

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        grid = QGridLayout()
        grid.setSpacing(8)

        self.e_ck = QLineEdit(init_ck)
        self.e_nhom = QLineEdit(init_nhom)
        self.e_sl = QLineEdit(str(init_sl))
        self.e_sh = QLineEdit(init_sh)
        self.c_stype = QComboBox(); self.c_stype.addItems(SHAPE_CHOICES); self.c_stype.setCurrentText(init_stype)
        self.e_dims = QLineEdit(init_dims)
        self.c_dia = QComboBox(); self.c_dia.setEditable(True); self.c_dia.addItems([str(d) for d in sorted(STANDARD_TCVN_DIAS)]); self.c_dia.setCurrentText(str(init_dia))
        self.e_L = QLineEdit(str(init_L))
        self.e_cnt = QLineEdit(str(init_cnt))
        self.e_x = QLineEdit(f"{init_x:.1f}")
        self.e_y = QLineEdit(f"{init_y:.1f}")
        self.e_note = QLineEdit(init_note)

        grid.addWidget(QLabel("Tên Cấu kiện:"), 0, 0); grid.addWidget(self.e_ck, 0, 1, 1, 3)
        grid.addWidget(QLabel("Nhóm / Mã dầm:"), 1, 0); grid.addWidget(self.e_nhom, 1, 1)
        grid.addWidget(QLabel("SL Cấu kiện:"), 1, 2); grid.addWidget(self.e_sl, 1, 3)
        grid.addWidget(QLabel("Số hiệu (SH):"), 2, 0); grid.addWidget(self.e_sh, 2, 1)
        grid.addWidget(QLabel("Hình dáng:"), 2, 2); grid.addWidget(self.c_stype, 2, 3)
        grid.addWidget(QLabel("Kích thước đoạn:"), 3, 0); grid.addWidget(self.e_dims, 3, 1, 1, 3)
        grid.addWidget(QLabel("Đường kính Ø:"), 4, 0); grid.addWidget(self.c_dia, 4, 1)
        grid.addWidget(QLabel("Chiều dài L (mm):"), 4, 2); grid.addWidget(self.e_L, 4, 3)
        grid.addWidget(QLabel("SL 1 Cấu kiện:"), 5, 0); grid.addWidget(self.e_cnt, 5, 1)
        grid.addWidget(QLabel("Tọa độ X / Y:"), 5, 2)
        xy_w = QWidget(); xy_l = QHBoxLayout(xy_w); xy_l.setContentsMargins(0, 0, 0, 0)
        xy_l.addWidget(self.e_x); xy_l.addWidget(self.e_y)
        grid.addWidget(xy_w, 5, 3)
        grid.addWidget(QLabel("Ghi chú:"), 6, 0); grid.addWidget(self.e_note, 6, 1, 1, 3)
        lay.addLayout(grid)

        self.mini_lbl = QLabel()
        self.mini_lbl.setAlignment(Qt.AlignCenter)
        self.mini_lbl.setFixedHeight(78)
        self.mini_lbl.setStyleSheet("background-color: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px;")
        lay.addWidget(self.mini_lbl)

        self.e_dims.textChanged.connect(lambda: self._update_preview(True))
        self.c_stype.currentTextChanged.connect(lambda: self._update_preview(True))
        self._update_preview(False)

        bot = QHBoxLayout()
        bot.addStretch()
        b_save = QPushButton("💾 Lưu thay đổi"); b_save.setObjectName("ExcelBtn"); b_save.clicked.connect(self._on_save)
        b_cancel = QPushButton("Hủy (Esc)"); b_cancel.clicked.connect(self.reject)
        bot.addWidget(b_save); bot.addWidget(b_cancel)
        lay.addLayout(bot)

        QShortcut(QKeySequence("Ctrl+S"), self, activated=self._on_save)

    def _update_preview(self, auto_calc=False):
        try:
            fb = int(self.e_L.text().strip().replace(",", "") or 0)
        except Exception:
            fb = 0
        d_parsed = parse_dims_string(self.e_dims.text(), fallback_L=fb)
        st = self.c_stype.currentText() or "straight"
        if auto_calc:
            calc_l = calc_length_from_dims(st, d_parsed, 0)
            if calc_l > 0:
                self.e_L.setText(str(calc_l))
        pm = self.parent_app._get_shape_pixmap(st, w=320, h=64)
        self.mini_lbl.setPixmap(pm)

    def _on_save(self):
        try:
            sl_v = max(1, int(self.e_sl.text().strip()))
            dia_v = int(self.c_dia.currentText().strip())
            L_v = int(self.e_L.text().strip().replace(",", ""))
            cnt_v = max(1, int(self.e_cnt.text().strip()))
            xv = float(self.e_x.text().strip() or 0.0)
            yv = float(self.e_y.text().strip() or 0.0)
        except ValueError:
            QMessageBox.critical(self, "Sai định dạng số", "SL CK, Ø, L (mm), SL 1 CK và Tọa độ X/Y phải là số hợp lệ.")
            return

        ck_name = self.e_ck.text().strip() or "CK1 (SL=1)"
        nhom_v = self.e_nhom.text().strip() or ck_name.split("(")[0].strip()
        st_v = self.c_stype.currentText().strip() or "straight"
        dims_d = parse_dims_string(self.e_dims.text(), fallback_L=L_v) or {"F": L_v}
        item_obj = {
            "sh": self.e_sh.text().strip() or "1",
            "dia": dia_v,
            "L": L_v,
            "cnt_per_ck": cnt_v,
            "stype": st_v,
            "dims": dims_d,
            "vmap": {"E": "bottom", "G": "top"} if st_v == "stirrup" else {"F": "top"},
            "note": self.e_note.text().strip(),
            "x": xv,
            "y": yv,
        }
        if self.is_edit:
            c_idx, i_idx = self.edit_ref
            comp_ref = self.parent_app._all_cad_components[c_idx]
            comp_ref["disp_name"] = ck_name
            comp_ref["beam_code"] = nhom_v
            comp_ref["sl"] = sl_v
            comp_ref["items"][i_idx] = item_obj
            self.parent_app.log(f"[Sửa dòng] Đã cập nhật {nhom_v} | SH={item_obj['sh']} Ø{dia_v} L={L_v:,}.")
        else:
            target_c = next((c for c in self.parent_app._all_cad_components if c.get("disp_name") == ck_name), None)
            if target_c is not None:
                target_c["sl"] = sl_v
                target_c["items"].append(item_obj)
            else:
                self.parent_app._all_cad_components.append({"disp_name": ck_name, "beam_code": nhom_v, "sl": sl_v, "items": [item_obj]})
            self.parent_app.log(f"[Thêm dòng] Đã thêm {nhom_v} | SH={item_obj['sh']} Ø{dia_v} L={L_v:,}.")
        self.accept()


class AIConfigDialog(QDialog):
    def __init__(self, parent_app):
        super().__init__(parent_app)
        self.papp = parent_app
        self.setWindowTitle("Cài đặt AI Online — Gemini / ChatGPT / Claude")
        self.setFixedSize(660, 440)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(8)

        top_prov = QHBoxLayout()
        top_prov.addWidget(QLabel("Nhà cung cấp AI đang dùng:"))
        self.c_provider = QComboBox()
        self.c_provider.addItem("Gemini (Google AI Studio)", "gemini")
        self.c_provider.addItem("ChatGPT (OpenAI API)", "openai")
        self.c_provider.addItem("Claude (Anthropic API)", "claude")
        cur_p = parent_app.ai_provider_val or "gemini"
        idx_p = self.c_provider.findData(cur_p)
        if idx_p >= 0:
            self.c_provider.setCurrentIndex(idx_p)
        top_prov.addWidget(self.c_provider, 1)
        lay.addLayout(top_prov)

        self.tabs = QTabWidget()

        # --- TAB 1: GEMINI ---
        t_gem = QWidget()
        g = QGridLayout(t_gem)
        g.addWidget(QLabel("Gemini API Key:"), 0, 0)
        self.e_key = QLineEdit(parent_app.api_key_val)
        self.e_key.setEchoMode(QLineEdit.Password)
        g.addWidget(self.e_key, 0, 1, 1, 2)
        chk_show = QCheckBox("Hiện")
        chk_show.stateChanged.connect(lambda: self.e_key.setEchoMode(QLineEdit.Normal if chk_show.isChecked() else QLineEdit.Password))
        g.addWidget(chk_show, 0, 3)

        g.addWidget(QLabel("Key dự phòng\n(mỗi dòng 1 key):"), 1, 0)
        self.t_backup = QTextEdit()
        self.t_backup.setFixedHeight(65)
        extra = [k for k in parent_app.api_keys_list if k != parent_app.api_key_val.strip()]
        if extra:
            self.t_backup.setPlainText("\n".join(extra))
        g.addWidget(self.t_backup, 1, 1, 1, 3)

        g.addWidget(QLabel("Model Gemini:"), 2, 0)
        self.c_model = QComboBox()
        self.c_model.setEditable(True)
        mdl_list = list(parent_app.models_cache or DEFAULT_GEMINI_MODELS)
        if parent_app.ai_model_val and parent_app.ai_model_val not in mdl_list:
            mdl_list.insert(0, parent_app.ai_model_val)
        self.c_model.addItems(mdl_list)
        self.c_model.setCurrentText(parent_app.ai_model_val or "gemini-3.0-flash")
        g.addWidget(self.c_model, 2, 1)

        self.c_lvl = QComboBox(); self.c_lvl.addItems(["low", "medium", "high"])
        self.c_lvl.setCurrentText(parent_app.thinking_level_val or "high")
        g.addWidget(self.c_lvl, 2, 2)

        b_fetch = QPushButton("🔄 Tải DS Model"); b_fetch.setObjectName("TopDarkBtn"); b_fetch.clicked.connect(self._on_fetch)
        g.addWidget(b_fetch, 2, 3)

        b_auto = QPushButton("✨ Tự tìm Model Gemini rảnh"); b_auto.setObjectName("PurpleBtn"); b_auto.clicked.connect(self._on_auto)
        g.addWidget(b_auto, 3, 1, 1, 3)
        self.tabs.addTab(t_gem, "Google Gemini")

        # --- TAB 2: CHATGPT (OPENAI) ---
        t_gpt = QWidget()
        g2 = QGridLayout(t_gpt)
        g2.addWidget(QLabel("OpenAI API Key\n(sk-...):"), 0, 0)
        self.e_oai_key = QLineEdit(parent_app.openai_key_val)
        self.e_oai_key.setEchoMode(QLineEdit.Password)
        g2.addWidget(self.e_oai_key, 0, 1)
        chk_oai = QCheckBox("Hiện")
        chk_oai.stateChanged.connect(lambda: self.e_oai_key.setEchoMode(QLineEdit.Normal if chk_oai.isChecked() else QLineEdit.Password))
        g2.addWidget(chk_oai, 0, 2)

        g2.addWidget(QLabel("Model ChatGPT:"), 1, 0)
        self.c_oai_model = QComboBox(); self.c_oai_model.setEditable(True)
        self.c_oai_model.addItems(["gpt-4o-mini", "gpt-4o", "gpt-4.1-mini", "gpt-4.1", "o4-mini"])
        self.c_oai_model.setCurrentText(parent_app.openai_model_val or "gpt-4o-mini")
        g2.addWidget(self.c_oai_model, 1, 1, 1, 2)
        g2.setRowStretch(2, 1)
        self.tabs.addTab(t_gpt, "ChatGPT (OpenAI)")

        # --- TAB 3: CLAUDE (ANTHROPIC) ---
        t_cla = QWidget()
        g3 = QGridLayout(t_cla)
        g3.addWidget(QLabel("Claude API Key\n(sk-ant-...):"), 0, 0)
        self.e_cla_key = QLineEdit(parent_app.claude_key_val)
        self.e_cla_key.setEchoMode(QLineEdit.Password)
        g3.addWidget(self.e_cla_key, 0, 1)
        chk_cla = QCheckBox("Hiện")
        chk_cla.stateChanged.connect(lambda: self.e_cla_key.setEchoMode(QLineEdit.Normal if chk_cla.isChecked() else QLineEdit.Password))
        g3.addWidget(chk_cla, 0, 2)

        g3.addWidget(QLabel("Model Claude:"), 1, 0)
        self.c_cla_model = QComboBox(); self.c_cla_model.setEditable(True)
        self.c_cla_model.addItems(["claude-sonnet-4-5-20250929", "claude-3-5-haiku-latest", "claude-3-7-sonnet-latest", "claude-opus-4-1-20250805"])
        self.c_cla_model.setCurrentText(parent_app.claude_model_val or "claude-sonnet-4-5-20250929")
        g3.addWidget(self.c_cla_model, 1, 1, 1, 2)
        g3.setRowStretch(2, 1)
        self.tabs.addTab(t_cla, "Claude (Anthropic)")

        self.tabs.setCurrentIndex({"gemini": 0, "openai": 1, "claude": 2}.get(cur_p, 0))
        self.c_provider.currentIndexChanged.connect(lambda i: self.tabs.setCurrentIndex(i))
        lay.addWidget(self.tabs)

        btns = QHBoxLayout()
        b_test = QPushButton("🔌 Test kết nối"); b_test.setObjectName("TealBtn"); b_test.clicked.connect(self._on_test)
        b_save = QPushButton("💾 Lưu & Bật AI Online"); b_save.setObjectName("BlueBtn"); b_save.clicked.connect(self._on_save)
        btns.addWidget(b_test); btns.addWidget(b_save)
        lay.addLayout(btns)

        self.lbl_st = QLabel("Tất cả Key chỉ lưu cục bộ trong ai_config.json ngay trên máy bạn.")
        self.lbl_st.setWordWrap(True)
        lay.addWidget(self.lbl_st)

    def _keys(self):
        return _normalize_key_list(self.e_key.text().strip(), self.t_backup.toPlainText().strip())

    def _on_fetch(self):
        ks = self._keys()
        if not ks:
            self.lbl_st.setText("Vui lòng nhập ít nhất 1 Gemini API Key.")
            return
        self.lbl_st.setText("Đang tải danh sách model...")
        QApplication.processEvents()
        try:
            live = fetch_available_gemini_models(ks[0], timeout=25)
            if live:
                self.papp.models_cache = list(live)
                self.c_model.clear(); self.c_model.addItems(live)
                self.lbl_st.setText(f"Đã tải {len(live)} model khả dụng! Gợi ý: {live[0]}")
        except Exception as exc:
            self.lbl_st.setText(f"Lỗi: {exc}")

    def _on_auto(self):
        ks = self._keys()
        if not ks:
            self.lbl_st.setText("Vui lòng nhập Gemini API Key.")
            return
        self.lbl_st.setText("Đang tự tìm model rảnh...")
        QApplication.processEvents()
        try:
            cands = [self.c_model.itemText(i) for i in range(self.c_model.count())]
            best_m, live, info = find_free_working_gemini_model(ks[0], candidate_models=cands, backup_keys=ks[1:])
            if live:
                self.papp.models_cache = list(live)
                self.c_model.clear(); self.c_model.addItems(live)
            self.c_model.setCurrentText(best_m)
            self.lbl_st.setText(f"Tìm thấy model rảnh: {best_m} — {info}")
        except Exception as exc:
            self.lbl_st.setText(f"Lỗi: {exc}")

    def _on_test(self):
        prov = self.c_provider.currentData() or "gemini"
        try:
            if prov == "openai":
                ans = call_openai_text_api(self.e_oai_key.text().strip(), "Trả lời đúng 2 chữ: OK", model=self.c_oai_model.currentText().strip(), timeout=20)
                self.lbl_st.setText(f"Kết nối ChatGPT THÀNH CÔNG! Phản hồi: {ans}")
            elif prov == "claude":
                ans = call_claude_text_api(self.e_cla_key.text().strip(), "Trả lời đúng 2 chữ: OK", model=self.c_cla_model.currentText().strip(), timeout=20)
                self.lbl_st.setText(f"Kết nối Claude THÀNH CÔNG! Phản hồi: {ans}")
            else:
                ks = self._keys()
                m = self.c_model.currentText().strip()
                if not ks or not m:
                    self.lbl_st.setText("Nhập Gemini API Key và Model trước.")
                    return
                ans = test_gemini_api_key(ks[0], model=m, backup_keys=ks[1:])
                self.lbl_st.setText(f"Kết nối Gemini THÀNH CÔNG ({m})! Phản hồi: {ans}")
        except Exception as exc:
            self.lbl_st.setText(f"Lỗi kết nối: {exc}")

    def _on_save(self):
        prov = self.c_provider.currentData() or "gemini"
        ks = self._keys()
        m = self.c_model.currentText().strip() or "gemini-3.0-flash"
        l = self.c_lvl.currentText().strip() or "high"
        oai_k = self.e_oai_key.text().strip()
        oai_m = self.c_oai_model.currentText().strip() or "gpt-4o-mini"
        cla_k = self.e_cla_key.text().strip()
        cla_m = self.c_cla_model.currentText().strip() or "claude-sonnet-4-5-20250929"

        self.papp.ai_provider_val = prov
        self.papp.api_keys_list = ks
        self.papp.api_key_val = ks[0] if ks else ""
        self.papp.ai_model_val = m
        self.papp.thinking_level_val = l
        self.papp.openai_key_val = oai_k
        self.papp.openai_model_val = oai_m
        self.papp.claude_key_val = cla_k
        self.papp.claude_model_val = cla_m

        has_active_key = bool((prov == "gemini" and ks) or (prov == "openai" and oai_k) or (prov == "claude" and cla_k))
        if has_active_key:
            self.papp.rb_online.setChecked(True)
        self.papp._save_current_ai_prefs()
        self.papp._refresh_ai_status_badge()
        self.papp.log(f"[Phiên AI] Đã lưu cấu hình | Đang chọn: {prov.upper()}")
        self.accept()


class AIReportDialog(QDialog):
    def __init__(self, parent_app, report_text, model_name, fixes=None, row_lookup=None):
        super().__init__(parent_app)
        self.papp = parent_app
        self.fixes = fixes or []
        self.row_lookup = row_lookup or {}
        self.setWindowTitle(f"Báo cáo AI Soát lỗi bảng ({model_name})")
        self.resize(820, 580)
        lay = QVBoxLayout(self)

        txt = QTextEdit(); txt.setReadOnly(True); txt.setPlainText(report_text or "Không có phản hồi.")
        lay.addWidget(txt, 3)

        if self.fixes:
            lay.addWidget(QLabel(f"✨ Gợi ý chỉnh sửa tự động từ AI ({len(self.fixes)} mục):"))
            self.fx_tbl = QTableWidget(len(self.fixes), 6)
            self.fx_tbl.setHorizontalHeaderLabels(["Chọn", "Mã dòng", "Hành động", "Trường", "Giá trị mới", "Lý do"])
            self.fx_tbl.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
            for idx, fx in enumerate(self.fixes):
                chk = QTableWidgetItem(""); chk.setCheckState(Qt.Checked)
                self.fx_tbl.setItem(idx, 0, chk)
                self.fx_tbl.setItem(idx, 1, QTableWidgetItem(str(fx.get("row_id", ""))))
                self.fx_tbl.setItem(idx, 2, QTableWidgetItem(str(fx.get("action", ""))))
                self.fx_tbl.setItem(idx, 3, QTableWidgetItem(str(fx.get("field", "-"))))
                self.fx_tbl.setItem(idx, 4, QTableWidgetItem(str(fx.get("new_value", "-"))))
                self.fx_tbl.setItem(idx, 5, QTableWidgetItem(str(fx.get("reason", ""))))
            lay.addWidget(self.fx_tbl, 2)

            bot = QHBoxLayout(); bot.addStretch()
            b_app = QPushButton("✅ Áp dụng gợi ý đã chọn lên bảng"); b_app.setObjectName("ExcelBtn"); b_app.clicked.connect(self._apply)
            b_cls = QPushButton("Đóng"); b_cls.clicked.connect(self.accept)
            bot.addWidget(b_app); bot.addWidget(b_cls)
            lay.addLayout(bot)

    def _apply(self):
        chosen = [self.fixes[r] for r in range(len(self.fixes)) if self.fx_tbl.item(r, 0).checkState() == Qt.Checked]
        if not chosen:
            QMessageBox.information(self, "Chưa chọn", "Hãy tích ít nhất 1 gợi ý.")
            return
        cnt = self.papp._apply_ai_fixes(chosen, self.row_lookup)
        QMessageBox.information(self, "Đã áp dụng", f"Đã áp dụng {cnt} chỉnh sửa từ AI lên bảng!")
        self.accept()


class UpdateDialog(QDialog):
    sig_info = Signal(dict)
    sig_err = Signal(str)

    def __init__(self, parent_app):
        super().__init__(parent_app)
        self.papp = parent_app
        cfg = load_update_config()
        self.setWindowTitle(f"Cập nhật phiên bản — v{APP_VERSION}" if IS_FROZEN else f"Tự động cập nhật từ GitHub — Phiên bản v{APP_VERSION}")
        self.setFixedSize(540 if IS_FROZEN else 650, 290 if IS_FROZEN else 420)
        self.state_info = parent_app._pending_update_info

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.addWidget(QLabel(
            f"Phiên bản hiện tại: v{APP_VERSION}" if IS_FROZEN
            else f"Phiên bản hiện tại: v{APP_VERSION} | Cấu hình kho GitHub để tự động cập nhật:"
        ))

        self.cfg_panel = QWidget()
        g = QGridLayout(self.cfg_panel)
        g.setContentsMargins(0, 0, 0, 0)
        g.addWidget(QLabel("Kho GitHub (user/repo):"), 0, 0)
        self.e_repo = QLineEdit(cfg.get("github_repo", ""))
        g.addWidget(self.e_repo, 0, 1, 1, 3)

        g.addWidget(QLabel("Nhánh (Branch):"), 1, 0)
        self.e_branch = QLineEdit(cfg.get("github_branch", "main"))
        g.addWidget(self.e_branch, 1, 1)
        g.addWidget(QLabel("Đường dẫn file:"), 1, 2)
        self.e_file = QLineEdit(cfg.get("github_file", "app_thong_ke_thep.py"))
        g.addWidget(self.e_file, 1, 3)

        g.addWidget(QLabel("GitHub Token (Private):"), 2, 0)
        self.e_tok = QLineEdit(cfg.get("github_token", "")); self.e_tok.setEchoMode(QLineEdit.Password)
        g.addWidget(self.e_tok, 2, 1, 1, 2)
        chk_t = QCheckBox("Hiện"); chk_t.stateChanged.connect(lambda: self.e_tok.setEchoMode(QLineEdit.Normal if chk_t.isChecked() else QLineEdit.Password))
        g.addWidget(chk_t, 2, 3)
        lay.addWidget(self.cfg_panel)
        if IS_FROZEN:
            self.cfg_panel.setVisible(False)

        self.chk_auto = QCheckBox("Tự động kiểm tra bản cập nhật mới mỗi khi mở App")
        self.chk_auto.setChecked(bool(cfg.get("auto_check_update", True)))
        lay.addWidget(self.chk_auto)

        self.info_box = QTextEdit(); self.info_box.setReadOnly(True); self.info_box.setFixedHeight(110)
        self.info_box.setPlainText(
            f"Phiên bản đang chạy: v{APP_VERSION}. Bấm '🔍 Kiểm tra ngay' để xem bản mới nhất." if IS_FROZEN
            else f"Kho hiện tại: {cfg.get('github_repo') or '(chưa nhập)'} | Nhánh: {cfg.get('github_branch', 'main')}"
        )
        lay.addWidget(self.info_box)

        row_b = QHBoxLayout()
        self.b_chk = QPushButton("🔍 Kiểm tra ngay"); self.b_chk.setObjectName("BlueBtn"); self.b_chk.clicked.connect(self._on_check)
        self.b_app = QPushButton("⬇ Cập nhật và Khởi động lại"); self.b_app.setObjectName("ExcelBtn"); self.b_app.clicked.connect(self._on_apply)
        b_save = QPushButton("💾 Lưu cấu hình"); b_save.clicked.connect(self._on_save)
        b_rb = QPushButton("↩ Bản cũ (.bak)"); b_rb.clicked.connect(self._on_rollback)
        row_b.addWidget(self.b_chk); row_b.addWidget(self.b_app)
        if not IS_FROZEN:
            row_b.addWidget(b_save)
        row_b.addWidget(b_rb)
        lay.addLayout(row_b)

        self.sig_info.connect(self._show_info)
        self.sig_err.connect(lambda e: (self.b_chk.setEnabled(True), self.info_box.setPlainText(f"❌ Lỗi: {e}")))

    def _cur_cfg(self):
        return {
            "github_repo": normalize_github_repo(self.e_repo.text()),
            "github_branch": self.e_branch.text().strip() or "main",
            "github_file": self.e_file.text().strip().lstrip("/") or "app_thong_ke_thep.py",
            "github_token": self.e_tok.text().strip(),
            "auto_check_update": self.chk_auto.isChecked(),
        }

    def _on_save(self):
        c = self._cur_cfg()
        self.e_repo.setText(c["github_repo"])
        save_update_config(c)
        self.papp.update_cfg = c
        self.info_box.setPlainText(f"Đã lưu cấu hình Auto-Update: {c['github_repo']} ({c['github_branch']})")

    def _on_check(self):
        c = self._cur_cfg()
        save_update_config(c)
        self.b_chk.setEnabled(False)
        self.info_box.setPlainText("Đang kết nối GitHub...")

        def _w():
            try:
                info = check_github_update(c, timeout=20)
                self.sig_info.emit(info)
            except Exception as exc:
                self.sig_err.emit(str(exc))

        threading.Thread(target=_w, daemon=True).start()

    def _show_info(self, info):
        self.b_chk.setEnabled(True)
        self.state_info = info
        if info.get("has_update"):
            self.info_box.setPlainText(f"✨ CÓ BẢN MỚI v{info['remote_version']} (hiện tại v{APP_VERSION})!\n{info.get('changelog', '')}")
        else:
            self.info_box.setPlainText(f"✓ Bạn đang dùng bản mới nhất (v{APP_VERSION} | GitHub: v{info['remote_version']}).")

    def _on_apply(self):
        c = self._cur_cfg()
        save_update_config(c)
        info = self.state_info or {
            "current_version": APP_VERSION,
            "remote_version": "mới nhất",
            "download_url": f"https://raw.githubusercontent.com/{c['github_repo']}/{c['github_branch']}/{c['github_file']}",
            "exe_url": "",
            "prefetched_code": None,
        }
        self.accept()
        self.papp._run_apply_update(info, c)

    def _on_rollback(self):
        if QMessageBox.question(self, "Khôi phục", "Quay lại bản sao lưu (.bak) gần nhất?") != QMessageBox.Yes:
            return
        try:
            tp = rollback_previous_version()
            QMessageBox.information(self, "Đã khôi phục", "Khôi phục thành công! App sẽ khởi động lại.")
            self.accept()
            self.papp._restart_app_after_update("py", tp)
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi", str(exc))


class RevCompareDialog(QDialog):
    def __init__(self, parent_app):
        super().__init__(parent_app)
        self.papp = parent_app
        self.setWindowTitle("So sánh 2 phiên bản bản vẽ (Rev cũ vs Rev mới)")
        self.resize(940, 560)
        self.old_comps = None
        self.new_comps = None

        lay = QVBoxLayout(self)
        g = QGridLayout()
        self.e_old = QLineEdit()
        self.e_new = QLineEdit("[Bảng đang mở trên App]" if parent_app._all_cad_components else "")
        b_old = QPushButton("Chọn Rev cũ..."); b_old.clicked.connect(lambda: self._pick(self.e_old))
        b_new = QPushButton("Chọn Rev mới..."); b_new.clicked.connect(lambda: self._pick(self.e_new))
        b_cur = QPushButton("Dùng bảng hiện tại"); b_cur.clicked.connect(lambda: self.e_new.setText("[Bảng đang mở trên App]"))

        g.addWidget(QLabel("Bản cũ (Rev 1):"), 0, 0); g.addWidget(self.e_old, 0, 1); g.addWidget(b_old, 0, 2)
        g.addWidget(QLabel("Bản mới (Rev 2):"), 1, 0); g.addWidget(self.e_new, 1, 1)
        nb_w = QWidget(); nbl = QHBoxLayout(nb_w); nbl.setContentsMargins(0, 0, 0, 0)
        nbl.addWidget(b_new); nbl.addWidget(b_cur)
        g.addWidget(nb_w, 1, 2)
        lay.addLayout(g)

        act = QHBoxLayout()
        self.lbl_sum = QLabel("Chọn Rev cũ & Rev mới rồi bấm '⚖ Chạy so sánh'.")
        self.lbl_sum.setStyleSheet("font-weight: 700; color: #1B365D;")
        b_run = QPushButton("⚖ Chạy so sánh"); b_run.setObjectName("PrimaryBtn"); b_run.clicked.connect(self._run)
        b_exp = QPushButton("📊 Xuất Excel So sánh"); b_exp.setObjectName("ExcelBtn"); b_exp.clicked.connect(self._export)
        act.addWidget(self.lbl_sum); act.addStretch(); act.addWidget(b_run); act.addWidget(b_exp)
        lay.addLayout(act)

        tabs = QTabWidget()
        self.t_ck = QTableWidget(0, 9)
        self.t_ck.setHorizontalHeaderLabels(["Cấu kiện", "Thanh cũ", "Thanh mới", "Δ Thanh", "KL cũ (kg)", "KL mới (kg)", "Δ KL (kg)", "% Đổi", "Trạng thái"])
        self.t_ck.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.t_dia = QTableWidget(0, 9)
        self.t_dia.setHorizontalHeaderLabels(["Ø (mm)", "Thanh cũ", "Thanh mới", "Δ Thanh", "Dài cũ (m)", "Dài mới (m)", "KL cũ (kg)", "KL mới (kg)", "Δ KL (kg)"])
        tabs.addTab(self.t_ck, "📋 Chênh lệch theo Cấu kiện")
        tabs.addTab(self.t_dia, "📊 Chênh lệch theo Đường kính Ø")
        lay.addWidget(tabs, 1)

    def _pick(self, edit):
        p, _ = QFileDialog.getOpenFileName(self, "Chọn file", "", "CAD / JSON / Excel (*.dxf *.dwg *.json *.xlsx)")
        if p:
            edit.setText(p)

    def _run(self):
        p_old = self.e_old.text().strip()
        p_new = self.e_new.text().strip()
        if not p_old or not os.path.exists(p_old):
            QMessageBox.warning(self, "Thiếu Rev cũ", "Vui lòng chọn file Rev cũ hợp lệ.")
            return
        try:
            self.old_comps = self.papp._load_any_source_components(p_old)
            if p_new == "[Bảng đang mở trên App]":
                if not self.papp._all_cad_components:
                    raise ValueError("Bảng hiện tại trên app đang trống.")
                self.new_comps = self.papp._all_cad_components
            elif p_new and os.path.exists(p_new):
                self.new_comps = self.papp._load_any_source_components(p_new)
            else:
                raise ValueError("Vui lòng chọn file Rev mới hợp lệ.")

            ck_rows, dia_rows = compare_rebar_revisions(self.old_comps, self.new_comps)
            self.t_ck.setRowCount(len(ck_rows))
            for r, row in enumerate(ck_rows):
                vals = [row["ck"], f"{row['old_bars']:,}", f"{row['new_bars']:,}", f"{row['diff_bars']:+,}",
                        f"{row['old_kg']:,.2f}", f"{row['new_kg']:,.2f}", f"{row['diff_kg']:+,.2f}", f"{row['pct']:+.1f}%", row["status"]]
                for c, v in enumerate(vals):
                    self.t_ck.setItem(r, c, QTableWidgetItem(v))
            self.t_dia.setRowCount(len(dia_rows))
            for r, dr in enumerate(dia_rows):
                vals = [f"Ø{dr['dia']}", f"{dr['old_bars']:,}", f"{dr['new_bars']:,}", f"{dr['diff_bars']:+,}",
                        f"{dr['old_m']:,.2f}", f"{dr['new_m']:,.2f}", f"{dr['old_kg']:,.2f}", f"{dr['new_kg']:,.2f}", f"{dr['diff_kg']:+,.2f}"]
                for c, v in enumerate(vals):
                    self.t_dia.setItem(r, c, QTableWidgetItem(v))

            tot_o = sum(r["old_kg"] for r in ck_rows)
            tot_n = sum(r["new_kg"] for r in ck_rows)
            diff = tot_n - tot_o
            self.lbl_sum.setText(f"Tổng KL cũ: {tot_o:,.2f} kg | Mới: {tot_n:,.2f} kg | Chênh lệch: {diff:+,.2f} kg")
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi so sánh Rev", str(exc))

    def _export(self):
        if not self.old_comps or not self.new_comps:
            self._run()
        if not self.old_comps or not self.new_comps:
            return
        out_p, _ = QFileDialog.getSaveFileName(self, "Lưu Báo cáo So sánh Rev", "Bao_Cao_So_Sanh_Rev.xlsx", "Excel (*.xlsx)")
        if out_p:
            export_rev_comparison_xlsx(self.old_comps, self.new_comps, self.e_old.text(), self.e_new.text(), out_p)
            self.papp.log(f"[So sánh Rev] Đã xuất: {out_p}")
            QMessageBox.information(self, "Hoàn tất", f"Đã xuất báo cáo so sánh Rev:\n{out_p}")


class WarehouseDialog(QDialog):
    """Hộp thoại quản lý Kho Phôi Dư luân chuyển giữa các đợt đổ bê tông."""
    def __init__(self, parent_app):
        super().__init__(parent_app)
        self.papp = parent_app
        self.setWindowTitle("📦 Kho Phôi Dư Luân Chuyển Giữa Các Đợt")
        self.resize(800, 500)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(8)

        info = QLabel(
            "Các đoạn thép dư từ đợt trước được lưu tại đây (kho_phoi_du.json). "
            "Khi xuất Excel đợt mới, App sẽ ưu tiên cắt từ kho này trước khi mua thêm cây 11,7m mới."
        )
        info.setWordWrap(True)
        info.setStyleSheet("color: #334155; font-size: 12px;")
        lay.addWidget(info)

        self.lbl_sum = QLabel()
        self.lbl_sum.setStyleSheet("font-weight: 700; color: #1B365D; background: #EFF6FF; padding: 6px 10px; border-radius: 6px;")
        lay.addWidget(self.lbl_sum)

        self.tbl = QTableWidget(0, 6)
        self.tbl.setHorizontalHeaderLabels(["Mã phôi", "Ø (mm)", "Chiều dài (mm)", "Số lượng", "Trọng lượng (kg)", "Nguồn gốc / Ghi chú"])
        self.tbl.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
        for ci, wpx in [(0, 115), (1, 70), (2, 110), (3, 80), (4, 115)]:
            self.tbl.setColumnWidth(ci, wpx)
        self.tbl.verticalHeader().setDefaultSectionSize(26)
        self.tbl.itemChanged.connect(self._on_item_changed)
        lay.addWidget(self.tbl, 1)

        act = QHBoxLayout()
        b_add = QPushButton("➕ Thêm phôi"); b_add.setObjectName("ExcelBtn"); b_add.clicked.connect(self._add_row)
        b_del = QPushButton("🗑 Xóa dòng"); b_del.setObjectName("DangerBtn"); b_del.clicked.connect(self._del_rows)
        b_imp = QPushButton("📥 Nạp phôi dư từ đợt vừa xuất"); b_imp.setObjectName("TealBtn"); b_imp.clicked.connect(self._load_from_last_export)
        b_clr = QPushButton("✖ Xóa sạch kho"); b_clr.setObjectName("DarkDangerBtn"); b_clr.clicked.connect(self._clear_all)
        act.addWidget(b_add); act.addWidget(b_del); act.addWidget(b_imp); act.addWidget(b_clr); act.addStretch()
        lay.addLayout(act)

        bot = QHBoxLayout()
        bot.addStretch()
        b_save = QPushButton("💾 Lưu Kho phôi dư"); b_save.setObjectName("BlueBtn"); b_save.clicked.connect(self._on_save)
        b_close = QPushButton("Đóng"); b_close.clicked.connect(self.reject)
        bot.addWidget(b_save); bot.addWidget(b_close)
        lay.addLayout(bot)

        self._populate(load_warehouse_remnants())

    def _populate(self, items: list):
        self.tbl.blockSignals(True)
        self.tbl.setRowCount(0)
        for it in items or []:
            self._append_item_row(
                it.get("code", ""), int(it.get("dia", 16) or 16),
                int(it.get("len_mm", 0) or 0), int(it.get("qty", 1) or 1), it.get("source", "")
            )
        self.tbl.blockSignals(False)
        self._recalc_all()

    def _append_item_row(self, code: str, dia: int, len_mm: int, qty: int, source: str):
        r = self.tbl.rowCount()
        self.tbl.insertRow(r)
        self.tbl.setItem(r, 0, QTableWidgetItem(str(code)))
        self.tbl.setItem(r, 1, QTableWidgetItem(str(dia)))
        self.tbl.setItem(r, 2, QTableWidgetItem(str(len_mm)))
        self.tbl.setItem(r, 3, QTableWidgetItem(str(qty)))
        kg_it = QTableWidgetItem("0.00")
        kg_it.setFlags(kg_it.flags() & ~Qt.ItemIsEditable)
        kg_it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.tbl.setItem(r, 4, kg_it)
        self.tbl.setItem(r, 5, QTableWidgetItem(str(source)))

    def _add_row(self):
        self.tbl.blockSignals(True)
        idx_n = self.tbl.rowCount() + 1
        self._append_item_row(f"PD-TAY-{idx_n:02d}", 16, 3000, 5, "Nhập tay")
        self.tbl.blockSignals(False)
        self._recalc_all()

    def _del_rows(self):
        rows = sorted({idx.row() for idx in self.tbl.selectedIndexes()}, reverse=True)
        if not rows:
            return
        self.tbl.blockSignals(True)
        for r in rows:
            self.tbl.removeRow(r)
        self.tbl.blockSignals(False)
        self._recalc_all()

    def _clear_all(self):
        if self.tbl.rowCount() == 0:
            return
        if QMessageBox.question(self, "Xóa sạch kho", "Xóa toàn bộ phôi dư đang hiển thị trong bảng?") == QMessageBox.Yes:
            self.tbl.setRowCount(0)
            self._recalc_all()

    def _collect_rows(self):
        items = []
        for r in range(self.tbl.rowCount()):
            try:
                code = (self.tbl.item(r, 0).text() if self.tbl.item(r, 0) else "").strip() or f"PD-{r+1:02d}"
                dia = int((self.tbl.item(r, 1).text() if self.tbl.item(r, 1) else "0").replace("Ø", "").strip() or 0)
                l_mm = int((self.tbl.item(r, 2).text() if self.tbl.item(r, 2) else "0").replace(",", "").strip() or 0)
                qty = int((self.tbl.item(r, 3).text() if self.tbl.item(r, 3) else "0").replace(",", "").strip() or 0)
                src = (self.tbl.item(r, 5).text() if self.tbl.item(r, 5) else "").strip()
                if dia > 0 and l_mm > 0 and qty > 0:
                    items.append({"code": code, "dia": dia, "len_mm": l_mm, "qty": qty, "source": src})
            except Exception:
                continue
        return items

    def _load_from_last_export(self):
        snap = LAST_EXPORT_WAREHOUSE_SNAPSHOT
        new_rems = snap.get("new_remnants") or []
        used_rems = snap.get("used") or []
        if not new_rems and not used_rems:
            QMessageBox.information(self, "Chưa có dữ liệu xuất gần nhất", "Hãy bấm 'XUẤT EXCEL' trước để sinh danh sách phôi dư từ đợt cắt.")
            return
        if snap.get("used_existing_warehouse"):
            nxt = list(snap.get("merged_next") or [])
        else:
            nxt = _merge_warehouse_items(self._collect_rows() + new_rems)
        self._populate(nxt)
        QMessageBox.information(
            self, "Đã nạp phôi dư",
            f"Đã cập nhật bảng kho theo đợt xuất gần nhất:\n"
            f"• Đã trừ {sum(x['qty'] for x in used_rems):,} đoạn cũ\n"
            f"• Thêm {sum(x['qty'] for x in new_rems):,} đoạn dư mới\n"
            f"Bấm '💾 Lưu Kho phôi dư' để chốt lưu."
        )

    def _on_item_changed(self, _item):
        self._recalc_all()

    def _recalc_all(self):
        self.tbl.blockSignals(True)
        tot_bars = 0
        tot_m = 0.0
        tot_kg = 0.0
        valid_codes = 0
        for r in range(self.tbl.rowCount()):
            try:
                dia = int((self.tbl.item(r, 1).text() if self.tbl.item(r, 1) else "0").replace("Ø", "").strip() or 0)
                l_mm = int((self.tbl.item(r, 2).text() if self.tbl.item(r, 2) else "0").replace(",", "").strip() or 0)
                qty = int((self.tbl.item(r, 3).text() if self.tbl.item(r, 3) else "0").replace(",", "").strip() or 0)
            except Exception:
                dia, l_mm, qty = 0, 0, 0
            m_v = (l_mm * qty) / 1000.0 if (dia > 0 and l_mm > 0 and qty > 0) else 0.0
            kg_v = m_v * (math.pi * (dia ** 2) / 4.0 * 0.00785) if dia > 0 else 0.0
            if self.tbl.item(r, 4) is not None:
                self.tbl.item(r, 4).setText(f"{kg_v:,.2f}")
            if m_v > 0:
                valid_codes += 1
                tot_bars += qty
                tot_m += m_v
                tot_kg += kg_v
        self.tbl.blockSignals(False)
        self.lbl_sum.setText(f"Tổng kho hiện có: {valid_codes} mã phôi | {tot_bars:,} đoạn | {tot_m:,.2f} m | {tot_kg:,.2f} kg")

    def _on_save(self):
        items = _merge_warehouse_items(self._collect_rows())
        save_warehouse_remnants(items)
        self.papp._refresh_yard_cost_panel()
        self.papp.log(f"[Kho Phôi Dư] Đã lưu {len(items)} mã phôi ({sum(x['qty'] for x in items):,} đoạn) vào kho_phoi_du.json.")
        self.accept()


class CostConcreteDialog(QDialog):
    """Hộp thoại cài đặt Đơn giá thép/nhân công & Thể tích bê tông (m³) để tính hàm lượng kg/m³."""
    def __init__(self, parent_app):
        super().__init__(parent_app)
        self.papp = parent_app
        self.setWindowTitle("💰 Đơn giá Thép & Thể tích Bê tông — Kiểm soát Hàm lượng (kg/m³)")
        self.resize(840, 560)
        cfg = load_cost_concrete_config()
        self._conc_vols = dict(cfg.get("concrete_vols") or {})

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(8)

        g = QGridLayout()
        g.setSpacing(6)
        self.e_coil = QLineEdit(str(cfg["coil_price"]))
        self.e_bar = QLineEdit(str(cfg["bar_price"]))
        self.e_labor = QLineEdit(str(cfg["labor_price"]))
        self.e_min_r = QLineEdit(str(cfg["min_ratio"]))
        self.e_max_r = QLineEdit(str(cfg["max_ratio"]))
        for ed in (self.e_coil, self.e_bar, self.e_labor, self.e_min_r, self.e_max_r):
            ed.textChanged.connect(self._recalc)

        g.addWidget(QLabel("Đơn giá thép cuộn ≤Ø8 (VNĐ/kg):"), 0, 0); g.addWidget(self.e_coil, 0, 1)
        g.addWidget(QLabel("Đơn giá thép cây ≥Ø10 (VNĐ/kg):"), 0, 2); g.addWidget(self.e_bar, 0, 3)
        g.addWidget(QLabel("Nhân công GC & LĐ (VNĐ/kg):"), 1, 0); g.addWidget(self.e_labor, 1, 1)
        g.addWidget(QLabel("Ngưỡng hàm lượng (Min - Max kg/m³):"), 1, 2)
        rng_w = QWidget(); rng_l = QHBoxLayout(rng_w); rng_l.setContentsMargins(0, 0, 0, 0)
        rng_l.addWidget(self.e_min_r); rng_l.addWidget(QLabel("đến")); rng_l.addWidget(self.e_max_r)
        g.addWidget(rng_w, 1, 3)
        lay.addLayout(g)

        tip = QLabel("Nhập Tổng thể tích bê tông (m³) cho từng cấu kiện vào cột nền xanh để tự động kiểm tra hàm lượng (kg/m³) & xuất Sheet 5:")
        tip.setStyleSheet("color: #334155; font-size: 12px;")
        lay.addWidget(tip)

        self.tbl = QTableWidget(0, 6)
        self.tbl.setHorizontalHeaderLabels(["Cấu kiện", "SL CK", "Tổng KL thép (kg)", "Thể tích BT (m³) [Nhập]", "Hàm lượng (kg/m³)", "Đánh giá"])
        self.tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        for ci, wpx in [(1, 60), (2, 125), (3, 145), (4, 120), (5, 145)]:
            self.tbl.setColumnWidth(ci, wpx)
        self.tbl.verticalHeader().setDefaultSectionSize(26)
        self.tbl.itemChanged.connect(self._recalc)
        lay.addWidget(self.tbl, 1)

        self.lbl_sum = QLabel()
        self.lbl_sum.setStyleSheet("font-weight: 700; color: #1B365D; background: #EFF6FF; padding: 7px 10px; border-radius: 6px;")
        lay.addWidget(self.lbl_sum)

        bot = QHBoxLayout()
        bot.addStretch()
        b_save = QPushButton("💾 Lưu cấu hình (áp dụng Sheet 5)"); b_save.setObjectName("ExcelBtn"); b_save.clicked.connect(self._on_save)
        b_close = QPushButton("Đóng"); b_close.clicked.connect(self.reject)
        bot.addWidget(b_save); bot.addWidget(b_close)
        lay.addLayout(bot)

        self._load_components_table()

    def _load_components_table(self):
        self.tbl.blockSignals(True)
        comps = list(self.papp._all_cad_components or [])
        self._comp_meta = []
        for comp in comps:
            dn = comp.get("disp_name", "")
            sl_ck = int(comp.get("sl", 1) or 1)
            kg_coil = 0.0
            kg_bar = 0.0
            for it in comp.get("items", []):
                dia = int(it.get("dia", 0) or 0)
                L_v = int(it.get("L", 0) or 0)
                bars = sl_ck * int(it.get("cnt_per_ck", 1) or 1)
                kg_v = (L_v * bars / 1000.0) * (math.pi * (dia ** 2) / 4.0 * 0.00785)
                if dia <= 8:
                    kg_coil += kg_v
                else:
                    kg_bar += kg_v
            self._comp_meta.append((dn, sl_ck, kg_coil, kg_bar))

        self.tbl.setRowCount(len(self._comp_meta))
        for r, (dn, sl_ck, kg_c, kg_b) in enumerate(self._comp_meta):
            tot_kg = kg_c + kg_b
            i0 = QTableWidgetItem(dn); i0.setFlags(i0.flags() & ~Qt.ItemIsEditable)
            i1 = QTableWidgetItem(str(sl_ck)); i1.setFlags(i1.flags() & ~Qt.ItemIsEditable); i1.setTextAlignment(Qt.AlignCenter)
            i2 = QTableWidgetItem(f"{tot_kg:,.2f}"); i2.setFlags(i2.flags() & ~Qt.ItemIsEditable); i2.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            v_init = float(self._conc_vols.get(dn, 0.0) or 0.0)
            i3 = QTableWidgetItem(f"{v_init:.2f}" if v_init > 0 else "")
            i3.setBackground(QBrush(QColor("#DBEAFE")))
            i3.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            i4 = QTableWidgetItem("-"); i4.setFlags(i4.flags() & ~Qt.ItemIsEditable); i4.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            i5 = QTableWidgetItem("Chưa nhập V bê tông"); i5.setFlags(i5.flags() & ~Qt.ItemIsEditable); i5.setTextAlignment(Qt.AlignCenter)
            for ci, item in enumerate((i0, i1, i2, i3, i4, i5)):
                self.tbl.setItem(r, ci, item)
        self.tbl.blockSignals(False)
        self._recalc()

    def _safe_num(self, s: str, default=0.0):
        try:
            return float(str(s or "").replace(",", "").strip())
        except Exception:
            return float(default)

    def _recalc(self, *_args):
        self.tbl.blockSignals(True)
        p_coil = max(0.0, self._safe_num(self.e_coil.text(), 16500))
        p_bar = max(0.0, self._safe_num(self.e_bar.text(), 16800))
        p_lab = max(0.0, self._safe_num(self.e_labor.text(), 4500))
        min_r = max(0.0, self._safe_num(self.e_min_r.text(), 50))
        max_r = max(1.0, self._safe_num(self.e_max_r.text(), 220))

        tot_kg = 0.0
        tot_vol = 0.0
        tot_cost = 0.0
        for r, (_dn, _sl, kg_c, kg_b) in enumerate(self._comp_meta):
            ck_kg = kg_c + kg_b
            tot_kg += ck_kg
            tot_cost += kg_c * (p_coil + p_lab) + kg_b * (p_bar + p_lab)
            v_txt = self.tbl.item(r, 3).text() if self.tbl.item(r, 3) else ""
            vol = max(0.0, self._safe_num(v_txt, 0.0))
            tot_vol += vol
            if vol > 0:
                ratio = ck_kg / vol
                self.tbl.item(r, 4).setText(f"{ratio:,.1f}")
                if ratio > max_r:
                    st_txt, col = f"⚠ Cao (>{max_r:.0f})", QColor("#DC2626")
                elif ratio < min_r:
                    st_txt, col = f"⚠ Thấp (<{min_r:.0f})", QColor("#D97706")
                else:
                    st_txt, col = "✓ Hợp lý", QColor("#15803D")
                self.tbl.item(r, 5).setText(st_txt)
                self.tbl.item(r, 5).setForeground(QBrush(col))
            else:
                self.tbl.item(r, 4).setText("-")
                self.tbl.item(r, 5).setText("Chưa nhập V bê tông")
                self.tbl.item(r, 5).setForeground(QBrush(QColor("#64748B")))
        self.tbl.blockSignals(False)

        avg_r = (tot_kg / tot_vol) if tot_vol > 0 else 0.0
        r_str = f"{avg_r:,.1f} kg/m³" if tot_vol > 0 else "chưa nhập V bê tông"
        self.lbl_sum.setText(
            f"Tổng KL thép: {tot_kg:,.2f} kg | Tổng V bê tông: {tot_vol:,.2f} m³ | "
            f"Hàm lượng TB: {r_str} | Dự toán sơ bộ: {tot_cost:,.0f} VNĐ"
        )

    def _on_save(self):
        vols = dict(self._conc_vols)
        for r, (dn, _sl, _kc, _kb) in enumerate(self._comp_meta):
            v_txt = self.tbl.item(r, 3).text() if self.tbl.item(r, 3) else ""
            vol = max(0.0, self._safe_num(v_txt, 0.0))
            if vol > 0:
                vols[dn] = round(vol, 3)
            elif dn in vols:
                vols.pop(dn, None)
        cfg = {
            "coil_price": max(0, int(round(self._safe_num(self.e_coil.text(), 16500)))),
            "bar_price": max(0, int(round(self._safe_num(self.e_bar.text(), 16800)))),
            "labor_price": max(0, int(round(self._safe_num(self.e_labor.text(), 4500)))),
            "min_ratio": max(0, int(round(self._safe_num(self.e_min_r.text(), 50)))),
            "max_ratio": max(1, int(round(self._safe_num(self.e_max_r.text(), 220)))),
            "concrete_vols": vols,
        }
        save_cost_concrete_config(cfg)
        self.papp._refresh_yard_cost_panel()
        self.papp.log(
            f"[Dự toán & Hàm lượng] Đã lưu đơn giá (Cuộn {cfg['coil_price']:,} | Cây {cfg['bar_price']:,} | "
            f"NC {cfg['labor_price']:,} đ/kg) & {len(vols)} cấu kiện có thể tích BT."
        )
        self.accept()


class RebarApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"App Thống Kê Cốt Thép CAD PRO v{APP_VERSION} — PySide6 + Auto-Update GitHub + 207 Hình KATA/KCS/DCE")
        self.resize(1340, 840)
        self.setMinimumSize(1080, 700)
        self.setAcceptDrops(True)

        self.ai_cfg = load_ai_config()
        self.ai_provider_val = self.ai_cfg.get("provider", "gemini")
        self.api_keys_list = list(self.ai_cfg.get("api_keys") or [])
        self.api_key_val = self.api_keys_list[0] if self.api_keys_list else self.ai_cfg.get("api_key", "")
        self.ai_model_val = self.ai_cfg.get("model", "gemini-3.0-flash")
        self.thinking_level_val = self.ai_cfg.get("thinking_level", "high")
        self.models_cache = list(self.ai_cfg.get("models_cache") or DEFAULT_GEMINI_MODELS)
        self.openai_key_val = self.ai_cfg.get("openai_api_key", "")
        self.openai_model_val = self.ai_cfg.get("openai_model", "gpt-4o-mini")
        self.claude_key_val = self.ai_cfg.get("claude_api_key", "")
        self.claude_model_val = self.ai_cfg.get("claude_model", "claude-sonnet-4-5-20250929")

        self._all_cad_components = []
        self._filtered_cad_components = []
        self._row_index_map = []
        self._warnings_map = {}
        self._shape_icon_cache = {}
        self.update_cfg = load_update_config()
        self._pending_update_info = None
        self._det_sort_state = {"col": None, "rev": False}
        self._sum_sort_state = {"col": None, "rev": False}

        self.signals = AppSignals()
        self.signals.log.connect(self._append_log_line)
        self.signals.cad_loaded.connect(self._on_cad_loaded)
        self.signals.cad_error.connect(lambda e: QMessageBox.critical(self, "Lỗi đọc CAD", e))
        self.signals.export_done.connect(self._on_export_done)
        self.signals.export_error.connect(self._on_export_error)
        self.signals.ai_report.connect(lambda r, m, f, rl: AIReportDialog(self, r, m, f, rl).exec())
        self.signals.ai_error.connect(lambda e: QMessageBox.critical(self, "Lỗi AI Online", e))
        self.signals.ai_finished.connect(self._on_ai_finished)
        self.signals.update_found.connect(self._on_startup_update_found)
        self.signals.update_applied.connect(self._on_update_applied)
        self.signals.update_error.connect(lambda e: QMessageBox.critical(self, "Lỗi cập nhật", e))

        root = QWidget()
        root.setObjectName("MainBg")
        self.setCentralWidget(root)
        main_lay = QVBoxLayout(root)
        main_lay.setContentsMargins(0, 0, 0, 0)
        main_lay.setSpacing(0)

        main_lay.addWidget(self._build_top_bar())

        body = QWidget()
        b_lay = QVBoxLayout(body)
        b_lay.setContentsMargins(12, 8, 12, 8)
        b_lay.setSpacing(6)
        b_lay.addWidget(self._build_file_row())
        b_lay.addWidget(self._build_filter_and_edit_rows())
        b_lay.addWidget(self._build_main_workspace(), 1)
        b_lay.addWidget(self._build_action_bar())
        b_lay.addWidget(self._build_log_drawer())
        main_lay.addWidget(body, 1)

        self.setStyleSheet(PYSIDE_QSS)
        self._refresh_ai_status_badge()
        self._refresh_yard_cost_panel()
        self._bind_shortcuts()
        QTimer.singleShot(150, self._enforce_license_on_startup)
        QTimer.singleShot(2500, self._startup_auto_check_update)

    def _enforce_license_on_startup(self):
        st_code, _, _, _ = get_license_status()
        if st_code == "expired":
            self.centralWidget().setEnabled(False)
            dlg = LicenseDialog(self)
            dlg.exec()
            self._refresh_license_badge()
            if not dlg.activated_ok:
                QApplication.quit()
                return
            self.centralWidget().setEnabled(True)

    # ---- Drag & Drop CAD ----
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            for u in event.mimeData().urls():
                if u.toLocalFile().lower().endswith((".dxf", ".dwg")):
                    event.acceptProposedAction()
                    return

    def dropEvent(self, event):
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.toLocalFile().lower().endswith((".dxf", ".dwg"))]
        if paths:
            self.dxf_edit.setText(" ; ".join(paths))
            base_dir = os.path.dirname(paths[0])
            stem = os.path.splitext(os.path.basename(paths[0]))[0]
            self.out_edit.setText(os.path.join(base_dir, f"Thong_ke_thep_{stem}.xlsx" if len(paths) == 1 else "Thong_ke_thep_Tong_Hop_Da_File.xlsx"))
            self.load_cad_check_data(silent=True)

    # ---- UI Builders ----
    def _build_top_bar(self):
        top = QFrame()
        top.setObjectName("TopBar")
        lay = QHBoxLayout(top)
        lay.setContentsMargins(12, 6, 12, 6)
        lay.setSpacing(8)

        lbl = QLabel("Chế độ đọc CAD:")
        lbl.setStyleSheet("font-weight: 700; color: #E2E8F0;")
        lay.addWidget(lbl)

        self.mode_grp = QButtonGroup(self)
        self.rb_online = QRadioButton("🌐 AI Online")
        self.rb_online.setStyleSheet("color: #38BDF8; font-weight: 700;")
        self.rb_offline = QRadioButton("💻 Offline CAD (Không cần mạng)")
        self.rb_offline.setStyleSheet("color: #CBD5E1; font-weight: 700;")
        self.mode_grp.addButton(self.rb_online)
        self.mode_grp.addButton(self.rb_offline)
        if self.ai_cfg.get("mode", "offline") == "online":
            self.rb_online.setChecked(True)
        else:
            self.rb_offline.setChecked(True)
        self.rb_online.toggled.connect(self._on_mode_changed)
        lay.addWidget(self.rb_online)
        lay.addWidget(self.rb_offline)

        lay.addWidget(QLabel("Lệnh phụ:"))
        self.extra_prompt_edit = QLineEdit(self.ai_cfg.get("extra_prompt", "Kiểm tra thật kỹ nhé"))
        self.extra_prompt_edit.setFixedWidth(160)
        lay.addWidget(self.extra_prompt_edit)

        self.fast_mode_chk = QCheckBox("⚡ Bóc nhanh")
        self.fast_mode_chk.setChecked(bool(self.ai_cfg.get("fast_mode", True)))
        self.fast_mode_chk.setStyleSheet("color: #FACC15; font-weight: 700;")
        self.fast_mode_chk.stateChanged.connect(self._save_current_ai_prefs)
        lay.addWidget(self.fast_mode_chk)

        lay.addStretch()
        self.ai_status_lbl = QLabel()
        self.ai_status_lbl.setStyleSheet("font-weight: 700;")
        lay.addWidget(self.ai_status_lbl)

        self.ai_audit_btn = QPushButton("🤖 AI Soát lỗi")
        self.ai_audit_btn.setObjectName("PurpleBtn")
        self.ai_audit_btn.clicked.connect(self.online_key_action)

        b_cfg = QPushButton("⚙ Phiên AI / Key")
        b_cfg.setObjectName("TealBtn")
        b_cfg.clicked.connect(lambda: AIConfigDialog(self).exec())

        b_keys = QPushButton("⌨ Phím tắt (F1)")
        b_keys.setObjectName("TopDarkBtn")
        b_keys.clicked.connect(lambda: ShortcutsDialog(self).exec())

        self.update_btn = QPushButton(f"🔄 Cập nhật (v{APP_VERSION})")
        self.update_btn.setObjectName("BlueBtn")
        self.update_btn.clicked.connect(lambda: UpdateDialog(self).exec())
        if IS_FROZEN:
            self.update_btn.setVisible(False)

        b_abt = QPushButton("ⓘ Giới thiệu")
        b_abt.setObjectName("TopDarkBtn")
        b_abt.clicked.connect(lambda: AboutDialog(self, on_update_cb=lambda: UpdateDialog(self).exec()).exec())

        for b in (self.ai_audit_btn, b_cfg, b_keys, self.update_btn, b_abt):
            lay.addWidget(b)
        return top

    def _build_file_row(self):
        card = QFrame()
        card.setObjectName("Card")
        lay = QHBoxLayout(card)
        lay.setContentsMargins(10, 6, 10, 6)
        lay.setSpacing(6)

        l1 = QLabel("File CAD:"); l1.setStyleSheet("font-weight: 700;")
        self.dxf_edit = QLineEdit()
        self.dxf_edit.setPlaceholderText("Chọn hoặc kéo-thả file .DWG / .DXF vào cửa sổ...")
        b_c1 = QPushButton("📂 Chọn CAD"); b_c1.setObjectName("BlueBtn"); b_c1.clicked.connect(self.browse_dxf)
        b_c2 = QPushButton("📁 Nhiều file"); b_c2.setObjectName("TealBtn"); b_c2.clicked.connect(self.browse_multi_dxf)
        b_c3 = QPushButton("🗂 Thư mục"); b_c3.setObjectName("TopDarkBtn"); b_c3.setToolTip("Quét toàn bộ bản vẽ .dwg/.dxf trong 1 thư mục (Ctrl+Shift+F)"); b_c3.clicked.connect(self.browse_folder_dxf)
        b_read = QPushButton("▶ Đọc CAD"); b_read.setObjectName("PrimaryBtn"); b_read.clicked.connect(self.load_cad_check_data)

        l2 = QLabel("File Excel:"); l2.setStyleSheet("font-weight: 700;")
        self.out_edit = QLineEdit()
        b_proj = QPushButton("🏢 Dự án/Logo"); b_proj.setToolTip("Cài đặt Tên Công ty, Dự án, Hạng mục, Logo & Người ký cho Excel"); b_proj.clicked.connect(lambda: ProjectInfoDialog(self).exec())
        b_save = QPushButton("Nơi lưu..."); b_save.clicked.connect(self.browse_out)
        b_open = QPushButton("Mở Excel"); b_open.clicked.connect(self.open_output_file)
        b_rev = QPushButton("⚖ So sánh Rev"); b_rev.setObjectName("PrimaryBtn"); b_rev.clicked.connect(lambda: RevCompareDialog(self).exec())

        lay.addWidget(l1); lay.addWidget(self.dxf_edit, 3); lay.addWidget(b_c1); lay.addWidget(b_c2); lay.addWidget(b_c3); lay.addWidget(b_read)
        lay.addWidget(l2); lay.addWidget(self.out_edit, 2); lay.addWidget(b_proj); lay.addWidget(b_save); lay.addWidget(b_open); lay.addWidget(b_rev)
        return card

    def _build_filter_and_edit_rows(self):
        card = QFrame()
        card.setObjectName("Card")
        vlay = QVBoxLayout(card)
        vlay.setContentsMargins(10, 6, 10, 6)
        vlay.setSpacing(6)

        # Row A: Filter + Cutting params
        r1 = QHBoxLayout()
        r1.addWidget(QLabel("Lọc CK/Nhóm:"))
        self.chk_comp_edit = QLineEdit(); self.chk_comp_edit.setFixedWidth(120)
        self.chk_comp_edit.textChanged.connect(self.refresh_cad_check_views)
        r1.addWidget(self.chk_comp_edit)

        r1.addWidget(QLabel("SH:"))
        self.chk_sh_edit = QLineEdit(); self.chk_sh_edit.setFixedWidth(56)
        self.chk_sh_edit.textChanged.connect(self.refresh_cad_check_views)
        r1.addWidget(self.chk_sh_edit)

        r1.addWidget(QLabel("Lọc Ø:"))
        self.dia_combo = QComboBox(); self.dia_combo.addItem("Tất cả"); self.dia_combo.setFixedWidth(82)
        self.dia_combo.currentIndexChanged.connect(self.refresh_cad_check_views)
        r1.addWidget(self.dia_combo)

        self.only_warn_chk = QCheckBox("⚠ Chỉ xem cảnh báo (0)")
        self.only_warn_chk.setStyleSheet("color: #B45309; font-weight: 700;")
        self.only_warn_chk.stateChanged.connect(self.refresh_cad_check_views)
        r1.addWidget(self.only_warn_chk)

        r1.addStretch()
        r1.addWidget(QLabel("Phôi:"))
        self.stock_edit = QLineEdit("11700"); self.stock_edit.setFixedWidth(58)
        self.stock_edit.textChanged.connect(self.refresh_cad_check_views)
        r1.addWidget(self.stock_edit)

        r1.addWidget(QLabel("Dư:"))
        self.reuse_edit = QLineEdit("1000"); self.reuse_edit.setFixedWidth(48)
        r1.addWidget(self.reuse_edit)

        r1.addWidget(QLabel("Nối >phôi:"))
        self.splice_combo = QComboBox()
        self.splice_combo.addItems(["Nối 40d", "Nối 30d", "Coupler (0d)", "Bỏ qua"])
        r1.addWidget(self.splice_combo)

        self.separate_coil_chk = QCheckBox("Tách cuộn ≤Ø8"); self.separate_coil_chk.setChecked(True)
        self.coil_waste_edit = QLineEdit("1.5"); self.coil_waste_edit.setFixedWidth(38); self.coil_waste_edit.setToolTip("Tỷ lệ hao hụt thép cuộn (%)")
        self.link_sh_chk = QCheckBox("Gộp SH"); self.link_sh_chk.setChecked(True)
        r1.addWidget(self.separate_coil_chk)
        r1.addWidget(QLabel("Hao hụt(%):"))
        r1.addWidget(self.coil_waste_edit)
        r1.addWidget(self.link_sh_chk)
        vlay.addLayout(r1)

        # Row B: Edit buttons (thoáng cho màn hình laptop 1366px)
        r2 = QHBoxLayout()
        r2.setSpacing(4)
        btns = [
            ("▾ Mở hết", "", lambda: self.preview_tree.expandAll()),
            ("▸ Gấp hết", "", lambda: self.preview_tree.collapseAll()),
            ("↺ Xóa lọc", "", self.reset_cad_check_filter),
            ("🎯 Zoom CAD", "AmberBtn", self.zoom_selected_bar_live),
            ("➕ Thêm", "ExcelBtn", self.add_new_row_dialog),
            ("📋 Nhân đôi", "TopDarkBtn", self.duplicate_selected_row),
            ("🔗 Gộp trùng", "PurpleBtn", self.merge_duplicate_rows),
            ("✏ Sửa dòng", "BlueBtn", self.edit_selected_row_dialog),
            ("✏ Đổi tên CK", "TealBtn", self.rename_selected_component),
            ("📦 Nhóm lại CK", "PurpleBtn", self.group_components_dialog),
            ("🔢 Đổi SL CK", "PrimaryBtn", self.change_selected_sl_ck),
            ("🗑 Xóa dòng", "DangerBtn", self.delete_selected_row),
            ("✖ Xóa ALL", "DarkDangerBtn", self.clear_all_rows),
        ]
        for txt, obj_n, fn in btns:
            b = QPushButton(txt)
            if obj_n:
                b.setObjectName(obj_n)
            b.clicked.connect(fn)
            r2.addWidget(b)
        r2.addStretch()
        vlay.addLayout(r2)
        return card

    def _build_main_workspace(self):
        splitter = QSplitter(Qt.Horizontal)
        splitter.setHandleWidth(8)

        # Left: 2 Tabs
        self.check_nb = QTabWidget()

        # Tab 1: Detail table
        self.det_cols = [
            ("nhom", "Nhóm", 65, Qt.AlignCenter),
            ("caukien", "Cấu kiện", 150, Qt.AlignLeft | Qt.AlignVCenter),
            ("sh", "SH", 48, Qt.AlignCenter),
            ("hinhdang", "Hình dáng", 115, Qt.AlignCenter),
            ("kichthuoc", "Kích thước đoạn", 115, Qt.AlignLeft | Qt.AlignVCenter),
            ("dia", "Ø", 42, Qt.AlignCenter),
            ("len_mm", "L (mm)", 65, Qt.AlignRight | Qt.AlignVCenter),
            ("sl_ck", "SL CK", 48, Qt.AlignCenter),
            ("sl_1ck", "SL 1 CK", 54, Qt.AlignCenter),
            ("tong_thanh", "Tổng thanh", 72, Qt.AlignRight | Qt.AlignVCenter),
            ("tong_dai", "Tổng dài (m)", 80, Qt.AlignRight | Qt.AlignVCenter),
            ("tong_kl", "Tổng KL (kg)", 82, Qt.AlignRight | Qt.AlignVCenter),
            ("coord_x", "X", 65, Qt.AlignRight | Qt.AlignVCenter),
            ("coord_y", "Y", 65, Qt.AlignRight | Qt.AlignVCenter),
            ("canhbao", "⚠ Cảnh báo", 110, Qt.AlignLeft | Qt.AlignVCenter),
            ("ghichu", "Vị trí / Ghi chú", 150, Qt.AlignLeft | Qt.AlignVCenter),
        ]
        self._det_numeric_cols = {"dia", "len_mm", "sl_ck", "sl_1ck", "tong_thanh", "tong_dai", "tong_kl", "coord_x", "coord_y"}
        self.preview_tree = QTreeWidget()
        self.preview_tree.setHeaderLabels([c[1] for c in self.det_cols])
        self.preview_tree.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.preview_tree.setAlternatingRowColors(True)
        self.preview_tree.setIconSize(QSize(105, 22))
        self.preview_tree.setUniformRowHeights(False)
        for idx, (_, _, wpx, _) in enumerate(self.det_cols):
            self.preview_tree.setColumnWidth(idx, wpx)
        self.preview_tree.header().setSectionsClickable(True)
        self.preview_tree.header().sectionClicked.connect(self._on_click_sort_detail)
        self.preview_tree.itemSelectionChanged.connect(self._on_tree_select)
        self.preview_tree.itemDoubleClicked.connect(lambda it, _c: self.edit_selected_row_dialog() if isinstance(it.data(0, Qt.UserRole), tuple) and isinstance(it.data(0, Qt.UserRole)[0], int) else None)
        self.preview_tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.preview_tree.customContextMenuRequested.connect(self._on_table_context_menu)
        self.check_nb.addTab(self.preview_tree, "📋 Bảng Chi Tiết Cốt Thép (Nhóm theo Cấu kiện)")

        # Tab 2: Summary table
        self.sum_cols = [
            ("nhom", "Nhóm / Tên dầm", 110, Qt.AlignCenter),
            ("caukien", "Cấu kiện", 260, Qt.AlignLeft | Qt.AlignVCenter),
            ("dia", "Đường kính Ø (mm)", 120, Qt.AlignCenter),
            ("so_muc", "Số đầu mục", 90, Qt.AlignCenter),
            ("tong_thanh", "Tổng thanh", 105, Qt.AlignRight | Qt.AlignVCenter),
            ("tong_dai", "Tổng chiều dài (m)", 130, Qt.AlignRight | Qt.AlignVCenter),
            ("tong_kl", "Tổng trọng lượng (kg)", 140, Qt.AlignRight | Qt.AlignVCenter),
        ]
        self._sum_numeric_cols = {"dia", "so_muc", "tong_thanh", "tong_dai", "tong_kl"}
        self.sum_table = QTableWidget(0, len(self.sum_cols))
        self.sum_table.setHorizontalHeaderLabels([c[1] for c in self.sum_cols])
        self.sum_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.sum_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.sum_table.verticalHeader().setDefaultSectionSize(26)
        self.sum_table.verticalHeader().setVisible(False)
        for idx, (_, _, wpx, _) in enumerate(self.sum_cols):
            self.sum_table.setColumnWidth(idx, wpx)
        self.sum_table.horizontalHeader().sectionClicked.connect(self._on_click_sort_summary)
        self.check_nb.addTab(self.sum_table, "📊 Tổng Hợp Tức Thời (Nhóm / Cấu kiện / Đường kính)")

        # Right Card: 1:1 Shape Preview
        right_card = QFrame()
        right_card.setObjectName("Card")
        right_card.setMinimumWidth(300)
        r_lay = QVBoxLayout(right_card)
        r_lay.setContentsMargins(12, 10, 12, 12)
        r_lay.setSpacing(8)

        rt = QLabel("Xem nhanh Hình Uốn 1:1")
        rt.setStyleSheet("font-size: 13px; font-weight: 700; color: #1B365D;")
        r_lay.addWidget(rt)

        img_box = QFrame()
        img_box.setStyleSheet("background-color: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px;")
        ib_lay = QVBoxLayout(img_box)
        self.shape_img_lbl = QLabel("Chọn 1 dòng thanh thép để xem hình 1:1")
        self.shape_img_lbl.setAlignment(Qt.AlignCenter)
        self.shape_img_lbl.setMinimumHeight(80)
        ib_lay.addWidget(self.shape_img_lbl)
        r_lay.addWidget(img_box)

        self.shape_info_lbl = QLabel("Chọn 1 dòng thanh thép trên bảng để xem hình uốn 1:1, kích thước từng đoạn và cảnh báo.")
        self.shape_info_lbl.setWordWrap(True)
        self.shape_info_lbl.setStyleSheet("font-size: 12px; color: #0F172A; line-height: 1.4;")
        r_lay.addWidget(self.shape_info_lbl)

        b_z = QPushButton("🎯 Zoom CAD Live (F3)")
        b_z.setObjectName("AmberBtn")
        b_z.clicked.connect(self.zoom_selected_bar_live)
        r_lay.addWidget(b_z)

        # Thẻ Bãi cắt (Kho phôi dư) & Dự toán / Hàm lượng (Sheet 4 & 5)
        yard_box = QFrame()
        yard_box.setStyleSheet("background-color: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 8px;")
        yl = QVBoxLayout(yard_box)
        yl.setContentsMargins(10, 8, 10, 8)
        yl.setSpacing(6)

        y_hdr = QLabel("🏭 Bãi cắt & Dự toán (Sheet 4 & 5)")
        y_hdr.setStyleSheet("font-size: 12px; font-weight: 700; color: #1B365D; border: none;")
        yl.addWidget(y_hdr)

        self.use_warehouse_chk = QCheckBox("Tự động trừ Kho phôi dư khi cắt")
        self.use_warehouse_chk.setChecked(True)
        self.use_warehouse_chk.setStyleSheet("font-weight: 600; color: #0F172A; border: none;")
        yl.addWidget(self.use_warehouse_chk)

        self.wh_status_lbl = QLabel("Kho phôi dư: 0 mã (trống)")
        self.wh_status_lbl.setWordWrap(True)
        self.wh_status_lbl.setStyleSheet("font-size: 11px; color: #334155; border: none;")
        yl.addWidget(self.wh_status_lbl)

        b_wh = QPushButton("📦 Quản lý Kho phôi dư")
        b_wh.setObjectName("TealBtn")
        b_wh.setToolTip("Xem, thêm hoặc nạp phôi dư luân chuyển giữa các đợt (Ctrl+Shift+K)")
        b_wh.clicked.connect(self._open_warehouse_dialog)
        yl.addWidget(b_wh)

        self.cost_status_lbl = QLabel("Đơn giá: Cuộn 16,500 | Cây 16,800 | NC 4,500 đ/kg")
        self.cost_status_lbl.setWordWrap(True)
        self.cost_status_lbl.setStyleSheet("font-size: 11px; color: #334155; border: none; padding-top: 4px;")
        yl.addWidget(self.cost_status_lbl)

        b_cost = QPushButton("💰 Đơn giá & Bê tông (kg/m³)")
        b_cost.setObjectName("PrimaryBtn")
        b_cost.setToolTip("Nhập đơn giá thép, nhân công & thể tích bê tông cho Sheet 5 (Ctrl+Shift+P)")
        b_cost.clicked.connect(self._open_cost_concrete_dialog)
        yl.addWidget(b_cost)

        r_lay.addWidget(yard_box)
        r_lay.addStretch()

        splitter.addWidget(self.check_nb)
        splitter.addWidget(right_card)
        splitter.setSizes([980, 320])
        return splitter

    def _build_action_bar(self):
        bar = QFrame()
        bar.setObjectName("Card")
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(10, 6, 10, 6)

        self.chk_summary_lbl = QLabel("Hiển thị: 0/0 dòng | Tổng thanh: 0 | Tổng dài: 0.00 m | Tổng KL: 0.00 kg (0.000 tấn)")
        self.chk_summary_lbl.setStyleSheet("font-weight: 700; color: #0F172A;")
        lay.addWidget(self.chk_summary_lbl)
        lay.addStretch()

        b_ojson = QPushButton("📂 Mở JSON"); b_ojson.clicked.connect(self.load_json_data)
        b_sjson = QPushButton("💾 Lưu JSON"); b_sjson.clicked.connect(self.save_json_data)
        b_imp = QPushButton("📥 Nhập Excel"); b_imp.setObjectName("PrimaryBtn"); b_imp.clicked.connect(self.import_excel_action)
        self.export_filtered_btn = QPushButton("📤 Xuất phần đang lọc"); self.export_filtered_btn.setObjectName("TealBtn")
        self.export_filtered_btn.clicked.connect(lambda: self.start_export(filtered_only=True))
        self.run_btn = QPushButton("▶ XUẤT EXCEL (Toàn bộ)"); self.run_btn.setObjectName("ExcelBtn")
        self.run_btn.clicked.connect(lambda: self.start_export(filtered_only=False))

        for b in (b_ojson, b_sjson, b_imp, self.export_filtered_btn, self.run_btn):
            lay.addWidget(b)
        return bar

    def _build_log_drawer(self):
        wrap = QWidget()
        v = QVBoxLayout(wrap)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(2)

        hdr = QHBoxLayout()
        hdr.addWidget(QLabel("Nhật ký xử lý & Kết quả AI:"))
        hint = QLabel("  |  Mẹo: F1 Phím tắt • Bấm tiêu đề cột để sort (▲/▼) • F2 Sửa • F3 Zoom CAD • Ctrl+E Xuất Excel")
        hint.setStyleSheet("font-size: 11px; color: #64748B;")
        hdr.addWidget(hint)
        hdr.addStretch()

        self.lic_badge_btn = QPushButton()
        self.lic_badge_btn.setCursor(Qt.PointingHandCursor)
        self.lic_badge_btn.clicked.connect(self._open_license_and_refresh)
        self._refresh_license_badge()
        hdr.addWidget(self.lic_badge_btn)

        self.log_toggle_btn = QPushButton("▼ Thu gọn nhật ký")
        self.log_toggle_btn.clicked.connect(self._toggle_log)
        hdr.addWidget(self.log_toggle_btn)
        v.addLayout(hdr)

        self.log_box = QTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setFixedHeight(90)
        self.log_box.setStyleSheet("font-family: Consolas; font-size: 11px; background-color: #FFFFFF; color: #0F172A;")
        v.addWidget(self.log_box)
        return wrap

    def _refresh_license_badge(self):
        st_code, st_msg, _, _ = get_license_status()
        if st_code == "activated":
            self.lic_badge_btn.setText(f"✅ {st_msg}")
            self.lic_badge_btn.setStyleSheet("background-color: #DCFCE7; color: #166534; border: none; border-radius: 6px; padding: 3px 10px; font-size: 11px; font-weight: 700;")
        elif st_code == "trial":
            self.lic_badge_btn.setText(f"🔑 {st_msg}")
            self.lic_badge_btn.setStyleSheet("background-color: #EEF2FF; color: #4F46E5; border: none; border-radius: 6px; padding: 3px 10px; font-size: 11px; font-weight: 700;")
        else:
            self.lic_badge_btn.setText("🔒 Hết hạn dùng thử — Kích hoạt")
            self.lic_badge_btn.setStyleSheet("background-color: #FEE2E2; color: #991B1B; border: none; border-radius: 6px; padding: 3px 10px; font-size: 11px; font-weight: 700;")

    def _open_license_and_refresh(self):
        LicenseDialog(self).exec()
        self._refresh_license_badge()

    def _toggle_log(self):
        vis = not self.log_box.isVisible()
        self.log_box.setVisible(vis)
        self.log_toggle_btn.setText("▼ Thu gọn nhật ký" if vis else "▲ Mở nhật ký")

    # ---- Shortcuts ----
    def _bind_shortcuts(self):
        pairs = [
            ("F1", lambda: ShortcutsDialog(self).exec()),
            ("F2", self.edit_selected_row_dialog),
            ("F3", self.zoom_selected_bar_live),
            ("F5", self.load_cad_check_data),
            ("F9", self.online_key_action),
            ("Escape", self.reset_cad_check_filter),
            ("Ctrl+O", self.browse_dxf),
            ("Ctrl+Shift+O", self.browse_multi_dxf),
            ("Ctrl+Shift+F", self.browse_folder_dxf),
            ("Ctrl+R", self.load_cad_check_data),
            ("Ctrl+S", self.save_json_data),
            ("Ctrl+L", self.load_json_data),
            ("Ctrl+I", self.import_excel_action),
            ("Ctrl+E", lambda: self.start_export(filtered_only=False)),
            ("Ctrl+Shift+E", lambda: self.start_export(filtered_only=True)),
            ("Ctrl+Shift+C", lambda: RevCompareDialog(self).exec()),
            ("Ctrl+F", lambda: (self.chk_comp_edit.setFocus(), self.chk_comp_edit.selectAll())),
            ("Ctrl+N", self.add_new_row_dialog),
            ("Ctrl+Shift+N", self.rename_selected_component),
            ("Ctrl+Shift+Q", self.change_selected_sl_ck),
            ("Ctrl+D", self.duplicate_selected_row),
            ("Ctrl+G", self.merge_duplicate_rows),
            ("Ctrl+Shift+G", self.group_components_dialog),
            ("Ctrl+Shift+K", self._open_warehouse_dialog),
            ("Ctrl+Shift+P", self._open_cost_concrete_dialog),
            ("Ctrl+M", self.zoom_selected_bar_live),
            ("Ctrl+W", lambda: self.only_warn_chk.setChecked(not self.only_warn_chk.isChecked())),
            ("Ctrl+1", lambda: self.check_nb.setCurrentIndex(0)),
            ("Ctrl+2", lambda: self.check_nb.setCurrentIndex(1)),
            ("Ctrl+U", lambda: UpdateDialog(self).exec() if not IS_FROZEN else None),
        ]
        for seq, fn in pairs:
            QShortcut(QKeySequence(seq), self, activated=fn)

        QShortcut(QKeySequence("Delete"), self.preview_tree, context=Qt.WidgetShortcut, activated=self.delete_selected_row)
        QShortcut(QKeySequence("Return"), self.preview_tree, context=Qt.WidgetShortcut, activated=self.edit_selected_row_dialog)
        QShortcut(QKeySequence("Insert"), self.preview_tree, context=Qt.WidgetShortcut, activated=self.add_new_row_dialog)

    # ---- Helpers ----
    def log(self, msg: str):
        self.signals.log.emit(str(msg))

    def _append_log_line(self, msg: str):
        self.log_box.append(msg)

    def _get_shape_pixmap(self, stype: str, w=105, h=22) -> QPixmap:
        key = (stype, w, h)
        if key not in self._shape_icon_cache:
            raw_png = render_shape_bytes(stype).getvalue()
            pm = QPixmap()
            pm.loadFromData(raw_png, "PNG")
            self._shape_icon_cache[key] = pm.scaled(w, h, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        return self._shape_icon_cache[key]

    def _get_splice_mode_code(self) -> str:
        m = self.splice_combo.currentText()
        if "30d" in m:
            return "lap_30d"
        if "Coupler" in m:
            return "coupler"
        if "Bỏ qua" in m:
            return "skip"
        return "lap_40d"

    def _get_stock_mm_safe(self) -> int:
        try:
            v = int(self.stock_edit.text().strip())
            return v if v > 0 else 11700
        except Exception:
            return 11700

    def _save_current_ai_prefs(self):
        keys_all = _normalize_key_list(self.api_key_val, self.api_keys_list)
        self.api_keys_list = keys_all
        self.api_key_val = keys_all[0] if keys_all else ""
        self.ai_cfg["provider"] = self.ai_provider_val or "gemini"
        self.ai_cfg["api_keys"] = keys_all
        self.ai_cfg["api_key"] = self.api_key_val
        self.ai_cfg["model"] = self.ai_model_val or "gemini-3.0-flash"
        self.ai_cfg["thinking_level"] = self.thinking_level_val or "high"
        self.ai_cfg["models_cache"] = list(self.models_cache or DEFAULT_GEMINI_MODELS)
        self.ai_cfg["openai_api_key"] = self.openai_key_val
        self.ai_cfg["openai_model"] = self.openai_model_val or "gpt-4o-mini"
        self.ai_cfg["claude_api_key"] = self.claude_key_val
        self.ai_cfg["claude_model"] = self.claude_model_val or "claude-sonnet-4-5-20250929"
        self.ai_cfg["mode"] = "online" if self.rb_online.isChecked() else "offline"
        self.ai_cfg["fast_mode"] = self.fast_mode_chk.isChecked()
        self.ai_cfg["extra_prompt"] = self.extra_prompt_edit.text().strip()
        save_ai_config(self.ai_cfg)

    def _get_active_ai_creds(self):
        prov = self.ai_provider_val or "gemini"
        if prov == "openai":
            return "openai", self.openai_key_val.strip(), [], (self.openai_model_val or "gpt-4o-mini")
        if prov == "claude":
            return "claude", self.claude_key_val.strip(), [], (self.claude_model_val or "claude-sonnet-4-5-20250929")
        ks = _normalize_key_list(self.api_key_val, self.api_keys_list)
        return "gemini", (ks[0] if ks else ""), ks[1:], (self.ai_model_val or "gemini-3.0-flash")

    def _refresh_ai_status_badge(self):
        is_on = self.rb_online.isChecked()
        prov, api_k, b_keys, mdl = self._get_active_ai_creds()
        pname = {"gemini": "Gemini", "openai": "ChatGPT", "claude": "Claude"}.get(prov, "AI")
        if not is_on:
            self.ai_status_lbl.setText("• Offline CAD")
            self.ai_status_lbl.setStyleSheet("color: #CBD5E1; font-weight: 700;")
        elif api_k:
            k_tag = f" | {1 + len(b_keys)} Key" if b_keys else ""
            self.ai_status_lbl.setText(f"• {pname}: {mdl}{k_tag}")
            self.ai_status_lbl.setStyleSheet("color: #4ADE80; font-weight: 700;")
        else:
            self.ai_status_lbl.setText(f"• Chưa cài Key {pname}")
            self.ai_status_lbl.setStyleSheet("color: #FBBF24; font-weight: 700;")

    def _on_mode_changed(self):
        self._refresh_ai_status_badge()
        self._save_current_ai_prefs()

    # ---- File Actions ----
    def browse_dxf(self):
        path, _ = QFileDialog.getOpenFileName(self, "Chọn file bản vẽ AutoCAD", "", "AutoCAD (*.dwg *.dxf);;Tất cả (*.*)")
        if path:
            self.dxf_edit.setText(path)
            base_dir = os.path.dirname(path)
            stem = os.path.splitext(os.path.basename(path))[0]
            self.out_edit.setText(os.path.join(base_dir, f"Thong_ke_thep_{stem}.xlsx"))
            self.load_cad_check_data(silent=True)

    def browse_multi_dxf(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "Chọn nhiều file bản vẽ AutoCAD", "", "AutoCAD (*.dwg *.dxf);;Tất cả (*.*)")
        if paths:
            self.dxf_edit.setText(" ; ".join(paths))
            self.out_edit.setText(os.path.join(os.path.dirname(paths[0]), "Thong_ke_thep_Tong_Hop_Da_File.xlsx"))
            self.load_cad_check_data(silent=True)

    def browse_folder_dxf(self):
        folder = QFileDialog.getExistingDirectory(self, "Chọn thư mục chứa các bản vẽ CAD (.dwg / .dxf)")
        if not folder:
            return
        top_files = sorted(
            os.path.join(folder, fn) for fn in os.listdir(folder)
            if os.path.isfile(os.path.join(folder, fn)) and fn.lower().endswith((".dwg", ".dxf"))
        )
        sub_files = []
        for r_dir, _, fns in os.walk(folder):
            for fn in sorted(fns):
                if fn.lower().endswith((".dwg", ".dxf")):
                    sub_files.append(os.path.join(r_dir, fn))

        chosen = top_files
        if len(sub_files) > len(top_files):
            ans = QMessageBox.question(
                self, "Quét thư mục con?",
                f"Thư mục này có {len(top_files)} file CAD ở thư mục chính và {len(sub_files) - len(top_files)} file trong các thư mục con.\n"
                "Bạn có muốn gộp luôn toàn bộ file trong các thư mục con không?",
            )
            if ans == QMessageBox.Yes:
                chosen = sub_files

        if not chosen:
            QMessageBox.warning(self, "Không tìm thấy file CAD", f"Không tìm thấy file .DWG hoặc .DXF nào trong:\n{folder}")
            return

        folder_name = os.path.basename(os.path.normpath(folder)) or "ThuMuc"
        self.dxf_edit.setText(" ; ".join(chosen))
        self.out_edit.setText(os.path.join(folder, f"Thong_ke_thep_TongHop_{folder_name}.xlsx"))
        self.log(f"[Quét Thư mục] Đã tìm thấy {len(chosen)} file CAD trong '{folder_name}'. Đang bóc tách...")
        self.load_cad_check_data(silent=True)

    def browse_out(self):
        path, _ = QFileDialog.getSaveFileName(self, "Lưu file Excel thống kê thép", self.out_edit.text() or "Thong_ke_thep.xlsx", "Excel (*.xlsx)")
        if path:
            self.out_edit.setText(path)

    def open_output_file(self):
        out_p = self.out_edit.text().strip()
        if out_p and os.path.exists(out_p):
            if sys.platform.startswith("win"):
                os.startfile(out_p)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", out_p])
            else:
                subprocess.Popen(["xdg-open", out_p])
        else:
            QMessageBox.information(self, "Chưa có file", "Chưa tìm thấy file Excel đầu ra. Hãy bấm XUẤT EXCEL trước.")

    # ---- CAD Load & Table Refresh ----
    def _update_dia_combobox(self):
        dias = sorted({int(it.get("dia", 0) or 0) for c in self._all_cad_components for it in c.get("items", []) if it.get("dia")})
        cur = self.dia_combo.currentText()
        vals = ["Tất cả"] + [f"Ø{d}" for d in dias]
        self.dia_combo.blockSignals(True)
        self.dia_combo.clear()
        self.dia_combo.addItems(vals)
        self.dia_combo.setCurrentText(cur if cur in vals else "Tất cả")
        self.dia_combo.blockSignals(False)

    def _filter_cad_components(self):
        q_c = self.chk_comp_edit.text().strip().upper()
        q_s = self.chk_sh_edit.text().strip().upper()
        q_d = self.dia_combo.currentText().strip()
        want_dia = int(q_d.replace("Ø", "")) if q_d.startswith("Ø") and q_d[1:].isdigit() else None
        only_warn = self.only_warn_chk.isChecked()

        out = []
        for comp_idx, comp in enumerate(self._all_cad_components):
            disp_n = str(comp.get("disp_name", ""))
            b_code = str(comp.get("beam_code", ""))
            c_ok = (not q_c) or (q_c in disp_n.upper()) or (q_c in b_code.upper())
            matched, matched_refs = [], []
            for item_idx, it in enumerate(comp.get("items", [])):
                sh_v = str(it.get("sh", "")).strip()
                dia_v = int(it.get("dia", 0) or 0)
                s_ok = (not q_s) or (q_s == sh_v.upper()) or (q_s in sh_v.upper())
                d_ok = (want_dia is None) or (dia_v == want_dia)
                w_ok = (not only_warn) or ((comp_idx, item_idx) in self._warnings_map)
                if c_ok and s_ok and d_ok and w_ok:
                    matched.append(it)
                    matched_refs.append((comp_idx, item_idx))
            if matched:
                cp = dict(comp); cp["items"] = matched; cp["_refs"] = matched_refs
                out.append(cp)
        return out

    def refresh_cad_check_views(self):
        self._warnings_map = detect_rebar_warnings(self._all_cad_components, stock_mm=self._get_stock_mm_safe())
        warn_cnt = len(self._warnings_map)
        self.only_warn_chk.setText(f"⚠ Chỉ xem cảnh báo ({warn_cnt})")

        self._filtered_cad_components = self._filter_cad_components()
        self.preview_tree.setUpdatesEnabled(False)
        try:
            self._populate_views_inner(warn_cnt)
        finally:
            self.preview_tree.setUpdatesEnabled(True)

    def _populate_views_inner(self, warn_cnt: int):
        self.preview_tree.clear()
        self._row_index_map = []
        tot_bars, tot_m, tot_kg = 0, 0.0, 0.0
        tot_rows_shown = 0
        grouped_sum = defaultdict(lambda: {"nhom": "", "count": 0, "bars": 0, "m": 0.0, "kg": 0.0})

        sort_cid = self._det_sort_state.get("col")
        sort_rev = bool(self._det_sort_state.get("rev", False))
        sort_is_num = sort_cid in self._det_numeric_cols if sort_cid else False

        comp_entries = []
        for comp in self._filtered_cad_components:
            sl_ck = int(comp.get("sl", 1) or 1)
            refs = comp.get("_refs", [])
            children_tups = []
            c_bars, c_m, c_kg = 0, 0.0, 0.0
            for idx_local, it in enumerate(comp.get("items", [])):
                ref_key = refs[idx_local] if idx_local < len(refs) else None
                dia_v = int(it.get("dia", 0) or 0)
                len_v = int(it.get("L", 0) or 0)
                cnt_1ck = int(it.get("cnt_per_ck", 1) or 1)
                bars_v = sl_ck * cnt_1ck
                m_v = len_v * bars_v / 1000.0
                kg_v = m_v * (math.pi * (dia_v ** 2) / 4.0 * 0.00785)
                c_bars += bars_v; c_m += m_v; c_kg += kg_v
                children_tups.append((comp, sl_ck, it, ref_key))
            if sort_cid:
                children_tups.sort(key=lambda tup: _tree_sort_key(self._cell_val_for_sort(*tup, sort_cid), is_numeric=sort_is_num), reverse=sort_rev)
            comp_entries.append((comp, sl_ck, c_bars, c_m, c_kg, children_tups))

        if sort_cid in ("nhom", "caukien", "sl_ck", "tong_thanh", "tong_dai", "tong_kl"):
            def _grp_key(entry):
                c_obj, sl_ck, cb, cm, ckg, _ = entry
                mp = {"nhom": c_obj.get("beam_code", ""), "caukien": c_obj.get("disp_name", ""),
                      "sl_ck": str(sl_ck), "tong_thanh": str(cb), "tong_dai": f"{cm:.4f}", "tong_kl": f"{ckg:.4f}"}
                return _tree_sort_key(mp.get(sort_cid, ""), is_numeric=sort_is_num)
            comp_entries.sort(key=_grp_key, reverse=sort_rev)

        f_grp = QFont("Segoe UI", 9, QFont.Bold)
        grp_bg = QBrush(QColor("#EFF6FF"))
        grp_fg = QBrush(QColor("#1B365D"))

        for comp, sl_ck, c_bars, c_m, c_kg, children_tups in comp_entries:
            first_c_idx = children_tups[0][3][0] if (children_tups and children_tups[0][3]) else 0
            grp_vals = [
                comp.get("beam_code", ""),
                f"{comp.get('disp_name', '')} ({len(children_tups)} mục)",
                "", "", "", "", "", str(sl_ck), "",
                f"{c_bars:,}", f"{c_m:,.2f}", f"{c_kg:,.2f}",
                "", "", "", ""
            ]
            parent_item = QTreeWidgetItem(grp_vals)
            parent_item.setData(0, Qt.UserRole, ("group", first_c_idx))
            for c_i in range(len(self.det_cols)):
                parent_item.setFont(c_i, f_grp)
                parent_item.setBackground(c_i, grp_bg)
                parent_item.setForeground(c_i, grp_fg)
                parent_item.setTextAlignment(c_i, int(self.det_cols[c_i][3]))

            for r_local, (comp, sl_ck, it, ref_key) in enumerate(children_tups):
                tot_rows_shown += 1
                self._row_index_map.append(ref_key)
                sh_v = str(it.get("sh", ""))
                stype_v = str(it.get("stype", "straight"))
                dims_s = " + ".join(f"{k}={v}" for k, v in (it.get("dims") or {}).items())
                dia_v = int(it.get("dia", 0) or 0)
                len_v = int(it.get("L", 0) or 0)
                cnt_1ck = int(it.get("cnt_per_ck", 1) or 1)
                bars_v = sl_ck * cnt_1ck
                m_v = len_v * bars_v / 1000.0
                kg_v = m_v * (math.pi * (dia_v ** 2) / 4.0 * 0.00785)
                x_v = float(it.get("x", 0.0) or 0.0)
                y_v = float(it.get("y", 0.0) or 0.0)

                tot_bars += bars_v; tot_m += m_v; tot_kg += kg_v
                w_info = self._warnings_map.get(ref_key)
                warn_txt = w_info[1] if w_info else ""
                row_bg = QBrush(QColor("#FEE2E2" if (w_info and w_info[0] == "err") else ("#FEF3C7" if w_info else ("#F8FAFC" if r_local % 2 == 1 else "#FFFFFF"))))
                row_fg = QBrush(QColor("#991B1B" if (w_info and w_info[0] == "err") else ("#92400E" if w_info else "#0F172A")))

                vals = [
                    comp.get("beam_code", ""), comp.get("disp_name", ""), sh_v, "", dims_s,
                    str(dia_v), f"{len_v:,}", str(sl_ck), str(cnt_1ck), f"{bars_v:,}",
                    f"{m_v:,.2f}", f"{kg_v:,.2f}", f"{x_v:.1f}", f"{y_v:.1f}", warn_txt, it.get("note", "")
                ]
                child_item = QTreeWidgetItem(vals)
                child_item.setData(0, Qt.UserRole, ref_key)
                child_item.setIcon(3, QIcon(self._get_shape_pixmap(stype_v)))
                child_item.setToolTip(3, stype_v)
                for c_i in range(len(self.det_cols)):
                    child_item.setTextAlignment(c_i, int(self.det_cols[c_i][3]))
                    child_item.setBackground(c_i, row_bg)
                    child_item.setForeground(c_i, row_fg)
                parent_item.addChild(child_item)

                gkey = (comp.get("disp_name", ""), dia_v)
                grouped_sum[gkey]["nhom"] = comp.get("beam_code", "")
                grouped_sum[gkey]["count"] += 1
                grouped_sum[gkey]["bars"] += bars_v
                grouped_sum[gkey]["m"] += m_v
                grouped_sum[gkey]["kg"] += kg_v

            self.preview_tree.addTopLevelItem(parent_item)
            parent_item.setExpanded(True)

        sum_rows = sorted(grouped_sum.items())
        if self._sum_sort_state.get("col"):
            scid = self._sum_sort_state["col"]
            srev = bool(self._sum_sort_state.get("rev", False))
            sis_num = scid in self._sum_numeric_cols
            sum_rows.sort(key=lambda pair: _tree_sort_key(self._sum_val_for_sort(pair, scid), is_numeric=sis_num), reverse=srev)

        self.sum_table.setRowCount(len(sum_rows))
        for sr_i, ((ck_n, d_v), st_d) in enumerate(sum_rows):
            svals = [st_d["nhom"], ck_n, f"Ø{d_v}", str(st_d["count"]), f"{st_d['bars']:,}", f"{st_d['m']:,.2f}", f"{st_d['kg']:,.2f}"]
            for sc_i, sv in enumerate(svals):
                itw = QTableWidgetItem(sv)
                itw.setTextAlignment(int(self.sum_cols[sc_i][3]))
                self.sum_table.setItem(sr_i, sc_i, itw)

        all_rows_cnt = sum(len(c.get("items", [])) for c in self._all_cad_components)
        warn_badge = f" | ⚠ Cảnh báo: {warn_cnt}" if warn_cnt > 0 else " | ✓ Không lỗi"
        self.chk_summary_lbl.setText(
            f"Hiển thị: {tot_rows_shown}/{all_rows_cnt} dòng ({len(comp_entries)} nhóm CK) | Tổng thanh: {tot_bars:,} | "
            f"Tổng dài: {tot_m:,.2f} m | Tổng KL: {tot_kg:,.2f} kg ({tot_kg/1000.0:,.3f} tấn){warn_badge}"
        )
        self._update_header_arrows(self.preview_tree, self.det_cols, self._det_sort_state)
        self._update_header_arrows(self.sum_table, self.sum_cols, self._sum_sort_state)
        self._refresh_yard_cost_panel()

    def _refresh_yard_cost_panel(self):
        if not hasattr(self, "wh_status_lbl"):
            return
        wh_items = load_warehouse_remnants()
        n_bars = sum(int(x.get("qty", 0) or 0) for x in wh_items)
        wh_kg = sum((int(x.get("len_mm", 0) or 0) * int(x.get("qty", 0) or 0) / 1000.0) * (math.pi * (int(x.get("dia", 0) or 0) ** 2) / 4.0 * 0.00785) for x in wh_items)
        if n_bars > 0:
            self.wh_status_lbl.setText(f"Kho hiện có: {len(wh_items)} mã · {n_bars:,} đoạn ({wh_kg:,.1f} kg)")
        else:
            self.wh_status_lbl.setText("Kho hiện có: 0 mã (chưa lưu phôi dư)")

        ccfg = load_cost_concrete_config()
        p_c, p_b, p_l = ccfg["coil_price"], ccfg["bar_price"], ccfg["labor_price"]
        est_vnd = 0.0
        for comp in self._all_cad_components or []:
            sl_ck = int(comp.get("sl", 1) or 1)
            for it in comp.get("items", []):
                dia = int(it.get("dia", 0) or 0)
                L_v = int(it.get("L", 0) or 0)
                bars = sl_ck * int(it.get("cnt_per_ck", 1) or 1)
                kg_v = (L_v * bars / 1000.0) * (math.pi * (dia ** 2) / 4.0 * 0.00785)
                est_vnd += kg_v * ((p_c if dia <= 8 else p_b) + p_l)
        est_str = f"\nDự toán sơ bộ: ~{est_vnd/1e6:,.2f} triệu VNĐ" if est_vnd > 0 else ""
        self.cost_status_lbl.setText(f"Cuộn {p_c:,} | Cây {p_b:,} | NC {p_l:,} đ/kg{est_str}")

    def _open_warehouse_dialog(self):
        WarehouseDialog(self).exec()
        self._refresh_yard_cost_panel()

    def _open_cost_concrete_dialog(self):
        CostConcreteDialog(self).exec()
        self._refresh_yard_cost_panel()

    def _apply_last_export_warehouse(self):
        snap = LAST_EXPORT_WAREHOUSE_SNAPSHOT
        if snap.get("used_existing_warehouse"):
            nxt = list(snap.get("merged_next") or [])
        else:
            nxt = _merge_warehouse_items(load_warehouse_remnants() + list(snap.get("new_remnants") or []))
        save_warehouse_remnants(nxt)
        self._refresh_yard_cost_panel()
        self.log(f"[Kho Phôi Dư] Đã chốt cập nhật Kho phôi dư: hiện còn {len(nxt)} mã ({sum(x['qty'] for x in nxt):,} đoạn).")

    def _cell_val_for_sort(self, comp, sl_ck, it, ref_key, cid):
        dia = int(it.get("dia", 0) or 0)
        L_v = int(it.get("L", 0) or 0)
        cnt = int(it.get("cnt_per_ck", 1) or 1)
        bars = sl_ck * cnt
        m_v = L_v * bars / 1000.0
        kg_v = m_v * (math.pi * (dia ** 2) / 4.0 * 0.00785)
        mapping = {
            "nhom": comp.get("beam_code", ""),
            "caukien": comp.get("disp_name", ""),
            "sh": str(it.get("sh", "")),
            "hinhdang": str(it.get("stype", "")),
            "kichthuoc": " + ".join(f"{k}={v}" for k, v in (it.get("dims") or {}).items()),
            "dia": str(dia),
            "len_mm": str(L_v),
            "sl_ck": str(sl_ck),
            "sl_1ck": str(cnt),
            "tong_thanh": str(bars),
            "tong_dai": f"{m_v:.4f}",
            "tong_kl": f"{kg_v:.4f}",
            "coord_x": f"{float(it.get('x', 0.0) or 0.0):.2f}",
            "coord_y": f"{float(it.get('y', 0.0) or 0.0):.2f}",
            "canhbao": (self._warnings_map.get(ref_key) or ("", ""))[1],
            "ghichu": str(it.get("note", "")),
        }
        return mapping.get(cid, "")

    def _sum_val_for_sort(self, pair, cid):
        (ck_n, d_v), st_d = pair
        mapping = {
            "nhom": st_d["nhom"], "caukien": ck_n, "dia": str(d_v),
            "so_muc": str(st_d["count"]), "tong_thanh": str(st_d["bars"]),
            "tong_dai": f"{st_d['m']:.4f}", "tong_kl": f"{st_d['kg']:.4f}",
        }
        return mapping.get(cid, "")

    def _update_header_arrows(self, tbl, cols_cfg, state):
        act = state.get("col")
        rev = state.get("rev", False)
        labels = []
        for cid, htxt, _, _ in cols_cfg:
            if cid == act:
                labels.append(f"{htxt} {'▼' if rev else '▲'}")
            else:
                labels.append(htxt)
        if hasattr(tbl, "setHeaderLabels"):
            tbl.setHeaderLabels(labels)
        else:
            tbl.setHorizontalHeaderLabels(labels)

    def _on_click_sort_detail(self, col_idx):
        cid = self.det_cols[col_idx][0]
        cur_col, cur_rev = self._det_sort_state.get("col"), self._det_sort_state.get("rev", False)
        if cur_col != cid:
            self._det_sort_state = {"col": cid, "rev": False}
        elif not cur_rev:
            self._det_sort_state = {"col": cid, "rev": True}
        else:
            self._det_sort_state = {"col": None, "rev": False}
        self.refresh_cad_check_views()

    def _on_click_sort_summary(self, col_idx):
        cid = self.sum_cols[col_idx][0]
        cur_col, cur_rev = self._sum_sort_state.get("col"), self._sum_sort_state.get("rev", False)
        if cur_col != cid:
            self._sum_sort_state = {"col": cid, "rev": False}
        elif not cur_rev:
            self._sum_sort_state = {"col": cid, "rev": True}
        else:
            self._sum_sort_state = {"col": None, "rev": False}
        self.refresh_cad_check_views()

    def _get_selected_row_ref(self):
        it = self.preview_tree.currentItem()
        if it is None:
            return None
        data = it.data(0, Qt.UserRole)
        if isinstance(data, tuple) and len(data) == 2 and isinstance(data[0], int):
            return data
        return None

    def _get_selected_comp_idx(self):
        it = self.preview_tree.currentItem()
        if it is None:
            return None
        data = it.data(0, Qt.UserRole)
        if isinstance(data, tuple) and len(data) == 2:
            if data[0] == "group":
                return data[1]
            if isinstance(data[0], int):
                return data[0]
        return None

    def _get_selected_row_refs(self):
        refs = []
        seen = set()
        for it in self.preview_tree.selectedItems():
            data = it.data(0, Qt.UserRole)
            if isinstance(data, tuple) and len(data) == 2:
                if data[0] == "group":
                    for k in range(it.childCount()):
                        cd = it.child(k).data(0, Qt.UserRole)
                        if isinstance(cd, tuple) and isinstance(cd[0], int) and cd not in seen:
                            seen.add(cd); refs.append(cd)
                elif isinstance(data[0], int) and data not in seen:
                    seen.add(data); refs.append(data)
        return refs

    def _on_tree_select(self):
        ref = self._get_selected_row_ref()
        if not ref:
            c_idx = self._get_selected_comp_idx()
            if c_idx is not None and 0 <= c_idx < len(self._all_cad_components):
                comp = self._all_cad_components[c_idx]
                sl_ck = int(comp.get("sl", 1) or 1)
                items = comp.get("items", [])
                c_bars = sum(sl_ck * int(it.get("cnt_per_ck", 1) or 1) for it in items)
                c_m = sum(int(it.get("L", 0) or 0) * sl_ck * int(it.get("cnt_per_ck", 1) or 1) / 1000.0 for it in items)
                c_kg = sum((int(it.get("L", 0) or 0) * sl_ck * int(it.get("cnt_per_ck", 1) or 1) / 1000.0) * (math.pi * (int(it.get("dia", 0) or 0) ** 2) / 4.0 * 0.00785) for it in items)
                self.shape_img_lbl.clear()
                self.shape_img_lbl.setText("Nhóm Cấu kiện (chọn dòng con để xem hình 1:1)")
                self.shape_info_lbl.setText(
                    f"📦 Nhóm: {comp.get('disp_name')}\n"
                    f"Số lượng cấu kiện (SL): {sl_ck}\n"
                    f"Số đầu mục thép: {len(items)} mục\n"
                    f"Tổng số thanh: {c_bars:,} thanh\n"
                    f"Tổng chiều dài: {c_m:,.2f} m\n"
                    f"Tổng trọng lượng: {c_kg:,.2f} kg"
                )
            return
        c_idx, i_idx = ref
        comp = self._all_cad_components[c_idx]
        it = comp["items"][i_idx]
        stype = it.get("stype", "straight")
        dims = it.get("dims") or {"F": it.get("L", 0)}
        pm = self._get_shape_pixmap(stype, w=280, h=60)
        self.shape_img_lbl.setPixmap(pm)
        w_info = self._warnings_map.get((c_idx, i_idx))
        w_str = f"\n\n⚠ CẢNH BÁO: {w_info[1]}" if w_info else "\n\n✓ Kiểm tra tự động: Hợp lệ"
        dims_txt = " + ".join(f"{k}={v:,}" for k, v in dims.items())
        self.shape_info_lbl.setText(
            f"Cấu kiện: {comp.get('disp_name')}\n"
            f"Số hiệu: {it.get('sh')}  |  Ø{it.get('dia')}  |  L = {int(it.get('L', 0) or 0):,} mm\n"
            f"Số lượng: {comp.get('sl', 1)} × {it.get('cnt_per_ck', 1)} thanh\n"
            f"Hình dáng: {stype} ({dims_txt})\n"
            f"Tọa độ CAD: X={float(it.get('x', 0) or 0):.1f}, Y={float(it.get('y', 0) or 0):.1f}"
            f"{w_str}"
        )

    def _on_table_context_menu(self, pos):
        it = self.preview_tree.itemAt(pos)
        if it is not None and not it.isSelected():
            self.preview_tree.setCurrentItem(it)
        menu = QMenu(self)
        menu.addAction("▾ Mở hết các nhóm", lambda: self.preview_tree.expandAll())
        menu.addAction("▸ Gấp hết các nhóm", lambda: self.preview_tree.collapseAll())
        menu.addSeparator()
        menu.addAction("🎯 Zoom thẳng AutoCAD (F3)", self.zoom_selected_bar_live)
        menu.addAction("✏ Sửa dòng này... (F2)", self.edit_selected_row_dialog)
        menu.addAction("📦 Nhóm lại Cấu kiện (Ctrl+Shift+G)", self.group_components_dialog)
        menu.addAction("📋 Nhân đôi dòng (Ctrl+D)", self.duplicate_selected_row)
        menu.addSeparator()
        menu.addAction("🗑 Xóa dòng (Delete)", self.delete_selected_row)
        menu.exec(self.preview_tree.viewport().mapToGlobal(pos))

    def reset_cad_check_filter(self):
        self.chk_comp_edit.clear()
        self.chk_sh_edit.clear()
        self.dia_combo.setCurrentText("Tất cả")
        self.only_warn_chk.setChecked(False)
        self._det_sort_state = {"col": None, "rev": False}
        self._sum_sort_state = {"col": None, "rev": False}
        self.refresh_cad_check_views()

    # ---- Edit Actions ----
    def zoom_selected_bar_live(self):
        ref = self._get_selected_row_ref()
        if not ref:
            QMessageBox.information(self, "Chưa chọn dòng", "Hãy chọn 1 dòng thanh thép trên bảng trước.")
            return
        c_idx, i_idx = ref
        comp = self._all_cad_components[c_idx]
        it = comp["items"][i_idx]
        x_v, y_v = float(it.get("x", 0.0) or 0.0), float(it.get("y", 0.0) or 0.0)
        zoom_cmd = f"_ZOOM _C {x_v:.1f},{y_v:.1f} 1750"
        QApplication.clipboard().setText(zoom_cmd)
        threading.Thread(target=lambda: self.log(f"[Zoom CAD] {comp.get('beam_code')} | SH={it.get('sh')} | {zoom_autocad_live(x_v, y_v, 1750.0)[1]}"), daemon=True).start()

    def add_new_row_dialog(self):
        if ItemEditorDialog(self, edit_ref=None).exec() == QDialog.Accepted:
            self._update_dia_combobox()
            self.refresh_cad_check_views()

    def edit_selected_row_dialog(self):
        ref = self._get_selected_row_ref()
        if not ref:
            QMessageBox.information(self, "Chưa chọn dòng", "Hãy chọn 1 dòng trên bảng chi tiết để sửa.")
            return
        if ItemEditorDialog(self, edit_ref=ref).exec() == QDialog.Accepted:
            self._update_dia_combobox()
            self.refresh_cad_check_views()

    def duplicate_selected_row(self):
        ref = self._get_selected_row_ref()
        if not ref:
            QMessageBox.information(self, "Chưa chọn dòng", "Hãy chọn 1 dòng để nhân đôi.")
            return
        c_idx, i_idx = ref
        comp = self._all_cad_components[c_idx]
        orig = comp["items"][i_idx]
        clone = dict(orig); clone["dims"] = dict(orig.get("dims") or {}); clone["vmap"] = dict(orig.get("vmap") or {})
        comp["items"].insert(i_idx + 1, clone)
        self.refresh_cad_check_views()
        self.log(f"[Nhân đôi] Đã nhân đôi dòng SH={clone.get('sh')} trong '{comp.get('disp_name')}'.")

    def merge_duplicate_rows(self):
        if not self._all_cad_components:
            return
        merged_count = 0
        for comp in self._all_cad_components:
            new_items, seen = [], {}
            for it in comp.get("items", []):
                key = (str(it.get("sh", "")).strip().upper(), int(it.get("dia", 0) or 0), int(it.get("L", 0) or 0), str(it.get("stype", "")))
                if key in seen:
                    seen[key]["cnt_per_ck"] = int(seen[key].get("cnt_per_ck", 1) or 1) + int(it.get("cnt_per_ck", 1) or 1)
                    merged_count += 1
                else:
                    cp = dict(it); seen[key] = cp; new_items.append(cp)
            comp["items"] = new_items
        self.refresh_cad_check_views()
        self.log(f"[Gộp trùng] Đã gộp {merged_count} dòng trùng.")
        QMessageBox.information(self, "Gộp trùng xong", f"Đã gộp {merged_count} dòng trùng trong cùng cấu kiện.")

    def rename_selected_component(self):
        c_idx = self._get_selected_comp_idx()
        if c_idx is None:
            QMessageBox.information(self, "Chưa chọn dòng", "Hãy chọn 1 nhóm hoặc dòng của cấu kiện cần đổi tên.")
            return
        comp = self._all_cad_components[c_idx]
        old_name = comp.get("disp_name", "")
        new_name, ok = QInputDialog.getText(self, "Đổi tên Cấu kiện", f"Nhập tên mới cho '{old_name}':", text=old_name)
        if ok and new_name.strip():
            comp["disp_name"] = new_name.strip()
            comp["beam_code"] = new_name.strip().split("(")[0].strip()
            self.refresh_cad_check_views()
            self.log(f"[Chỉnh sửa] Đổi tên '{old_name}' -> '{comp['disp_name']}'.")

    def group_components_dialog(self):
        if not self._all_cad_components:
            QMessageBox.information(self, "Trống", "Chưa có dữ liệu để nhóm cấu kiện.")
            return

        refs = self._get_selected_row_refs()

        # Trường hợp 1: Đang chọn từ 2 dòng trở lên -> Gom các dòng đã chọn vào 1 Cấu kiện chung
        if len(refs) >= 2:
            c0_idx, _ = refs[0]
            base_c = self._all_cad_components[c0_idx]
            default_name = base_c.get("disp_name", "CK1 (SL=1)")
            new_name, ok = QInputDialog.getText(
                self, "Nhóm các dòng đã chọn",
                f"Nhập tên Cấu kiện chung cho {len(refs)} dòng đã chọn:",
                text=default_name,
            )
            if not ok or not new_name.strip():
                return
            new_name = new_name.strip()
            new_sl, ok_sl = QInputDialog.getInt(
                self, "Số lượng Cấu kiện",
                f"Nhập SL Cấu kiện cho '{new_name}':",
                value=int(base_c.get("sl", 1) or 1), minValue=1,
            )
            if not ok_sl:
                return

            moved_items = []
            for c_idx, i_idx in sorted(refs, reverse=True):
                if 0 <= c_idx < len(self._all_cad_components):
                    items = self._all_cad_components[c_idx].get("items", [])
                    if 0 <= i_idx < len(items):
                        moved_items.append(items.pop(i_idx))
            moved_items.reverse()

            self._all_cad_components = [c for c in self._all_cad_components if c.get("items")]
            target_c = next((c for c in self._all_cad_components if c.get("disp_name") == new_name), None)
            if target_c is not None:
                target_c["sl"] = int(new_sl)
                target_c["items"].extend(moved_items)
            else:
                self._all_cad_components.append({
                    "disp_name": new_name,
                    "beam_code": new_name.split("(")[0].strip(),
                    "sl": int(new_sl),
                    "items": moved_items,
                })

            if self.link_sh_chk.isChecked():
                self._all_cad_components = link_rebar_by_sh(self._all_cad_components, mode="link_all")

            self._update_dia_combobox()
            self.refresh_cad_check_views()
            self.log(f"[Nhóm cấu kiện] Đã gom {len(moved_items)} dòng vào '{new_name}' (SL={new_sl}).")
            return

        # Trường hợp 2: Chưa chọn nhiều dòng -> Tự động nhóm các cấu kiện cùng Nhóm / Mã dầm (bỏ tag nguồn/tách đoạn)
        before_cnt = len(self._all_cad_components)
        grouped = {}
        order_keys = []
        for comp in self._all_cad_components:
            b_code = str(comp.get("beam_code") or "").strip()
            disp_n = str(comp.get("disp_name") or "").strip()
            clean_key = (b_code or re.sub(r"\s*\[[^\]]+\]\s*$", "", disp_n).split("(")[0].strip()).upper()
            if clean_key not in grouped:
                clean_disp = re.sub(r"\s*\[[^\]]+\]\s*$", "", disp_n).strip() or b_code
                grouped[clean_key] = {
                    "disp_name": clean_disp,
                    "beam_code": b_code or clean_disp.split("(")[0].strip(),
                    "sl": int(comp.get("sl", 1) or 1),
                    "items": list(comp.get("items", [])),
                }
                order_keys.append(clean_key)
            else:
                grouped[clean_key]["items"].extend(comp.get("items", []))

        after_cnt = len(order_keys)
        if after_cnt == before_cnt:
            QMessageBox.information(
                self, "Không có cấu kiện cần gộp",
                "Các cấu kiện hiện tại đã tách biệt theo từng Nhóm / Mã dầm.\n"
                "Mẹo: Bạn có thể bôi đen nhiều dòng bất kỳ trên bảng rồi bấm '📦 Nhóm lại CK' để gom thủ công vào 1 cấu kiện!",
            )
            return

        if QMessageBox.question(
            self, "Xác nhận nhóm lại cấu kiện",
            f"Tự động gộp các cấu kiện cùng Nhóm / Mã dầm:\n"
            f"Từ {before_cnt} cấu kiện -> còn {after_cnt} cấu kiện?\n\n"
            "(Mẹo: Để gom thủ công các dòng tùy chọn, hãy bôi đen nhiều dòng rồi bấm lại nút này)",
        ) != QMessageBox.Yes:
            return

        self._all_cad_components = [grouped[k] for k in order_keys]
        if self.link_sh_chk.isChecked():
            self._all_cad_components = link_rebar_by_sh(self._all_cad_components, mode="link_all")
        self._update_dia_combobox()
        self.refresh_cad_check_views()
        self.log(f"[Nhóm cấu kiện] Đã tự động gộp {before_cnt} -> {after_cnt} cấu kiện.")

    def change_selected_sl_ck(self):
        c_idx = self._get_selected_comp_idx()
        if c_idx is None:
            QMessageBox.information(self, "Chưa chọn dòng", "Hãy chọn 1 nhóm hoặc dòng của cấu kiện cần đổi SL CK.")
            return
        comp = self._all_cad_components[c_idx]
        old_sl = int(comp.get("sl", 1) or 1)
        new_sl, ok = QInputDialog.getInt(self, "Đổi SL Cấu kiện", f"Nhập SL CK cho '{comp.get('disp_name')}':", value=old_sl, minValue=1)
        if ok:
            comp["sl"] = int(new_sl)
            self.refresh_cad_check_views()
            self.log(f"[Chỉnh sửa] Đổi SL CK '{comp.get('disp_name')}': {old_sl} -> {new_sl}.")

    def delete_selected_row(self):
        refs = sorted(self._get_selected_row_refs(), reverse=True)
        if not refs:
            QMessageBox.information(self, "Chưa chọn dòng", "Hãy chọn ít nhất 1 dòng hoặc nhóm trên bảng để xóa.")
            return
        for c_idx, i_idx in refs:
            if 0 <= c_idx < len(self._all_cad_components):
                items = self._all_cad_components[c_idx].get("items", [])
                if 0 <= i_idx < len(items):
                    items.pop(i_idx)
        self._all_cad_components = [c for c in self._all_cad_components if c.get("items")]
        self._update_dia_combobox()
        self.refresh_cad_check_views()
        self.log(f"[Chỉnh sửa] Đã xóa {len(refs)} dòng.")

    def clear_all_rows(self):
        if not self._all_cad_components:
            return
        if QMessageBox.question(self, "Xác nhận", "Xóa toàn bộ dữ liệu đang hiển thị trên bảng?") == QMessageBox.Yes:
            self._all_cad_components = []
            self._filtered_cad_components = []
            self._update_dia_combobox()
            self.refresh_cad_check_views()
            self.shape_img_lbl.clear()

    # ---- JSON / Excel I/O ----
    def save_json_data(self):
        import json
        if not self._all_cad_components:
            QMessageBox.information(self, "Trống", "Chưa có dữ liệu để lưu JSON.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Lưu dữ liệu JSON", "", "JSON (*.json)")
        if path:
            with open(path, "w", encoding="utf-8") as jf:
                json.dump(self._all_cad_components, jf, ensure_ascii=False, indent=2)
            self.log(f"[JSON] Đã lưu: {path}")

    def load_json_data(self):
        import json
        path, _ = QFileDialog.getOpenFileName(self, "Mở file JSON", "", "JSON (*.json);;Tất cả (*.*)")
        if path:
            with open(path, "r", encoding="utf-8") as jf:
                data = json.load(jf)
            self._all_cad_components = data
            self._update_dia_combobox()
            self.refresh_cad_check_views()
            if not self.out_edit.text().strip():
                stem = os.path.splitext(os.path.basename(path))[0]
                self.out_edit.setText(os.path.join(os.path.dirname(path), f"Thong_ke_thep_{stem}.xlsx"))
            self.log(f"[JSON] Đã nạp {len(data)} cấu kiện.")

    def import_excel_action(self):
        path, _ = QFileDialog.getOpenFileName(self, "Chọn file Excel (.xlsx)", "", "Excel (*.xlsx)")
        if not path:
            return
        try:
            comps = import_excel_components(path)
            if not comps:
                raise ValueError("Không đọc được dòng thanh thép nào trong file Excel này.")
            self._all_cad_components = comps
            self._update_dia_combobox()
            self.refresh_cad_check_views()
            stem = os.path.splitext(os.path.basename(path))[0]
            self.out_edit.setText(os.path.join(os.path.dirname(path), f"{stem}_ToHopCat_CapNhat.xlsx"))
            self.log(f"[Nhập Excel] Đã nạp {len(comps)} cấu kiện từ '{os.path.basename(path)}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi nhập Excel", str(exc))

    def _load_any_source_components(self, path: str):
        low = path.lower()
        if low.endswith(".json"):
            import json
            with open(path, "r", encoding="utf-8") as jf:
                return json.load(jf)
        if low.endswith(".xlsx"):
            return import_excel_components(path)
        real_p = convert_dwg_to_dxf(path, log_fn=self.log) if low.endswith(".dwg") else path
        return link_rebar_by_sh(parse_dxf_components(real_p), mode=("link_all" if self.link_sh_chk.isChecked() else "none"))

    # ---- CAD Load Worker ----
    def load_cad_check_data(self, silent: bool = False):
        dxf_list = [p.strip() for p in self.dxf_edit.text().split(";") if p.strip() and os.path.exists(p.strip())]
        if not dxf_list:
            if not silent:
                QMessageBox.warning(self, "Chưa có file CAD", "Vui lòng chọn file .DWG hoặc .DXF trước khi đọc.")
            return
        self._save_current_ai_prefs()
        mode_sh = "link_all" if self.link_sh_chk.isChecked() else "none"
        read_mode = "online" if self.rb_online.isChecked() else "offline"
        prov, api_k, b_keys, mdl = self._get_active_ai_creds()
        t_lvl = self.thinking_level_val or "high"
        extra_p, fast_m = self.extra_prompt_edit.text().strip(), self.fast_mode_chk.isChecked()
        self.log(f"[Đọc CAD - {'AI Online (' + prov.upper() + ')' if read_mode == 'online' else 'Offline CAD'}] Đang xử lý {len(dxf_list)} file...")

        def _w():
            try:
                loaded = []
                for fp in dxf_list:
                    real_p = convert_dwg_to_dxf(fp, log_fn=self.log) if fp.lower().endswith(".dwg") else fp
                    comps = link_rebar_by_sh(parse_dxf_components(real_p), mode=mode_sh)
                    if read_mode == "online" and api_k:
                        try:
                            comps, _, _, _ = ai_online_supplement_from_cad_texts(
                                api_key=api_k, dxf_path=real_p, components=comps, extra_prompt=extra_p,
                                fast_mode=fast_m, model=mdl, thinking_level=t_lvl, backup_keys=b_keys, log_fn=self.log, provider=prov
                            )
                        except Exception as ai_exc:
                            self.log(f"[CẢNH BÁO AI ONLINE] {ai_exc}")
                    if len(dxf_list) > 1:
                        stem = os.path.splitext(os.path.basename(fp))[0]
                        for c in comps:
                            c["disp_name"] = f"{c['disp_name']} [{stem}]"
                    loaded.extend(comps)
                self.signals.cad_loaded.emit(loaded)
            except Exception as exc:
                self.log(f"[LỖI ĐỌC CAD] {exc}")
                if not silent:
                    self.signals.cad_error.emit(str(exc))

        threading.Thread(target=_w, daemon=True).start()

    def _on_cad_loaded(self, loaded):
        self._all_cad_components = loaded
        self._update_dia_combobox()
        self.refresh_cad_check_views()
        r_cnt = sum(len(c.get("items", [])) for c in loaded)
        self.log(f"[Check CAD] Đã nạp {len(loaded)} cấu kiện ({r_cnt} dòng, {len(self._warnings_map)} cảnh báo).")

    # ---- AI Audit ----
    def _apply_ai_fixes(self, selected_fixes, row_lookup):
        applied, delete_refs = 0, []
        for fx in selected_fixes:
            rid = str(fx.get("row_id", "")).strip().upper()
            if rid not in row_lookup:
                continue
            c_idx, i_idx = row_lookup[rid]
            if not (0 <= c_idx < len(self._all_cad_components)):
                continue
            comp = self._all_cad_components[c_idx]
            items = comp.get("items", [])
            if not (0 <= i_idx < len(items)):
                continue
            action = str(fx.get("action", "")).strip().lower()
            if action == "delete":
                delete_refs.append((c_idx, i_idx))
            elif action == "update":
                field, new_val, it = str(fx.get("field", "")).strip(), fx.get("new_value"), items[i_idx]
                try:
                    if field == "disp_name" and new_val:
                        comp["disp_name"] = str(new_val).strip(); comp["beam_code"] = comp["disp_name"].split("(")[0].strip(); applied += 1
                    elif field == "sl_ck":
                        comp["sl"] = max(1, int(new_val)); applied += 1
                    elif field == "sh":
                        it["sh"] = str(new_val).strip(); applied += 1
                    elif field == "dia":
                        it["dia"] = int(new_val); applied += 1
                    elif field == "L":
                        it["L"] = int(new_val)
                        if it.get("stype") == "straight": it["dims"] = {"F": it["L"]}
                        applied += 1
                    elif field == "cnt_per_ck":
                        it["cnt_per_ck"] = max(1, int(new_val)); applied += 1
                    elif field == "note":
                        it["note"] = str(new_val).strip(); applied += 1
                except Exception:
                    continue
        for c_idx, i_idx in sorted(set(delete_refs), reverse=True):
            if 0 <= c_idx < len(self._all_cad_components):
                items = self._all_cad_components[c_idx].get("items", [])
                if 0 <= i_idx < len(items):
                    items.pop(i_idx); applied += 1
        self._all_cad_components = [c for c in self._all_cad_components if c.get("items")]
        self._update_dia_combobox()
        self.refresh_cad_check_views()
        self.log(f"[AI Áp dụng 1 chạm] Đã áp dụng {applied} gợi ý!")
        return applied

    def online_key_action(self):
        self._save_current_ai_prefs()
        prov, api_k, b_keys, mdl = self._get_active_ai_creds()
        if not api_k:
            QMessageBox.warning(self, "Chưa có API Key", f"Vui lòng bấm '⚙ Phiên AI / Key' để nhập API Key cho {prov.upper()}.")
            AIConfigDialog(self).exec()
            return
        dxf_list = [p.strip() for p in self.dxf_edit.text().split(";") if p.strip() and os.path.exists(p.strip())]
        comps_ready = self._all_cad_components
        if not comps_ready and not dxf_list:
            QMessageBox.warning(self, "Chưa có dữ liệu", "Vui lòng chọn file CAD hoặc nạp dữ liệu vào bảng trước.")
            return
        t_lvl = self.thinking_level_val or "high"
        extra_p, fast_m = self.extra_prompt_edit.text().strip(), self.fast_mode_chk.isChecked()
        self.ai_audit_btn.setEnabled(False)
        self.log(f"[AI Soát lỗi - {prov.upper()}] Đang gửi bảng sang {mdl}...")

        def _w():
            try:
                if comps_ready:
                    src_p = dxf_list[0] if dxf_list else "Bang_Thong_Ke_CAD.dxf"
                    rep, fixes, r_lookup = analyze_dxf_online_with_key(
                        api_key=api_k, dxf_path=src_p, components=comps_ready, extra_prompt=extra_p,
                        fast_mode=fast_m, model=mdl, thinking_level=t_lvl, backup_keys=b_keys, log_fn=self.log, provider=prov
                    )
                else:
                    real_p = convert_dwg_to_dxf(dxf_list[0], log_fn=self.log) if dxf_list[0].lower().endswith(".dwg") else dxf_list[0]
                    comps = link_rebar_by_sh(parse_dxf_components(real_p), mode=("link_all" if self.link_sh_chk.isChecked() else "none"))
                    rep, fixes, r_lookup = analyze_dxf_online_with_key(
                        api_key=api_k, dxf_path=real_p, components=comps, extra_prompt=extra_p,
                        fast_mode=fast_m, model=mdl, thinking_level=t_lvl, backup_keys=b_keys, log_fn=self.log, provider=prov
                    )
                if rep or fixes:
                    self.signals.ai_report.emit(rep, f"{prov.upper()} / {mdl}", fixes, r_lookup)
            except Exception as exc:
                self.signals.ai_error.emit(str(exc))
            finally:
                self.signals.ai_finished.emit()

        threading.Thread(target=_w, daemon=True).start()

    def _on_ai_finished(self):
        latest_cfg = load_ai_config()
        if latest_cfg.get("model"):
            self.ai_model_val = latest_cfg["model"]
        self._refresh_ai_status_badge()
        self.ai_audit_btn.setEnabled(True)

    # ---- Export Excel (WYSIWYG Sort) ----
    def _build_ordered_rows_for_export(self, filtered_only: bool = False):
        tree_refs = []
        for top_i in range(self.preview_tree.topLevelItemCount()):
            p_item = self.preview_tree.topLevelItem(top_i)
            for ch_i in range(p_item.childCount()):
                cd = p_item.child(ch_i).data(0, Qt.UserRole)
                if isinstance(cd, tuple) and isinstance(cd[0], int):
                    tree_refs.append(cd)

        if filtered_only:
            return [(self._all_cad_components[c_idx], self._all_cad_components[c_idx]["items"][i_idx]) for c_idx, i_idx in tree_refs]

        all_cnt = sum(len(c.get("items", [])) for c in self._all_cad_components)
        if len(tree_refs) == all_cnt and all_cnt > 0:
            return [(self._all_cad_components[c_idx], self._all_cad_components[c_idx]["items"][i_idx]) for c_idx, i_idx in tree_refs]

        rows = [
            (c, int(c.get("sl", 1) or 1), it, (c_idx, i_idx))
            for c_idx, c in enumerate(self._all_cad_components)
            for i_idx, it in enumerate(c.get("items", []))
        ]
        cid = self._det_sort_state.get("col")
        if cid:
            rev = bool(self._det_sort_state.get("rev", False))
            is_num = cid in self._det_numeric_cols
            rows.sort(key=lambda tup: _tree_sort_key(self._cell_val_for_sort(*tup, cid), is_numeric=is_num), reverse=rev)
        return [(c, it) for c, _, it, _ in rows]

    def start_export(self, filtered_only: bool = False):
        st_code, _, _, _ = get_license_status()
        if st_code == "expired":
            dlg = LicenseDialog(self)
            dlg.exec()
            self._refresh_license_badge()
            if not dlg.activated_ok:
                return

        out_p = self.out_edit.text().strip()
        dxf_list = [p.strip() for p in self.dxf_edit.text().split(";") if p.strip()]
        if not out_p:
            QMessageBox.warning(self, "Thiếu đường dẫn lưu", "Vui lòng chọn nơi lưu file .XLSX.")
            return
        try:
            stock_mm = int(self.stock_edit.text().strip())
            reuse_mm = int(self.reuse_edit.text().strip())
            coil_waste = float(self.coil_waste_edit.text().strip().replace(",", "."))
            if coil_waste < 0:
                raise ValueError
        except ValueError:
            QMessageBox.critical(self, "Sai tham số", "Chiều dài cây gốc, ngưỡng tận dụng phải là số nguyên (mm) và hao hụt cuộn (%) >= 0.")
            return

        ordered_rows_exp = None
        if self._all_cad_components:
            ordered_rows_exp = self._build_ordered_rows_for_export(filtered_only=filtered_only)
            if not ordered_rows_exp:
                QMessageBox.warning(self, "Không có dòng lọc", "Bộ lọc hiện tại không có dòng nào để xuất.")
                return
        elif not dxf_list or not all(os.path.exists(p) for p in dxf_list):
            QMessageBox.warning(self, "Thiếu file bản vẽ", "Vui lòng chọn file .DWG / .DXF hoặc mở file JSON / Excel.")
            return

        src_lbl = dxf_list[0] if dxf_list else os.path.basename(out_p)
        sep_coil = self.separate_coil_chk.isChecked()
        sp_mode = self._get_splice_mode_code()
        link_sh = self.link_sh_chk.isChecked()
        wh_items = load_warehouse_remnants() if self.use_warehouse_chk.isChecked() else None
        cost_cfg_now = load_cost_concrete_config()
        self.run_btn.setEnabled(False)
        self.export_filtered_btn.setEnabled(False)

        def _w():
            try:
                if ordered_rows_exp is not None:
                    export_components_to_workbook(
                        components=None, source_label=src_lbl, out_xlsx_path=out_p, stock_mm=stock_mm,
                        reuse_min_mm=reuse_mm, separate_coil=sep_coil, coil_waste_pct=coil_waste,
                        splice_mode=sp_mode, ordered_rows=ordered_rows_exp,
                        warehouse_remnants=wh_items, cost_cfg=cost_cfg_now, log_fn=self.log
                    )
                else:
                    export_multiple_dxf_workbook(
                        dxf_list, out_p, stock_mm=stock_mm, reuse_min_mm=reuse_mm,
                        link_mode=("link_all" if link_sh else "none"), separate_coil=sep_coil,
                        coil_waste_pct=coil_waste, splice_mode=sp_mode,
                        warehouse_remnants=wh_items, cost_cfg=cost_cfg_now, log_fn=self.log
                    )
                self.signals.export_done.emit(out_p)
            except Exception as exc:
                self.signals.export_error.emit(str(exc))

        threading.Thread(target=_w, daemon=True).start()

    def _on_export_done(self, out_p):
        self.run_btn.setEnabled(True)
        self.export_filtered_btn.setEnabled(True)
        self._refresh_yard_cost_panel()

        snap = LAST_EXPORT_WAREHOUSE_SNAPSHOT
        n_used = sum(int(x.get("qty", 0) or 0) for x in snap.get("used", []))
        n_new = sum(int(x.get("qty", 0) or 0) for x in snap.get("new_remnants", []))
        kg_new = sum((x["len_mm"] * x["qty"] / 1000.0) * math.pi * (x["dia"] ** 2) / 4.0 * 0.00785 for x in snap.get("new_remnants", []))

        if n_used > 0 or n_new > 0:
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Information)
            box.setWindowTitle("Hoàn tất xuất Excel 5 Sheet")
            wh_lines = []
            if n_used > 0:
                wh_lines.append(f"• Đã lấy từ Kho phôi cũ: {n_used:,} đoạn")
            if n_new > 0:
                wh_lines.append(f"• Phát sinh phôi dư mới lưu kho: {n_new:,} đoạn ({kg_new:,.1f} kg)")
            box.setText(
                f"Đã xuất file Excel 5 Sheet thành công:\n{out_p}\n\n"
                + "\n".join(wh_lines)
                + "\n\nBạn có muốn cập nhật Kho phôi dư cho đợt tiếp theo và mở file Excel ngay không?"
            )
            btn_both = box.addButton("📂 Mở Excel + Cập nhật Kho phôi", QMessageBox.AcceptRole)
            btn_open = box.addButton("📂 Chỉ mở Excel", QMessageBox.ActionRole)
            box.addButton("Đóng", QMessageBox.RejectRole)
            box.exec()
            clicked = box.clickedButton()
            if clicked == btn_both:
                self._apply_last_export_warehouse()
                self.open_output_file()
            elif clicked == btn_open:
                self.open_output_file()
        else:
            if QMessageBox.question(
                self, "Hoàn tất",
                f"Đã xuất file Excel 5 Sheet thành công:\n{out_p}\n\nBạn có muốn mở file Excel vừa xuất ngay bây giờ không?",
            ) == QMessageBox.Yes:
                self.open_output_file()

    def _on_export_error(self, err):
        self.run_btn.setEnabled(True)
        self.export_filtered_btn.setEnabled(True)
        self.log(f"[LỖI] {err}")
        QMessageBox.critical(self, "Lỗi xử lý", err)

    # ---- Auto-Update ----
    def _startup_auto_check_update(self):
        if not self.centralWidget().isEnabled():
            return
        cfg = load_update_config()
        self.update_cfg = cfg
        if not cfg.get("auto_check_update") or not cfg.get("github_repo"):
            return

        def _w():
            try:
                info = check_github_update(cfg, timeout=12)
                if info.get("has_update"):
                    if IS_FROZEN and not (info.get("exe_url") or "").strip():
                        return
                    self.signals.update_found.emit(info)
            except Exception:
                pass

        threading.Thread(target=_w, daemon=True).start()

    def _on_startup_update_found(self, info):
        if not self.centralWidget().isEnabled():
            return
        self._pending_update_info = info
        r_ver = info.get("remote_version", "")
        note = (info.get("changelog") or "").strip()
        if not IS_FROZEN:
            self.update_btn.setText(f"🔄 Có bản v{r_ver}!")
            self.update_btn.setObjectName("UpdateGreenBtn")
            self.update_btn.style().unpolish(self.update_btn)
            self.update_btn.style().polish(self.update_btn)
        self.log(f"[Auto-Update] Phát hiện phiên bản mới v{r_ver} (hiện tại v{APP_VERSION}).")
        note_blk = f"\nNội dung mới:\n{note}\n" if note else ""
        msg = (
            f"Đã có phiên bản mới v{r_ver} (hiện tại: v{APP_VERSION}).\n"
            f"{note_blk}\n"
            "Bạn có muốn tự động cập nhật và khởi động lại App ngay bây giờ không?"
        )
        if QMessageBox.question(self, "Có bản cập nhật mới!", msg) == QMessageBox.Yes:
            self.chk_summary_lbl.setText(f"⏳ Đang tải bản cập nhật v{r_ver}, vui lòng chờ trong giây lát...")
            self._run_apply_update(info, self.update_cfg)

    def _run_apply_update(self, info, cfg):
        def _w():
            try:
                mode, target_p, helper_bat = apply_github_update(info, cfg, log_fn=self.log)
                self.signals.update_applied.emit(mode, target_p, helper_bat, str(info.get("remote_version", "")))
            except Exception as exc:
                self.signals.update_error.emit(str(exc))

        threading.Thread(target=_w, daemon=True).start()

    def _on_update_applied(self, mode, target_p, helper_bat, r_ver):
        QMessageBox.information(self, "Cập nhật thành công!", f"Đã nâng cấp lên v{r_ver}!\nApp sẽ khởi động lại ngay.")
        self._restart_app_after_update(mode, target_p, helper_bat)

    def _restart_app_after_update(self, mode: str, target_path: str, helper_bat: str = ""):
        try:
            if mode == "exe" and helper_bat and os.path.exists(helper_bat):
                subprocess.Popen(["cmd", "/c", helper_bat], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            else:
                subprocess.Popen([sys.executable, target_path])
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi khởi động lại", f"Đã cập nhật xong nhưng không tự mở lại được:\n{exc}")
            return
        QApplication.quit()


def _resolve_app_icon_path() -> str:
    candidates = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        candidates.append(os.path.join(sys._MEIPASS, "app_icon.ico"))
        candidates.append(os.path.join(sys._MEIPASS, "app_icon.png"))
    base = _get_app_base_dir()
    candidates.append(os.path.join(base, "app_icon.ico"))
    candidates.append(os.path.join(base, "app_icon.png"))
    for p in candidates:
        if os.path.exists(p):
            return p
    return ""


if __name__ == "__main__":
    if len(sys.argv) >= 2:
        in_dxf = sys.argv[1]
        out_xlsx = sys.argv[2] if len(sys.argv) >= 3 else f"Thong_ke_thep_{os.path.splitext(os.path.basename(in_dxf))[0]}.xlsx"
        export_rebar_workbook(in_dxf, out_xlsx)
    else:
        qt_app = QApplication(sys.argv)
        apply_forced_light_palette(qt_app)
        ico_p = _resolve_app_icon_path()
        if ico_p:
            qt_app.setWindowIcon(QIcon(ico_p))
        win = RebarApp()
        if ico_p:
            win.setWindowIcon(QIcon(ico_p))
        win.show()
        sys.exit(qt_app.exec())
