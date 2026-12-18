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


APP_VERSION = "5.33"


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
        m = re.match(r"^(\d+)(?:\.(\d+))?([A-Za-z]*)$", str(sh).strip())
        if m:
            return (int(m.group(1)), int(m.group(2) or 0), m.group(3))
        return (9999, 0, str(sh))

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
    # NHÓM 3: DCE (Dce_KhtThepDai2: DKVAKC, SH, VITRI + DCE_ThepDai)
    # ==========================================================================
    dce_items_raw = [
        ins for ins in inserts
        if ins["name"].upper() == "DCE_KHTTHEPDAI2" or (_get_att_ci(ins["attribs"], "DKVAKC") and "DCE" in ins["name"].upper())
    ]
    if dce_items_raw:
        dce_long_pat = re.compile(r"^(?:(?P<cnt>\d+)\s*[x×*]?\s*)?Ø\s*(?P<dia>\d+)\s*\(\s*L\s*=\s*(?P<len>\d+)\s*\)$", re.IGNORECASE)
        dce_stir_pat = re.compile(r"^(?:(?P<cnt>\d+)\s*[x×*]?\s*)?Ø\s*(?P<dia>\d+)\s*a\s*(?P<sp>\d+)$", re.IGNORECASE)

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
            # Parse measurement from all_entities if available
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

        # Lấy tên trục đầu và trục cuối từ Dce_KhTenTruc nếu không có text tiêu đề dầm riêng
        truc_ins = sorted([ins for ins in inserts if ins["name"] == "Dce_KhTenTruc"], key=lambda z: z["x"])
        if len(truc_ins) >= 2:
            t1 = _get_att_ci(truc_ins[0]["attribs"], "TRUC")
            t2 = _get_att_ci(truc_ins[-1]["attribs"], "TRUC")
            default_dce_title = f"Dầm DCE Trục {t1}÷{t2} (SL=1)"
        else:
            default_dce_title = "Dầm DCE (SL=1)"

        ys_dce = [ins["y"] for ins in dce_items_raw]
        y_mid_dce = (max(ys_dce) + min(ys_dce)) / 2.0

        for ins in dce_items_raw:
            dk_txt = _get_att_ci(ins["attribs"], "DKVAKC")
            sh_c = (_get_att_ci(ins["attribs"], "SH", "SH2") or "1").strip()
            if not dk_txt:
                continue
            m_l = dce_long_pat.match(dk_txt)
            m_s = dce_stir_pat.match(dk_txt)
            if not (m_l or m_s):
                continue

            # Kiểm tra xem có tiêu đề dầm thực sự nằm ngay trong khung DCE (< 20.000mm) không
            local_dce_titles = [
                b for b in beam_tds
                if math.hypot(b["x"] - ins["x"], b["y"] - ins["y"]) < 20000
            ]
            b_title = local_dce_titles[0]["attribs"]["SECTDET1"].strip() if local_dce_titles else default_dce_title

            if m_l:
                cnt_c = int(m_l.group("cnt")) if m_l.group("cnt") else 1
                dia_c = int(m_l.group("dia"))
                L_c = int(m_l.group("len"))
                if L_c >= 11700 or sh_c.startswith(("1.2", "1.3", "2.2", "2.3", "3")):
                    stype, dims, vmap, sdesc = "straight", {"F": L_c}, {"F": "top"}, f"Thanh thẳng L={L_c}mm"
                else:
                    hook_l = 410 if ins["y"] > y_mid_dce else 290
                    stype, dims, vmap, sdesc = "l_left_up", {"D": hook_l, "F": max(50, L_c - hook_l)}, {"F": "top"}, f"Thanh có móc {hook_l}+{L_c - hook_l}mm"
                layer_pos = "Thép lớp trên" if ins["y"] > y_mid_dce else "Thép lớp dưới"
                _add_item_to_beam(b_title, {
                    "sh": sh_c, "dia": dia_c, "L": L_c, "cnt_per_ck": cnt_c,
                    "stype": stype, "dims": dims, "vmap": vmap,
                    "note": f"[DCE] {layer_pos} ({sdesc})" + (" [Cây 11,7m]" if L_c >= 11700 else ""),
                    "y": ins["y"], "x": ins["x"],
                }, source_tag="Loại 3 - DCE")
            elif m_s:
                cnt_c = int(m_s.group("cnt")) if m_s.group("cnt") else 1
                dia_c, sp_c = int(m_s.group("dia")), int(m_s.group("sp"))
                _add_item_to_beam(b_title, {
                    "sh": sh_c, "dia": dia_c, "L": L_stir_dce, "cnt_per_ck": cnt_c,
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


# ==============================================================================
# 3. THUẬT TOÁN TỔ HỢP CẮT - TẬN DỤNG ĐOẠN DƯ, TÁCH THÉP CUỘN & NỐI THÉP > 11.7m
# ==============================================================================
STANDARD_TCVN_DIAS = {6, 8, 10, 12, 14, 16, 18, 20, 22, 25, 28, 32, 36, 40}
SHAPE_CHOICES = [
    "straight", "l_left_up", "l_right_up", "l_left_down", "l_right_down",
    "u_up", "u_down", "c_tie", "crank", "crank_both",
    "hook_135_90", "crank_hook", "u_crank_u", "stirrup",
] + sorted(KATA_SHAPES_LIB.keys())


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
):
    summary_rows = []
    pattern_rows = []

    for d_val in sorted(items_by_dia.keys()):
        raw_list = items_by_dia[d_val]
        is_coil = bool(separate_coil and d_val <= coil_max_dia)

        # ---- NHÁNH A: THÉP CUỘN (Ø6, Ø8) — NẮN CẮT LIÊN TỤC KHÔNG ÉP CÂY 11.7M ----
        if is_coil:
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
                    "cut_detail": det_str,
                    "rem_mm": 0,
                    "is_highlight": False,
                    "is_warehouse_remnant": False,
                    "status": f"Thép cuộn nắn cắt (hao hụt chuẩn {coil_waste_pct:.1f}%)",
                })
            continue

        # ---- NHÁNH B: THÉP CÂY (Ø10+) — XỬ LÝ NỐI > 11.7M + TỔ HỢP TẬN DỤNG ĐOẠN DƯ ----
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

        primary_pieces = [p for p in pieces if p[0] > 3000]
        secondary_pieces = [p for p in pieces if p[0] <= 3000]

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
                "parent_pa": None,
            })

        all_recs = s1_pa_records + reuse_pa_records + s2_new_records

        stock_bars_total = sum(r["n_bars"] for r in all_recs if not r["is_offcut_source"])
        stock_m_total = stock_bars_total * stock_mm / 1000.0
        finished_m_total = sum(sum(l * q for l, _, _, q in r["sig"]) * r["n_bars"] for r in all_recs) / 1000.0
        finished_bars_total = sum(sum(q for _, _, _, q in r["sig"]) * r["n_bars"] for r in all_recs)
        reused_offcut_m_total = sum(sum(l * q for l, _, _, q in r["sig"]) * r["n_bars"] for r in reuse_pa_records) / 1000.0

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
            cut_detail_str = " + ".join(f"{q}×{l:,}[{bc}:{s}]" if q > 1 else f"{l:,}[{bc}:{s}]" for l, bc, s, q in r["sig"])
            pieces_per_bar = sum(q for _, _, _, q in r["sig"])

            if r["is_offcut_source"]:
                source_label = f"Phôi dư {r['parent_pa']} ({r['donor_len']:,}mm)"
            else:
                source_label = f"Cây gốc {stock_mm:,}mm"

            if r["reused_count"] > 0:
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
                "cut_detail": cut_detail_str,
                "rem_mm": r["rem_mm"],
                "is_highlight": (r["reused_count"] > 0 or r["is_offcut_source"] or r["rem_mm"] >= reuse_min_mm),
                "is_warehouse_remnant": (unconsumed_bars > 0 and r["rem_mm"] >= reuse_min_mm),
                "status": status,
            })

    return summary_rows, pattern_rows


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
            if L_mm > stock_mm:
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
        "api_key": env_k,
        "api_keys": [env_k] if env_k else [],
        "model": "gemini-3.0-flash",
        "thinking_level": "high",
        "models_cache": list(DEFAULT_GEMINI_MODELS),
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
    cfg["api_keys"] = _normalize_key_list(cfg.get("api_key", ""), cfg.get("api_keys", []))
    cfg["api_key"] = cfg["api_keys"][0] if cfg["api_keys"] else ""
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

    raw_out = call_gemini_text_api(
        api_key, prompt_text, model=model, timeout=50,
        auto_fallback=True, backup_keys=backup_keys, log_fn=log_fn
    )
    clean_text, fixes = _extract_ai_suggested_fixes(raw_out)
    if clean_text:
        log_fn(f"[AI Online - {model}] Kết quả rà soát ({len(fixes)} gợi ý sửa 1 chạm):")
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
        raw_reply = call_gemini_text_api(
            api_key, extract_prompt, model=model, timeout=55,
            auto_fallback=True, backup_keys=backup_keys, log_fn=log_fn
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
        "github_repo": "",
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
    cfg["github_repo"] = normalize_github_repo(cfg.get("github_repo", ""))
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
            raise RuntimeError(
                "App đang chạy ở dạng file đóng gói (.EXE) và version.json chưa khai báo 'exe_url'.\n"
                "Mẹo: Hãy chạy App bằng 'CHAY_APP_THONG_KE_THEP.bat' để tự cập nhật file .py siêu nhẹ (~300 KB) trong 1 giây, "
                "hoặc thêm đường dẫn 'exe_url' của GitHub Release vào version.json."
            )
        cur_exe = os.path.abspath(sys.executable)
        new_exe = cur_exe + ".new"
        bak_exe = cur_exe + ".bak"
        log_fn(f"[Auto-Update] Đang tải bản .EXE mới từ {exe_url} ...")
        exe_bytes = _github_http_get(exe_url, token=token, timeout=120)
        if len(exe_bytes) < 500_000:
            raise RuntimeError("File .EXE tải về quá nhỏ hoặc không hợp lệ — đã hủy cập nhật để bảo vệ App.")
        with open(new_exe, "wb") as f:
            f.write(exe_bytes)
        swap_bat = os.path.join(_get_app_base_dir(), "_apply_exe_update.bat")
        bat_body = (
            "@echo off\r\n"
            "timeout /t 2 /nobreak >nul\r\n"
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


def export_components_to_workbook(components, source_label: str, out_xlsx_path: str, stock_mm: int = 11700, reuse_min_mm: int = 1000, separate_coil: bool = True, coil_waste_pct: float = 1.5, splice_mode: str = 'lap_40d', ordered_rows=None, log_fn=print):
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

    base_name = os.path.splitext(os.path.basename(source_label))[0]
    ws1.merge_cells("A1:R1")
    ws1["A1"] = f"BẢNG THỐNG KÊ CỐT THÉP — {base_name}"
    ws1["A1"].font = f_title
    ws1["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[1].height = 24

    ws1.merge_cells("A2:R2")
    ws1["A2"] = f"Nguồn: {os.path.basename(source_label)} | {len(components)} cấu kiện ({total_items_cnt} đầu mục) | Cột A không gộp ô (hỗ trợ SUMIF) + Cột B Tên dầm | 1 hàng / 1 ký hiệu (30 pt)"
    ws1["A2"].font = f_subtitle
    ws1["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[2].height = 18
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

    dias_used = sorted(items_by_dia.keys())
    ws1.freeze_panes = "A6"
    ws1.print_title_rows = "4:5"
    ws1.page_setup.orientation = ws1.ORIENTATION_LANDSCAPE
    ws1.page_setup.paperSize = ws1.PAPERSIZE_A4
    ws1.sheet_properties.pageSetUpPr.fitToPage = True
    ws1.page_setup.fitToWidth = 1
    ws1.page_setup.fitToHeight = 0

    tcvn_unit = {6: 0.222, 8: 0.395, 10: 0.617, 12: 0.888, 14: 1.208, 16: 1.578, 18: 1.998, 20: 2.466, 22: 2.984, 25: 3.853, 28: 4.834, 32: 6.313}
    ws2.merge_cells("A1:I1")
    ws2["A1"] = f"BẢNG TỔNG HỢP KHỐI LƯỢNG CỐT THÉP & BIỂU ĐỒ PHÂN BỔ — {base_name}"
    ws2["A1"].font = f_title
    ws2["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws2.row_dimensions[1].height = 24

    ws2.merge_cells("A2:I2")
    ws2["A2"] = f"Nguồn: {os.path.basename(source_label)} | Dùng SUMIF chuẩn trên cột Cấu kiện (A) và cột Đường kính (I) không gộp ô"
    ws2["A2"].font = f_subtitle
    ws2["A2"].alignment = Alignment(horizontal="left", vertical="center")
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

    ws2_widths = {1: 12, 2: 32, 3: 12, 4: 13, 5: 13, 6: 15, 7: 15, 8: 15, 9: 11}
    for c_idx, w in ws2_widths.items():
        ws2.column_dimensions[get_column_letter(c_idx)].width = w
    ws2.page_setup.orientation = ws2.ORIENTATION_LANDSCAPE
    ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
    ws2.sheet_properties.pageSetUpPr.fitToPage = True
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 0

    log_fn("Đang chạy thuật toán tối ưu tổ hợp cắt — tách thép cuộn, xử lý nối >11,7m & tận dụng đoạn dư...")
    sum_rows, pat_rows = optimize_cutting_explicit_sequential_reuse(
        items_by_dia,
        stock_mm=stock_mm,
        reuse_min_mm=reuse_min_mm,
        separate_coil=separate_coil,
        coil_max_dia=8,
        coil_waste_pct=coil_waste_pct,
        splice_mode=splice_mode,
    )

    splice_lbl_map = {"lap_40d": "Nối chồng 40d", "lap_30d": "Nối chồng 30d", "coupler": "Nối Coupler (0d)", "skip": "Tách riêng thanh > cây gốc"}
    coil_lbl = f"Tách thép cuộn ≤Ø8 (hao hụt {coil_waste_pct:.1f}%)" if separate_coil else "Gộp tất cả vào cây phôi"

    ws_cut.merge_cells("A1:O1")
    ws_cut["A1"] = f"BẢNG TỔ HỢP CẮT — TẬN DỤNG ĐOẠN DƯ & ĐỐI SOÁT KHÓA CHÉO — {base_name}"
    ws_cut["A1"].font = f_title
    ws_cut["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws_cut.row_dimensions[1].height = 24

    ws_cut.merge_cells("A2:O2")
    ws_cut["A2"] = (
        f"Phôi thép cây: {stock_mm:,} mm | Đoạn dư tận dụng: ≥ {reuse_min_mm:,} mm | "
        f"Xử lý thanh > {stock_mm:,} mm: {splice_lbl_map.get(splice_mode, splice_mode)} | {coil_lbl}"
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
        zf = coil_fill if pr.get("is_coil") else (reuse_fill if pr["is_highlight"] else (zebra_even if (idx_p % 2 == 1) else zebra_odd))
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

    ws_shop.merge_cells("A1:I1")
    ws_shop["A1"] = f"PHIẾU GIAO CẮT THÉP TẠI BÃI & KHO PHÔI DƯ LUÂN CHUYỂN — {base_name}"
    ws_shop["A1"].font = f_title
    ws_shop["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws_shop.row_dimensions[1].height = 24

    ws_shop.merge_cells("A2:I2")
    ws_shop["A2"] = f"Bản in gọn cho tổ đội bãi: Phần A — Kho phôi dư ≥ {reuse_min_mm:,} mm lưu kho luân chuyển | Phần B — Phiếu lệnh cắt thép theo lô"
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
    for idx_h, h_txt in enumerate(sh_a_headers, start=1):
        c = ws_shop.cell(row=sh_a_hdr, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = sub_navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr

    sh_a_start = 6
    if rem_items:
        for idx_r, pr in enumerate(rem_items):
            r = sh_a_start + idx_r
            ws_shop.row_dimensions[r].height = 19
            ws_shop.cell(row=r, column=1, value=idx_r + 1).number_format = "0"
            ws_shop.cell(row=r, column=2, value=f"PD-{pr['pa_id']}")
            ws_shop.cell(row=r, column=3, value=pr["dia"]).number_format = "0"
            ws_shop.cell(row=r, column=4, value=pr["rem_mm"]).number_format = "#,##0"
            ws_shop.cell(row=r, column=5, value=pr["unconsumed_bars"]).number_format = "#,##0"
            ws_shop.cell(row=r, column=6, value=f"=D{r}*E{r}/1000").number_format = "#,##0.00"
            ws_shop.cell(row=r, column=7, value=f"=F{r}*PI()*(C{r}^2)/4*0.00785").number_format = "#,##0.00"
            ws_shop.cell(row=r, column=8, value=f"Dư từ PA {pr['pa_id']} ({pr['cut_lengths']})")
            ws_shop.cell(row=r, column=9, value="Sẵn sàng cắt thép đai / thép cấu tạo / thanh ngắn đợt sau")
            for cc in range(1, 10):
                cell = ws_shop.cell(row=r, column=cc)
                cell.font = f_data
                cell.fill = reuse_fill
                cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
                cell.alignment = Alignment(horizontal="left" if cc in (8, 9) else ("right" if cc in (6, 7) else "center"), vertical="center")
        sh_a_end = sh_a_start + len(rem_items) - 1
    else:
        ws_shop.row_dimensions[sh_a_start].height = 19
        ws_shop.merge_cells(f"A{sh_a_start}:I{sh_a_start}")
        ws_shop[f"A{sh_a_start}"] = f"Không còn đoạn dư ≥ {reuse_min_mm:,} mm lưu kho (toàn bộ đoạn dư đã được tận dụng hết)."
        ws_shop[f"A{sh_a_start}"].font = f_data
        sh_a_end = sh_a_start

    sh_a_tot = sh_a_end + 1
    ws_shop.row_dimensions[sh_a_tot].height = 21
    ws_shop.merge_cells(f"A{sh_a_tot}:D{sh_a_tot}")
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
    for cc in range(1, 10):
        cell = ws_shop.cell(row=sh_a_tot, column=cc)
        cell.font = f_total
        cell.fill = total_fill
        cell.border = b_total
        cell.alignment = Alignment(horizontal="right" if cc in (6, 7) else "center", vertical="center")

    sh_b_title = sh_a_tot + 2
    ws_shop[f"A{sh_b_title}"] = f"B. PHIẾU LỆNH CẮT THÉP NGOÀI BÃI GIA CÔNG ({len(pat_rows)} LỆNH CẮT)"
    ws_shop[f"A{sh_b_title}"].font = Font(name=FONT_NAME, size=11, bold=True, color="1B365D")
    ws_shop.row_dimensions[sh_b_title].height = 20

    sh_b_hdr = sh_b_title + 1
    ws_shop.row_dimensions[sh_b_hdr].height = 24
    sh_b_headers = ["Lệnh\ncắt", "Ø\n(mm)", "Lấy phôi từ", "SL cây /\nđoạn lấy", "Quy cách cắt trên mỗi cây (mm)", "Cấu kiện & Số hiệu nhận thép", "Đoạn dư\ncuối (mm)", "Xử lý đoạn dư", "Tổ đội ký\nxác nhận"]
    for idx_h, h_txt in enumerate(sh_b_headers, start=1):
        c = ws_shop.cell(row=sh_b_hdr, column=idx_h, value=h_txt)
        c.font = f_hdr
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr

    sh_b_start = sh_b_hdr + 1
    for idx_p, pr in enumerate(pat_rows):
        r = sh_b_start + idx_p
        ws_shop.row_dimensions[r].height = 19
        zf = reuse_fill if pr["is_highlight"] else (zebra_even if (idx_p % 2 == 1) else zebra_odd)
        ws_shop.cell(row=r, column=1, value=pr["pa_id"])
        ws_shop.cell(row=r, column=2, value=pr["dia"]).number_format = "0"
        ws_shop.cell(row=r, column=3, value=pr["source_label"])
        ws_shop.cell(row=r, column=4, value=pr["n_bars"]).number_format = "#,##0"
        ws_shop.cell(row=r, column=5, value=pr["cut_lengths"])
        ws_shop.cell(row=r, column=6, value=pr["cut_detail"])
        ws_shop.cell(row=r, column=7, value=pr["rem_mm"]).number_format = "#,##0"
        ws_shop.cell(row=r, column=8, value=pr["status"])
        ws_shop.cell(row=r, column=9, value="")
        for cc in range(1, 10):
            cell = ws_shop.cell(row=r, column=cc)
            cell.font = f_data
            cell.fill = zf
            cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
            cell.alignment = Alignment(horizontal="left" if cc in (3, 5, 6, 8) else "center", vertical="center")

    shop_widths = {1: 11, 2: 12, 3: 24, 4: 13, 5: 28, 6: 38, 7: 13, 8: 34, 9: 16}
    for c_idx, w in shop_widths.items():
        ws_shop.column_dimensions[get_column_letter(c_idx)].width = w
    ws_shop.page_setup.orientation = ws_shop.ORIENTATION_LANDSCAPE
    ws_shop.page_setup.paperSize = ws_shop.PAPERSIZE_A4
    ws_shop.sheet_properties.pageSetUpPr.fitToPage = True
    ws_shop.page_setup.fitToWidth = 1
    ws_shop.page_setup.fitToHeight = 0

    wb.save(out_xlsx_path)
    log_fn(f"HOÀN TẤT! Đã xuất file: {out_xlsx_path}")


def export_rebar_workbook(dxf_path: str, out_xlsx_path: str, stock_mm: int = 11700, reuse_min_mm: int = 1000, link_mode: str = "link_all", separate_coil: bool = True, coil_waste_pct: float = 1.5, splice_mode: str = "lap_40d", log_fn=print):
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
        log_fn=log_fn,
    )

# ==============================================================================
# 5. GIAO DIỆN DESKTOP TKINTER (CHỌN FILE DXF -> XUẤT EXCEL 1 CLICK)
# ==============================================================================

def export_multiple_dxf_workbook(dxf_paths, out_xlsx_path: str, stock_mm: int = 11700, reuse_min_mm: int = 1000, link_mode: str = "link_all", separate_coil: bool = True, coil_waste_pct: float = 1.5, splice_mode: str = "lap_40d", log_fn=print):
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

    log_fn(f"Đã gộp {len(all_components)} cấu kiện từ {len(dxf_paths)} file bản vẽ. Đang xuất Excel 4 sheet...")
    return export_components_to_workbook(
        all_components,
        source_label=f"Tong_Hop_{len(dxf_paths)}_File_CAD.dxf",
        out_xlsx_path=out_xlsx_path,
        stock_mm=stock_mm,
        reuse_min_mm=reuse_min_mm,
        separate_coil=separate_coil,
        coil_waste_pct=coil_waste_pct,
        splice_mode=splice_mode,
        log_fn=log_fn,
    )


def draw_rebar_shape_on_canvas(canvas: tk.Canvas, stype: str, dims: dict, custom_pts=None):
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


class RebarApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(f"App Thống Kê Cốt Thép CAD PRO v{APP_VERSION} — Auto-Update GitHub + Phím Tắt + 83 Hình KATA")
        self.root.geometry("1240x820")
        self.root.minsize(1060, 700)
        self.root.resizable(True, True)

        self.ai_cfg = load_ai_config()

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Treeview.Heading", background="#1B365D", foreground="#FFFFFF", font=("Segoe UI", 9.5, "bold"), padding=(4, 5))
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 9.5), background="#FFFFFF", foreground="#0F172A", fieldbackground="#FFFFFF")
        style.map("Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", "#1E3A8A")])

        # ======================================================================
        # THANH TOP BAR HYBRID: CHẾ ĐỘ OFFLINE / ONLINE GIỐNG BÊN TKT ẢNH
        # ======================================================================
        top_bar = tk.Frame(root, bg="#0F172A", padx=12, pady=7)
        top_bar.pack(fill="x")

        tk.Label(
            top_bar, text="Chế độ đọc CAD:", font=("Segoe UI", 9, "bold"),
            bg="#0F172A", fg="#E2E8F0"
        ).pack(side="left", padx=(0, 6))

        self.read_mode_var = tk.StringVar(value=self.ai_cfg.get("mode", "offline"))

        tk.Radiobutton(
            top_bar,
            text="🌐 AI Online (Gemini — Siêu thông minh)",
            variable=self.read_mode_var,
            value="online",
            font=("Segoe UI", 9, "bold"),
            bg="#0F172A", fg="#38BDF8",
            selectcolor="#1E293B",
            activebackground="#0F172A", activeforeground="#7DD3FC",
            cursor="hand2",
            command=self._on_mode_changed,
        ).pack(side="left", padx=(0, 8))

        tk.Radiobutton(
            top_bar,
            text="💻 Offline CAD (Không cần mạng)",
            variable=self.read_mode_var,
            value="offline",
            font=("Segoe UI", 9, "bold"),
            bg="#0F172A", fg="#CBD5E1",
            selectcolor="#1E293B",
            activebackground="#0F172A", activeforeground="#FFFFFF",
            cursor="hand2",
            command=self._on_mode_changed,
        ).pack(side="left", padx=(0, 12))

        tk.Label(
            top_bar, text="Lệnh phụ:", font=("Segoe UI", 9),
            bg="#0F172A", fg="#CBD5E1"
        ).pack(side="left", padx=(0, 4))

        self.extra_prompt_var = tk.StringVar(value=self.ai_cfg.get("extra_prompt", "Kiểm tra thật kỹ nhé"))
        tk.Entry(
            top_bar, textvariable=self.extra_prompt_var, width=20,
            font=("Segoe UI", 9), bg="#FFFFFF", fg="#0F172A", relief="flat"
        ).pack(side="left", padx=(0, 8), ipady=2)

        self.fast_mode_var = tk.BooleanVar(value=bool(self.ai_cfg.get("fast_mode", True)))
        tk.Checkbutton(
            top_bar,
            text="⚡ Bóc nhanh (ít token)",
            variable=self.fast_mode_var,
            font=("Segoe UI", 9, "bold"),
            bg="#0F172A", fg="#FACC15",
            selectcolor="#1E293B",
            activebackground="#0F172A", activeforeground="#FDE047",
            cursor="hand2",
            command=self._save_current_ai_prefs,
        ).pack(side="left", padx=(0, 10))

        # Nút bên phải trên thanh top bar
        self.update_btn = tk.Button(
            top_bar, text=f"🔄 Cập nhật (v{APP_VERSION})", font=("Segoe UI", 9, "bold"),
            bg="#0369A1", fg="white", activebackground="#075985", activeforeground="white",
            padx=8, pady=2, relief="flat", cursor="hand2",
            command=self.open_update_dialog,
        )
        self.update_btn.pack(side="right", padx=(4, 0))

        self.help_keys_btn = tk.Button(
            top_bar, text="⌨ Phím tắt (F1)", font=("Segoe UI", 9, "bold"),
            bg="#334155", fg="white", activebackground="#475569", activeforeground="white",
            padx=8, pady=2, relief="flat", cursor="hand2",
            command=self.show_shortcuts_dialog,
        )
        self.help_keys_btn.pack(side="right", padx=(4, 0))

        self.session_btn = tk.Button(
            top_bar, text="⚙ Phiên AI / Key", font=("Segoe UI", 9, "bold"),
            bg="#0D9488", fg="white", activebackground="#0F766E", activeforeground="white",
            padx=8, pady=2, relief="flat", cursor="hand2",
            command=self.open_ai_config_dialog,
        )
        self.session_btn.pack(side="right", padx=(4, 0))

        self.ai_audit_btn = tk.Button(
            top_bar, text="🤖 AI Soát lỗi bảng", font=("Segoe UI", 9, "bold"),
            bg="#7C3AED", fg="white", activebackground="#6D28D9", activeforeground="white",
            padx=8, pady=2, relief="flat", cursor="hand2",
            command=self.online_key_action,
        )
        self.ai_audit_btn.pack(side="right", padx=(4, 0))

        self.ai_status_var = tk.StringVar()
        self.ai_status_lbl = tk.Label(
            top_bar, textvariable=self.ai_status_var,
            font=("Segoe UI", 9, "bold"), bg="#0F172A", fg="#4ADE80"
        )
        self.ai_status_lbl.pack(side="right", padx=(0, 8))

        self.api_keys_list = list(self.ai_cfg.get("api_keys") or [])
        self.api_key_var = tk.StringVar(value=self.api_keys_list[0] if self.api_keys_list else self.ai_cfg.get("api_key", ""))
        self.ai_model_var = tk.StringVar(value=self.ai_cfg.get("model", "gemini-3.0-flash"))
        self.thinking_level_var = tk.StringVar(value=self.ai_cfg.get("thinking_level", "high"))
        self.models_cache = list(self.ai_cfg.get("models_cache") or DEFAULT_GEMINI_MODELS)
        self._refresh_ai_status_badge()

        # ======================================================================
        # PHẦN THÂN CHÍNH
        # ======================================================================
        body = tk.Frame(root, padx=12, pady=8)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(3, weight=5)
        body.rowconfigure(5, weight=2)

        # --- HÀNG 1: CHỌN FILE CAD, FILE EXCEL & SO SÁNH REV ---
        row1 = tk.Frame(body)
        row1.grid(row=0, column=0, sticky="we", pady=(0, 5))
        row1.columnconfigure(1, weight=3)
        row1.columnconfigure(4, weight=2)

        tk.Label(row1, text="File CAD:", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 4))
        self.dxf_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.dxf_var).grid(row=0, column=1, sticky="we", padx=(0, 4))

        cad_btns = tk.Frame(row1)
        cad_btns.grid(row=0, column=2, sticky="w", padx=(0, 10))
        tk.Button(
            cad_btns, text="📂 Chọn CAD", font=("Segoe UI", 9, "bold"),
            bg="#2563EB", fg="white", padx=8, pady=2, relief="flat", cursor="hand2",
            command=self.browse_dxf,
        ).pack(side="left", padx=(0, 3))
        tk.Button(
            cad_btns, text="📁 Nhiều file", font=("Segoe UI", 9, "bold"),
            bg="#0284C7", fg="white", padx=8, pady=2, relief="flat", cursor="hand2",
            command=self.browse_multi_dxf,
        ).pack(side="left", padx=(0, 3))
        tk.Button(
            cad_btns, text="▶ Đọc CAD", font=("Segoe UI", 9, "bold"),
            bg="#DC2626", fg="white", padx=10, pady=2, relief="flat", cursor="hand2",
            command=self.load_cad_check_data,
        ).pack(side="left")

        tk.Label(row1, text="File Excel:", font=("Segoe UI", 9, "bold")).grid(row=0, column=3, sticky="w", padx=(0, 4))
        self.out_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.out_var).grid(row=0, column=4, sticky="we", padx=(0, 4))

        out_btns = tk.Frame(row1)
        out_btns.grid(row=0, column=5, sticky="e")
        ttk.Button(out_btns, text="Nơi lưu...", command=self.browse_out).pack(side="left", padx=(0, 3))
        ttk.Button(out_btns, text="Mở Excel", command=self.open_output_file).pack(side="left", padx=(0, 4))
        tk.Button(
            out_btns, text="⚖ So sánh Rev", font=("Segoe UI", 9, "bold"),
            bg="#4F46E5", fg="white", padx=8, pady=2, relief="flat", cursor="hand2",
            command=self.open_rev_compare_dialog,
        ).pack(side="left")

        # --- HÀNG 2: BỘ LỌC + THAM SỐ CẮT NÂNG CAO (NỐI >11.7m + TÁCH CUỘN Ø6-8) ---
        row2 = tk.Frame(body)
        row2.grid(row=1, column=0, sticky="we", pady=(0, 5))

        tk.Label(row2, text="Lọc CK/Nhóm:", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.chk_comp_var = tk.StringVar(value="")
        self.chk_comp_entry = ttk.Entry(row2, textvariable=self.chk_comp_var, width=14)
        self.chk_comp_entry.pack(side="left", padx=(3, 8))
        self.chk_comp_entry.bind("<KeyRelease>", lambda _e: self.refresh_cad_check_views())

        tk.Label(row2, text="SH:", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.chk_sh_var = tk.StringVar(value="")
        s_ent = ttk.Entry(row2, textvariable=self.chk_sh_var, width=6)
        s_ent.pack(side="left", padx=(3, 8))
        s_ent.bind("<KeyRelease>", lambda _e: self.refresh_cad_check_views())

        tk.Label(row2, text="Lọc Ø:", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.chk_dia_var = tk.StringVar(value="Tất cả")
        self.dia_combo = ttk.Combobox(row2, textvariable=self.chk_dia_var, values=["Tất cả"], width=7, state="readonly")
        self.dia_combo.pack(side="left", padx=(3, 8))
        self.dia_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_cad_check_views())

        self.only_warn_var = tk.BooleanVar(value=False)
        self.only_warn_chk = ttk.Checkbutton(
            row2, text="⚠ Chỉ xem cảnh báo (0)", variable=self.only_warn_var,
            command=self.refresh_cad_check_views
        )
        self.only_warn_chk.pack(side="left", padx=(0, 10))

        # Tham số tổ hợp cắt bên phải hàng 2
        cut_grp = tk.Frame(row2)
        cut_grp.pack(side="right")

        tk.Label(cut_grp, text="Phôi:").pack(side="left")
        self.stock_var = tk.StringVar(value="11700")
        st_ent = ttk.Entry(cut_grp, textvariable=self.stock_var, width=6)
        st_ent.pack(side="left", padx=(2, 6))
        st_ent.bind("<KeyRelease>", lambda _e: self.refresh_cad_check_views())

        tk.Label(cut_grp, text="Dư:").pack(side="left")
        self.reuse_var = tk.StringVar(value="1000")
        ttk.Entry(cut_grp, textvariable=self.reuse_var, width=5).pack(side="left", padx=(2, 6))

        tk.Label(cut_grp, text="Nối >phôi:").pack(side="left")
        self.splice_mode_var = tk.StringVar(value="Nối 40d")
        ttk.Combobox(
            cut_grp, textvariable=self.splice_mode_var,
            values=["Nối 40d", "Nối 30d", "Coupler (0d)", "Bỏ qua"],
            width=11, state="readonly",
        ).pack(side="left", padx=(2, 6))

        self.separate_coil_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(cut_grp, text="Tách cuộn ≤Ø8", variable=self.separate_coil_var).pack(side="left", padx=(0, 6))

        self.link_sh_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(cut_grp, text="Gộp SH", variable=self.link_sh_var).pack(side="left")

        # --- HÀNG 2B: THANH CÔNG CỤ CHỈNH SỬA & ZOOM CAD TRỰC TIẾP ---
        row2b = tk.Frame(body)
        row2b.grid(row=2, column=0, sticky="we", pady=(0, 5))

        tk.Label(
            row2b, text="Mẹo: F1 Phím tắt | Bấm tiêu đề cột để sort (▲/▼) | F2 Sửa | Del Xóa | F3 Zoom CAD | Ctrl+E Xuất Excel",
            font=("Segoe UI", 8), fg="#475569"
        ).pack(side="left")

        edit_grp = tk.Frame(row2b)
        edit_grp.pack(side="right")

        btn_specs = [
            ("↺ Xóa lọc", "#E2E8F0", "#0F172A", self.reset_cad_check_filter),
            ("🎯 Zoom CAD Live", "#D97706", "white", self.zoom_selected_bar_live),
            ("➕ Thêm", "#059669", "white", self.add_new_row_dialog),
            ("📋 Nhân đôi", "#475569", "white", self.duplicate_selected_row),
            ("🔗 Gộp trùng", "#7C3AED", "white", self.merge_duplicate_rows),
            ("✏ Sửa dòng", "#2563EB", "white", self.edit_selected_row_dialog),
            ("✏ Đổi tên CK", "#0284C7", "white", self.rename_selected_component),
            ("🔢 Đổi SL CK", "#0369A1", "white", self.change_selected_sl_ck),
            ("🗑 Xóa dòng", "#DC2626", "white", self.delete_selected_row),
            ("✖ Xóa ALL", "#991B1B", "white", self.clear_all_rows),
        ]
        for btxt, bbg, bfg, bcmd in btn_specs:
            tk.Button(
                edit_grp, text=btxt, font=("Segoe UI", 9, "bold" if bfg == "white" else "normal"),
                bg=bbg, fg=bfg, padx=6, pady=2, relief="flat", cursor="hand2",
                command=bcmd,
            ).pack(side="left", padx=(0, 3))

        # --- HÀNG 3: 2 TAB CHECK TRƯỚC + KHUNG XEM NHANH HÌNH DẠNG 1:1 ---
        self.check_nb = ttk.Notebook(body)
        self.check_nb.grid(row=3, column=0, sticky="nsew", pady=(0, 5))

        tab_det = tk.Frame(self.check_nb)
        tab_sum = tk.Frame(self.check_nb)
        tab_det.columnconfigure(0, weight=1)
        tab_det.rowconfigure(0, weight=1)
        tab_sum.columnconfigure(0, weight=1)
        tab_sum.rowconfigure(0, weight=1)
        self.check_nb.add(tab_det, text="📋 Bảng Chi Tiết Cốt Thép (Double-click sửa)")
        self.check_nb.add(tab_sum, text="📊 Tổng Hợp Tức Thời (Nhóm / Cấu kiện / Đường kính)")

        det_cols = (
            "nhom", "caukien", "sh", "hinhdang", "kichthuoc", "dia",
            "len_mm", "sl_ck", "sl_1ck", "tong_thanh", "tong_dai", "tong_kl",
            "coord_x", "coord_y", "canhbao", "ghichu"
        )
        self.preview_tree = ttk.Treeview(tab_det, columns=det_cols, show="headings", height=11)
        det_cfg = [
            ("nhom", "Nhóm", 68, "center"),
            ("caukien", "Cấu kiện", 160, "w"),
            ("sh", "SH", 48, "center"),
            ("hinhdang", "Hình dáng", 78, "center"),
            ("kichthuoc", "Kích thước đoạn", 120, "w"),
            ("dia", "Ø", 40, "center"),
            ("len_mm", "L (mm)", 65, "e"),
            ("sl_ck", "SL CK", 48, "center"),
            ("sl_1ck", "SL 1 CK", 52, "center"),
            ("tong_thanh", "Tổng thanh", 70, "e"),
            ("tong_dai", "Tổng dài (m)", 78, "e"),
            ("tong_kl", "Tổng KL (kg)", 82, "e"),
            ("coord_x", "X", 70, "e"),
            ("coord_y", "Y", 70, "e"),
            ("canhbao", "⚠ Cảnh báo", 118, "w"),
            ("ghichu", "Vị trí / Ghi chú", 160, "w"),
        ]
        self._det_col_headers = {cid: htxt for cid, htxt, _, _ in det_cfg}
        self._det_numeric_cols = {"dia", "len_mm", "sl_ck", "sl_1ck", "tong_thanh", "tong_dai", "tong_kl", "coord_x", "coord_y"}
        self._det_sort_state = {"col": None, "rev": False}
        for cid, htxt, wpx, anc in det_cfg:
            self.preview_tree.heading(cid, text=htxt, command=lambda c=cid: self._on_click_sort_detail(c))
            self.preview_tree.column(cid, width=wpx, anchor=anc)

        # Tags tô màu cảnh báo trực quan
        self.preview_tree.tag_configure("err", background="#FEE2E2", foreground="#991B1B")
        self.preview_tree.tag_configure("warn", background="#FEF3C7", foreground="#92400E")
        self.preview_tree.tag_configure("even", background="#F8FAFC", foreground="#0F172A")
        self.preview_tree.tag_configure("odd", background="#FFFFFF", foreground="#0F172A")

        det_sy = ttk.Scrollbar(tab_det, orient="vertical", command=self.preview_tree.yview)
        det_sx = ttk.Scrollbar(tab_det, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=det_sy.set, xscrollcommand=det_sx.set)
        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        det_sy.grid(row=0, column=1, sticky="ns")
        det_sx.grid(row=1, column=0, sticky="we")

        self.preview_tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.preview_tree.bind("<Double-1>", lambda _e: self.edit_selected_row_dialog())
        self.preview_tree.bind("<Button-3>", self._on_tree_right_click)

        # Menu chuột phải trên bảng chi tiết
        self.row_menu = tk.Menu(self.root, tearoff=0)
        self.row_menu.add_command(label="🎯 Zoom thẳng AutoCAD   (F3 / Ctrl+M)", command=self.zoom_selected_bar_live)
        self.row_menu.add_command(label="✏ Sửa dòng này...       (F2 / Enter)", command=self.edit_selected_row_dialog)
        self.row_menu.add_command(label="📋 Nhân đôi dòng        (Ctrl+D)", command=self.duplicate_selected_row)
        self.row_menu.add_separator()
        self.row_menu.add_command(label="🗑 Xóa dòng             (Delete)", command=self.delete_selected_row)

        # Khung xem nhanh hình dạng 1:1 ngay bên dưới bảng chi tiết trong Tab 1
        shape_bar = tk.Frame(tab_det, bg="#F8FAFC", bd=1, relief="solid", padx=8, pady=4)
        shape_bar.grid(row=2, column=0, columnspan=2, sticky="we", pady=(4, 0))
        shape_bar.columnconfigure(1, weight=1)

        self.shape_canvas = tk.Canvas(shape_bar, width=360, height=76, bg="#FFFFFF", highlightthickness=1, highlightbackground="#CBD5E1")
        self.shape_canvas.grid(row=0, column=0, sticky="w", padx=(0, 12))

        self.shape_info_var = tk.StringVar(
            value="Chọn 1 dòng thanh thép trên bảng để xem hình uốn 1:1, kích thước từng đoạn và cảnh báo kiểm soát lỗi."
        )
        tk.Label(
            shape_bar, textvariable=self.shape_info_var,
            font=("Segoe UI", 9), bg="#F8FAFC", fg="#0F172A", justify="left", anchor="w", wraplength=740
        ).grid(row=0, column=1, sticky="we")

        # Tab 2: Tổng hợp tức thời
        sum_cols = ("nhom", "caukien", "dia", "so_muc", "tong_thanh", "tong_dai", "tong_kl")
        self.sum_tree = ttk.Treeview(tab_sum, columns=sum_cols, show="headings", height=12)
        sum_cfg = [
            ("nhom", "Nhóm / Tên dầm", 110, "center"),
            ("caukien", "Cấu kiện", 280, "w"),
            ("dia", "Đường kính Ø (mm)", 120, "center"),
            ("so_muc", "Số đầu mục", 90, "center"),
            ("tong_thanh", "Tổng thanh", 105, "e"),
            ("tong_dai", "Tổng chiều dài (m)", 130, "e"),
            ("tong_kl", "Tổng trọng lượng (kg)", 140, "e"),
        ]
        self._sum_col_headers = {cid: htxt for cid, htxt, _, _ in sum_cfg}
        self._sum_numeric_cols = {"dia", "so_muc", "tong_thanh", "tong_dai", "tong_kl"}
        self._sum_sort_state = {"col": None, "rev": False}
        for cid, htxt, wpx, anc in sum_cfg:
            self.sum_tree.heading(cid, text=htxt, command=lambda c=cid: self._on_click_sort_summary(c))
            self.sum_tree.column(cid, width=wpx, anchor=anc)
        sum_sy = ttk.Scrollbar(tab_sum, orient="vertical", command=self.sum_tree.yview)
        self.sum_tree.configure(yscrollcommand=sum_sy.set)
        self.sum_tree.grid(row=0, column=0, sticky="nsew")
        sum_sy.grid(row=0, column=1, sticky="ns")

        # --- HÀNG 4: THANH TỔNG HỢP & CÁC NÚT NHẬP / XUẤT ---
        action_bar = tk.Frame(body, bg="#F1F5F9", bd=1, relief="solid", padx=8, pady=6)
        action_bar.grid(row=4, column=0, sticky="we", pady=(0, 5))

        self.chk_summary_var = tk.StringVar(
            value="Hiển thị: 0/0 dòng | Tổng thanh: 0 | Tổng dài: 0.00 m | Tổng KL (PI*7850): 0.00 kg (0.000 tấn)"
        )
        tk.Label(
            action_bar,
            textvariable=self.chk_summary_var,
            font=("Segoe UI", 9, "bold"),
            bg="#F1F5F9",
            fg="#0F172A",
        ).pack(side="left")

        btn_right = tk.Frame(action_bar, bg="#F1F5F9")
        btn_right.pack(side="right")

        tk.Button(
            btn_right, text="📂 Mở JSON", font=("Segoe UI", 9, "bold"),
            bg="#64748B", fg="white", padx=8, pady=4, relief="flat", cursor="hand2",
            command=self.load_json_data,
        ).pack(side="left", padx=(0, 4))

        tk.Button(
            btn_right, text="💾 Lưu JSON", font=("Segoe UI", 9, "bold"),
            bg="#475569", fg="white", padx=8, pady=4, relief="flat", cursor="hand2",
            command=self.save_json_data,
        ).pack(side="left", padx=(0, 4))

        tk.Button(
            btn_right, text="📥 Nhập Excel", font=("Segoe UI", 9, "bold"),
            bg="#4F46E5", fg="white", padx=10, pady=4, relief="flat", cursor="hand2",
            command=self.import_excel_action,
        ).pack(side="left", padx=(0, 4))

        self.export_filtered_btn = tk.Button(
            btn_right, text="📤 Xuất phần đang lọc", font=("Segoe UI", 9, "bold"),
            bg="#0F766E", fg="white", padx=10, pady=4, relief="flat", cursor="hand2",
            command=lambda: self.start_export(filtered_only=True),
        )
        self.export_filtered_btn.pack(side="left", padx=(0, 4))

        self.run_btn = tk.Button(
            btn_right, text="▶ XUẤT EXCEL (Toàn bộ)", font=("Segoe UI", 9, "bold"),
            bg="#15803D", fg="white", padx=12, pady=4, relief="flat", cursor="hand2",
            command=lambda: self.start_export(filtered_only=False),
        )
        self.run_btn.pack(side="left")

        # --- HÀNG 5: NHẬT KÝ XỬ LÝ (CÓ NÚT THU GỌN / MỞ RỘNG) ---
        log_frame = tk.Frame(body)
        log_frame.grid(row=5, column=0, sticky="nsew")
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(1, weight=1)
        log_hdr = tk.Frame(log_frame)
        log_hdr.grid(row=0, column=0, columnspan=2, sticky="we")
        tk.Label(log_hdr, text="Nhật ký xử lý & Kết quả AI:", font=("Segoe UI", 9, "bold")).pack(side="left")
        self._log_collapsed = False
        self.log_box = tk.Text(log_frame, height=5, font=("Consolas", 9), bg="#F8FAFC", fg="#0F172A", state="disabled")
        self.log_box.grid(row=1, column=0, sticky="nsew", pady=(2, 0))
        log_sy = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=log_sy.set)
        log_sy.grid(row=1, column=1, sticky="ns", pady=(2, 0))

        def _toggle_log():
            if self._log_collapsed:
                self.log_box.configure(height=5)
                self.log_box.grid()
                log_sy.grid()
                body.rowconfigure(5, weight=2)
                log_toggle_btn.configure(text="▼ Thu gọn nhật ký")
                self._log_collapsed = False
            else:
                self.log_box.grid_remove()
                log_sy.grid_remove()
                body.rowconfigure(5, weight=0)
                log_toggle_btn.configure(text="▲ Mở nhật ký")
                self._log_collapsed = True

        log_toggle_btn = tk.Button(
            log_hdr, text="▼ Thu gọn nhật ký", font=("Segoe UI", 8, "bold"),
            bg="#E2E8F0", fg="#0F172A", padx=8, pady=1, relief="flat", cursor="hand2",
            command=_toggle_log,
        )
        log_toggle_btn.pack(side="right")

        self._all_cad_components = []
        self._filtered_cad_components = []
        self._row_index_map = {}
        self._warnings_map = {}
        self.update_cfg = load_update_config()
        self._pending_update_info = None
        self._bind_shortcuts()
        self.root.after(2500, self._startup_auto_check_update)

    def _is_typing_focus(self, event=None) -> bool:
        w = event.widget if (event is not None and hasattr(event, "widget")) else self.root.focus_get()
        if w is None:
            return False
        try:
            cls = str(w.winfo_class())
        except Exception:
            return False
        return cls in ("Entry", "TEntry", "Text", "Combobox", "TCombobox", "Spinbox", "TSpinbox")

    def _on_ctrl_shortcut(self, event):
        try:
            w = event.widget
            if w is not None and w.winfo_toplevel() != self.root:
                return None
        except Exception:
            pass
        ks = (getattr(event, "keysym", "") or "").lower()
        shift_held = bool(getattr(event, "state", 0) & 0x0001)

        # Giữ nguyên Ctrl+C / Ctrl+V / Ctrl+X / Ctrl+A khi đang gõ trong ô nhập
        if not shift_held and ks in ("c", "v", "x", "a", "z"):
            return None

        if ks == "o" and not shift_held:
            self.browse_dxf(); return "break"
        if ks == "o" and shift_held:
            self.browse_multi_dxf(); return "break"
        if ks == "r" and not shift_held:
            self.load_cad_check_data(); return "break"
        if ks == "s" and not shift_held:
            self.save_json_data(); return "break"
        if ks == "l" and not shift_held:
            self.load_json_data(); return "break"
        if ks == "i" and not shift_held:
            self.import_excel_action(); return "break"
        if ks == "e" and not shift_held:
            self.start_export(filtered_only=False); return "break"
        if ks == "e" and shift_held:
            self.start_export(filtered_only=True); return "break"
        if ks == "c" and shift_held:
            self.open_rev_compare_dialog(); return "break"
        if ks == "f" and not shift_held:
            self.chk_comp_entry.focus_set()
            self.chk_comp_entry.selection_range(0, "end")
            return "break"
        if ks == "n" and not shift_held:
            self.add_new_row_dialog(); return "break"
        if ks == "n" and shift_held:
            self.rename_selected_component(); return "break"
        if ks == "q" and shift_held:
            self.change_selected_sl_ck(); return "break"
        if ks == "d" and not shift_held:
            self.duplicate_selected_row(); return "break"
        if ks == "g" and not shift_held:
            self.merge_duplicate_rows(); return "break"
        if ks == "m" and not shift_held:
            self.zoom_selected_bar_live(); return "break"
        if ks == "w" and not shift_held:
            self.only_warn_var.set(not bool(self.only_warn_var.get()))
            self.refresh_cad_check_views()
            return "break"
        if ks == "1":
            self.check_nb.select(0); return "break"
        if ks == "2":
            self.check_nb.select(1); return "break"
        if ks == "u" and not shift_held:
            self.open_update_dialog(); return "break"
        return None

    def _bind_shortcuts(self):
        self.root.bind("<Control-KeyPress>", self._on_ctrl_shortcut)
        self.root.bind("<F1>", lambda _e: (self.show_shortcuts_dialog(), "break")[1])
        self.root.bind("<F2>", lambda _e: (self.edit_selected_row_dialog(), "break")[1] if not self._is_typing_focus(_e) else None)
        self.root.bind("<F3>", lambda _e: (self.zoom_selected_bar_live(), "break")[1])
        self.root.bind("<F5>", lambda _e: (self.load_cad_check_data(), "break")[1])
        self.root.bind("<F9>", lambda _e: (self.online_key_action(), "break")[1])
        self.root.bind("<Escape>", lambda _e: (self.reset_cad_check_filter(), "break")[1])

        # Phím thao tác trực tiếp khi đang đứng trên bảng Chi Tiết (không cản trở việc gõ trong ô Entry)
        self.preview_tree.bind("<Delete>", lambda _e: (self.delete_selected_row(), "break")[1])
        self.preview_tree.bind("<Return>", lambda _e: (self.edit_selected_row_dialog(), "break")[1])
        self.preview_tree.bind("<Insert>", lambda _e: (self.add_new_row_dialog(), "break")[1])

    def show_shortcuts_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("Danh sách phím tắt nhanh — App Thống Kê Cốt Thép CAD PRO")
        win.geometry("560x500")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        win.bind("<Escape>", lambda _e: win.destroy())

        frm = tk.Frame(win, padx=14, pady=12)
        frm.pack(fill="both", expand=True)

        tk.Label(
            frm, text="⌨ BẢNG PHÍM TẮT THAO TÁC NHANH (QS PRO)",
            font=("Segoe UI", 11, "bold"), fg="#1B365D"
        ).pack(anchor="w", pady=(0, 8))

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
            ("F9", "Chạy AI Online soát lỗi bảng"),
            ("Ctrl + U", "Kiểm tra & tự động cập nhật bản mới từ GitHub"),
            ("F1", "Mở bảng hướng dẫn phím tắt này"),
        ]

        tv = ttk.Treeview(frm, columns=("key", "desc"), show="headings", height=16)
        tv.heading("key", text="Phím tắt")
        tv.heading("desc", text="Chức năng")
        tv.column("key", width=185, anchor="w")
        tv.column("desc", width=335, anchor="w")
        sy = ttk.Scrollbar(frm, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sy.set)
        tv.pack(side="left", fill="both", expand=True)
        sy.pack(side="left", fill="y")

        for k_str, d_str in shortcuts_data:
            tv.insert("", "end", values=(k_str, d_str))

        tk.Button(
            win, text="Đóng (Esc)", font=("Segoe UI", 9, "bold"),
            bg="#1B365D", fg="white", padx=16, pady=5, relief="flat", cursor="hand2",
            command=win.destroy,
        ).pack(pady=(0, 10))

    def _restart_app_after_update(self, mode: str, target_path: str, helper_bat: str = ""):
        try:
            if mode == "exe" and helper_bat and os.path.exists(helper_bat):
                subprocess.Popen(["cmd", "/c", helper_bat], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            else:
                subprocess.Popen([sys.executable, target_path])
        except Exception as exc:
            messagebox.showerror("Không tự khởi động lại được", f"Đã cập nhật xong nhưng không tự mở lại được App:\n{exc}\nHãy mở lại App thủ công.")
            return
        self.root.after(150, self.root.destroy)

    def _startup_auto_check_update(self):
        cfg = load_update_config()
        self.update_cfg = cfg
        if not cfg.get("auto_check_update") or not cfg.get("github_repo"):
            return

        def _bg():
            try:
                info = check_github_update(cfg, timeout=12)
                if info.get("has_update"):
                    self._pending_update_info = info
                    r_ver = info.get("remote_version", "")
                    note = info.get("changelog", "")
                    def _notify():
                        if not self.root.winfo_exists():
                            return
                        self.update_btn.configure(text=f"🔄 Có bản v{r_ver}!", bg="#16A34A", activebackground="#15803D")
                        self.log(f"[Auto-Update] Phát hiện bản mới v{r_ver} trên GitHub (hiện tại v{APP_VERSION}). Bấm nút '🔄 Có bản v{r_ver}!' hoặc Ctrl+U để cập nhật.")
                        msg = (
                            f"Đã có phiên bản mới v{r_ver} trên GitHub (hiện tại: v{APP_VERSION}).\n\n"
                            + (f"Nội dung cập nhật:\n{note}\n\n" if note else "")
                            + "Bạn có muốn tự động cập nhật và khởi động lại App ngay bây giờ không?\n"
                            "(Toàn bộ API Key và cấu hình được giữ nguyên 100%)"
                        )
                        if messagebox.askyesno("Có bản cập nhật mới!", msg, parent=self.root):
                            self._run_apply_update(info, cfg)
                    self.root.after(0, _notify)
            except Exception:
                # Lỗi mạng lúc khởi động bỏ qua im lặng để không làm phiền chế độ Offline
                pass

        threading.Thread(target=_bg, daemon=True).start()

    def _run_apply_update(self, update_info: dict, cfg: dict, parent_win=None, status_cb=None):
        def _w():
            try:
                if status_cb:
                    status_cb("Đang tải mã nguồn mới & kiểm tra cú pháp Python...", "#0284C7")
                mode, target_p, helper_bat = apply_github_update(update_info, cfg, log_fn=self.log)
                def _done():
                    if parent_win and parent_win.winfo_exists():
                        parent_win.destroy()
                    messagebox.showinfo(
                        "Cập nhật thành công!",
                        f"Đã nâng cấp lên phiên bản v{update_info.get('remote_version', '')}!\n"
                        "App sẽ tự động khởi động lại ngay bây giờ.",
                        parent=self.root,
                    )
                    self._restart_app_after_update(mode, target_p, helper_bat)
                self.root.after(0, _done)
            except Exception as exc:
                self.log(f"[LỖI AUTO-UPDATE] {exc}")
                if status_cb:
                    status_cb(f"Lỗi cập nhật: {exc}", "#DC2626")
                self.root.after(0, lambda e=exc: messagebox.showerror("Lỗi cập nhật", str(e), parent=(parent_win if parent_win and parent_win.winfo_exists() else self.root)))

        threading.Thread(target=_w, daemon=True).start()

    def open_update_dialog(self):
        cfg = load_update_config()
        self.update_cfg = cfg

        win = tk.Toplevel(self.root)
        win.title(f"Tự động cập nhật từ GitHub — Phiên bản hiện tại v{APP_VERSION}")
        win.geometry("650x410")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        win.bind("<Escape>", lambda _e: win.destroy())

        frm = tk.Frame(win, padx=16, pady=12)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        run_mode_txt = "Đang chạy bản .EXE đóng gói" if getattr(sys, "frozen", False) else "Đang chạy bản Python (.py) — hỗ trợ cập nhật tức thì ~300 KB"
        tk.Label(
            frm,
            text=(
                f"Phiên bản hiện tại: v{APP_VERSION}  |  {run_mode_txt}\n"
                "Nhập kho GitHub của bạn (chỉ cần đẩy file app_thong_ke_thep.py mới lên GitHub là mọi máy tự cập nhật).\n"
                "Toàn bộ cấu hình AI Key (ai_config.json) và file làm việc được giữ nguyên 100%."
            ),
            font=("Segoe UI", 9), fg="#334155", justify="left",
        ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 10))

        tk.Label(frm, text="Kho GitHub (user/repo):", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=4)
        v_repo = tk.StringVar(value=cfg.get("github_repo", ""))
        ttk.Entry(frm, textvariable=v_repo).grid(row=1, column=1, columnspan=3, sticky="we", padx=(8, 0), pady=4)

        tk.Label(frm, text="Nhánh (Branch):", font=("Segoe UI", 9)).grid(row=2, column=0, sticky="w", pady=4)
        v_branch = tk.StringVar(value=cfg.get("github_branch", "main"))
        ttk.Entry(frm, textvariable=v_branch, width=14).grid(row=2, column=1, sticky="w", padx=(8, 12), pady=4)

        tk.Label(frm, text="Đường dẫn file:", font=("Segoe UI", 9)).grid(row=2, column=2, sticky="e", pady=4)
        v_file = tk.StringVar(value=cfg.get("github_file", "app_thong_ke_thep.py"))
        ttk.Entry(frm, textvariable=v_file, width=26).grid(row=2, column=3, sticky="we", padx=(6, 0), pady=4)

        tk.Label(frm, text="GitHub Token (Private):", font=("Segoe UI", 9)).grid(row=3, column=0, sticky="w", pady=4)
        v_token = tk.StringVar(value=cfg.get("github_token", ""))
        tok_ent = ttk.Entry(frm, textvariable=v_token, show="*")
        tok_ent.grid(row=3, column=1, columnspan=2, sticky="we", padx=(8, 8), pady=4)
        v_show_tok = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frm, text="Hiện (để trống nếu Public)",
            variable=v_show_tok,
            command=lambda: tok_ent.configure(show="" if v_show_tok.get() else "*"),
        ).grid(row=3, column=3, sticky="w", pady=4)

        v_auto = tk.BooleanVar(value=bool(cfg.get("auto_check_update", True)))
        ttk.Checkbutton(
            frm, text="☑ Tự động kiểm tra bản cập nhật mới mỗi khi mở App",
            variable=v_auto,
        ).grid(row=4, column=0, columnspan=4, sticky="w", pady=(6, 10))

        # Khu vực hiển thị trạng thái / changelog
        info_box = tk.Text(frm, height=5, font=("Segoe UI", 9), bg="#F8FAFC", fg="#0F172A", relief="solid", bd=1, wrap="word")
        info_box.grid(row=5, column=0, columnspan=4, sticky="we", pady=(0, 10))

        def _set_info(txt: str, color: str = "#0F172A"):
            def _u():
                if win.winfo_exists():
                    info_box.configure(state="normal", fg=color)
                    info_box.delete("1.0", "end")
                    info_box.insert("1.0", txt)
                    info_box.configure(state="disabled")
            win.after(0, _u)

        state_holder = {"info": self._pending_update_info}
        if state_holder["info"] and state_holder["info"].get("has_update"):
            pi = state_holder["info"]
            _set_info(
                f"✨ ĐÃ CÓ BẢN MỚI v{pi['remote_version']} (hiện tại v{APP_VERSION})!\n"
                f"Nguồn: {pi.get('source', '')}\n"
                f"Ghi chú: {pi.get('changelog', '')}\n"
                "Bấm '⬇ Cập nhật & Khởi động lại' để nâng cấp ngay.",
                "#15803D",
            )
        else:
            _set_info(
                "Hướng dẫn nhanh:\n"
                "1) Tạo 1 kho GitHub (Public hoặc Private), ví dụ: ten_cua_ban/thong-ke-thep\n"
                "2) Dán tên kho (hoặc dán nguyên link GitHub) vào ô trên rồi bấm '💾 Lưu cấu hình'.\n"
                "3) Mỗi lần có bản mới, chỉ cần tải file app_thong_ke_thep.py lên GitHub — mọi máy tự động nhận bản mới!",
                "#334155",
            )

        btn_row = tk.Frame(frm)
        btn_row.grid(row=6, column=0, columnspan=4, sticky="we")

        def _cur_cfg():
            return {
                "github_repo": normalize_github_repo(v_repo.get()),
                "github_branch": v_branch.get().strip() or "main",
                "github_file": v_file.get().strip().lstrip("/") or "app_thong_ke_thep.py",
                "github_token": v_token.get().strip(),
                "auto_check_update": bool(v_auto.get()),
            }

        def _on_save_cfg():
            c_new = _cur_cfg()
            v_repo.set(c_new["github_repo"])
            save_update_config(c_new)
            self.update_cfg = c_new
            _set_info(f"Đã lưu cấu hình Auto-Update vào update_config.json!\nRepo: {c_new['github_repo'] or '(chưa nhập)'} | Nhánh: {c_new['github_branch']}", "#15803D")
            self.log(f"[Auto-Update] Đã lưu cấu hình GitHub: {c_new['github_repo']} ({c_new['github_branch']})")

        def _on_check():
            c_new = _cur_cfg()
            if not c_new["github_repo"] or "/" not in c_new["github_repo"]:
                _set_info("Vui lòng nhập tên kho GitHub hợp lệ (ví dụ: ten_user/thong-ke-thep).", "#DC2626")
                return
            v_repo.set(c_new["github_repo"])
            save_update_config(c_new)
            self.update_cfg = c_new
            check_btn.configure(state="disabled")
            apply_btn.configure(state="disabled")
            _set_info(f"Đang kết nối GitHub ({c_new['github_repo']}, nhánh {c_new['github_branch']})...", "#0284C7")

            def _w():
                try:
                    info = check_github_update(c_new, timeout=20)
                    state_holder["info"] = info
                    def _done():
                        if not win.winfo_exists():
                            return
                        check_btn.configure(state="normal")
                        if info["has_update"]:
                            self._pending_update_info = info
                            self.update_btn.configure(text=f"🔄 Có bản v{info['remote_version']}!", bg="#16A34A")
                            apply_btn.configure(state="normal")
                            _set_info(
                                f"✨ CÓ BẢN CẬP NHẬT MỚI: v{info['remote_version']} (hiện tại: v{APP_VERSION})\n"
                                f"Nguồn kiểm tra: {info['source']}\n"
                                f"Nội dung: {info.get('changelog') or 'Bản cập nhật mới nhất trên GitHub.'}\n"
                                "Bấm nút '⬇ Cập nhật & Khởi động lại' để cài tự động!",
                                "#15803D",
                            )
                        else:
                            apply_btn.configure(state="normal")
                            _set_info(
                                f"✓ Bạn đang dùng phiên bản mới nhất! (Hiện tại: v{APP_VERSION} | Trên GitHub: v{info['remote_version']})\n"
                                f"Nguồn kiểm tra: {info['source']}\n"
                                "(Nếu muốn ép tải lại nguyên bản từ GitHub, bạn vẫn có thể bấm '⬇ Cập nhật & Khởi động lại').",
                                "#0F766E",
                            )
                    win.after(0, _done)
                except Exception as exc:
                    _set_info(f"❌ Lỗi kiểm tra cập nhật:\n{exc}", "#DC2626")
                    win.after(0, lambda: check_btn.configure(state="normal") if win.winfo_exists() else None)

            threading.Thread(target=_w, daemon=True).start()

        def _on_apply():
            c_new = _cur_cfg()
            save_update_config(c_new)
            info = state_holder.get("info")
            if not info:
                info = {
                    "current_version": APP_VERSION,
                    "remote_version": "mới nhất",
                    "download_url": f"https://raw.githubusercontent.com/{c_new['github_repo']}/{c_new['github_branch']}/{c_new['github_file']}",
                    "exe_url": "",
                    "prefetched_code": None,
                }
            apply_btn.configure(state="disabled")
            check_btn.configure(state="disabled")
            self._run_apply_update(info, c_new, parent_win=win, status_cb=_set_info)

        def _on_gen_manifest():
            c_new = _cur_cfg()
            out_p = write_sample_version_json(_get_app_base_dir(), c_new)
            _set_info(f"Đã tạo file mẫu 'version.json' tại:\n{out_p}\nBạn có thể tải file này lên cùng kho GitHub để hiện ghi chú cập nhật (changelog).", "#15803D")
            self.log(f"[Auto-Update] Đã tạo file mẫu: {out_p}")

        def _on_rollback():
            if not messagebox.askyesno("Khôi phục bản cũ", "Quay lại bản sao lưu (.bak) ngay trước lần cập nhật gần nhất và khởi động lại App?", parent=win):
                return
            try:
                tp = rollback_previous_version()
                messagebox.showinfo("Đã khôi phục", "Đã khôi phục bản cũ thành công! App sẽ tự khởi động lại.", parent=win)
                win.destroy()
                self._restart_app_after_update("py", tp)
            except Exception as exc:
                _set_info(f"Không khôi phục được: {exc}", "#DC2626")

        check_btn = tk.Button(
            btn_row, text="🔍 Kiểm tra ngay", font=("Segoe UI", 9, "bold"),
            bg="#0284C7", fg="white", padx=10, pady=5, relief="flat", cursor="hand2",
            command=_on_check,
        )
        check_btn.pack(side="left", padx=(0, 5))

        apply_btn = tk.Button(
            btn_row, text="⬇ Cập nhật & Khởi động lại", font=("Segoe UI", 9, "bold"),
            bg="#15803D", fg="white", padx=10, pady=5, relief="flat", cursor="hand2",
            state=("normal" if (state_holder["info"] and state_holder["info"].get("has_update")) else "disabled"),
            command=_on_apply,
        )
        apply_btn.pack(side="left", padx=(0, 5))

        tk.Button(
            btn_row, text="💾 Lưu cấu hình", font=("Segoe UI", 9, "bold"),
            bg="#1D4ED8", fg="white", padx=10, pady=5, relief="flat", cursor="hand2",
            command=_on_save_cfg,
        ).pack(side="left", padx=(0, 5))

        tk.Button(
            btn_row, text="📄 Tạo version.json", font=("Segoe UI", 9),
            bg="#E2E8F0", fg="#0F172A", padx=8, pady=5, relief="flat", cursor="hand2",
            command=_on_gen_manifest,
        ).pack(side="left", padx=(0, 5))

        tk.Button(
            btn_row, text="↩ Bản cũ (.bak)", font=("Segoe UI", 9),
            bg="#FEF3C7", fg="#92400E", padx=8, pady=5, relief="flat", cursor="hand2",
            command=_on_rollback,
        ).pack(side="right")

    def _get_splice_mode_code(self) -> str:
        m = self.splice_mode_var.get()
        if "30d" in m:
            return "lap_30d"
        if "Coupler" in m:
            return "coupler"
        if "Bỏ qua" in m:
            return "skip"
        return "lap_40d"

    def _get_stock_mm_safe(self) -> int:
        try:
            v = int(self.stock_var.get().strip())
            return v if v > 0 else 11700
        except Exception:
            return 11700

    def _save_current_ai_prefs(self):
        keys_all = _normalize_key_list(self.api_key_var.get().strip(), self.api_keys_list)
        self.api_keys_list = keys_all
        self.ai_cfg["api_keys"] = keys_all
        self.ai_cfg["api_key"] = keys_all[0] if keys_all else ""
        self.ai_cfg["model"] = self.ai_model_var.get().strip() or "gemini-3.0-flash"
        self.ai_cfg["thinking_level"] = self.thinking_level_var.get().strip() or "high"
        self.ai_cfg["models_cache"] = list(self.models_cache or DEFAULT_GEMINI_MODELS)
        self.ai_cfg["mode"] = self.read_mode_var.get()
        self.ai_cfg["fast_mode"] = bool(self.fast_mode_var.get())
        self.ai_cfg["extra_prompt"] = self.extra_prompt_var.get().strip()
        save_ai_config(self.ai_cfg)

    def _refresh_ai_status_badge(self):
        mode = self.read_mode_var.get()
        keys_cnt = len(_normalize_key_list(self.api_key_var.get().strip(), self.api_keys_list))
        mdl = self.ai_model_var.get().strip() or "gemini-3.0-flash"
        if mode == "offline":
            self.ai_status_var.set("• Offline CAD (Không cần mạng)")
            self.ai_status_lbl.configure(fg="#CBD5E1")
        elif keys_cnt > 0:
            k_tag = f" | {keys_cnt} Key" if keys_cnt > 1 else ""
            self.ai_status_var.set(f"• Sẵn sàng ({mdl}{k_tag})")
            self.ai_status_lbl.configure(fg="#4ADE80")
        else:
            self.ai_status_var.set("• Chưa cài API Key")
            self.ai_status_lbl.configure(fg="#FBBF24")

    def _on_mode_changed(self):
        self._refresh_ai_status_badge()
        self._save_current_ai_prefs()
        if self.read_mode_var.get() == "online" and not self.api_key_var.get().strip():
            self.log("[AI Online] Chưa có API Key — bấm nút '⚙ Phiên AI / Key' ở góc phải trên để nhập Key.")

    def open_ai_config_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("Cài đặt AI Online — Gemini API (Hỗ trợ xoay vòng nhiều Key)")
        win.geometry("640x365")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()

        frm = tk.Frame(win, padx=18, pady=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        tk.Label(
            frm,
            text=(
                "Nhập Gemini API Key (lấy tại aistudio.google.com → Get API key).\n"
                "Key chỉ lưu cục bộ trong ai_config.json ngay trên máy bạn. Có thể thêm Key dự phòng để tự xoay vòng khi gặp 429."
            ),
            font=("Segoe UI", 9), fg="#334155", justify="left",
        ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 10))

        # Row 1: Primary Gemini API Key + Hiện
        tk.Label(frm, text="Gemini API Key:", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=(0, 8))
        key_var = tk.StringVar(value=self.api_key_var.get())
        key_ent = ttk.Entry(frm, textvariable=key_var, show="*")
        key_ent.grid(row=1, column=1, columnspan=2, sticky="we", padx=(8, 8), pady=(0, 8))

        show_var = tk.BooleanVar(value=False)
        def _toggle_show():
            key_ent.configure(show="" if show_var.get() else "*")
        ttk.Checkbutton(frm, text="Hiện", variable=show_var, command=_toggle_show).grid(row=1, column=3, sticky="w", pady=(0, 8))

        # Row 2: Backup keys (rotation on HTTP 429)
        tk.Label(frm, text="Key dự phòng\n(mỗi dòng 1 key):", font=("Segoe UI", 9)).grid(row=2, column=0, sticky="nw", pady=(0, 10))
        backup_txt = tk.Text(frm, height=3, font=("Consolas", 9), bg="#FFFFFF", fg="#0F172A", relief="solid", bd=1)
        backup_txt.grid(row=2, column=1, columnspan=3, sticky="we", padx=(8, 0), pady=(0, 10))
        extra_existing = [k for k in self.api_keys_list if k != self.api_key_var.get().strip()]
        if extra_existing:
            backup_txt.insert("1.0", "\n".join(extra_existing))

        # Row 3: Model AI + Level + Tải DS Model
        tk.Label(frm, text="Model AI:", font=("Segoe UI", 9, "bold")).grid(row=3, column=0, sticky="w", pady=(0, 12))

        mdl_list = list(self.models_cache or DEFAULT_GEMINI_MODELS)
        cur_mdl = self.ai_model_var.get().strip() or (mdl_list[0] if mdl_list else "gemini-3.0-flash")
        if cur_mdl and cur_mdl not in mdl_list:
            mdl_list.insert(0, cur_mdl)

        mdl_var = tk.StringVar(value=cur_mdl)
        mdl_combo = ttk.Combobox(frm, textvariable=mdl_var, values=mdl_list, width=28)
        mdl_combo.grid(row=3, column=1, sticky="we", padx=(8, 8), pady=(0, 12))

        lvl_var = tk.StringVar(value=self.thinking_level_var.get() or "high")
        lvl_combo = ttk.Combobox(frm, textvariable=lvl_var, values=["low", "medium", "high"], width=9, state="readonly")
        lvl_combo.grid(row=3, column=2, sticky="w", padx=(0, 8), pady=(0, 12))

        fetch_btn = tk.Button(
            frm, text="🔄 Tải DS Model", font=("Segoe UI", 9, "bold"),
            bg="#1E293B", fg="white", activebackground="#334155", activeforeground="white",
            padx=10, pady=3, relief="flat", cursor="hand2",
        )
        fetch_btn.grid(row=3, column=3, sticky="e", pady=(0, 12))

        # Row 4: 3 nút chính
        btn_row = tk.Frame(frm)
        btn_row.grid(row=4, column=0, columnspan=4, pady=(2, 8))

        auto_btn = tk.Button(
            btn_row, text="✨ Tự tìm Model rảnh", font=("Segoe UI", 9, "bold"),
            bg="#7C3AED", fg="white", activebackground="#6D28D9", activeforeground="white",
            padx=14, pady=6, relief="flat", cursor="hand2",
        )
        auto_btn.pack(side="left", padx=(0, 8))

        test_btn = tk.Button(
            btn_row, text="🔌 Test kết nối", font=("Segoe UI", 9, "bold"),
            bg="#0D9488", fg="white", activebackground="#0F766E", activeforeground="white",
            padx=14, pady=6, relief="flat", cursor="hand2",
        )
        test_btn.pack(side="left", padx=(0, 8))

        save_btn = tk.Button(
            btn_row, text="💾 Lưu & Bật AI Online", font=("Segoe UI", 9, "bold"),
            bg="#1D4ED8", fg="white", activebackground="#1E40AF", activeforeground="white",
            padx=16, pady=6, relief="flat", cursor="hand2",
        )
        save_btn.pack(side="left")

        status_var = tk.StringVar(value="Mẹo: Nhập thêm 1-2 Key dự phòng để khi chạm hạn mức 429 app tự xoay vòng không gián đoạn.")
        status_lbl = tk.Label(frm, textvariable=status_var, font=("Segoe UI", 9), fg="#334155", wraplength=600, justify="left")
        status_lbl.grid(row=5, column=0, columnspan=4, sticky="w", pady=(4, 0))

        def _collect_keys():
            return _normalize_key_list(key_var.get().strip(), backup_txt.get("1.0", "end").strip())

        def _set_busy(busy: bool):
            st = "disabled" if busy else "normal"
            for b in (fetch_btn, auto_btn, test_btn, save_btn):
                try:
                    b.configure(state=st)
                except Exception:
                    pass

        def _set_status(msg: str, color: str = "#334155"):
            def _u():
                if win.winfo_exists():
                    status_var.set(msg)
                    status_lbl.configure(fg=color)
            win.after(0, _u)

        def _on_fetch_models():
            ks = _collect_keys()
            if not ks:
                _set_status("Vui lòng nhập ít nhất 1 Gemini API Key trước khi tải DS model.", "#DC2626")
                return
            _set_busy(True)
            _set_status("Đang tải danh sách model từ Google AI Studio...", "#0284C7")

            def _w():
                try:
                    live = fetch_available_gemini_models(ks[0], timeout=25)
                    def _done():
                        if not win.winfo_exists():
                            return
                        if live:
                            self.models_cache = list(live)
                            mdl_combo["values"] = live
                            if mdl_var.get().strip() not in live:
                                mdl_var.set(live[0])
                            _set_status(f"Đã tải {len(live)} model khả dụng! Gợi ý đầu bảng: {live[0]}", "#15803D")
                        else:
                            _set_status("Không tìm thấy model Gemini nào hỗ trợ generateContent cho Key này.", "#DC2626")
                    win.after(0, _done)
                except Exception as exc:
                    _set_status(f"Lỗi tải DS Model: {exc}", "#DC2626")
                finally:
                    win.after(0, lambda: _set_busy(False) if win.winfo_exists() else None)

            threading.Thread(target=_w, daemon=True).start()

        def _on_auto_find():
            ks = _collect_keys()
            if not ks:
                _set_status("Vui lòng nhập Gemini API Key trước khi tự tìm model rảnh.", "#DC2626")
                return
            _set_busy(True)

            def _w():
                try:
                    best_m, live, info = find_free_working_gemini_model(
                        ks[0],
                        candidate_models=list(mdl_combo["values"]),
                        backup_keys=ks[1:],
                        progress_fn=lambda msg: _set_status(msg, "#7C3AED"),
                    )
                    def _done():
                        if not win.winfo_exists():
                            return
                        if live:
                            self.models_cache = list(live)
                            mdl_combo["values"] = live
                        mdl_var.set(best_m)
                        _set_status(f"Đã tìm thấy model rảnh: {best_m} — {info}. Bấm '💾 Lưu & Bật AI Online'!", "#15803D")
                    win.after(0, _done)
                except Exception as exc:
                    _set_status(f"Lỗi tự tìm model rảnh: {exc}", "#DC2626")
                finally:
                    win.after(0, lambda: _set_busy(False) if win.winfo_exists() else None)

            threading.Thread(target=_w, daemon=True).start()

        def _on_test_key():
            ks = _collect_keys()
            m = mdl_var.get().strip()
            if not ks:
                _set_status("Vui lòng nhập API Key trước khi test kết nối.", "#DC2626")
                return
            if not m:
                _set_status("Vui lòng chọn hoặc nhập tên Model AI.", "#DC2626")
                return
            _set_busy(True)
            _set_status(f"Đang test kết nối model '{m}' ({len(ks)} key)...", "#0D9488")

            def _w():
                try:
                    ans = test_gemini_api_key(ks[0], model=m, backup_keys=ks[1:])
                    _set_status(f"Kết nối THÀNH CÔNG ({m}, {len(ks)} key)! Phản hồi: {ans}", "#15803D")
                except Exception as exc:
                    _set_status(f"Lỗi kết nối ({m}): {exc}", "#DC2626")
                finally:
                    win.after(0, lambda: _set_busy(False) if win.winfo_exists() else None)

            threading.Thread(target=_w, daemon=True).start()

        def _on_save_enable():
            ks = _collect_keys()
            m = mdl_var.get().strip() or "gemini-3.0-flash"
            l = lvl_var.get().strip() or "high"
            self.api_keys_list = ks
            self.api_key_var.set(ks[0] if ks else "")
            self.ai_model_var.set(m)
            self.thinking_level_var.set(l)
            cur_vals = list(mdl_combo["values"])
            if m and m not in cur_vals:
                cur_vals.insert(0, m)
            if cur_vals:
                self.models_cache = cur_vals
            if ks:
                self.read_mode_var.set("online")
            self._save_current_ai_prefs()
            self._refresh_ai_status_badge()
            self.log(f"[Phiên AI] Đã lưu & bật AI Online | Model={m} | Mức={l} | Số Key={len(ks)}")
            win.destroy()

        fetch_btn.configure(command=_on_fetch_models)
        auto_btn.configure(command=_on_auto_find)
        test_btn.configure(command=_on_test_key)
        save_btn.configure(command=_on_save_enable)

    def log(self, msg: str):
        def _append():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.root.after(0, _append)

    def browse_dxf(self):
        path = filedialog.askopenfilename(
            title="Chọn file bản vẽ AutoCAD (.dwg / .dxf)",
            filetypes=[("AutoCAD DWG / DXF", "*.dwg *.dxf"), ("AutoCAD DWG", "*.dwg"), ("AutoCAD DXF", "*.dxf"), ("Tất cả tệp", "*.*")],
        )
        if path:
            self.dxf_var.set(path)
            base_dir = os.path.dirname(path)
            stem = os.path.splitext(os.path.basename(path))[0]
            self.out_var.set(os.path.join(base_dir, f"Thong_ke_thep_{stem}.xlsx"))
            self.load_cad_check_data(silent=True)

    def browse_multi_dxf(self):
        paths = filedialog.askopenfilenames(
            title="Chọn nhiều file bản vẽ AutoCAD (.dwg / .dxf)",
            filetypes=[("AutoCAD DWG / DXF", "*.dwg *.dxf"), ("AutoCAD DWG", "*.dwg"), ("AutoCAD DXF", "*.dxf"), ("Tất cả tệp", "*.*")],
        )
        if paths:
            self.dxf_var.set(" ; ".join(paths))
            base_dir = os.path.dirname(paths[0])
            self.out_var.set(os.path.join(base_dir, "Thong_ke_thep_Tong_Hop_Da_File.xlsx"))
            self.load_cad_check_data(silent=True)

    def browse_out(self):
        path = filedialog.asksaveasfilename(
            title="Lưu file Excel thống kê thép",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if path:
            self.out_var.set(path)

    def open_output_file(self):
        out_p = self.out_var.get().strip()
        if out_p and os.path.exists(out_p):
            if sys.platform.startswith("win"):
                os.startfile(out_p)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", out_p])
            else:
                subprocess.Popen(["xdg-open", out_p])
        else:
            messagebox.showinfo("Chưa có file", "Chưa tìm thấy file Excel đầu ra. Hãy bấm XUẤT EXCEL trước.")

    def _update_dia_combobox(self):
        dias = sorted({int(it.get("dia", 0) or 0) for c in self._all_cad_components for it in c.get("items", []) if it.get("dia")})
        vals = ["Tất cả"] + [f"Ø{d}" for d in dias]
        self.dia_combo["values"] = vals
        if self.chk_dia_var.get() not in vals:
            self.chk_dia_var.set("Tất cả")

    def _filter_cad_components(self):
        q_c = self.chk_comp_var.get().strip().upper()
        q_s = self.chk_sh_var.get().strip().upper()
        q_d = self.chk_dia_var.get().strip()
        want_dia = int(q_d.replace("Ø", "")) if q_d.startswith("Ø") and q_d[1:].isdigit() else None
        only_warn = bool(self.only_warn_var.get())

        out = []
        for comp_idx, comp in enumerate(self._all_cad_components):
            disp_n = str(comp.get("disp_name", ""))
            b_code = str(comp.get("beam_code", ""))
            c_ok = (not q_c) or (q_c in disp_n.upper()) or (q_c in b_code.upper())
            matched = []
            matched_refs = []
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
                cp = dict(comp)
                cp["items"] = matched
                cp["_refs"] = matched_refs
                out.append(cp)
        return out

    def refresh_cad_check_views(self):
        self._warnings_map = detect_rebar_warnings(self._all_cad_components, stock_mm=self._get_stock_mm_safe())
        warn_cnt = len(self._warnings_map)
        self.only_warn_chk.configure(text=f"⚠ Chỉ xem cảnh báo ({warn_cnt})")

        for iid in self.preview_tree.get_children():
            self.preview_tree.delete(iid)
        for iid in self.sum_tree.get_children():
            self.sum_tree.delete(iid)
        self._row_index_map.clear()

        self._filtered_cad_components = self._filter_cad_components()
        tot_rows = 0
        tot_bars = 0
        tot_m = 0.0
        tot_kg = 0.0
        grouped_sum = defaultdict(lambda: {"nhom": "", "count": 0, "bars": 0, "m": 0.0, "kg": 0.0})

        for comp in self._filtered_cad_components:
            sl_ck = int(comp.get("sl", 1) or 1)
            refs = comp.get("_refs", [])
            for idx_local, it in enumerate(comp.get("items", [])):
                tot_rows += 1
                ref_key = refs[idx_local] if idx_local < len(refs) else None
                sh_v = str(it.get("sh", ""))
                stype_v = str(it.get("stype", "straight"))
                dims_d = it.get("dims") or {}
                dims_s = " + ".join(f"{k}={v}" for k, v in dims_d.items())
                dia_v = int(it.get("dia", 0) or 0)
                len_v = int(it.get("L", 0) or 0)
                cnt_1ck = int(it.get("cnt_per_ck", 1) or 1)
                bars_v = sl_ck * cnt_1ck
                m_v = len_v * bars_v / 1000.0
                kg_v = m_v * (math.pi * (dia_v ** 2) / 4.0 * 0.00785)
                x_v = float(it.get("x", 0.0) or 0.0)
                y_v = float(it.get("y", 0.0) or 0.0)

                w_info = self._warnings_map.get(ref_key)
                if w_info:
                    tag_use = w_info[0]
                    warn_txt = w_info[1]
                else:
                    tag_use = "even" if (tot_rows % 2 == 0) else "odd"
                    warn_txt = ""

                tot_bars += bars_v
                tot_m += m_v
                tot_kg += kg_v

                iid = self.preview_tree.insert(
                    "",
                    "end",
                    values=(
                        comp.get("beam_code", ""),
                        comp.get("disp_name", ""),
                        sh_v,
                        stype_v,
                        dims_s,
                        dia_v,
                        f"{len_v:,}",
                        sl_ck,
                        cnt_1ck,
                        f"{bars_v:,}",
                        f"{m_v:,.2f}",
                        f"{kg_v:,.2f}",
                        f"{x_v:.1f}",
                        f"{y_v:.1f}",
                        warn_txt,
                        it.get("note", ""),
                    ),
                    tags=(tag_use,),
                )
                if ref_key is not None:
                    self._row_index_map[iid] = ref_key

                gkey = (comp.get("disp_name", ""), dia_v)
                grouped_sum[gkey]["nhom"] = comp.get("beam_code", "")
                grouped_sum[gkey]["count"] += 1
                grouped_sum[gkey]["bars"] += bars_v
                grouped_sum[gkey]["m"] += m_v
                grouped_sum[gkey]["kg"] += kg_v

        for (ck_n, d_v), st_d in sorted(grouped_sum.items()):
            self.sum_tree.insert(
                "",
                "end",
                values=(
                    st_d["nhom"],
                    ck_n,
                    f"Ø{d_v}",
                    st_d["count"],
                    f"{st_d['bars']:,}",
                    f"{st_d['m']:,.2f}",
                    f"{st_d['kg']:,.2f}",
                ),
            )

        all_rows_cnt = sum(len(c.get("items", [])) for c in self._all_cad_components)
        warn_badge = f" | ⚠ Cảnh báo: {warn_cnt}" if warn_cnt > 0 else " | ✓ Không lỗi"
        self.chk_summary_var.set(
            f"Hiển thị: {tot_rows}/{all_rows_cnt} dòng | Tổng thanh: {tot_bars:,} | "
            f"Tổng dài: {tot_m:,.2f} m | Tổng KL: {tot_kg:,.2f} kg ({tot_kg/1000.0:,.3f} tấn){warn_badge}"
        )
        # Tự giữ trạng thái sắp xếp nếu người dùng đang bật sort cột
        if self._det_sort_state.get("col"):
            self._apply_tree_sort(
                self.preview_tree, self._det_col_headers, self._det_numeric_cols,
                self._det_sort_state["col"], self._det_sort_state["rev"], keep_warn_tags=True,
            )
        if self._sum_sort_state.get("col"):
            self._apply_tree_sort(
                self.sum_tree, self._sum_col_headers, self._sum_numeric_cols,
                self._sum_sort_state["col"], self._sum_sort_state["rev"], keep_warn_tags=False,
            )

    def _update_sort_headings(self, tree: ttk.Treeview, headers_map: dict, active_col, reverse: bool):
        for cid, base_txt in headers_map.items():
            if cid == active_col:
                arrow = " ▼" if reverse else " ▲"
                tree.heading(cid, text=f"{base_txt}{arrow}")
            else:
                tree.heading(cid, text=base_txt)

    def _apply_tree_sort(self, tree: ttk.Treeview, headers_map: dict, numeric_cols: set, col_id: str, reverse: bool, keep_warn_tags: bool = False):
        is_num = col_id in numeric_cols
        rows_data = [(tree.set(iid, col_id), iid) for iid in tree.get_children("")]
        rows_data.sort(key=lambda pair: _tree_sort_key(pair[0], is_numeric=is_num), reverse=reverse)
        for idx_pos, (_, iid) in enumerate(rows_data):
            tree.move(iid, "", idx_pos)
            if keep_warn_tags:
                cur_tags = set(tree.item(iid, "tags") or ())
                if "err" not in cur_tags and "warn" not in cur_tags:
                    tree.item(iid, tags=("even" if ((idx_pos + 1) % 2 == 0) else "odd",))
        self._update_sort_headings(tree, headers_map, col_id, reverse)

    def _on_click_sort_detail(self, col_id: str):
        cur_col = self._det_sort_state.get("col")
        cur_rev = self._det_sort_state.get("rev", False)
        if cur_col != col_id:
            self._det_sort_state = {"col": col_id, "rev": False}
            self._apply_tree_sort(self.preview_tree, self._det_col_headers, self._det_numeric_cols, col_id, False, keep_warn_tags=True)
        elif not cur_rev:
            self._det_sort_state = {"col": col_id, "rev": True}
            self._apply_tree_sort(self.preview_tree, self._det_col_headers, self._det_numeric_cols, col_id, True, keep_warn_tags=True)
        else:
            # Bấm lần 3: trả về thứ tự mặc định của bản vẽ
            self._det_sort_state = {"col": None, "rev": False}
            self._update_sort_headings(self.preview_tree, self._det_col_headers, None, False)
            self.refresh_cad_check_views()

    def _on_click_sort_summary(self, col_id: str):
        cur_col = self._sum_sort_state.get("col")
        cur_rev = self._sum_sort_state.get("rev", False)
        if cur_col != col_id:
            self._sum_sort_state = {"col": col_id, "rev": False}
            self._apply_tree_sort(self.sum_tree, self._sum_col_headers, self._sum_numeric_cols, col_id, False, keep_warn_tags=False)
        elif not cur_rev:
            self._sum_sort_state = {"col": col_id, "rev": True}
            self._apply_tree_sort(self.sum_tree, self._sum_col_headers, self._sum_numeric_cols, col_id, True, keep_warn_tags=False)
        else:
            self._sum_sort_state = {"col": None, "rev": False}
            self._update_sort_headings(self.sum_tree, self._sum_col_headers, None, False)
            self.refresh_cad_check_views()

    def _build_ordered_rows_for_export(self, filtered_only: bool = False):
        """
        Trả về danh sách phẳng [(comp_dict, item_dict), ...] theo ĐÚNG THỨ TỰ từng dòng
        người dùng đã sort trên bảng Tab 1 (giữ nguyên thứ tự toàn cục giữa mọi cấu kiện).
        """
        tree_iids = list(self.preview_tree.get_children(""))
        if filtered_only:
            rows = []
            for iid in tree_iids:
                ref = self._row_index_map.get(iid)
                if ref is not None:
                    c_idx, i_idx = ref
                    if 0 <= c_idx < len(self._all_cad_components):
                        c = self._all_cad_components[c_idx]
                        items = c.get("items", [])
                        if 0 <= i_idx < len(items):
                            rows.append((c, items[i_idx]))
            return rows

        # Nếu đang không lọc (tất cả các dòng đều đang hiển thị trên bảng Tab 1), lấy trực tiếp từ thứ tự Treeview
        all_cnt = sum(len(c.get("items", [])) for c in self._all_cad_components)
        if len(tree_iids) == all_cnt and all_cnt > 0:
            rows = []
            for iid in tree_iids:
                ref = self._row_index_map.get(iid)
                if ref is not None:
                    c_idx, i_idx = ref
                    rows.append((self._all_cad_components[c_idx], self._all_cad_components[c_idx]["items"][i_idx]))
            return rows

        # Nếu người dùng đang lọc nhưng bấm "XUẤT EXCEL (Toàn bộ)", lấy toàn bộ dòng và sort toàn cục theo đúng cột đang chọn
        rows = [
            (c_idx, i_idx, c, it)
            for c_idx, c in enumerate(self._all_cad_components)
            for i_idx, it in enumerate(c.get("items", []))
        ]
        col_id = self._det_sort_state.get("col")
        if not col_id:
            return [(c, it) for _, _, c, it in rows]

        rev = bool(self._det_sort_state.get("rev", False))
        is_num = col_id in self._det_numeric_cols

        def _row_col_str(c_idx, i_idx, c, it):
            sl_ck = int(c.get("sl", 1) or 1)
            dia = int(it.get("dia", 0) or 0)
            L_v = int(it.get("L", 0) or 0)
            cnt = int(it.get("cnt_per_ck", 1) or 1)
            bars = sl_ck * cnt
            m_v = L_v * bars / 1000.0
            kg_v = m_v * (math.pi * (dia ** 2) / 4.0 * 0.00785)
            if col_id == "nhom":
                return c.get("beam_code", "")
            if col_id == "caukien":
                return c.get("disp_name", "")
            if col_id == "sh":
                return str(it.get("sh", ""))
            if col_id == "hinhdang":
                return str(it.get("stype", ""))
            if col_id == "kichthuoc":
                return " + ".join(f"{k}={v}" for k, v in (it.get("dims") or {}).items())
            if col_id == "dia":
                return str(dia)
            if col_id == "len_mm":
                return str(L_v)
            if col_id == "sl_ck":
                return str(sl_ck)
            if col_id == "sl_1ck":
                return str(cnt)
            if col_id == "tong_thanh":
                return str(bars)
            if col_id == "tong_dai":
                return f"{m_v:.4f}"
            if col_id == "tong_kl":
                return f"{kg_v:.4f}"
            if col_id == "coord_x":
                return f"{float(it.get('x', 0.0) or 0.0):.2f}"
            if col_id == "coord_y":
                return f"{float(it.get('y', 0.0) or 0.0):.2f}"
            if col_id == "canhbao":
                w_info = self._warnings_map.get((c_idx, i_idx))
                return w_info[1] if w_info else ""
            if col_id == "ghichu":
                return str(it.get("note", ""))
            return ""

        rows.sort(key=lambda tup: _tree_sort_key(_row_col_str(*tup), is_numeric=is_num), reverse=rev)
        return [(c, it) for _, _, c, it in rows]

    def _on_tree_select(self, _event=None):
        sel = self.preview_tree.selection()
        if not sel or sel[0] not in self._row_index_map:
            return
        c_idx, i_idx = self._row_index_map[sel[0]]
        if not (0 <= c_idx < len(self._all_cad_components)):
            return
        comp = self._all_cad_components[c_idx]
        items = comp.get("items", [])
        if not (0 <= i_idx < len(items)):
            return
        it = items[i_idx]
        stype = it.get("stype", "straight")
        dims = it.get("dims") or {"F": it.get("L", 0)}
        draw_rebar_shape_on_canvas(self.shape_canvas, stype, dims, custom_pts=it.get('shape_pts'))

        w_info = self._warnings_map.get((c_idx, i_idx))
        w_str = f"\n⚠ CẢNH BÁO: {w_info[1]}" if w_info else "\n✓ Kiểm tra tự động: Hợp lệ"
        dims_txt = " + ".join(f"{k}={v:,}" for k, v in dims.items())
        self.shape_info_var.set(
            f"Cấu kiện: {comp.get('disp_name')}  |  Số hiệu: {it.get('sh')}  |  Ø{it.get('dia')}  |  "
            f"L = {int(it.get('L', 0) or 0):,} mm  |  SL = {comp.get('sl', 1)}×{it.get('cnt_per_ck', 1)} thanh\n"
            f"Hình dáng: {stype} ({dims_txt})  |  Tọa độ CAD: X={float(it.get('x', 0) or 0):.1f}, Y={float(it.get('y', 0) or 0):.1f}"
            f"{w_str}"
        )

    def _on_tree_right_click(self, event):
        iid = self.preview_tree.identify_row(event.y)
        if iid:
            self.preview_tree.selection_set(iid)
            self._on_tree_select()
            try:
                self.row_menu.tk_popup(event.x_root, event.y_root)
            finally:
                self.row_menu.grab_release()

    def reset_cad_check_filter(self):
        self.chk_comp_var.set("")
        self.chk_sh_var.set("")
        self.chk_dia_var.set("Tất cả")
        self.only_warn_var.set(False)
        self._det_sort_state = {"col": None, "rev": False}
        self._sum_sort_state = {"col": None, "rev": False}
        self._update_sort_headings(self.preview_tree, self._det_col_headers, None, False)
        self._update_sort_headings(self.sum_tree, self._sum_col_headers, None, False)
        self.refresh_cad_check_views()

    def zoom_selected_bar_live(self):
        sel = self.preview_tree.selection()
        if not sel or sel[0] not in self._row_index_map:
            messagebox.showinfo("Chưa chọn dòng", "Hãy chọn 1 dòng thanh thép trên Bảng Chi Tiết Cốt Thép trước.")
            return
        c_idx, i_idx = self._row_index_map[sel[0]]
        comp = self._all_cad_components[c_idx]
        it = comp["items"][i_idx]
        x_v = float(it.get("x", 0.0) or 0.0)
        y_v = float(it.get("y", 0.0) or 0.0)
        zoom_cmd = f"_ZOOM _C {x_v:.1f},{y_v:.1f} 1750"
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(zoom_cmd)
        except Exception:
            pass

        def _zoom_worker():
            ok, msg = zoom_autocad_live(x_v, y_v, 1750.0)
            self.log(
                f"[Zoom CAD] {comp.get('beam_code')} | SH={it.get('sh')} | Ø{it.get('dia')} L={it.get('L')} "
                f"| XY=({x_v:.1f}, {y_v:.1f}) -> {msg}" + ("" if ok else f" ({zoom_cmd})")
            )

        threading.Thread(target=_zoom_worker, daemon=True).start()

    def _open_item_editor(self, edit_ref=None):
        """Hộp thoại Thêm mới hoặc Sửa trực tiếp 1 dòng thanh thép."""
        is_edit = edit_ref is not None
        if is_edit:
            c_idx, i_idx = edit_ref
            comp = self._all_cad_components[c_idx]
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
            sel = self.preview_tree.selection()
            if sel and sel[0] in self._row_index_map:
                c_sel, _ = self._row_index_map[sel[0]]
                base_c = self._all_cad_components[c_sel]
                init_ck = base_c.get("disp_name", "D1 (SL=1)")
                init_nhom = base_c.get("beam_code", "D1")
                init_sl = int(base_c.get("sl", 1) or 1)
                init_sh = str(len(base_c.get("items", [])) + 1)
            else:
                init_ck, init_nhom, init_sl, init_sh = "D1 (SL=1)", "D1", 1, "1"
            init_stype, init_dims, init_dia, init_L, init_cnt = "straight", "F=4000", 16, 4000, 2
            init_x, init_y, init_note = 0.0, 0.0, "Nhập tay"

        win = tk.Toplevel(self.root)
        win.title("Sửa dòng cốt thép" if is_edit else "Thêm dòng cốt thép mới")
        win.geometry("540x430")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()

        frm = tk.Frame(win, padx=16, pady=12)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)
        frm.columnconfigure(3, weight=1)

        v_ck = tk.StringVar(value=init_ck)
        v_nhom = tk.StringVar(value=init_nhom)
        v_sl = tk.StringVar(value=str(init_sl))
        v_sh = tk.StringVar(value=init_sh)
        v_stype = tk.StringVar(value=init_stype)
        v_dims = tk.StringVar(value=init_dims)
        v_dia = tk.StringVar(value=str(init_dia))
        v_L = tk.StringVar(value=str(init_L))
        v_cnt = tk.StringVar(value=str(init_cnt))
        v_x = tk.StringVar(value=f"{init_x:.1f}")
        v_y = tk.StringVar(value=f"{init_y:.1f}")
        v_note = tk.StringVar(value=init_note)

        tk.Label(frm, text="Tên Cấu kiện:", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_ck).grid(row=0, column=1, columnspan=3, sticky="we", padx=(6, 0), pady=4)

        tk.Label(frm, text="Nhóm / Mã dầm:", font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_nhom).grid(row=1, column=1, sticky="we", padx=(6, 8), pady=4)
        tk.Label(frm, text="SL Cấu kiện:", font=("Segoe UI", 9)).grid(row=1, column=2, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_sl, width=10).grid(row=1, column=3, sticky="we", padx=(6, 0), pady=4)

        tk.Label(frm, text="Số hiệu (SH):", font=("Segoe UI", 9, "bold")).grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_sh).grid(row=2, column=1, sticky="we", padx=(6, 8), pady=4)
        tk.Label(frm, text="Hình dáng:", font=("Segoe UI", 9, "bold")).grid(row=2, column=2, sticky="w", pady=4)
        st_cb = ttk.Combobox(frm, textvariable=v_stype, values=SHAPE_CHOICES, state="readonly")
        st_cb.grid(row=2, column=3, sticky="we", padx=(6, 0), pady=4)

        tk.Label(frm, text="Kích thước đoạn:", font=("Segoe UI", 9)).grid(row=3, column=0, sticky="w", pady=4)
        dims_ent = ttk.Entry(frm, textvariable=v_dims)
        dims_ent.grid(row=3, column=1, columnspan=3, sticky="we", padx=(6, 0), pady=4)

        tk.Label(frm, text="Đường kính Ø:", font=("Segoe UI", 9, "bold")).grid(row=4, column=0, sticky="w", pady=4)
        ttk.Combobox(frm, textvariable=v_dia, values=[str(d) for d in sorted(STANDARD_TCVN_DIAS)]).grid(row=4, column=1, sticky="we", padx=(6, 8), pady=4)
        tk.Label(frm, text="Chiều dài L (mm):", font=("Segoe UI", 9, "bold")).grid(row=4, column=2, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_L).grid(row=4, column=3, sticky="we", padx=(6, 0), pady=4)

        tk.Label(frm, text="SL 1 Cấu kiện:", font=("Segoe UI", 9, "bold")).grid(row=5, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_cnt).grid(row=5, column=1, sticky="we", padx=(6, 8), pady=4)
        tk.Label(frm, text="Tọa độ X / Y:", font=("Segoe UI", 9)).grid(row=5, column=2, sticky="w", pady=4)
        xy_f = tk.Frame(frm)
        xy_f.grid(row=5, column=3, sticky="we", padx=(6, 0), pady=4)
        ttk.Entry(xy_f, textvariable=v_x, width=8).pack(side="left", padx=(0, 4))
        ttk.Entry(xy_f, textvariable=v_y, width=8).pack(side="left")

        tk.Label(frm, text="Ghi chú:", font=("Segoe UI", 9)).grid(row=6, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_note).grid(row=6, column=1, columnspan=3, sticky="we", padx=(6, 0), pady=4)

        # Mini preview canvas trong dialog
        mini_cv = tk.Canvas(frm, width=480, height=74, bg="#FFFFFF", highlightthickness=1, highlightbackground="#CBD5E1")
        mini_cv.grid(row=7, column=0, columnspan=4, sticky="we", pady=(8, 8))

        def _update_mini(_e=None):
            d_parsed = parse_dims_string(v_dims.get(), fallback_L=int(v_L.get() or 0) if v_L.get().isdigit() else 0)
            st_now = v_stype.get() or "straight"
            calc_l = calc_length_from_dims(st_now, d_parsed, 0)
            if calc_l > 0 and _e is not None:
                v_L.set(str(calc_l))
            draw_rebar_shape_on_canvas(mini_cv, st_now, d_parsed)

        dims_ent.bind("<KeyRelease>", _update_mini)
        st_cb.bind("<<ComboboxSelected>>", _update_mini)
        win.after(60, _update_mini)

        def _save_item():
            try:
                sl_v = max(1, int(v_sl.get().strip()))
                dia_v = int(v_dia.get().strip())
                L_v = int(v_L.get().strip().replace(",", ""))
                cnt_v = max(1, int(v_cnt.get().strip()))
                xv = float(v_x.get().strip() or 0.0)
                yv = float(v_y.get().strip() or 0.0)
            except ValueError:
                messagebox.showerror("Sai định dạng số", "SL CK, Ø, L (mm), SL 1 CK và Tọa độ X/Y phải là số hợp lệ.", parent=win)
                return

            ck_name = v_ck.get().strip() or "CK1 (SL=1)"
            nhom_v = v_nhom.get().strip() or ck_name.split("(")[0].strip()
            st_v = v_stype.get().strip() or "straight"
            dims_d = parse_dims_string(v_dims.get(), fallback_L=L_v)
            if not dims_d:
                dims_d = {"F": L_v}
            item_obj = {
                "sh": v_sh.get().strip() or "1",
                "dia": dia_v,
                "L": L_v,
                "cnt_per_ck": cnt_v,
                "stype": st_v,
                "dims": dims_d,
                "vmap": {"E": "bottom", "G": "top"} if st_v == "stirrup" else {"F": "top"},
                "note": v_note.get().strip(),
                "x": xv,
                "y": yv,
            }

            if is_edit:
                c_idx, i_idx = edit_ref
                comp_ref = self._all_cad_components[c_idx]
                comp_ref["disp_name"] = ck_name
                comp_ref["beam_code"] = nhom_v
                comp_ref["sl"] = sl_v
                comp_ref["items"][i_idx] = item_obj
                self.log(f"[Sửa dòng] Đã cập nhật {nhom_v} | SH={item_obj['sh']} Ø{dia_v} L={L_v:,}.")
            else:
                target_c = next((c for c in self._all_cad_components if c.get("disp_name") == ck_name), None)
                if target_c is not None:
                    target_c["sl"] = sl_v
                    target_c["items"].append(item_obj)
                else:
                    self._all_cad_components.append({
                        "disp_name": ck_name,
                        "beam_code": nhom_v,
                        "sl": sl_v,
                        "items": [item_obj],
                    })
                self.log(f"[Thêm dòng] Đã thêm {nhom_v} | SH={item_obj['sh']} Ø{dia_v} L={L_v:,}.")

            self._update_dia_combobox()
            self.refresh_cad_check_views()
            win.destroy()

        b_row = tk.Frame(frm)
        b_row.grid(row=8, column=0, columnspan=4, sticky="e", pady=(4, 0))
        tk.Button(
            b_row, text="💾 Lưu thay đổi", font=("Segoe UI", 9, "bold"),
            bg="#15803D", fg="white", padx=14, pady=5, relief="flat", cursor="hand2",
            command=_save_item,
        ).pack(side="left", padx=(0, 6))
        tk.Button(
            b_row, text="Hủy (Esc)", font=("Segoe UI", 9),
            bg="#E2E8F0", fg="#0F172A", padx=12, pady=5, relief="flat", cursor="hand2",
            command=win.destroy,
        ).pack(side="left")
        win.bind("<Escape>", lambda _e: win.destroy())
        win.bind("<Control-s>", lambda _e: (_save_item(), "break")[1])
        win.bind("<Control-S>", lambda _e: (_save_item(), "break")[1])

    def add_new_row_dialog(self):
        self._open_item_editor(edit_ref=None)

    def edit_selected_row_dialog(self):
        sel = self.preview_tree.selection()
        if not sel or sel[0] not in self._row_index_map:
            messagebox.showinfo("Chưa chọn dòng", "Hãy chọn 1 dòng trên bảng chi tiết để sửa.")
            return
        self._open_item_editor(edit_ref=self._row_index_map[sel[0]])

    def duplicate_selected_row(self):
        sel = self.preview_tree.selection()
        if not sel or sel[0] not in self._row_index_map:
            messagebox.showinfo("Chưa chọn dòng", "Hãy chọn 1 dòng để nhân đôi.")
            return
        c_idx, i_idx = self._row_index_map[sel[0]]
        comp = self._all_cad_components[c_idx]
        orig = comp["items"][i_idx]
        clone = dict(orig)
        clone["dims"] = dict(orig.get("dims") or {})
        clone["vmap"] = dict(orig.get("vmap") or {})
        comp["items"].insert(i_idx + 1, clone)
        self.refresh_cad_check_views()
        self.log(f"[Nhân đôi] Đã nhân đôi dòng SH={clone.get('sh')} Ø{clone.get('dia')} L={clone.get('L')} trong '{comp.get('disp_name')}'.")

    def merge_duplicate_rows(self):
        if not self._all_cad_components:
            return
        merged_count = 0
        for comp in self._all_cad_components:
            new_items = []
            seen = {}
            for it in comp.get("items", []):
                key = (
                    str(it.get("sh", "")).strip().upper(),
                    int(it.get("dia", 0) or 0),
                    int(it.get("L", 0) or 0),
                    str(it.get("stype", "")),
                )
                if key in seen:
                    seen[key]["cnt_per_ck"] = int(seen[key].get("cnt_per_ck", 1) or 1) + int(it.get("cnt_per_ck", 1) or 1)
                    merged_count += 1
                else:
                    cp = dict(it)
                    seen[key] = cp
                    new_items.append(cp)
            comp["items"] = new_items
        self.refresh_cad_check_views()
        self.log(f"[Gộp trùng] Đã gộp {merged_count} dòng trùng hoàn toàn (cùng Cấu kiện, SH, Ø, L, Hình dáng).")
        messagebox.showinfo("Gộp trùng xong", f"Đã gộp {merged_count} dòng trùng trong cùng cấu kiện.")

    def rename_selected_component(self):
        from tkinter import simpledialog
        sel = self.preview_tree.selection()
        if not sel or sel[0] not in self._row_index_map:
            messagebox.showinfo("Chưa chọn dòng", "Hãy chọn 1 dòng của cấu kiện cần đổi tên.")
            return
        c_idx, _ = self._row_index_map[sel[0]]
        comp = self._all_cad_components[c_idx]
        old_name = comp.get("disp_name", "")
        new_name = simpledialog.askstring("Đổi tên Cấu kiện", f"Nhập tên mới cho '{old_name}':", initialvalue=old_name, parent=self.root)
        if new_name and new_name.strip():
            comp["disp_name"] = new_name.strip()
            comp["beam_code"] = new_name.strip().split("(")[0].strip()
            self.refresh_cad_check_views()
            self.log(f"[Chỉnh sửa] Đã đổi tên cấu kiện '{old_name}' -> '{comp['disp_name']}'.")

    def change_selected_sl_ck(self):
        from tkinter import simpledialog
        sel = self.preview_tree.selection()
        if not sel or sel[0] not in self._row_index_map:
            messagebox.showinfo("Chưa chọn dòng", "Hãy chọn 1 dòng của cấu kiện cần đổi SL CK.")
            return
        c_idx, _ = self._row_index_map[sel[0]]
        comp = self._all_cad_components[c_idx]
        old_sl = int(comp.get("sl", 1) or 1)
        new_sl = simpledialog.askinteger("Đổi SL Cấu kiện", f"Nhập số lượng cấu kiện (SL CK) cho '{comp.get('disp_name')}':", initialvalue=old_sl, minvalue=1, parent=self.root)
        if new_sl:
            comp["sl"] = int(new_sl)
            self.refresh_cad_check_views()
            self.log(f"[Chỉnh sửa] Đã đổi SL CK của '{comp.get('disp_name')}': {old_sl} -> {new_sl}.")

    def delete_selected_row(self):
        sel = self.preview_tree.selection()
        if not sel:
            messagebox.showinfo("Chưa chọn dòng", "Hãy chọn ít nhất 1 dòng trên bảng để xóa.")
            return
        refs_to_del = sorted([self._row_index_map[iid] for iid in sel if iid in self._row_index_map], reverse=True)
        for c_idx, i_idx in refs_to_del:
            if 0 <= c_idx < len(self._all_cad_components):
                items = self._all_cad_components[c_idx].get("items", [])
                if 0 <= i_idx < len(items):
                    items.pop(i_idx)
        self._all_cad_components = [c for c in self._all_cad_components if c.get("items")]
        self._update_dia_combobox()
        self.refresh_cad_check_views()
        self.log(f"[Chỉnh sửa] Đã xóa {len(refs_to_del)} dòng khỏi bảng check.")

    def clear_all_rows(self):
        if not self._all_cad_components:
            return
        if messagebox.askyesno("Xác nhận", "Xóa toàn bộ dữ liệu đang hiển thị trên bảng check?"):
            self._all_cad_components = []
            self._filtered_cad_components = []
            self._update_dia_combobox()
            self.refresh_cad_check_views()
            self.shape_canvas.delete("all")
            self.log("[Chỉnh sửa] Đã xóa toàn bộ bảng check.")

    def save_json_data(self):
        import json
        if not self._all_cad_components:
            messagebox.showinfo("Trống", "Chưa có dữ liệu trên bảng check để lưu JSON.")
            return
        path = filedialog.asksaveasfilename(
            title="Lưu dữ liệu check ra file JSON",
            defaultextension=".json",
            filetypes=[("JSON file", "*.json")],
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as jf:
                json.dump(self._all_cad_components, jf, ensure_ascii=False, indent=2)
            self.log(f"[JSON] Đã lưu dữ liệu check: {path}")
        except Exception as exc:
            messagebox.showerror("Lỗi lưu JSON", str(exc))

    def load_json_data(self):
        import json
        path = filedialog.askopenfilename(
            title="Mở file JSON đã lưu",
            filetypes=[("JSON file", "*.json"), ("Tất cả tệp", "*.*")],
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as jf:
                data = json.load(jf)
            if not isinstance(data, list):
                raise ValueError("File JSON không đúng định dạng danh sách cấu kiện.")
            self._all_cad_components = data
            self._update_dia_combobox()
            self.refresh_cad_check_views()
            if not self.out_var.get().strip():
                stem = os.path.splitext(os.path.basename(path))[0]
                self.out_var.set(os.path.join(os.path.dirname(path), f"Thong_ke_thep_{stem}.xlsx"))
            self.log(f"[JSON] Đã nạp {len(data)} cấu kiện từ {os.path.basename(path)}.")
        except Exception as exc:
            messagebox.showerror("Lỗi mở JSON", str(exc))

    def import_excel_action(self):
        path = filedialog.askopenfilename(
            title="Chọn file Excel thống kê thép (.xlsx) để nạp & chạy lại tổ hợp cắt",
            filetypes=[("Excel Workbook", "*.xlsx"), ("Tất cả tệp", "*.*")],
        )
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
            self.out_var.set(os.path.join(os.path.dirname(path), f"{stem}_ToHopCat_CapNhat.xlsx"))
            r_cnt = sum(len(c.get("items", [])) for c in comps)
            self.log(f"[Nhập Excel] Đã nạp {len(comps)} cấu kiện ({r_cnt} dòng) từ '{os.path.basename(path)}'. Có thể bấm XUẤT EXCEL để chạy lại tổ hợp cắt!")
        except Exception as exc:
            self.log(f"[LỖI NHẬP EXCEL] {exc}")
            messagebox.showerror("Lỗi nhập Excel", str(exc))

    def _load_any_source_components(self, path: str):
        low = path.lower()
        if low.endswith(".json"):
            import json
            with open(path, "r", encoding="utf-8") as jf:
                return json.load(jf)
        if low.endswith(".xlsx"):
            return import_excel_components(path)
        real_p = convert_dwg_to_dxf(path, log_fn=self.log) if low.endswith(".dwg") else path
        return link_rebar_by_sh(parse_dxf_components(real_p), mode=("link_all" if self.link_sh_var.get() else "none"))

    def open_rev_compare_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("So sánh 2 phiên bản bản vẽ (Rev cũ vs Rev mới)")
        win.geometry("940x560")
        win.transient(self.root)

        frm = tk.Frame(win, padx=12, pady=10)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(3, weight=1)

        v_old = tk.StringVar()
        v_new = tk.StringVar(value="[Bảng đang mở trên App]" if self._all_cad_components else "")
        state_data = {"old_comps": None, "new_comps": None}

        ftypes = [("CAD / JSON / Excel", "*.dxf *.dwg *.json *.xlsx"), ("Tất cả tệp", "*.*")]
        tk.Label(frm, text="Bản cũ (Rev 1):", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(frm, textvariable=v_old).grid(row=0, column=1, sticky="we", padx=6, pady=3)
        ttk.Button(frm, text="Chọn Rev cũ...", command=lambda: v_old.set(filedialog.askopenfilename(parent=win, filetypes=ftypes) or v_old.get())).grid(row=0, column=2, pady=3)

        tk.Label(frm, text="Bản mới (Rev 2):", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(frm, textvariable=v_new).grid(row=1, column=1, sticky="we", padx=6, pady=3)
        new_b_grp = tk.Frame(frm)
        new_b_grp.grid(row=1, column=2, pady=3)
        ttk.Button(new_b_grp, text="Chọn Rev mới...", command=lambda: v_new.set(filedialog.askopenfilename(parent=win, filetypes=ftypes) or v_new.get())).pack(side="left", padx=(0, 4))
        ttk.Button(new_b_grp, text="Dùng bảng hiện tại", command=lambda: v_new.set("[Bảng đang mở trên App]")).pack(side="left")

        act_f = tk.Frame(frm)
        act_f.grid(row=2, column=0, columnspan=3, sticky="we", pady=6)
        summary_lbl_var = tk.StringVar(value="Chọn Rev cũ & Rev mới rồi bấm '⚖ Chạy so sánh'.")
        tk.Label(act_f, textvariable=summary_lbl_var, font=("Segoe UI", 9, "bold"), fg="#1B365D").pack(side="left")

        nb = ttk.Notebook(frm)
        nb.grid(row=3, column=0, columnspan=3, sticky="nsew")
        t_ck = tk.Frame(nb)
        t_dia = tk.Frame(nb)
        t_ck.columnconfigure(0, weight=1); t_ck.rowconfigure(0, weight=1)
        t_dia.columnconfigure(0, weight=1); t_dia.rowconfigure(0, weight=1)
        nb.add(t_ck, text="📋 Chênh lệch theo Cấu kiện")
        nb.add(t_dia, text="📊 Chênh lệch theo Đường kính Ø")

        ck_tree = ttk.Treeview(t_ck, columns=("ck", "ob", "nb", "db", "okg", "nkg", "dkg", "pct", "st"), show="headings")
        ck_hdrs_map = {}
        ck_sort_st = {"col": None, "rev": False}
        ck_num_cols = {"ob", "nb", "db", "okg", "nkg", "dkg", "pct"}
        def _sort_ck(c_id):
            rev = (ck_sort_st["col"] == c_id and not ck_sort_st["rev"])
            ck_sort_st["col"], ck_sort_st["rev"] = c_id, rev
            self._apply_tree_sort(ck_tree, ck_hdrs_map, ck_num_cols, c_id, rev, keep_warn_tags=False)
        for cid, ht, wpx, anc in [
            ("ck", "Cấu kiện", 180, "w"), ("ob", "Thanh cũ", 80, "e"), ("nb", "Thanh mới", 80, "e"),
            ("db", "Δ Thanh", 75, "e"), ("okg", "KL cũ (kg)", 95, "e"), ("nkg", "KL mới (kg)", 95, "e"),
            ("dkg", "Δ KL (kg)", 95, "e"), ("pct", "% Đổi", 70, "e"), ("st", "Trạng thái", 95, "center")
        ]:
            ck_hdrs_map[cid] = ht
            ck_tree.heading(cid, text=ht, command=lambda c=cid: _sort_ck(c)); ck_tree.column(cid, width=wpx, anchor=anc)
        ck_tree.tag_configure("inc", background="#FEF3C7", foreground="#92400E")
        ck_tree.tag_configure("dec", background="#DCFCE7", foreground="#166534")
        ck_sy = ttk.Scrollbar(t_ck, orient="vertical", command=ck_tree.yview)
        ck_tree.configure(yscrollcommand=ck_sy.set)
        ck_tree.grid(row=0, column=0, sticky="nsew"); ck_sy.grid(row=0, column=1, sticky="ns")

        dia_tree = ttk.Treeview(t_dia, columns=("dia", "ob", "nb", "db", "om", "nm", "okg", "nkg", "dkg"), show="headings")
        dia_hdrs_map = {}
        dia_sort_st = {"col": None, "rev": False}
        dia_num_cols = {"dia", "ob", "nb", "db", "om", "nm", "okg", "nkg", "dkg"}
        def _sort_dia(c_id):
            rev = (dia_sort_st["col"] == c_id and not dia_sort_st["rev"])
            dia_sort_st["col"], dia_sort_st["rev"] = c_id, rev
            self._apply_tree_sort(dia_tree, dia_hdrs_map, dia_num_cols, c_id, rev, keep_warn_tags=False)
        for cid, ht, wpx, anc in [
            ("dia", "Ø (mm)", 80, "center"), ("ob", "Thanh cũ", 85, "e"), ("nb", "Thanh mới", 85, "e"),
            ("db", "Δ Thanh", 80, "e"), ("om", "Dài cũ (m)", 95, "e"), ("nm", "Dài mới (m)", 95, "e"),
            ("okg", "KL cũ (kg)", 100, "e"), ("nkg", "KL mới (kg)", 100, "e"), ("dkg", "Δ KL (kg)", 100, "e")
        ]:
            dia_hdrs_map[cid] = ht
            dia_tree.heading(cid, text=ht, command=lambda c=cid: _sort_dia(c)); dia_tree.column(cid, width=wpx, anchor=anc)
        dia_sy = ttk.Scrollbar(t_dia, orient="vertical", command=dia_tree.yview)
        dia_tree.configure(yscrollcommand=dia_sy.set)
        dia_tree.grid(row=0, column=0, sticky="nsew"); dia_sy.grid(row=0, column=1, sticky="ns")

        def _run_compare():
            p_old = v_old.get().strip()
            p_new = v_new.get().strip()
            if not p_old or not os.path.exists(p_old):
                messagebox.showwarning("Thiếu Rev cũ", "Vui lòng chọn file Rev cũ hợp lệ.", parent=win)
                return
            try:
                old_c = self._load_any_source_components(p_old)
                if p_new == "[Bảng đang mở trên App]":
                    if not self._all_cad_components:
                        raise ValueError("Bảng hiện tại trên app đang trống.")
                    new_c = self._all_cad_components
                elif p_new and os.path.exists(p_new):
                    new_c = self._load_any_source_components(p_new)
                else:
                    raise ValueError("Vui lòng chọn file Rev mới hợp lệ hoặc dùng bảng hiện tại.")

                state_data["old_comps"] = old_c
                state_data["new_comps"] = new_c
                ck_rows, dia_rows = compare_rebar_revisions(old_c, new_c)

                for iid in ck_tree.get_children():
                    ck_tree.delete(iid)
                for iid in dia_tree.get_children():
                    dia_tree.delete(iid)

                for r in ck_rows:
                    tg = ("inc",) if r["diff_kg"] > 0.01 else (("dec",) if r["diff_kg"] < -0.01 else ())
                    ck_tree.insert("", "end", values=(
                        r["ck"], f"{r['old_bars']:,}", f"{r['new_bars']:,}", f"{r['diff_bars']:+,}",
                        f"{r['old_kg']:,.2f}", f"{r['new_kg']:,.2f}", f"{r['diff_kg']:+,.2f}",
                        f"{r['pct']:+.1f}%", r["status"]
                    ), tags=tg)

                for dr in dia_rows:
                    dia_tree.insert("", "end", values=(
                        f"Ø{dr['dia']}", f"{dr['old_bars']:,}", f"{dr['new_bars']:,}", f"{dr['diff_bars']:+,}",
                        f"{dr['old_m']:,.2f}", f"{dr['new_m']:,.2f}",
                        f"{dr['old_kg']:,.2f}", f"{dr['new_kg']:,.2f}", f"{dr['diff_kg']:+,.2f}"
                    ))

                tot_old = sum(r["old_kg"] for r in ck_rows)
                tot_new = sum(r["new_kg"] for r in ck_rows)
                tot_diff = tot_new - tot_old
                summary_lbl_var.set(f"Tổng KL cũ: {tot_old:,.2f} kg | Mới: {tot_new:,.2f} kg | Chênh lệch: {tot_diff:+,.2f} kg ({(tot_diff/tot_old*100 if tot_old else 0):+.1f}%)")
            except Exception as exc:
                messagebox.showerror("Lỗi so sánh Rev", str(exc), parent=win)

        def _export_compare():
            if not state_data["old_comps"] or not state_data["new_comps"]:
                _run_compare()
            if not state_data["old_comps"] or not state_data["new_comps"]:
                return
            out_p = filedialog.asksaveasfilename(
                parent=win, title="Lưu Báo cáo So sánh Rev (.xlsx)",
                defaultextension=".xlsx", initialfile="Bao_Cao_So_Sanh_Rev.xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
            if not out_p:
                return
            try:
                export_rev_comparison_xlsx(state_data["old_comps"], state_data["new_comps"], v_old.get(), v_new.get(), out_p)
                self.log(f"[So sánh Rev] Đã xuất báo cáo Excel: {out_p}")
                messagebox.showinfo("Hoàn tất", f"Đã xuất báo cáo so sánh Rev:\n{out_p}", parent=win)
            except Exception as exc:
                messagebox.showerror("Lỗi xuất Excel", str(exc), parent=win)

        tk.Button(
            act_f, text="📊 Xuất Excel So sánh", font=("Segoe UI", 9, "bold"),
            bg="#15803D", fg="white", padx=10, pady=4, relief="flat", cursor="hand2",
            command=_export_compare,
        ).pack(side="right", padx=(6, 0))
        tk.Button(
            act_f, text="⚖ Chạy so sánh", font=("Segoe UI", 9, "bold"),
            bg="#4F46E5", fg="white", padx=12, pady=4, relief="flat", cursor="hand2",
            command=_run_compare,
        ).pack(side="right")

    def load_cad_check_data(self, silent: bool = False):
        dxf_p = self.dxf_var.get().strip()
        dxf_list = [p.strip() for p in dxf_p.split(";") if p.strip() and os.path.exists(p.strip())]
        if not dxf_list:
            if not silent:
                messagebox.showwarning("Chưa có file CAD", "Vui lòng chọn file .DWG hoặc .DXF trước khi đọc.")
            return

        self._save_current_ai_prefs()
        mode_sh = "link_all" if self.link_sh_var.get() else "none"
        read_mode = self.read_mode_var.get()
        ks = _normalize_key_list(self.api_key_var.get().strip(), self.api_keys_list)
        api_k = ks[0] if ks else ""
        b_keys = ks[1:]
        mdl = self.ai_model_var.get().strip() or "gemini-3.0-flash"
        t_lvl = self.thinking_level_var.get().strip() or "high"
        extra_p = self.extra_prompt_var.get().strip()
        fast_m = bool(self.fast_mode_var.get())

        mode_lbl = f"AI Online ({mdl})" if read_mode == "online" else "Offline CAD"
        self.log(f"[Đọc CAD - {mode_lbl}] Đang xử lý {len(dxf_list)} file bản vẽ...")

        def _read_worker():
            try:
                loaded = []
                for fp in dxf_list:
                    real_p = convert_dwg_to_dxf(fp, log_fn=self.log) if fp.lower().endswith(".dwg") else fp
                    comps = link_rebar_by_sh(parse_dxf_components(real_p), mode=mode_sh)
                    if read_mode == "online":
                        if api_k:
                            try:
                                comps, _, _, _ = ai_online_supplement_from_cad_texts(
                                    api_key=api_k,
                                    dxf_path=real_p,
                                    components=comps,
                                    extra_prompt=extra_p,
                                    fast_mode=fast_m,
                                    model=mdl,
                                    thinking_level=t_lvl,
                                    backup_keys=b_keys,
                                    log_fn=self.log,
                                )
                            except Exception as ai_exc:
                                self.log(f"[CẢNH BÁO AI ONLINE] {ai_exc} -> Giữ nguyên kết quả đọc CAD nội bộ.")
                        else:
                            self.log("[AI Online] Chưa có API Key -> Tự động đọc bằng Offline CAD (bấm '⚙ Phiên AI / Key' để nhập Key).")
                    if len(dxf_list) > 1:
                        stem = os.path.splitext(os.path.basename(fp))[0]
                        for c in comps:
                            c["disp_name"] = f"{c['disp_name']} [{stem}]"
                    loaded.extend(comps)

                def _done():
                    self._all_cad_components = loaded
                    self._update_dia_combobox()
                    self.refresh_cad_check_views()
                    r_cnt = sum(len(c.get("items", [])) for c in loaded)
                    w_cnt = len(self._warnings_map)
                    self.log(f"[Check CAD] Đã nạp {len(loaded)} cấu kiện ({r_cnt} dòng, {w_cnt} dòng có cảnh báo) lên bảng 2 tab.")
                self.root.after(0, _done)
            except Exception as exc:
                self.log(f"[LỖI ĐỌC CAD] {exc}")
                if not silent:
                    self.root.after(0, lambda e=exc: messagebox.showerror("Lỗi đọc CAD", str(e)))

        threading.Thread(target=_read_worker, daemon=True).start()

    def _apply_ai_fixes(self, selected_fixes, row_lookup):
        applied = 0
        delete_refs = []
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
                field = str(fx.get("field", "")).strip()
                new_val = fx.get("new_value")
                it = items[i_idx]
                try:
                    if field == "disp_name" and new_val:
                        comp["disp_name"] = str(new_val).strip()
                        comp["beam_code"] = comp["disp_name"].split("(")[0].strip()
                        applied += 1
                    elif field == "sl_ck":
                        comp["sl"] = max(1, int(new_val))
                        applied += 1
                    elif field == "sh":
                        it["sh"] = str(new_val).strip()
                        applied += 1
                    elif field == "dia":
                        it["dia"] = int(new_val)
                        applied += 1
                    elif field == "L":
                        it["L"] = int(new_val)
                        if it.get("stype") == "straight":
                            it["dims"] = {"F": it["L"]}
                        applied += 1
                    elif field == "cnt_per_ck":
                        it["cnt_per_ck"] = max(1, int(new_val))
                        applied += 1
                    elif field == "note":
                        it["note"] = str(new_val).strip()
                        applied += 1
                except Exception:
                    continue

        for c_idx, i_idx in sorted(set(delete_refs), reverse=True):
            if 0 <= c_idx < len(self._all_cad_components):
                items = self._all_cad_components[c_idx].get("items", [])
                if 0 <= i_idx < len(items):
                    items.pop(i_idx)
                    applied += 1

        self._all_cad_components = [c for c in self._all_cad_components if c.get("items")]
        self._update_dia_combobox()
        self.refresh_cad_check_views()
        self.log(f"[AI Áp dụng 1 chạm] Đã áp dụng thành công {applied} gợi ý chỉnh sửa lên bảng!")
        return applied

    def _show_ai_report_window(self, report_text: str, model_name: str, fixes=None, row_lookup=None):
        fixes = fixes or []
        row_lookup = row_lookup or {}
        win = tk.Toplevel(self.root)
        win.title(f"Báo cáo AI Soát lỗi bảng ({model_name})")
        win.geometry("820x580")

        top_f = tk.Frame(win, padx=10, pady=8)
        top_f.pack(fill="both", expand=True)
        top_f.columnconfigure(0, weight=1)
        top_f.rowconfigure(0, weight=3)

        txt = tk.Text(top_f, font=("Segoe UI", 10), wrap="word", padx=10, pady=8, bg="#FFFFFF", fg="#0F172A")
        sy = ttk.Scrollbar(top_f, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sy.set)
        txt.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        txt.insert("1.0", report_text or "Không có phản hồi.")
        txt.configure(state="disabled")

        if fixes:
            top_f.rowconfigure(2, weight=2)
            tk.Label(
                top_f,
                text=f"✨ Gợi ý chỉnh sửa tự động từ AI ({len(fixes)} mục — nháy vào dòng để bật/tắt ☑ rồi bấm Áp dụng):",
                font=("Segoe UI", 9, "bold"), fg="#1B365D",
            ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 4))

            fx_tree = ttk.Treeview(top_f, columns=("sel", "rid", "act", "fld", "val", "reason"), show="headings", height=6)
            for cid, ht, wpx, anc in [
                ("sel", "Chọn", 48, "center"), ("rid", "Mã dòng", 65, "center"),
                ("act", "Hành động", 78, "center"), ("fld", "Trường", 85, "center"),
                ("val", "Giá trị mới", 110, "w"), ("reason", "Lý do đề xuất", 360, "w")
            ]:
                fx_tree.heading(cid, text=ht); fx_tree.column(cid, width=wpx, anchor=anc)
            fx_sy = ttk.Scrollbar(top_f, orient="vertical", command=fx_tree.yview)
            fx_tree.configure(yscrollcommand=fx_sy.set)
            fx_tree.grid(row=2, column=0, sticky="nsew")
            fx_sy.grid(row=2, column=1, sticky="ns")

            checked_map = {}
            for idx_f, fx in enumerate(fixes):
                iid = fx_tree.insert("", "end", values=(
                    "☑", fx.get("row_id", ""), fx.get("action", ""),
                    fx.get("field", "-"), fx.get("new_value", "-"), fx.get("reason", "")
                ))
                checked_map[iid] = [True, fx]

            def _toggle_fix(_e):
                sel_i = fx_tree.selection()
                if not sel_i:
                    return
                iid = sel_i[0]
                if iid in checked_map:
                    checked_map[iid][0] = not checked_map[iid][0]
                    vals = list(fx_tree.item(iid, "values"))
                    vals[0] = "☑" if checked_map[iid][0] else "☐"
                    fx_tree.item(iid, values=vals)

            fx_tree.bind("<ButtonRelease-1>", _toggle_fix)

            b_bar = tk.Frame(top_f)
            b_bar.grid(row=3, column=0, columnspan=2, sticky="e", pady=(8, 0))

            def _do_apply():
                chosen = [pair[1] for pair in checked_map.values() if pair[0]]
                if not chosen:
                    messagebox.showinfo("Chưa chọn gợi ý", "Hãy tích chọn ít nhất 1 gợi ý để áp dụng.", parent=win)
                    return
                cnt_ok = self._apply_ai_fixes(chosen, row_lookup)
                messagebox.showinfo("Đã áp dụng", f"Đã áp dụng {cnt_ok} chỉnh sửa từ AI lên bảng!", parent=win)
                win.destroy()

            tk.Button(
                b_bar, text="✅ Áp dụng gợi ý đã chọn lên bảng", font=("Segoe UI", 9, "bold"),
                bg="#15803D", fg="white", padx=14, pady=5, relief="flat", cursor="hand2",
                command=_do_apply,
            ).pack(side="left", padx=(0, 6))
            tk.Button(
                b_bar, text="Đóng", font=("Segoe UI", 9),
                bg="#E2E8F0", fg="#0F172A", padx=12, pady=5, relief="flat", cursor="hand2",
                command=win.destroy,
            ).pack(side="left")

    def online_key_action(self):
        self._save_current_ai_prefs()
        ks = _normalize_key_list(self.api_key_var.get().strip(), self.api_keys_list)
        if not ks:
            messagebox.showwarning("Chưa có API Key", "Vui lòng bấm nút '⚙ Phiên AI / Key' để nhập Gemini API Key trước khi soát lỗi Online.")
            self.open_ai_config_dialog()
            return

        dxf_p = self.dxf_var.get().strip()
        dxf_list = [p.strip() for p in dxf_p.split(";") if p.strip() and os.path.exists(p.strip())]
        comps_ready = self._all_cad_components
        if not comps_ready and not dxf_list:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng chọn file CAD (.dwg / .dxf) hoặc nạp dữ liệu vào bảng trước.")
            return

        mdl = self.ai_model_var.get().strip() or "gemini-3.0-flash"
        t_lvl = self.thinking_level_var.get().strip() or "high"
        extra_p = self.extra_prompt_var.get().strip()
        fast_m = bool(self.fast_mode_var.get())

        self.ai_audit_btn.configure(state="disabled")
        self.log(f"[AI Soát lỗi] Đang gửi bảng sang {mdl} ({len(ks)} key dự phòng, mức={t_lvl})...")

        def _online_worker():
            try:
                if comps_ready:
                    src_p = dxf_list[0] if dxf_list else "Bang_Thong_Ke_CAD.dxf"
                    report, fixes, r_lookup = analyze_dxf_online_with_key(
                        api_key=ks[0], dxf_path=src_p, components=comps_ready,
                        extra_prompt=extra_p, fast_mode=fast_m, model=mdl,
                        thinking_level=t_lvl, backup_keys=ks[1:], log_fn=self.log
                    )
                else:
                    real_p = convert_dwg_to_dxf(dxf_list[0], log_fn=self.log) if dxf_list[0].lower().endswith(".dwg") else dxf_list[0]
                    comps = link_rebar_by_sh(parse_dxf_components(real_p), mode=("link_all" if self.link_sh_var.get() else "none"))
                    report, fixes, r_lookup = analyze_dxf_online_with_key(
                        api_key=ks[0], dxf_path=real_p, components=comps,
                        extra_prompt=extra_p, fast_mode=fast_m, model=mdl,
                        thinking_level=t_lvl, backup_keys=ks[1:], log_fn=self.log
                    )
                if report or fixes:
                    self.root.after(0, lambda r=report, m=mdl, f=fixes, rl=r_lookup: self._show_ai_report_window(r, m, f, rl))
            except Exception as exc:
                self.log(f"[LỖI AI SOÁT LỖI] {exc}")
                self.root.after(0, lambda e=exc: messagebox.showerror("Lỗi AI Online", str(e)))
            finally:
                def _sync_after():
                    latest_cfg = load_ai_config()
                    if latest_cfg.get("model"):
                        self.ai_model_var.set(latest_cfg["model"])
                    if latest_cfg.get("models_cache"):
                        self.models_cache = list(latest_cfg["models_cache"])
                    self._refresh_ai_status_badge()
                    self.ai_audit_btn.configure(state="normal")
                self.root.after(0, _sync_after)

        threading.Thread(target=_online_worker, daemon=True).start()

    def start_export(self, filtered_only: bool = False):
        dxf_p = self.dxf_var.get().strip()
        out_p = self.out_var.get().strip()
        dxf_list = [p.strip() for p in dxf_p.split(";") if p.strip()]

        if not out_p:
            messagebox.showwarning("Thiếu đường dẫn lưu", "Vui lòng chọn nơi lưu file .XLSX.")
            return
        try:
            stock_mm = int(self.stock_var.get().strip())
            reuse_mm = int(self.reuse_var.get().strip())
        except ValueError:
            messagebox.showerror("Sai tham số", "Chiều dài cây gốc và ngưỡng tận dụng phải là số nguyên (mm).")
            return

        ordered_rows_exp = None
        if self._all_cad_components:
            ordered_rows_exp = self._build_ordered_rows_for_export(filtered_only=filtered_only)
            if not ordered_rows_exp:
                messagebox.showwarning("Không có dòng lọc", "Bộ lọc hiện tại không có dòng nào để xuất.")
                return
            if self._det_sort_state.get("col"):
                col_lbl = self._det_col_headers.get(self._det_sort_state["col"], self._det_sort_state["col"])
                dir_lbl = "Giảm dần ▼" if self._det_sort_state.get("rev") else "Tăng dần ▲"
                self.log(f"[Xuất Excel] Giữ nguyên đúng thứ tự từng dòng đang sort theo '{col_lbl}' ({dir_lbl}).")
        elif not dxf_list or not all(os.path.exists(p) for p in dxf_list):
            messagebox.showwarning("Thiếu file bản vẽ", "Vui lòng chọn file bản vẽ .DWG / .DXF hợp lệ hoặc mở file JSON / Excel.")
            return

        src_lbl = dxf_list[0] if dxf_list else os.path.basename(out_p)
        sep_coil = bool(self.separate_coil_var.get())
        sp_mode = self._get_splice_mode_code()
        self.run_btn.configure(state="disabled")
        self.export_filtered_btn.configure(state="disabled")
        threading.Thread(
            target=self._worker,
            args=(dxf_list, out_p, stock_mm, reuse_mm, self.link_sh_var.get(), sep_coil, sp_mode, ordered_rows_exp, src_lbl),
            daemon=True,
        ).start()

    def _worker(self, dxf_list, out_p, stock_mm, reuse_mm, link_sh=True, sep_coil=True, sp_mode="lap_40d", ordered_rows_exp=None, src_lbl=""):
        try:
            if ordered_rows_exp is not None:
                export_components_to_workbook(
                    components=None,
                    source_label=src_lbl,
                    out_xlsx_path=out_p,
                    stock_mm=stock_mm,
                    reuse_min_mm=reuse_mm,
                    separate_coil=sep_coil,
                    coil_waste_pct=1.5,
                    splice_mode=sp_mode,
                    ordered_rows=ordered_rows_exp,
                    log_fn=self.log,
                )
            else:
                if isinstance(dxf_list, str):
                    dxf_list = [p.strip() for p in dxf_list.split(";") if p.strip()]
                export_multiple_dxf_workbook(
                    dxf_list,
                    out_p,
                    stock_mm=stock_mm,
                    reuse_min_mm=reuse_mm,
                    link_mode=("link_all" if link_sh else "none"),
                    separate_coil=sep_coil,
                    coil_waste_pct=1.5,
                    splice_mode=sp_mode,
                    log_fn=self.log,
                )
            self.root.after(0, lambda: messagebox.showinfo("Hoàn tất", f"Đã xuất file Excel thành công:\n{out_p}"))
        except Exception as exc:
            self.log(f"[LỖI] {exc}")
            self.root.after(0, lambda e=exc: messagebox.showerror("Lỗi xử lý", str(e)))
        finally:
            self.root.after(0, lambda: self.run_btn.configure(state="normal"))
            self.root.after(0, lambda: self.export_filtered_btn.configure(state="normal"))


if __name__ == "__main__":
    if len(sys.argv) >= 2:
        in_dxf = sys.argv[1]
        out_xlsx = sys.argv[2] if len(sys.argv) >= 3 else f"Thong_ke_thep_{os.path.splitext(os.path.basename(in_dxf))[0]}.xlsx"
        export_rebar_workbook(in_dxf, out_xlsx)
    else:
        root = tk.Tk()
        app = RebarApp(root)
        root.mainloop()
