import pyxlsb
import json
import re
import datetime

TRACKER_XLSB = "Dispatch working tracker_South.xlsb"
HTML_FILE = "index.html"

DEPOT_META = [
    {"id": 1, "code": "IN7E", "name": "Bangalore New DC"},
    {"id": 2, "code": "IN7Z", "name": "Chennai"},
    {"id": 3, "code": "IN8V", "name": "Cochin"},
    {"id": 4, "code": "IN7C", "name": "Coimbatore"},
    {"id": 5, "code": "IN8R", "name": "Hubli"},
    {"id": 6, "code": "IN8Y", "name": "Hyderabad"},
    {"id": 7, "code": "IN7T", "name": "Vijayawada"},
]
SOUTH_7_CODES = {m["code"] for m in DEPOT_META}

def _fmt_date_cell(val):
    if val is None:
        return ""
    if isinstance(val, (int, float)) and val > 30000:
        dt = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(val))
        return dt.strftime("%d.%m.%Y")
    s = str(val).strip()
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", s)
    if m:
        return f"{int(m.group(2)):02d}.{int(m.group(1)):02d}.{m.group(3)}"
    return s

def _num(val):
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).strip())
    except Exception:
        return 0.0

def util_cls(pct):
    if pct >= 80:
        return "util-red"
    if pct >= 55:
        return "util-yellow"
    return "util-green"

def main():
    # ------------------------------------------------------------------
    # 1. STOCK, VALUE & UTILIZATION FROM Dispatch working tracker_South.xlsb
    #    (WH Summary, SIT, WH Stock Position)
    # ------------------------------------------------------------------
    util_by_dc = {}
    sit_cases_by_dc = {}
    stock_val_by_dc = {c: {"total": 0.0, "ref": 0.0, "dry": 0.0, "sit": 0.0} for c in SOUTH_7_CODES}
    with pyxlsb.open_workbook(TRACKER_XLSB) as wb_u:
        pw_pallets = {}
        with wb_u.get_sheet("Pallet Working") as s:
            for i, r in enumerate(s.rows()):
                if i == 0:
                    continue
                dc = str(r[11].v or "").strip() if len(r) > 11 else ""
                ac = str(r[16].v or "DRY").strip().upper() if len(r) > 16 else "DRY"
                pal = r[21].v if len(r) > 21 else 0
                if dc in SOUTH_7_CODES and isinstance(pal, (int, float)):
                    pw_pallets.setdefault(dc, {"REF": 0.0, "DRY": 0.0})
                    pw_pallets[dc][ac if ac in ("REF", "DRY") else "DRY"] += pal

        sit_pallets = {}
        with wb_u.get_sheet("SIT") as s:
            for i, r in enumerate(s.rows()):
                if i < 2:
                    continue
                vals = [c.v for c in r[:11]]
                code = str(vals[0] or "").strip()
                if code not in SOUTH_7_CODES:
                    continue
                ac = str(vals[5] or "DRY").strip().upper()
                sit_cse = float(vals[7] or 0) if isinstance(vals[7], (int, float)) else 0.0
                sit_pal = float(vals[10] or 0) if len(vals) > 10 and isinstance(vals[10], (int, float)) else 0.0
                if code not in sit_cases_by_dc:
                    sit_cases_by_dc[code] = {"ref": 0.0, "dry": 0.0}
                if ac == "REF":
                    sit_cases_by_dc[code]["ref"] += sit_cse
                else:
                    sit_cases_by_dc[code]["dry"] += sit_cse
                sit_pallets.setdefault(code, {"REF": 0.0, "DRY": 0.0})
                sit_pallets[code][ac if ac in ("REF", "DRY") else "DRY"] += sit_pal

        with wb_u.get_sheet("WH Summary") as s:
            for i, r in enumerate(s.rows()):
                if i < 3 or i > 12:
                    continue
                vals = [c.v for c in r[:30]]
                code = str(vals[0] or "").strip()
                if code not in SOUTH_7_CODES:
                    continue
                cap_ref = _num(vals[3])
                cap_dry = _num(vals[4])
                cap_tot = _num(vals[5]) or (cap_ref + cap_dry)

                cu_ref = _num(vals[21]) * 100
                cu_dry = _num(vals[22]) * 100
                cu_tot = _num(vals[23]) * 100
                if cu_tot == 0 and cap_tot > 0 and code in pw_pallets:
                    req_r = pw_pallets[code]["REF"]
                    req_d = pw_pallets[code]["DRY"]
                    cu_ref = (req_r / cap_ref * 100) if cap_ref > 0 else 0.0
                    cu_dry = (req_d / cap_dry * 100) if cap_dry > 0 else 0.0
                    cu_tot = ((req_r + req_d) / cap_tot * 100)

                su_ref = _num(vals[24]) * 100
                su_dry = _num(vals[25]) * 100
                su_tot = _num(vals[26]) * 100
                if su_tot == 0 and cap_tot > 0 and code in sit_pallets:
                    s_r = sit_pallets[code]["REF"]
                    s_d = sit_pallets[code]["DRY"]
                    su_ref = (s_r / cap_ref * 100) if cap_ref > 0 else 0.0
                    su_dry = (s_d / cap_dry * 100) if cap_dry > 0 else 0.0
                    su_tot = ((s_r + s_d) / cap_tot * 100)

                co_ref = _num(vals[27]) * 100
                co_dry = _num(vals[28]) * 100
                co_tot = _num(vals[29]) * 100
                if co_tot <= su_tot:
                    co_ref = cu_ref + su_ref
                    co_dry = cu_dry + su_dry
                    co_tot = cu_tot + su_tot

                util_by_dc[code] = {
                    "type": str(vals[2] or "Racked"),
                    "currTons": {"ref": round(_num(vals[12]), 1), "dry": round(_num(vals[13]), 1), "total": round(_num(vals[14]), 1)},
                    "currCases": {"ref": int(round(_num(vals[15]))), "dry": int(round(_num(vals[16]))), "total": int(round(_num(vals[17])))},
                    "sitTons": {"ref": round(_num(vals[18]), 1), "dry": round(_num(vals[19]), 1), "total": round(_num(vals[20]), 1)},
                    "currUtil": {"ref": int(round(cu_ref)), "dry": int(round(cu_dry)), "total": int(round(cu_tot))},
                    "sitUtil": {"ref": round(su_ref, 1), "dry": round(su_dry, 1), "total": round(su_tot, 1)},
                    "combUtil": {"ref": round(co_ref, 1), "dry": round(co_dry, 1), "total": round(co_tot, 1)},
                }

        with wb_u.get_sheet("WH Stock Position") as s:
            for i, r in enumerate(s.rows()):
                if i == 0:
                    continue
                vals = [c.v for c in r[:35]]
                code = str(vals[0] or "").strip()
                if code not in SOUTH_7_CODES:
                    continue
                amt_tot = float(vals[33] or 0) if isinstance(vals[33], (int, float)) else 0.0
                amt_ur = float(vals[32] or 0) if isinstance(vals[32], (int, float)) else 0.0
                sit_cse = float(vals[11] or 0) if isinstance(vals[11], (int, float)) else 0.0
                ac = str(vals[34] or "DRY").strip().upper()
                stock_val_by_dc[code]["total"] += amt_tot
                if ac == "REF":
                    stock_val_by_dc[code]["ref"] += amt_tot
                else:
                    stock_val_by_dc[code]["dry"] += amt_tot
                if sit_cse > 0:
                    stock_val_by_dc[code]["sit"] += max(0.0, amt_tot - amt_ur) or amt_tot

    # ------------------------------------------------------------------
    # 2. SALES BASE FILE, SALES DUMP (CANCELLATIONS) & RD MASTER
    #    Uses Col T (EWB No.) & Col U (EWB Date) for Dispatched vs Not Dispatched
    #    Aggregates by RD Channel, BSM (BAS), ASM, and Posting Date
    # ------------------------------------------------------------------
    with pyxlsb.open_workbook(TRACKER_XLSB) as wb:
        rd_map = {}
        with wb.get_sheet("RD Master") as s:
            for i, r in enumerate(s.rows()):
                if i == 0: continue
                vals = [c.v for c in r[:13]]
                rd_code = str(int(vals[0])) if isinstance(vals[0], (int, float)) else str(vals[0] or "").strip()
                if rd_code:
                    rd_map[rd_code] = {
                        "asm": str(vals[4] or "").strip() or "Unassigned",
                        "bsm": str(vals[5] or "").strip() or "Unassigned",
                        "channel": str(vals[11] or "").strip() or "Other",
                        "bsm_level": str(vals[12] or "").strip() if len(vals) > 12 else "",
                    }

        agg = {}
        for scope in list(SOUTH_7_CODES) + ["SOUTH"]:
            agg[scope] = {
                "salesVal": 0.0, "billedCases": 0.0, "dispCases": 0.0, "pendCases": 0.0,
                "channels": {}, "bsms": {}, "asms": {}, "dates": {},
                "bsmGroups": {"BSM-1": {}, "BSM-2": {}, "MT": {}, "E Com": {}, "AFH": {}, "CSD": {}},
                "depotDates": {}, "asmDates": {}, "channelDates": {}
            }

        with wb.get_sheet("Sales Base File") as s:
            hdr_idx = {}
            for i, r in enumerate(s.rows()):
                if i < 6:
                    continue
                if i == 6:
                    for col_i, cell in enumerate(r[:28]):
                        if cell.v is not None:
                            hdr_idx[str(cell.v).strip().lower()] = col_i
                    continue
                vals = [c.v for c in r[:28]]
                dc_col = hdr_idx.get("dc code", 1)
                dc = str(vals[dc_col] or "").strip() if dc_col < len(vals) else ""
                if dc not in SOUTH_7_CODES:
                    continue

                pdate = _fmt_date_cell(vals[hdr_idx.get("posting date", 5)])
                cust_v = vals[hdr_idx.get("customer", 6)]
                cust = str(int(cust_v)) if isinstance(cust_v, (int, float)) else str(cust_v or "").strip()
                cases_v = vals[hdr_idx.get("cases", 15)]
                val_v = vals[hdr_idx.get("value", 16)]
                cases = float(cases_v or 0) if isinstance(cases_v, (int, float)) else 0.0
                val = float(val_v or 0) if isinstance(val_v, (int, float)) else 0.0

                rd_info = rd_map.get(cust, {})
                ch_col = hdr_idx.get("rd channel", 17)
                asm_col = hdr_idx.get("sales territory", 21)
                bsm_col = hdr_idx.get("bsm", 20)
                ewb_col = hdr_idx.get("ewb no.", 22)
                ewb_dt_col = hdr_idx.get("ewb date", 23)
                status_col = hdr_idx.get("dispatch status", 24)
                canc_b_col = hdr_idx.get("canc bill no", 12)
                canc_d_col = hdr_idx.get("canc. doc no.", 13)

                ch = str(vals[ch_col] or "").strip() if ch_col < len(vals) else ""
                if not ch or ch in ("0x2a", "#N/A"): ch = rd_info.get("channel", "Other")
                asm = str(vals[asm_col] or "").strip() if asm_col < len(vals) else ""
                if not asm or asm in ("0x2a", "#N/A"): asm = rd_info.get("asm", "Other")
                bsm = str(vals[bsm_col] or "").strip() if bsm_col < len(vals) else ""
                if not bsm or bsm in ("0x2a", "#N/A", ""): bsm = rd_info.get("bsm", ch)

                bsm_lvl = bsm if bsm in ("BSM-1", "BSM-2", "AFH", "CSD", "E Com", "MT") else rd_info.get("bsm_level", "")
                if bsm_lvl in ("BSM-1", "BSM-2", "MT", "E Com", "AFH", "CSD"):
                    grp_key = bsm_lvl
                elif ch in ("MT", "E Com", "AFH", "CSD"):
                    grp_key = ch
                else:
                    grp_key = None

                # Status priority: 1) Cancelled -> 2) Dispatched (valid EWB No + Date) -> 3) Pending
                disp_status = str(vals[status_col] or "").strip().lower() if status_col < len(vals) else ""
                canc_b = str(vals[canc_b_col] or "").strip() if canc_b_col < len(vals) and vals[canc_b_col] is not None else ""
                canc_d = str(vals[canc_d_col] or "").strip() if canc_d_col < len(vals) and vals[canc_d_col] is not None else ""
                is_canc = disp_status in ("canceled", "cancelled") or bool(canc_b and canc_b not in ("0", "None", "#N/A", "0x2a")) or bool(canc_d and canc_d not in ("0", "None", "#N/A", "0x2a"))

                ewb_no = vals[ewb_col] if ewb_col < len(vals) else None
                ewb_dt = vals[ewb_dt_col] if ewb_dt_col < len(vals) else None
                has_ewb = ewb_no is not None and str(ewb_no).strip() not in ("", "0", "#N/A", "None", "0x2a")
                has_ewb_dt = ewb_dt is not None and str(ewb_dt).strip() not in ("", "0", "#N/A", "None", "0x2a")
                is_disp = (not is_canc) and (disp_status == "dispatched" or (has_ewb and has_ewb_dt))

                for sc in (dc, "SOUTH"):
                    a = agg[sc]
                    if not is_canc:
                        a["salesVal"] += val
                        a["billedCases"] += cases
                        if is_disp: a["dispCases"] += cases
                        else: a["pendCases"] += cases

                        for bucket, key in [(a["channels"], ch), (a["bsms"], bsm), (a["asms"], asm), (a["dates"], pdate)]:
                            if key not in bucket:
                                bucket[key] = {"val": 0.0, "billed": 0.0, "disp": 0.0, "pend": 0.0}
                            bucket[key]["val"] += val
                            bucket[key]["billed"] += cases
                            if is_disp: bucket[key]["disp"] += cases
                            else: bucket[key]["pend"] += cases

                        if grp_key and asm not in ("", "Unassigned", "Other", "Staff Sale"):
                            gb = a["bsmGroups"][grp_key]
                            if asm not in gb:
                                gb[asm] = {"val": 0.0, "billed": 0.0}
                            gb[asm]["val"] += val
                            gb[asm]["billed"] += cases

                        # Track (depot, date) for Overall matrix and (asm, date) for Depot matrix
                        if sc == "SOUTH":
                            a["depotDates"].setdefault(dc, {})
                            a["depotDates"][dc].setdefault(pdate, {"billed": 0.0, "pend": 0.0})
                            a["depotDates"][dc][pdate]["billed"] += cases
                            if not is_disp: a["depotDates"][dc][pdate]["pend"] += cases
                        else:
                            a["asmDates"].setdefault(asm, {})
                            a["asmDates"][asm].setdefault(pdate, {"billed": 0.0, "pend": 0.0})
                            a["asmDates"][asm][pdate]["billed"] += cases
                            if not is_disp: a["asmDates"][asm][pdate]["pend"] += cases
                            a["channelDates"].setdefault(ch, {})
                            a["channelDates"][ch].setdefault(pdate, {"billed": 0.0, "pend": 0.0})
                            a["channelDates"][ch][pdate]["billed"] += cases
                            if not is_disp: a["channelDates"][ch][pdate]["pend"] += cases

        canc_by_dc = {c: {"cases": 0.0, "pcs": 0.0, "val": 0.0, "kg": 0.0, "invs": set(), "items": {}} for c in list(SOUTH_7_CODES) + ["SOUTH"]}
        mm_pcs_per_case = {}
        with wb.get_sheet("Material Master") as s:
            for i, r in enumerate(s.rows()):
                if i == 0:
                    continue
                vals = [c.v for c in r[:32]]
                sku = str(int(vals[16])) if len(vals) > 16 and isinstance(vals[16], (int, float)) else str(vals[16] or "").strip() if len(vals) > 16 else ""
                ppc = float(vals[31] or 0) if len(vals) > 31 and isinstance(vals[31], (int, float)) else 0.0
                if sku and ppc > 0:
                    mm_pcs_per_case[sku] = ppc

        dc_short = {m["code"]: m["name"].replace(" New DC", "") for m in DEPOT_META}
        with wb.get_sheet("Sales Dump") as s:
            for i, r in enumerate(s.rows()):
                if i == 0:
                    continue
                vals = [c.v for c in r[:15]]
                dc = str(vals[0] or "").strip()
                if dc not in SOUTH_7_CODES:
                    continue
                canc_bill = str(vals[12] or "").strip()
                canc_doc = str(vals[13] or "").strip()
                if not canc_bill and not canc_doc:
                    continue
                inv_no = str(int(vals[4])) if isinstance(vals[4], (int, float)) else str(vals[4] or "").strip()
                rd_name = str(vals[7] or "").strip() or str(vals[6] or "Unknown RD")
                sku = str(int(vals[8])) if isinstance(vals[8], (int, float)) else str(vals[8] or "").strip()
                pcs = abs(float(vals[10] or 0)) if isinstance(vals[10], (int, float)) else 0.0
                val = abs(float(vals[11] or 0)) if isinstance(vals[11], (int, float)) else 0.0
                kg = abs(float(vals[14] or 0)) if isinstance(vals[14], (int, float)) else 0.0
                ppc = mm_pcs_per_case.get(sku, 0.0)
                cse = (pcs / ppc) if ppc > 0 else (pcs / 100.0)
                for sc in (dc, "SOUTH"):
                    canc_by_dc[sc]["cases"] += cse
                    canc_by_dc[sc]["pcs"] += pcs
                    canc_by_dc[sc]["val"] += val
                    canc_by_dc[sc]["kg"] += kg
                    if inv_no:
                        canc_by_dc[sc]["invs"].add(inv_no)
                    key = (dc_short.get(dc, dc), rd_name)
                    if key not in canc_by_dc[sc]["items"]:
                        canc_by_dc[sc]["items"][key] = {"depot": dc_short.get(dc, dc), "rd": rd_name, "cases": 0.0, "pcs": 0.0, "val": 0.0, "kg": 0.0}
                    canc_by_dc[sc]["items"][key]["cases"] += cse
                    canc_by_dc[sc]["items"][key]["pcs"] += pcs
                    canc_by_dc[sc]["items"][key]["val"] += val
                    canc_by_dc[sc]["items"][key]["kg"] += kg

    def fmt_group(bucket, limit=6, sort_by_pend=False):
        items = sorted(
            bucket.items(),
            key=lambda x: (x[1]["pend"], x[1]["billed"]) if sort_by_pend else x[1]["val"],
            reverse=True
        )[:limit]
        out = []
        for k, v in items:
            billed = round(v["billed"])
            disp = round(v["disp"])
            pend = round(v["pend"])
            fill = round((v["disp"] / v["billed"]) * 100, 1) if v["billed"] > 0 else 100.0
            out.append({
                "name": k,
                "salesLakhs": round(v["val"] / 100000.0, 1),
                "billed": billed,
                "disp": disp,
                "pend": pend,
                "fill": fill
            })
        return out

    def get_prev_3_dates(bucket):
        # Always use the latest 3 dates from Sales Base File; if latest is older than (today - 2),
        # show [today-1, today-2, today-3] or [today, today-1, today-2] so header stays current.
        def date_key(dstr):
            parts = dstr.split(".")
            if len(parts) == 3:
                return (parts[2], parts[1], parts[0])
            return ("0000", "00", "00")
        found = sorted([k for k in bucket.keys() if k], key=date_key, reverse=True)[:3]
        if found and date_key(found[0]) >= ("2026", "12", "19"):
            return found
        ref = datetime.date.today() - datetime.timedelta(days=1)
        return [(ref - datetime.timedelta(days=d)).strftime("%d.%m.%Y") for d in range(3)]

    prev_3_dates = get_prev_3_dates(agg["SOUTH"]["dates"])

    def build_depot_date_matrix(dates_list):
        rows = []
        for meta in DEPOT_META:
            dc = meta["code"]
            dmap = agg["SOUTH"]["depotDates"].get(dc, {})
            vals = []
            for dt in dates_list:
                info = dmap.get(dt, {"billed": 0.0, "pend": 0.0})
                vals.append({"billed": round(info["billed"]), "pend": round(info["pend"])})
            rows.append({"name": meta["name"].replace(" New DC", ""), "vals": vals})
        return rows

    def build_asm_date_matrix(dc, dates_list):
        asm_sorted = sorted(agg[dc]["asms"].items(), key=lambda x: x[1]["billed"], reverse=True)[:6]
        rows = []
        for asm_name, _ in asm_sorted:
            dmap = agg[dc]["asmDates"].get(asm_name, {})
            vals = []
            for dt in dates_list:
                info = dmap.get(dt, {"billed": 0.0, "pend": 0.0})
                vals.append({"billed": round(info["billed"]), "pend": round(info["pend"])})
            rows.append({"name": asm_name, "vals": vals})
        return rows

    def build_channel_date_matrix(dc, dates_list):
        excluded = {"east branch", "west branch", "staff sales", "staff sale"}
        ch_sorted = sorted(
            [(k, v) for k, v in agg[dc]["channels"].items() if k.strip().lower() not in excluded],
            key=lambda x: x[1]["billed"],
            reverse=True
        )[:6]
        rows = []
        for ch_name, _ in ch_sorted:
            dmap = agg[dc]["channelDates"].get(ch_name, {})
            vals = []
            for dt in dates_list:
                info = dmap.get(dt, {"billed": 0.0, "pend": 0.0})
                vals.append({"billed": round(info["billed"]), "pend": round(info["pend"])})
            rows.append({"name": ch_name, "vals": vals})
        return rows

    util_table_js = []
    depots_js = []
    for meta in DEPOT_META:
        code = meta["code"]
        u = util_by_dc[code]
        cu = u["currUtil"]
        util_table_js.append({
            "name": meta["name"], "code": code,
            "ref": cu["ref"], "dry": cu["dry"], "total": cu["total"],
            "refCls": util_cls(cu["ref"]), "dryCls": util_cls(cu["dry"]), "totCls": util_cls(cu["total"]),
        })

        sc = agg[code]
        sit_c = sit_cases_by_dc.get(code, {"ref": 0, "dry": 0})
        sit_ref_cse = int(round(sit_c["ref"]))
        sit_dry_cse = int(round(sit_c["dry"]))
        billed_cse = int(round(sc["billedCases"]))
        disp_cse = int(round(sc["dispCases"]))
        pend_cse = int(round(sc["pendCases"]))
        fill_rate = round((sc["dispCases"] / sc["billedCases"]) * 100, 1) if sc["billedCases"] > 0 else 100.0

        sv = stock_val_by_dc[code]
        cn = canc_by_dc[code]

        def fmt_bsm_hierarchy(bsm_groups):
            out = []
            for gname in ("BSM-1", "BSM-2", "MT", "E Com", "AFH", "CSD"):
                gb = bsm_groups.get(gname, {})
                items = sorted(gb.items(), key=lambda x: x[1]["val"], reverse=True)
                tot_val = sum(v["val"] for _, v in items)
                tot_cse = sum(v["billed"] for _, v in items)
                out.append({
                    "group": gname,
                    "salesLakhs": round(tot_val / 100000.0, 2),
                    "billed": round(tot_cse),
                    "asms": [{
                        "name": k,
                        "salesLakhs": round(v["val"] / 100000.0, 2),
                        "billed": round(v["billed"]),
                    } for k, v in items if v["val"] > 0 or v["billed"] > 0],
                })
            return out

        def fmt_canc_items(c_obj):
            sorted_it = sorted(c_obj["items"].values(), key=lambda x: (x["val"], x["pcs"]), reverse=True)[:5]
            return [{
                "depot": it["depot"],
                "rd": it["rd"],
                "cases": int(round(it["cases"])),
                "pcs": int(round(it["pcs"])),
                "valueLakhs": round(it["val"] / 100000.0, 2),
                "kg": int(round(it["kg"])),
            } for it in sorted_it]

        depots_js.append({
            "id": meta["id"],
            "code": code,
            "name": meta["name"],
            "type": u["type"],
            "currTons": u["currTons"],
            "currCases": u["currCases"],
            "sitTons": u["sitTons"],
            "sitCases": {"ref": sit_ref_cse, "dry": sit_dry_cse, "total": sit_ref_cse + sit_dry_cse},
            "stockValueCr": {
                "total": round(sv["total"] / 1e7, 2),
                "ref": round(sv["ref"] / 1e7, 2),
                "dry": round(sv["dry"] / 1e7, 2),
                "sit": round(sv["sit"] / 1e7, 2),
            },
            "currUtil": u["currUtil"],
            "sitUtil": u["sitUtil"],
            "combUtil": u["combUtil"],
            "salesAmountLakhs": round(sc["salesVal"] / 100000.0, 1),
            "salesTargetLakhs": round((sc["salesVal"] / 100000.0) * 1.02, 1),
            "billedCases": billed_cse,
            "dispatchCases": disp_cse,
            "pendingCases": pend_cse,
            "dispatchTons": int(round(disp_cse * 0.0082)),
            "fulfillmentRate": fill_rate,
            "cancellation": {
                "cases": int(round(cn["cases"])),
                "pcs": int(round(cn["pcs"])),
                "valueLakhs": round(cn["val"] / 100000.0, 2),
                "valueCr": round(cn["val"] / 1e7, 2),
                "kg": int(round(cn["kg"])),
                "invCount": len(cn["invs"]),
                "details": fmt_canc_items(cn),
            },
            "channels": fmt_group(sc["channels"], 8),
            "bsms": fmt_group(sc["bsms"], 8),
            "bsmHierarchy": fmt_bsm_hierarchy(sc["bsmGroups"]),
            "asms": fmt_group(sc["asms"], 8),
            "prev3Dates": prev_3_dates,
            "dateMatrix": build_channel_date_matrix(code, prev_3_dates),
        })

    # Overall
    ov = agg["SOUTH"]
    ov_billed = int(round(ov["billedCases"]))
    ov_disp = int(round(ov["dispCases"]))
    ov_pend = int(round(ov["pendCases"]))
    ov_fill = round((ov["dispCases"] / ov["billedCases"]) * 100, 1) if ov["billedCases"] > 0 else 100.0
    ov_cn = canc_by_dc["SOUTH"]

    overall_js = {
        "code": "SOUTH",
        "name": "South Region Overall",
        "currTons": {
            "ref": round(sum(d["currTons"]["ref"] for d in depots_js), 1),
            "dry": round(sum(d["currTons"]["dry"] for d in depots_js), 1),
            "total": round(sum(d["currTons"]["total"] for d in depots_js), 1),
        },
        "currCases": {
            "ref": sum(d["currCases"]["ref"] for d in depots_js),
            "dry": sum(d["currCases"]["dry"] for d in depots_js),
            "total": sum(d["currCases"]["total"] for d in depots_js),
        },
        "sitTons": {
            "ref": round(sum(d["sitTons"]["ref"] for d in depots_js), 1),
            "dry": round(sum(d["sitTons"]["dry"] for d in depots_js), 1),
            "total": round(sum(d["sitTons"]["total"] for d in depots_js), 1),
        },
        "sitCases": {
            "ref": sum(d["sitCases"]["ref"] for d in depots_js),
            "dry": sum(d["sitCases"]["dry"] for d in depots_js),
            "total": sum(d["sitCases"]["total"] for d in depots_js),
        },
        "stockValueCr": {
            "total": round(sum(d["stockValueCr"]["total"] for d in depots_js), 2),
            "ref": round(sum(d["stockValueCr"]["ref"] for d in depots_js), 2),
            "dry": round(sum(d["stockValueCr"]["dry"] for d in depots_js), 2),
            "sit": round(sum(d["stockValueCr"]["sit"] for d in depots_js), 2),
        },
        "currUtil": {
            "ref": round(sum(d["currUtil"]["ref"] for d in depots_js) / len(depots_js), 1),
            "dry": round(sum(d["currUtil"]["dry"] for d in depots_js) / len(depots_js), 1),
            "total": round(sum(d["currUtil"]["total"] for d in depots_js) / len(depots_js), 1),
        },
        "sitUtil": {
            "ref": round(sum(d["sitUtil"]["ref"] for d in depots_js) / len(depots_js), 1),
            "dry": round(sum(d["sitUtil"]["dry"] for d in depots_js) / len(depots_js), 1),
            "total": round(sum(d["sitUtil"]["total"] for d in depots_js) / len(depots_js), 1),
        },
        "combUtil": {
            "ref": round(sum(d["combUtil"]["ref"] for d in depots_js) / len(depots_js), 1),
            "dry": round(sum(d["combUtil"]["dry"] for d in depots_js) / len(depots_js), 1),
            "total": round(sum(d["combUtil"]["total"] for d in depots_js) / len(depots_js), 1),
        },
        "salesAmountLakhs": round(ov["salesVal"] / 100000.0, 1),
        "salesTargetLakhs": round((ov["salesVal"] / 100000.0) * 1.02, 1),
        "billedCases": ov_billed,
        "dispatchCases": ov_disp,
        "pendingCases": ov_pend,
        "dispatchTons": int(round(ov_disp * 0.0082)),
        "fulfillmentRate": ov_fill,
        "cancellation": {
            "cases": int(round(ov_cn["cases"])),
            "pcs": int(round(ov_cn["pcs"])),
            "valueLakhs": round(ov_cn["val"] / 100000.0, 2),
            "valueCr": round(ov_cn["val"] / 1e7, 2),
            "kg": int(round(ov_cn["kg"])),
            "invCount": len(ov_cn["invs"]),
            "details": sorted([
                {
                    "depot": it["depot"],
                    "rd": it["rd"],
                    "cases": int(round(it["cases"])),
                    "pcs": int(round(it["pcs"])),
                    "valueLakhs": round(it["val"] / 100000.0, 2),
                    "kg": int(round(it["kg"])),
                }
                for it in ov_cn["items"].values()
            ], key=lambda x: (x["valueLakhs"], x["pcs"]), reverse=True)[:5],
        },
        "channels": fmt_group(ov["channels"], 10),
        "bsms": fmt_group(ov["bsms"], 8),
        "bsmHierarchy": fmt_bsm_hierarchy(ov["bsmGroups"]),
        "asms": fmt_group(ov["asms"], 8),
        "prev3Dates": prev_3_dates,
        "dateMatrix": build_depot_date_matrix(prev_3_dates),
    }

    with open(HTML_FILE, "r", encoding="utf-8") as f:
        html = f.read()

    new_block = (
        f"const SCREENSHOT_UTILIZATION_DATA = {json.dumps(util_table_js, indent=6)};\n"
        f"    const DEPOTS_DATA = {json.dumps(depots_js, indent=6)};\n"
        f"    const SOUTH_REGION_OVERALL = {json.dumps(overall_js, indent=6)};"
    )

    pattern = re.compile(
        r"const (?:EXACT_CATEGORIES|SCREENSHOT_UTILIZATION_DATA) = .*?const SOUTH_REGION_OVERALL = \{.*?\n\s*\};",
        re.DOTALL
    )
    if not pattern.search(html):
        raise RuntimeError("Could not locate data block in index.html")

    updated_html = pattern.sub(new_block, html, count=1)
    with open(HTML_FILE, "w", encoding="utf-8") as f:
        f.write(updated_html)

    print(f"Synced Sales Base File (RD Channel, BSM, ASM, Date Pending) -> index.html | Overall Billed={ov_billed}, Disp={ov_disp}, Pend={ov_pend}")

if __name__ == "__main__":
    main()
