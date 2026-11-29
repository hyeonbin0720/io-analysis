import io
import json
import numpy as np
import openpyxl

SHEET_UNITS = {
    "A표_총거래표(생산자)": "백만원 (생산자가격 기준)",
    "A표_수입거래표(생산자)": "백만원 (생산자가격 기준)",
    "A표_국산거래표(생산자)": "백만원 (생산자가격 기준)",
    "총투입계수(A)": "무차원 계수 (총투입 1단위당 투입비중)",
    "수입투입계수(Am)": "무차원 계수 (총투입 1단위당 수입중간재 투입비중)",
    "국산투입계수(Ad)": "무차원 계수 (총투입 1단위당 국산중간재 투입비중)",
    "생산유발계수": "무차원 계수 (최종수요 1단위당 생산유발액)",
    "수입유발계수": "무차원 계수 (최종수요 1단위당 수입유발액)",
    "부가가치유발계수": "무차원 계수 (최종수요 1단위당 부가가치유발액)",
    "최종수요 항목별 생산유발액": "백만원 (구성비 %, 유발계수 무차원)",
    "최종수요 항목별 수입유발액": "백만원 (구성비 %, 유발계수 무차원)",
    "최종수요 항목별 부가가치유발액": "백만원 (구성비 %, 유발계수 무차원)",
}

STATE = {
    "wb_data": {},
    "sectors": [],
    "sector_index": {},
    "Ad": None,
    "Am": None,
    "leontief": None,
    "va_ratios": None,
    "imp_mult_col": None,
    "va_mult_col": None,
    "prod_mult_col": None,
    "forward_linkage": None,
    "backward_linkage": None,
}


def _clean_str(v):
    if v is None:
        return ""
    return str(v).replace("\n", " ").replace("\u3000", " ").strip()


def _to_float(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except (ValueError, TypeError):
        return 0.0


def load_workbook_bytes(file_bytes, label="선택 자료"):
    wb = openpyxl.load_workbook(io.BytesIO(bytes(file_bytes)), data_only=True, read_only=True)
    sheet_names = wb.sheetnames
    wb_data = {}

    for sname in sheet_names:
        ws = wb[sname]
        all_rows = list(ws.iter_rows(values_only=True))
        if len(all_rows) < 7:
            continue

        code_row = all_rows[4]
        name_row = all_rows[5]
        cols = []
        for c_idx in range(2, len(code_row)):
            c_code = _clean_str(code_row[c_idx])
            c_name = _clean_str(name_row[c_idx]) if c_idx < len(name_row) else ""
            if c_code or c_name:
                cols.append({"idx": c_idx, "code": c_code, "name": c_name or c_code})

        rows = []
        for r_idx in range(6, len(all_rows)):
            r = all_rows[r_idx]
            if not r or len(r) < 3:
                continue
            r_code = _clean_str(r[0])
            r_name = _clean_str(r[1])
            if not r_code and not r_name:
                continue
            vals = [_to_float(r[c["idx"]]) if c["idx"] < len(r) else 0.0 for c in cols]
            rows.append({
                "code": r_code,
                "name": r_name or r_code,
                "values": vals,
            })

        wb_data[sname] = {
            "unit": SHEET_UNITS.get(sname, "백만원 / 계수"),
            "cols": [{"code": c["code"], "name": c["name"]} for c in cols],
            "rows": rows,
        }

    wb.close()
    STATE["wb_data"] = wb_data

    # Extract core industry sectors from 국산거래표 or 총거래표 (rows before '9590')
    base_sheet = wb_data.get("A표_국산거래표(생산자)") or wb_data.get("A표_총거래표(생산자)")
    sectors = []
    for r in base_sheet["rows"]:
        if r["code"] == "9590" or r["name"] == "중간투입계":
            break
        sectors.append({"code": r["code"], "name": r["name"]})

    n = len(sectors)
    STATE["sectors"] = sectors
    STATE["sector_index"] = {s["code"]: i for i, s in enumerate(sectors)}

    # Build Ad, Am, and value-added ratio vectors directly from transaction tables & verify against official sheets
    tot_sheet = wb_data["A표_총거래표(생산자)"]
    dom_sheet = wb_data["A표_국산거래표(생산자)"]
    imp_sheet = wb_data["A표_수입거래표(생산자)"]

    # Find total input row (9790) and value added row (9690)
    tot_input_row = next(r for r in tot_sheet["rows"] if r["code"] == "9790")
    va_row = next(r for r in tot_sheet["rows"] if r["code"] == "9690")

    X = np.array(tot_input_row["values"][:n], dtype=float)
    V = np.array(va_row["values"][:n], dtype=float)

    Z_d = np.array([dom_sheet["rows"][i]["values"][:n] for i in range(n)], dtype=float)
    Z_m = np.array([imp_sheet["rows"][i]["values"][:n] for i in range(n)], dtype=float)

    X_safe = np.where(X == 0, 1.0, X)
    Ad = Z_d / X_safe
    Am = Z_m / X_safe
    va_ratios = V / X_safe

    I = np.eye(n)
    L_calc = np.linalg.inv(I - Ad)

    # Compare calculated Leontief inverse with official '생산유발계수' sheet
    prod_sheet = wb_data["생산유발계수"]
    L_off = np.array([prod_sheet["rows"][i]["values"][:n] for i in range(n)], dtype=float)
    max_diff = float(np.max(np.abs(L_calc - L_off)))

    # Official multipliers & linkage indices
    va_mult_sheet = wb_data["부가가치유발계수"]
    imp_mult_sheet = wb_data["수입유발계수"]

    prod_col_sum = np.sum(L_off, axis=0)
    va_col_sum = np.array([va_mult_sheet["rows"][i]["values"][:n] for i in range(n)], dtype=float).sum(axis=0)
    imp_col_sum = np.array([imp_mult_sheet["rows"][i]["values"][:n] for i in range(n)], dtype=float).sum(axis=0)

    # Influence (Backward linkage) & Sensitivity (Forward linkage)
    fl_row = next((r for r in prod_sheet["rows"] if r["code"] == "9801"), None)
    if fl_row:
        backward_linkage = np.array(fl_row["values"][:n], dtype=float)
    else:
        backward_linkage = prod_col_sum / np.mean(prod_col_sum)

    bl_col_idx = next((idx for idx, c in enumerate(prod_sheet["cols"]) if c["code"] == "9802"), None)
    if bl_col_idx is not None:
        forward_linkage = np.array([prod_sheet["rows"][i]["values"][bl_col_idx] for i in range(n)], dtype=float)
    else:
        row_sums = np.sum(L_off, axis=1)
        forward_linkage = row_sums / np.mean(row_sums)

    STATE["Ad"] = Ad
    STATE["Am"] = Am
    STATE["leontief"] = L_off
    STATE["va_ratios"] = va_ratios
    STATE["prod_mult_col"] = prod_col_sum
    STATE["va_mult_col"] = va_col_sum
    STATE["imp_mult_col"] = imp_col_sum
    STATE["backward_linkage"] = backward_linkage
    STATE["forward_linkage"] = forward_linkage

    linkage_table = []
    for i, s in enumerate(sectors):
        linkage_table.append({
            "code": s["code"],
            "name": s["name"],
            "prod_mult": float(prod_col_sum[i]),
            "va_mult": float(va_col_sum[i]),
            "imp_mult": float(imp_col_sum[i]),
            "backward": float(backward_linkage[i]),
            "forward": float(forward_linkage[i]),
        })

    verify_msg = (
        f"[검증 완료] 대상 자료: {label}\n"
        f"- 포함 시트 수: {len(wb_data)}개 ({', '.join(list(wb_data.keys())[:4])} 등)\n"
        f"- 분석 산업 부문 수: {n}개 부문\n"
        f"- 자체 산출 레온티에프 역행렬 (I - Ad)^(-1) vs 한국은행 공표 생산유발계수 최대 오차: {max_diff:.2e}\n"
        f"- 전산업 평균 생산유발계수: {float(np.mean(prod_col_sum)):.4f} | 평균 부가가치유발계수: {float(np.mean(va_col_sum)):.4f} | 평균 수입유발계수: {float(np.mean(imp_col_sum)):.4f}"
    )

    return json.dumps({
        "sheets": list(wb_data.keys()),
        "sectors": sectors,
        "linkage": linkage_table,
        "verify": verify_msg,
    }, ensure_ascii=False)


def get_sheet_meta(sheet_name):
    s = STATE["wb_data"][sheet_name]
    rows_meta = [{"idx": i, "code": r["code"], "name": r["name"]} for i, r in enumerate(s["rows"])]
    return json.dumps({
        "unit": s["unit"],
        "rows": rows_meta,
    }, ensure_ascii=False)


def get_row_detail(sheet_name, row_idx):
    s = STATE["wb_data"][sheet_name]
    row = s["rows"][int(row_idx)]
    cols = s["cols"]
    vals = row["values"]

    # Determine denominator for share (%) if applicable (e.g., 총수요계 9290 or 열합)
    denom = None
    for c, v in zip(cols, vals):
        if c["code"] in ("9290", "9090", "9190") and v != 0:
            if c["code"] == "9290":
                denom = v
                break
            elif denom is None:
                denom = v

    items = []
    for c, v in zip(cols, vals):
        share = (v / denom * 100.0) if (denom and denom != 0 and "계수" not in sheet_name) else None
        items.append({
            "code": c["code"],
            "name": c["name"],
            "value": v,
            "share": share,
        })

    return json.dumps({
        "row_code": row["code"],
        "row_name": row["name"],
        "unit": s["unit"],
        "items": items,
    }, ensure_ascii=False)


def run_simulation(shocks_json):
    shocks = json.loads(shocks_json)
    sectors = STATE["sectors"]
    n = len(sectors)
    idx_map = STATE["sector_index"]

    dY = np.zeros(n, dtype=float)
    for item in shocks:
        code = item["code"]
        amt = float(item["amount"])
        if code in idx_map:
            dY[idx_map[code]] += amt

    L = STATE["leontief"]
    Am = STATE["Am"]
    va_ratios = STATE["va_ratios"]

    dX = L @ dY
    dV = va_ratios * dX
    dM = Am @ dX

    total_shock = float(np.sum(dY))
    total_prod = float(np.sum(dX))
    total_va = float(np.sum(dV))
    total_imp = float(np.sum(dM))

    results = []
    for i, s in enumerate(sectors):
        results.append({
            "code": s["code"],
            "name": s["name"],
            "shock": float(dY[i]),
            "prod": float(dX[i]),
            "share": float(dX[i] / total_prod * 100.0) if total_prod != 0 else 0.0,
            "va": float(dV[i]),
            "imp": float(dM[i]),
        })

    results.sort(key=lambda x: x["prod"], reverse=True)

    return json.dumps({
        "total_shock": total_shock,
        "total_prod": total_prod,
        "total_va": total_va,
        "total_imp": total_imp,
        "prod_mult": (total_prod / total_shock) if total_shock != 0 else 0.0,
        "va_mult": (total_va / total_shock) if total_shock != 0 else 0.0,
        "imp_mult": (total_imp / total_shock) if total_shock != 0 else 0.0,
        "results": results,
    }, ensure_ascii=False)
