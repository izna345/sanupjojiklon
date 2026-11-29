import json
import zipfile
import xml.etree.ElementTree as ET
import numpy as np
import pandas as pd

CURRENT_STATE = {
    "codes": [],
    "names": [],
    "Z": None,          # 중간투입 행렬 (n x n)
    "X": None,          # 총산출액 벡터 (n,)
    "VA": None,         # 부가가치 벡터 (n,)
    "A": None,          # 투입계수 행렬
    "L": None,          # 레온티에프 역행렬 (I - A)^(-1)
    "va_coeff": None    # 부가가치계수 벡터
}

def load_workbook_sheets(filepath):
    sheets = []
    with zipfile.ZipFile(filepath, 'r') as zf:
        xml_content = zf.read('xl/workbook.xml')
        root = ET.fromstring(xml_content)
        for elem in root.iter():
            if elem.tag.endswith('sheet'):
                name = elem.attrib.get('name')
                if name and not name.startswith('_'):
                    sheets.append(name)
    return json.dumps({"sheets": sheets})
    
def parse_io_sheet(filepath, sheet_name):
    df_raw = pd.read_excel(filepath, sheet_name=sheet_name, header=None)

    # 단위 텍스트 자동 탐지 (상단 10행 내 '단위' 포함 셀)
    unit_note = "십억 원 (명목)"
    for r in range(min(10, len(df_raw))):
        for c in range(min(10, df_raw.shape[1])):
            val = str(df_raw.iat[r, c])
            if "단위" in val:
                unit_note = val.strip()
                break

    # '총산출액' 또는 '총투입액' 행/열 위치 동적 탐색
    header_row = None
    code_col = 0
    name_col = 1
    for r in range(min(20, len(df_raw))):
        row_strs = [str(x).replace(" ", "") for x in df_raw.iloc[r].tolist()]
        if any("부문명" in s or "상품분류" in s or "산업분류" in s for s in row_strs):
            header_row = r
            for idx, s in enumerate(row_strs):
                if "부문코드" in s or "코드" in s:
                    code_col = idx
                elif "부문명" in s or "분류" in s:
                    name_col = idx
            break

    if header_row is None:
        header_row = 4

    # 중간수요계 / 총산출액 열 찾기
    headers = [str(x).replace(" ", "") for x in df_raw.iloc[header_row].tolist()]
    inter_demand_col = None
    total_output_col = None
    for idx, h in enumerate(headers):
        if "중간수요계" in h:
            inter_demand_col = idx
        elif "총산출액" in h or "총공급" in h:
            total_output_col = idx

    # 데이터 행 추출 (중간투입계 이전까지)
    codes, names = [], []
    data_rows = []
    inter_input_row = None
    va_total_row = None

    for r in range(header_row + 1, len(df_raw)):
        c_val = str(df_raw.iat[r, code_col]).strip()
        n_val = str(df_raw.iat[r, name_col]).strip()
        clean_n = n_val.replace(" ", "")

        if "중간투입계" in clean_n:
            inter_input_row = r
            break
        if c_val in ("", "nan", "None") or n_val in ("", "nan", "None"):
            continue
        codes.append(c_val)
        names.append(n_val)
        data_rows.append(r)

    n = len(data_rows)
    start_col = name_col + 1
    Z = np.zeros((n, n), dtype=float)

    for i, r_idx in enumerate(data_rows):
        for j in range(n):
            val = pd.to_numeric(df_raw.iat[r_idx, start_col + j], errors='coerce')
            Z[i, j] = 0.0 if np.isnan(val) else float(val)

    # 총산출액 벡터 X 추출
    if total_output_col is not None:
        X = np.array([
            float(pd.to_numeric(df_raw.iat[r_idx, total_output_col], errors='coerce') or 0.0)
            for r_idx in data_rows
        ])
    else:
        X = Z.sum(axis=1) * 1.5

    # 중간투입계 및 부가가치계 추출
    if inter_input_row is not None:
        inter_inputs = np.array([
            float(pd.to_numeric(df_raw.iat[inter_input_row, start_col + j], errors='coerce') or 0.0)
            for j in range(n)
        ])
    else:
        inter_inputs = Z.sum(axis=0)

    VA = np.maximum(X - inter_inputs, 0.0)

    # 투입계수 A 및 레온티에프 역행렬 L = (I - A)^(-1)
    X_safe = np.where(X == 0, 1e-9, X)
    A = Z / X_safe[None, :]
    I = np.eye(n)
    L = np.linalg.inv(I - A)
    va_coeff = VA / X_safe

    CURRENT_STATE.update({
        "codes": codes, "names": names, "Z": Z, "X": X,
        "VA": VA, "A": A, "L": L, "va_coeff": va_coeff
    })

    rows_out = []
    va_rates = []
    for i in range(n):
        inter_rate = (inter_inputs[i] / X_safe[i]) * 100 if X[i] > 0 else 0.0
        va_rate = (VA[i] / X_safe[i]) * 100 if X[i] > 0 else 0.0
        va_rates.append(va_rate)
        rows_out.append({
            "code": codes[i],
            "name": names[i],
            "output": round(float(X[i]), 2),
            "interInput": round(float(inter_inputs[i]), 2),
            "valueAdded": round(float(VA[i]), 2),
            "interRate": round(float(inter_rate), 2),
            "vaRate": round(float(va_rate), 2)
        })

    va_arr = np.array(va_rates)
    return json.dumps({
        "sheetName": sheet_name,
        "unitNote": unit_note,
        "sectors": [{"code": codes[i], "name": names[i]} for i in range(n)],
        "rows": rows_out,
        "summary": {
            "totalOutput": round(float(X.sum()), 2),
            "avgVaRate": float(np.mean(va_arr)),
            "stdVaRate": float(np.std(va_arr)),
            "medianVaRate": float(np.median(va_arr)),
            "maxVaRate": float(np.max(va_arr)),
            "minVaRate": float(np.min(va_arr))
        }
    })

# 응용 1: 최종수요 파급효과 시뮬레이션
def calc_demand_shock(sector_idx, amount):
    L = CURRENT_STATE["L"]
    va_coeff = CURRENT_STATE["va_coeff"]
    names = CURRENT_STATE["names"]
    n = len(names)

    dY = np.zeros(n)
    dY[sector_idx] = float(amount)

    dX = L @ dY
    dVA = dX * va_coeff
    total_prod = float(dX.sum())
    total_va = float(dVA.sum())

    impacts = []
    for i in range(n):
        impacts.append({
            "name": names[i],
            "prodImpact": float(dX[i]),
            "share": float((dX[i] / total_prod) * 100) if total_prod > 0 else 0.0,
            "vaImpact": float(dVA[i])
        })
    impacts.sort(key=lambda x: x["prodImpact"], reverse=True)

    return json.dumps({
        "totalProd": total_prod,
        "prodMultiplier": float(L[:, sector_idx].sum()),
        "totalVa": total_va,
        "vaMultiplier": float(total_va / amount) if amount > 0 else 0.0,
        "topImpacts": impacts
    })

# 응용 2: 전·후방 연쇄효과 및 4분면 분류
def calc_linkage_effects():
    L = CURRENT_STATE["L"]
    codes = CURRENT_STATE["codes"]
    names = CURRENT_STATE["names"]
    n = len(names)

    col_sums = L.sum(axis=0)
    row_sums = L.sum(axis=1)
    mean_val = L.sum() / n

    backward = col_sums / mean_val  # 영향력계수
    forward = row_sums / mean_val   # 감응도계수

    items = []
    for i in range(n):
        b, f = float(backward[i]), float(forward[i])
        if b >= 1.0 and f >= 1.0:
            cat = "I사분면: 핵심·중추산업 (전후방 모두 높음)"
        elif b >= 1.0 and f < 1.0:
            cat = "II사분면: 최종수요형 제조업 (후방연쇄 높음)"
        elif b < 1.0 and f >= 1.0:
            cat = "IV사분면: 기초원자재·인프라형 (전방연쇄 높음)"
        else:
            cat = "III사분면: 독립·서비스형 (전후방 모두 낮음)"

        items.append({
            "code": codes[i],
            "name": names[i],
            "backward": b,
            "forward": f,
            "category": cat
        })

    return json.dumps({"items": items})

# 응용 3: 산업별 투입·배분 집중도 통계 (HHI, CR3)
def calc_concentration_stats():
    Z = CURRENT_STATE["Z"]
    names = CURRENT_STATE["names"]
    n = len(names)
    items = []

    for i in range(n):
        # 투입 구조 (열 기준)
        col = Z[:, i]
        col_sum = col.sum()
        if col_sum > 0:
            s_in = np.sort(col / col_sum)[::-1]
            in_hhi = float(np.sum((s_in * 100) ** 2))
            in_cr3 = float(np.sum(s_in[:3]) * 100)
        else:
            in_hhi, in_cr3 = 0.0, 0.0

        # 배분 구조 (행 기준)
        row = Z[i, :]
        row_sum = row.sum()
        if row_sum > 0:
            s_out = np.sort(row / row_sum)[::-1]
            out_hhi = float(np.sum((s_out * 100) ** 2))
            out_cr3 = float(np.sum(s_out[:3]) * 100)
        else:
            out_hhi, out_cr3 = 0.0, 0.0

        grade = "고집중(편중)" if max(in_hhi, out_hhi) >= 2500 else ("중간집중" if max(in_hhi, out_hhi) >= 1500 else "다변화(안정)")
        items.append({
            "name": names[i],
            "inHHI": in_hhi,
            "inCR3": in_cr3,
            "outHHI": out_hhi,
            "outCR3": out_cr3,
            "grade": grade
        })

    return json.dumps({"items": items})

# 응용 4: 공급망 병목(Bottleneck) 연쇄 차질 분석
def calc_supply_bottleneck(sector_idx, drop_rate):
    A = CURRENT_STATE["A"]
    X = CURRENT_STATE["X"]
    names = CURRENT_STATE["names"]
    n = len(names)
    rate = float(drop_rate) / 100.0

    items = []
    for j in range(n):
        if j == sector_idx:
            continue
        dep_coeff = float(A[sector_idx, j])  # j산업 생산 1단위당 sector_idx 투입비중
        if dep_coeff > 0:
            loss = X[j] * dep_coeff * rate
            risk = "고위험" if dep_coeff >= 0.1 else "주의"
            items.append({
                "name": names[j],
                "depRate": dep_coeff * 100,
                "lossAmount": float(loss),
                "risk": risk
            })

    items.sort(key=lambda x: x["lossAmount"], reverse=True)
    return json.dumps({"items": items})
