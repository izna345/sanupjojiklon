import json
import re
import zipfile
import xml.etree.ElementTree as ET
import numpy as np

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

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pkg": "http://schemas.openxmlformats.org/package/2006/relationships"
}

def _col_to_idx(col_str):
    idx = 0
    for ch in col_str:
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1

def _get_sheet_path_map(zf):
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

    rid_to_target = {}
    for rel in rels_root.findall("pkg:Relationship", NS):
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "").lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        rid_to_target[rid] = target

    sheet_map = {}
    for sh in wb_root.findall(".//main:sheet", NS):
        name = sh.attrib.get("name")
        rid = sh.attrib.get(f"{{{NS['r']}}}id")
        if name and rid in rid_to_target:
            sheet_map[name] = rid_to_target[rid]
    return sheet_map

def _get_shared_strings(zf):
    strings = []
    if "xl/sharedStrings.xml" not in zf.namelist():
        return strings
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    for si in root.findall("main:si", NS):
        parts = []
        for t in si.iter(f"{{{NS['main']}}}t"):
            if t.text:
                parts.append(t.text)
        strings.append("".join(parts))
    return strings

def _read_sheet_grid(zf, sheet_path, shared_strings):
    root = ET.fromstring(zf.read(sheet_path))
    rows_dict = {}
    max_col = 0

    for row_elem in root.findall(".//main:row", NS):
        r_attr = row_elem.attrib.get("r")
        r_idx = int(r_attr) - 1 if r_attr and r_attr.isdigit() else len(rows_dict)
        row_cells = {}

        for c_elem in row_elem.findall("main:c", NS):
            ref = c_elem.attrib.get("r", "")
            m = re.match(r"^([A-Z]+)(\d+)$", ref)
            c_idx = _col_to_idx(m.group(1)) if m else len(row_cells)

            t_attr = c_elem.attrib.get("t")
            val = ""

            if t_attr == "inlineStr":
                parts = [t.text for t in c_elem.iter(f"{{{NS['main']}}}t") if t.text]
                val = "".join(parts)
            else:
                v_elem = c_elem.find("main:v", NS)
                if v_elem is not None and v_elem.text is not None:
                    raw_v = v_elem.text
                    if t_attr == "s":
                        s_idx = int(raw_v)
                        val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else raw_v
                    elif t_attr == "b":
                        val = "TRUE" if raw_v == "1" else "FALSE"
                    else:
                        try:
                            val = float(raw_v)
                        except ValueError:
                            val = raw_v

            row_cells[c_idx] = val
            if c_idx + 1 > max_col:
                max_col = c_idx + 1

        rows_dict[r_idx] = row_cells

    if not rows_dict:
        return []

    max_row = max(rows_dict.keys()) + 1
    grid = []
    for r in range(max_row):
        c_map = rows_dict.get(r, {})
        grid.append([c_map.get(c, "") for c in range(max_col)])
    return grid

def _to_float(val):
    if isinstance(val, (int, float)):
        return 0.0 if np.isnan(val) else float(val)
    if val is None or str(val).strip() in ("", "-", "nan", "None"):
        return 0.0
    cleaned = str(val).replace(",", "").strip()
    try:
        num = float(cleaned)
        return 0.0 if np.isnan(num) else num
    except ValueError:
        return 0.0

def load_workbook_sheets(filepath):
    with zipfile.ZipFile(filepath, "r") as zf:
        sheet_map = _get_sheet_path_map(zf)
        sheets = [s for s in sheet_map.keys() if not s.startswith("_")]
    return json.dumps({"sheets": sheets})

def parse_io_sheet(filepath, sheet_name):
    with zipfile.ZipFile(filepath, "r") as zf:
        sheet_map = _get_sheet_path_map(zf)
        if sheet_name not in sheet_map:
            raise ValueError(f"시트를 찾을 수 없습니다: {sheet_name}")
        shared_strings = _get_shared_strings(zf)
        grid = _read_sheet_grid(zf, sheet_map[sheet_name], shared_strings)

    if not grid:
        raise ValueError("시트에 데이터가 없습니다.")

    num_rows = len(grid)
    num_cols = max(len(r) for r in grid)
    for r in grid:
        if len(r) < num_cols:
            r.extend([""] * (num_cols - len(r)))

    # 단위 텍스트 자동 탐지
    unit_note = "십억 원 (명목)"
    for r in range(min(10, num_rows)):
        for c in range(min(10, num_cols)):
            s = str(grid[r][c])
            if "단위" in s:
                unit_note = s.strip()
                break

    # 헤더 행 및 코드/부문명 열 탐색
    header_row = None
    code_col = 0
    name_col = 1
    for r in range(min(25, num_rows)):
        row_strs = [str(x).replace(" ", "") for x in grid[r]]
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

    headers = [str(x).replace(" ", "") for x in grid[header_row]]
    total_output_col = None
    for idx, h in enumerate(headers):
        if "총산출액" in h or "총공급" in h:
            total_output_col = idx

    codes, names, data_rows = [], [], []
    inter_input_row = None

    for r in range(header_row + 1, num_rows):
        c_val = str(grid[r][code_col]).strip()
        n_val = str(grid[r][name_col]).strip()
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
    if n == 0:
        raise ValueError("분석할 산업 부문 행을 찾지 못했습니다. 엑셀 시트 헤더 형식을 확인해 주세요.")

    start_col = name_col + 1
    Z = np.zeros((n, n), dtype=float)
    for i, r_idx in enumerate(data_rows):
        for j in range(n):
            col_i = start_col + j
            if col_i < num_cols:
                Z[i, j] = _to_float(grid[r_idx][col_i])

    if total_output_col is not None and total_output_col < num_cols:
        X = np.array([_to_float(grid[r_idx][total_output_col]) for r_idx in data_rows], dtype=float)
    else:
        X = Z.sum(axis=1) * 1.5

    if inter_input_row is not None:
        inter_inputs = np.array([
            _to_float(grid[inter_input_row][start_col + j]) if (start_col + j) < num_cols else 0.0
            for j in range(n)
        ], dtype=float)
    else:
        inter_inputs = Z.sum(axis=0)

    VA = np.maximum(X - inter_inputs, 0.0)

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
        inter_rate = (inter_inputs[i] / X_safe[i]) * 100.0 if X[i] > 0 else 0.0
        va_rate = (VA[i] / X_safe[i]) * 100.0 if X[i] > 0 else 0.0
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

    va_arr = np.array(va_rates, dtype=float)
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

    backward = col_sums / mean_val
    forward = row_sums / mean_val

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
        col = Z[:, i]
        col_sum = col.sum()
        if col_sum > 0:
            s_in = np.sort(col / col_sum)[::-1]
            in_hhi = float(np.sum((s_in * 100) ** 2))
            in_cr3 = float(np.sum(s_in[:3]) * 100)
        else:
            in_hhi, in_cr3 = 0.0, 0.0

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
        dep_coeff = float(A[sector_idx, j])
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
