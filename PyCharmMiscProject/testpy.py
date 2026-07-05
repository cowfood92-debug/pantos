import streamlit as st
import pandas as pd
import pdfplumber
import openpyxl
from openpyxl.utils import column_index_from_string
import io
import re
from datetime import datetime

st.set_page_config(page_title="판토스 물류비 정산 시스템", layout="wide")

st.title("📦 판토스 물류비 100% 완벽 정산 시스템")
st.write("마감내역서(PDF) 안의 모든 세부 비용 항목을 실제로 읽어서 엑셀 양식에 맞춰 정리해 드립니다.")

st.sidebar.header("📂 파일 업로드")
uploaded_excel = st.sidebar.file_uploader("1. 기본 양식 엑셀 파일 (항목별 상세정산 리포트용)", type=["xlsx"])
uploaded_pantos = st.sidebar.file_uploader("2. 판토스 마감내역서 (PDF)", type=["pdf"])
uploaded_factory = st.sidebar.file_uploader("3. 판토스 공장입고 엑셀 (6월 시트에 채워 넣을 원본)", type=["xlsx"])

STANDARD_TRUCKING = 699000      # 철송 기준 내륙운송비 (580,000 + 119,000)
BASE_COMPONENT = 580000         # 안전운임제 기본 구성요소 (고정)
RAIL_COMPONENT = 119000         # 철송 이용 시 구성요소

# 마감내역서 FREIGHT 항목명 -> 최종 리포트 컬럼명 매핑
ITEM_MAP = {
    "OCEAN FREIGHT": "1. 해상운임 (OCEAN)",
    "WHARFAGE": "2. 화물입출항료 (WHARFAGE)",
    "CONTAINER CLEANING FEE": "3. 세척비 (CLEANING)",
    "CHASSIS CHARGE": "4. 샤시운임 (CHASSIS)",
    "EMERGENCY BUNKER SURCHARGE": "5. 유류할증료 (BUNKER)",
    "PREPULL CHARGE": "6. 프리풀 (PREPULL)",
    "TERMINAL HANDLING CHARGE": "7. 터미널조작비 (THC)",
    "TRUCKING CHARGE": "8. 트러킹 (TRUCKING)",
    "TRANSPORTATION CHARGE": "9. 선적지내륙운송 (TRANSPORT)",
    "DOCUMENT FEE": "10. 서류발급비 (DOC FEE)",
    "DOCUMENT FEE AT ORIGIN PORT": "11. 선적지서류비 (ORG DOC)",
}
OTHER_COL = "12. 기타 (그 외 항목)"
ITEM_COLS = list(ITEM_MAP.values()) + [OTHER_COL]

# 선적지(해외/출발지, USD 청구 항목) vs 도착지(국내/부산항, KRW 청구 항목) 비용 그룹
ORIGIN_COLS = [
    ITEM_MAP["OCEAN FREIGHT"],
    ITEM_MAP["CHASSIS CHARGE"],
    ITEM_MAP["EMERGENCY BUNKER SURCHARGE"],
    ITEM_MAP["PREPULL CHARGE"],
    ITEM_MAP["TRANSPORTATION CHARGE"],
    ITEM_MAP["DOCUMENT FEE AT ORIGIN PORT"],
]
DEST_COLS = [
    ITEM_MAP["WHARFAGE"],
    ITEM_MAP["CONTAINER CLEANING FEE"],
    ITEM_MAP["TERMINAL HANDLING CHARGE"],
    ITEM_MAP["TRUCKING CHARGE"],
    ITEM_MAP["DOCUMENT FEE"],
]

# 공장입고 엑셀의 "국내운송비(트러킹제외)"에 들어가는 도착지 항목 (트러킹 제외)
DEST_EXTRUCK_ITEMS = ["WHARFAGE", "CONTAINER CLEANING FEE", "TERMINAL HANDLING CHARGE", "DOCUMENT FEE"]

# 공장입고 엑셀의 선적지(외화 RATE) 항목 -> 컬럼 매핑에 쓰이는 원본 FREIGHT 명
ORIGIN_RATE_ITEMS = {
    "OCEAN FREIGHT": "N",
    "CHASSIS CHARGE": "O",
    "DOCUMENT FEE AT ORIGIN PORT": "P",
    "EMERGENCY BUNKER SURCHARGE": "Q",
    "PREPULL CHARGE": "R",
    "TRANSPORTATION CHARGE": "S",
}
KNOWN_FREIGHT_NAMES = set(ORIGIN_RATE_ITEMS.keys()) | set(DEST_EXTRUCK_ITEMS) | {"TRUCKING CHARGE"}


def to_num(s):
    """'1,234' 같은 문자열을 숫자로. 빈값/'-'는 None."""
    if s is None:
        return None
    s = str(s).replace(",", "").strip()
    if s in ("", "-"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def normalize_lot(text):
    """엑셀 Lot 표기와 PDF REF NO. 표기를 비교 가능하도록 정규화."""
    if text is None:
        return ""
    t = str(text)
    t = re.sub(r"\(.*?\)", "", t)          # (샘플) 등 괄호 설명 제거
    t = t.replace("\n", " ")
    t = re.sub(r"\s+", "", t)              # 모든 공백 제거
    t = t.rstrip(",")
    return t.upper()


@st.cache_data(show_spinner=False)
def parse_pantos_pdf(file_bytes):
    """
    판토스 CHECK INVOICE PDF를 파싱해서
    (lots, order) 형태로 반환한다.

    lots: { REF NO(원본 표기) : {
              항목명: 금액(KRW) (기존 항목별 리포트용),
              '__EXRATE__':.., '__TOTAL__':.., '__TRUCK_RATE__':..,
              '__QTY__':.., '__ARRDT__': 'YYYY/MM/DD' 문자열,
              '__RATES__': {항목명: RATE 값(외화 or 원화 단가)},
           }, ... }
    order: PDF에 등장한 순서 그대로의 REF NO 리스트
    """
    rows_all = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                # FREIGHT 상세 내역이 담긴 큰 표만 사용 (헤더에 'FREIGHT' 포함)
                if any(r and "FREIGHT" in [str(c) for c in r] for r in table):
                    rows_all.extend(table)

    lots = {}
    order = []
    current_ref = None

    for r in rows_all:
        if r is None or len(r) < 18:
            continue
        # 헤더/합계 행 건너뛰기
        if r[0] == "NO." or (r[0] and "T O T A L" in str(r[0])):
            continue

        # Lot(=REF NO.)이 시작되는 행: 맨 앞 칸이 순번(숫자)
        if r[0] is not None and str(r[0]).strip().isdigit():
            current_ref = r[4]
            arr_dt_raw = r[1]
            arr_dt = None
            if arr_dt_raw:
                m = re.search(r"(\d{4}/\d{2}/\d{2})", str(arr_dt_raw))
                if m:
                    arr_dt = m.group(1)
            if current_ref not in lots:
                lots[current_ref] = {
                    "__EXRATE__": None,
                    "__TOTAL__": 0.0,
                    "__TRUCK_RATE__": None,
                    "__QTY__": None,
                    "__ARRDT__": arr_dt,
                    "__RATES__": {},
                }
                order.append(current_ref)

        freight_name = r[8]
        if current_ref is None or not freight_name or freight_name in ("FREIGHT",):
            continue

        per_type = r[5]
        qty = to_num(r[6])
        rate = to_num(r[9])
        curr = r[10]
        exrate = to_num(r[11])
        amt_l = to_num(r[13]) or 0
        proxy_l = to_num(r[16]) or 0
        sum_krw = to_num(r[17])

        # 실제 청구금액: AMT(L)이 0이면 PROXY(L)(대납금액)을 사용 (예: WHARFAGE)
        value = amt_l if amt_l else proxy_l

        d = lots[current_ref]
        d[freight_name] = d.get(freight_name, 0) + value

        # 항목별 단가(RATE)도 별도 보관 (공장입고 엑셀 채우기용)
        if freight_name not in d["__RATES__"]:
            d["__RATES__"][freight_name] = {"rate": rate, "curr": curr}

        if curr == "USD" and exrate and d["__EXRATE__"] is None:
            d["__EXRATE__"] = exrate
        if freight_name == "TRUCKING CHARGE" and rate:
            d["__TRUCK_RATE__"] = rate
        if per_type and per_type != "HBL" and qty:
            d["__QTY__"] = qty
        if sum_krw is not None:
            # SUM(KRW)은 Lot당 하나의 값(병합 셀)인데, 페이지가 나뉘는 Lot의 경우
            # pdfplumber가 동일한 값을 두 번 추출하는 경우가 있어 누적(+=)이 아니라 대입으로 처리
            d["__TOTAL__"] = sum_krw

    return lots, order


def find_data_rows(ws):
    """
    공장입고 엑셀에서 실제 Lot 데이터가 들어갈 행 목록을 찾는다.
    A열(NO.)에 1부터 연속된 정수가 들어있는 행들을 찾는다.
    """
    start_row = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, (int, float)) and v == 1:
            start_row = r
            break
    if start_row is None:
        return []

    rows = []
    r = start_row
    while True:
        v = ws.cell(row=r, column=1).value
        if isinstance(v, (int, float)):
            rows.append(r)
            r += 1
        else:
            break
    return rows


def fill_factory_excel(file_bytes, pdf_lots, pdf_order, sheet_name):
    """
    판토스 공장입고 엑셀의 지정 시트(예: '6월')에 마감내역서 PDF 내용을
    PDF에 나온 순서 그대로 채워 넣는다.
    엑셀에서 PDF로 알 수 없는 값(선적일, ROLL, kg, SQM, 외화물품대, 발주월,
    공장입고일, 통관일 등)은 건드리지 않고 공란으로 둔다.

    반환: (수정된 workbook, 경고 메시지 리스트)
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))  # 수식 보존을 위해 data_only 사용 안 함
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"'{sheet_name}' 시트를 찾을 수 없습니다. 시트 목록: {wb.sheetnames}")

    ws = wb[sheet_name]
    warnings = []

    data_rows = find_data_rows(ws)
    if not data_rows:
        raise ValueError(f"'{sheet_name}' 시트에서 데이터 입력 행(NO. 1부터 시작하는 행)을 찾지 못했습니다.")

    n_template = len(data_rows)
    n_lots = len(pdf_order)

    if n_lots > n_template:
        overflow = pdf_order[n_template:]
        warnings.append(
            f"⚠️ 마감내역서의 Lot 수({n_lots}건)가 공장입고 엑셀 템플릿의 입력 가능 행수({n_template}행)보다 많습니다. "
            f"초과된 {len(overflow)}건은 입력되지 못했습니다: " + ", ".join(overflow)
        )
    elif n_lots < n_template:
        warnings.append(
            f"ℹ️ 공장입고 엑셀 템플릿은 {n_template}행이 준비되어 있으나 마감내역서에는 {n_lots}건의 Lot만 있어 "
            f"나머지 {n_template - n_lots}행은 빈 상태로 남겨둡니다."
        )

    w2 = ws["W2"].value
    x2 = ws["X2"].value
    w2 = w2 if isinstance(w2, (int, float)) else 200400
    x2 = x2 if isinstance(x2, (int, float)) else 119000

    def col(letter):
        return column_index_from_string(letter)

    unmapped_found = set()

    for i, row in enumerate(data_rows):
        if i >= n_lots:
            break  # 남는 템플릿 행은 손대지 않고 그대로 공란 유지

        ref = pdf_order[i]
        d = pdf_lots[ref]
        rates = d.get("__RATES__", {})

        # --- Lot 번호 ---
        ws.cell(row=row, column=col("B")).value = ref

        # --- 입항일 ---
        arr_dt = d.get("__ARRDT__")
        if arr_dt:
            try:
                dt = datetime.strptime(arr_dt, "%Y/%m/%d")
                ws.cell(row=row, column=col("D")).value = dt
            except ValueError:
                ws.cell(row=row, column=col("D")).value = arr_dt
        # 선적일(C), ROLL(E), kg(F), SQM(G), 외화물품대(H), 발주월(I),
        # 공장입고(J), 통관(K)은 마감내역서로 알 수 없으므로 손대지 않음(공란 유지)

        # --- 환율 ---
        if d.get("__EXRATE__"):
            ws.cell(row=row, column=col("M")).value = d["__EXRATE__"]

        # --- 선적지 비용 RATE (외화) ---
        for freight_name, col_letter in ORIGIN_RATE_ITEMS.items():
            info = rates.get(freight_name)
            if info and info.get("rate") is not None:
                ws.cell(row=row, column=col(col_letter)).value = info["rate"]

        # --- 기타(U): 매핑되지 않은 항목의 RATE 합산 ---
        other_rate_sum = 0
        for freight_name, info in rates.items():
            if freight_name not in KNOWN_FREIGHT_NAMES:
                unmapped_found.add(freight_name)
                if info.get("rate"):
                    other_rate_sum += info["rate"]
        if other_rate_sum:
            ws.cell(row=row, column=col("U")).value = other_rate_sum

        # --- 컨테이너 수량 ---
        qty = d.get("__QTY__")
        if qty:
            ws.cell(row=row, column=col("AG")).value = qty
            ws.cell(row=row, column=col("AO")).value = qty

        # --- 트러킹(국내운송) 기본/안전운임제 구분 ---
        truck_rate = d.get("__TRUCK_RATE__")
        if truck_rate:
            ws.cell(row=row, column=col("Y")).value = BASE_COMPONENT
            premium = truck_rate - BASE_COMPONENT
            if abs(truck_rate - STANDARD_TRUCKING) < 1:
                # 철송 기준 (580,000 + 119,000)
                ws.cell(row=row, column=col("X")).value = x2 if abs(premium - x2) < 1 else premium
            else:
                # 철송 기준을 초과 -> 육송(도로운송) 할증 적용
                ws.cell(row=row, column=col("W")).value = premium

        # --- 국내운송비(트러킹 제외) ---
        dest_sum = sum((d.get(name, 0) or 0) for name in DEST_EXTRUCK_ITEMS)
        if dest_sum:
            ws.cell(row=row, column=col("AA")).value = dest_sum

        # --- 계산용 수식 보강 (템플릿에서 비어있는 경우만 채움) ---
        l_cell = ws.cell(row=row, column=col("L"))
        if l_cell.value in (None, ""):
            l_cell.value = f"=SUM(N{row}:Q{row},R{row}:U{row})"
        z_cell = ws.cell(row=row, column=col("Z"))
        if z_cell.value in (None, ""):
            z_cell.value = f"=(Y{row}+W{row}+X{row})*AG{row}"
        ab_cell = ws.cell(row=row, column=col("AB"))
        if ab_cell.value in (None, ""):
            ab_cell.value = f"=SUM(Z{row}:AA{row})"

    if unmapped_found:
        warnings.append(
            "⚠️ 마감내역서에서 매핑되지 않은 새 항목이 발견되어 '기타' 항목(U열)에 합산했습니다: "
            + ", ".join(sorted(unmapped_found))
        )

    return wb, warnings


# =========================================================================
# PDF 파싱 (두 기능이 공용으로 사용)
# =========================================================================
pdf_lots, pdf_order = None, None
if uploaded_pantos:
    with st.spinner("마감내역서 PDF에서 모든 항목을 읽어오는 중..."):
        pdf_lots, pdf_order = parse_pantos_pdf(uploaded_pantos.getvalue())
    if not pdf_lots:
        st.error("마감내역서 PDF에서 데이터를 읽지 못했습니다. 파일 형식을 확인해주세요.")
        st.stop()
    st.success(f"마감내역서에서 총 {len(pdf_lots)}개 Lot의 세부 항목을 읽어왔습니다.")


# =========================================================================
# 기능 1. 기본 양식 엑셀 + 마감내역서 -> 항목별 상세정산 리포트
# =========================================================================
if uploaded_excel and uploaded_pantos:

    st.header("① 항목별 상세정산 리포트")

    # PDF 항목명 중 미리 정의한 매핑(ITEM_MAP)에 없는 새로운 항목이 있는지 확인
    known_names = set(ITEM_MAP.keys())
    unknown_names = set()
    for d in pdf_lots.values():
        for k in d.keys():
            if not k.startswith("__") and k not in known_names:
                unknown_names.add(k)
    if unknown_names:
        st.warning(f"⚠️ 매핑되지 않은 새로운 비용 항목이 발견되어 '{OTHER_COL}'에 합산했습니다: {', '.join(sorted(unknown_names))}")

    # PDF Lot 매칭용 정규화 딕셔너리
    pdf_norm_map = {normalize_lot(ref): ref for ref in pdf_order}

    try:
        df_excel = pd.read_excel(uploaded_excel, sheet_name="6월", skiprows=2)
        df_excel = df_excel.dropna(subset=["Lot (서류발송)"])
        df_excel = df_excel[df_excel["Lot (서류발송)"] != "총계"]
    except Exception as e:
        st.error(f"엑셀을 읽는 중 오류가 났습니다. '6월' 시트가 있는지 확인해주세요. 오류내용: {e}")
        st.stop()

    st.subheader("🔍 세부 항목별 정산 내역 (미리보기)")

    results = []
    unmatched_lots = []

    excel_lots_norm = [normalize_lot(v) for v in df_excel["Lot (서류발송)"]]

    for pos, (idx, row) in enumerate(df_excel.iterrows()):
        lot_no_raw = str(row["Lot (서류발송)"]).strip()
        norm = excel_lots_norm[pos]

        pdf_ref = pdf_norm_map.get(norm)

        # 정규화 매칭 실패 시, 순서(같은 위치)로 한번 더 시도
        if pdf_ref is None and pos < len(pdf_order):
            pdf_ref = pdf_order[pos]
            unmatched_lots.append(lot_no_raw)

        item_values = {c: 0 for c in ITEM_COLS}
        exrate = None
        pdf_total = 0
        truck_rate = None
        qty = None

        if pdf_ref is not None:
            d = pdf_lots[pdf_ref]
            exrate = d.get("__EXRATE__")
            pdf_total = d.get("__TOTAL__", 0)
            truck_rate = d.get("__TRUCK_RATE__")
            qty = d.get("__QTY__")
            for name, amount in d.items():
                if name.startswith("__"):
                    continue
                col_name = ITEM_MAP.get(name, OTHER_COL)
                item_values[col_name] += amount

        row_sum = sum(item_values.values())

        status = "정상"
        note = "특이사항 없음"
        is_road_trucking = False

        if truck_rate and truck_rate > STANDARD_TRUCKING:
            excess = truck_rate - STANDARD_TRUCKING
            is_road_trucking = True
            status = "🚚 육송운송 (내륙운송비 상승)"
            note = (
                f"철송 대신 육송운송이 적용되어 내륙운송비 단가가 상승했습니다. "
                f"(기본 {BASE_COMPONENT:,.0f}원 + {RAIL_COMPONENT + excess:,.0f}원 = {truck_rate:,.0f}원, "
                f"철송 기준 {STANDARD_TRUCKING:,.0f}원 대비 {excess:,.0f}원 상승)"
            )

        if pdf_ref is None:
            status = "❌ 매칭 실패"
            note = "마감내역서에서 해당 Lot을 찾지 못했습니다"
        elif pdf_total and abs(row_sum - pdf_total) > 1:
            status = "⚠️ 금액 불일치" if status == "정상" else status
            note = (note + " / " if note != "특이사항 없음" else "") + \
                   f"항목합계({row_sum:,.0f}) vs 명세서합계({pdf_total:,.0f}) 불일치"

        result_row = {
            "Lot 번호": lot_no_raw,
            "환율": f"{exrate:,.1f}" if exrate else "-",
        }
        for col_name in ITEM_COLS:
            result_row[col_name] = item_values[col_name]
        result_row["항목 합계"] = row_sum
        result_row["마감내역서 합계(원본)"] = pdf_total
        result_row["상태"] = status
        result_row["비고"] = note
        result_row["_컨테이너수"] = qty or 0
        result_row["_육송운송여부"] = is_road_trucking
        results.append(result_row)

    df_result = pd.DataFrame(results)

    if unmatched_lots:
        st.info(
            "다음 Lot들은 텍스트가 완전히 일치하지 않아 순서 기준으로 매칭했습니다 (내용 확인 권장): "
            + ", ".join(unmatched_lots)
        )

    def highlight_status(val):
        if val == "🚚 육송운송 (내륙운송비 상승)":
            return "background-color: #ffe5cc; color: #b45f06; font-weight: bold;"
        if val == "❌ 매칭 실패":
            return "background-color: #999999; color: #ffffff; font-weight: bold;"
        if val == "⚠️ 금액 불일치":
            return "background-color: #fff3cd; color: #856404; font-weight: bold;"
        return ""

    # 화면/엑셀에는 내부 분석용 컬럼(_컨테이너수, _육송운송여부)은 숨긴다
    df_display = df_result.drop(columns=["_컨테이너수", "_육송운송여부"])
    st.dataframe(df_display.style.map(highlight_status, subset=["상태"]))

    total_pdf_invoice = sum(d.get("__TOTAL__", 0) for d in pdf_lots.values())
    total_report = df_result["항목 합계"].sum()
    c1, c2 = st.columns(2)
    c1.metric("마감내역서 전체 합계", f"{total_pdf_invoice:,.0f} 원")
    c2.metric("리포트 항목 합계", f"{total_report:,.0f} 원", delta=f"{total_report - total_pdf_invoice:,.0f} 원 차이")

    # ---------- 이번달 운송 분석 (화면 표시 전용) ----------
    st.subheader("📊 이번달 운송 분석")

    total_lots = len(df_result)
    total_qty = int(df_result["_컨테이너수"].sum())
    road_trucking_rows = df_result[df_result["_육송운송여부"]]
    road_count = len(road_trucking_rows)

    m1, m2, m3 = st.columns(3)
    m1.metric("이번달 총 운송 건수", f"{total_lots} 건")
    m2.metric("총 컨테이너 수", f"{total_qty} 개")
    m3.metric("육송운송 발생 건수", f"{road_count} 건")

    origin_total = df_result[ORIGIN_COLS].sum().sum()
    dest_total = df_result[DEST_COLS].sum().sum()
    o1, o2 = st.columns(2)
    o1.metric(
        "선적지 운송비용 합계 (해상운임·샤시·프리풀 등)",
        f"{origin_total:,.0f} 원",
        f"건당 평균 {origin_total / total_lots:,.0f} 원",
    )
    o2.metric(
        "도착지 운송비용 합계 (부두사용료·터미널·트러킹 등)",
        f"{dest_total:,.0f} 원",
        f"건당 평균 {dest_total / total_lots:,.0f} 원",
    )

    st.markdown("**🔎 특이사항**")
    if road_count > 0:
        road_extra_total = 0
        for _, r in road_trucking_rows.iterrows():
            m = re.search(r"([\d,]+)원\s*상승\)", r["비고"])
            if m:
                road_extra_total += to_num(m.group(1)) or 0
        st.warning(
            f"🚚 이번달 {road_count}건의 Lot에서 철송 대신 육송운송이 적용되어 내륙운송비가 상승했습니다 "
            f"(총 상승액 약 {road_extra_total:,.0f}원). 해당 Lot: "
            + ", ".join(road_trucking_rows["Lot 번호"].tolist())
        )
    else:
        st.success("이번달은 육송운송으로 인한 내륙운송비 상승 사례가 없었습니다.")

    mismatch_rows = df_result[df_result["상태"] == "⚠️ 금액 불일치"]
    if not mismatch_rows.empty:
        st.warning(
            f"⚠️ {len(mismatch_rows)}건의 Lot에서 항목 합계와 마감내역서 원본 합계가 일치하지 않습니다. "
            "엑셀 다운로드 파일에서 세부 내용을 확인해주세요: " + ", ".join(mismatch_rows["Lot 번호"].tolist())
        )

    st.subheader("📥 전체 항목 분리 완료! 최종 엑셀 다운로드")

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        df_display.to_excel(writer, sheet_name="항목별_상세정산내역", index=False)

        workbook = writer.book
        worksheet = writer.sheets["항목별_상세정산내역"]

        for i, col_name in enumerate(df_display.columns):
            worksheet.set_column(i, i, 20)

        status_col_idx = list(df_display.columns).index("상태")
        status_col_letter = chr(ord("A") + status_col_idx) if status_col_idx < 26 else "A"

        warning_format = workbook.add_format({"bg_color": "#FFE5CC", "font_color": "#B45F06"})
        worksheet.conditional_format(
            f"{status_col_letter}2:{status_col_letter}1000",
            {"type": "text", "criteria": "containing", "value": "육송운송", "format": warning_format},
        )
        mismatch_format = workbook.add_format({"bg_color": "#FFEB9C", "font_color": "#9C6500"})
        worksheet.conditional_format(
            f"{status_col_letter}2:{status_col_letter}1000",
            {"type": "text", "criteria": "containing", "value": "불일치", "format": mismatch_format},
        )

    st.download_button(
        label="📊 항목별 세부 정산 리포트 다운로드 (클릭)",
        data=buffer.getvalue(),
        file_name="판토스_항목별_세부리포트.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_report",
    )

elif uploaded_pantos and not uploaded_excel:
    st.info("👈 '① 항목별 상세정산 리포트'를 받으려면 왼쪽에 '기본 양식 엑셀 파일'도 함께 올려주세요. (선택 사항)")


# =========================================================================
# 기능 2. 판토스 공장입고 엑셀에 마감내역서 내용을 그대로 채워넣기 (신규)
# =========================================================================
if uploaded_factory and uploaded_pantos:

    st.header("② 판토스 공장입고 엑셀 - 6월 시트 자동 채우기")
    st.write("공장입고 엑셀의 양식은 그대로 두고, 마감내역서에 나온 순서대로 Lot 정보를 채워 넣습니다. "
             "마감내역서로 알 수 없는 값(선적일, ROLL, kg, SQM, 외화물품대, 발주월, 공장입고일, 통관일 등)은 공란으로 남습니다.")

    try:
        wb_preview = openpyxl.load_workbook(io.BytesIO(uploaded_factory.getvalue()), read_only=True)
        sheet_names = wb_preview.sheetnames
    except Exception as e:
        st.error(f"공장입고 엑셀을 여는 중 오류가 발생했습니다: {e}")
        sheet_names = []

    default_sheet = "6월" if "6월" in sheet_names else (sheet_names[0] if sheet_names else None)

    if default_sheet is None:
        st.error("공장입고 엑셀에서 시트를 찾지 못했습니다.")
    else:
        target_sheet = st.selectbox(
            "채워 넣을 시트를 선택하세요",
            options=sheet_names,
            index=sheet_names.index(default_sheet),
        )

        try:
            wb_filled, fill_warnings = fill_factory_excel(
                uploaded_factory.getvalue(), pdf_lots, pdf_order, target_sheet
            )
        except Exception as e:
            st.error(f"공장입고 엑셀을 채우는 중 오류가 발생했습니다: {e}")
            wb_filled = None
            fill_warnings = []

        if wb_filled is not None:
            for w in fill_warnings:
                if w.startswith("⚠️"):
                    st.warning(w)
                else:
                    st.info(w)

            st.success(f"'{target_sheet}' 시트에 마감내역서 {len(pdf_order)}건의 Lot 정보를 순서대로 채워 넣었습니다.")

            out_buffer = io.BytesIO()
            wb_filled.save(out_buffer)

            st.download_button(
                label="📥 채워진 공장입고 엑셀 다운로드",
                data=out_buffer.getvalue(),
                file_name="판토스_공장입고_채움완료.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_factory",
            )

elif uploaded_pantos and not uploaded_factory:
    st.info("👈 '② 판토스 공장입고 엑셀 채우기'를 사용하려면 왼쪽에 '판토스 공장입고 엑셀'을 올려주세요. (선택 사항)")

if not uploaded_pantos:
    st.info("👈 왼쪽 사이드바에 마감내역서(PDF)를 올려주시면 시작됩니다. 기본 양식 엑셀과 공장입고 엑셀은 각 기능별로 선택 업로드하세요.")