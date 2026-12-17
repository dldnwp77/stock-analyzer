import io
import math
from datetime import datetime
import pandas as pd
import streamlit as st

st.set_page_config(page_title="WEBGATE 5개년 재고·거래처 분석기", page_icon="📊", layout="wide")

st.title("📊 5개년 ERP 출하 & 타깃 재고 분석기")
st.caption("업로드한 파일은 서버에 저장되지 않으며, 브라우저를 닫으면 메모리에서 자동 삭제됩니다.")

# ==========================================================
# 사이드바: 파일 업로드 및 계산 기준 설정
# ==========================================================
with st.sidebar:
    st.header("1. 파일 업로드")
    erp_files = st.file_uploader(
        "ERP 출하 이력 파일 (.xlsx / .csv) — 여러 개 동시 업로드 가능",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
    )
    stock_file = st.file_uploader(
        "현재고 파일 (선택, .xlsx / .csv)",
        type=["xlsx", "xls", "csv"],
        help="품목번호와 현재고(재고/수량) 열이 있으면 자동으로 차감 계산합니다. 미업로드 시 현재고 0 기준으로 표시됩니다.",
    )

    st.divider()
    st.header("2. 타깃 재고 계산 기준")
    target_months = st.number_input("목표 재고 개월 수", min_value=1, max_value=12, value=3, step=1)
    avg_basis = st.selectbox(
        "월평균 계산 기준 기간",
        ["최근 12개월", "최근 6개월", "최근 3개월", "전체 기간"],
        index=0,
    )
    safety_buffer_pct = st.slider("안전재고 여유 버퍼 (%)", min_value=0, max_value=50, value=0, step=5)


def load_table(uploaded_file):
    """상위 15행 중 실제 제목 줄을 자동 탐색하고 ERP 유사 컬럼명을 표준화하여 로드"""
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        raw = pd.read_csv(uploaded_file, header=None)
    else:
        raw = pd.read_excel(uploaded_file, header=None)

    header_keywords = ["일자", "출하일", "매출일", "전표일", "품목명", "품명", "수량", "거래처"]
    header_idx = 0
    best_score = -1
    for i in range(min(15, len(raw))):
        row_vals = [str(v).strip() for v in raw.iloc[i].tolist() if pd.notna(v)]
        score = sum(1 for v in row_vals if any(k in v for k in header_keywords))
        if score > best_score:
            best_score = score
            header_idx = i

    df_out = raw.iloc[header_idx + 1:].copy()
    df_out.columns = [str(c).strip().replace("\n", "") for c in raw.iloc[header_idx].tolist()]

    rename_map = {}
    for col in df_out.columns:
        c_clean = col.replace(" ", "")
        if any(k in c_clean for k in ["출하일자", "매출일자", "전표일자", "일자", "출하일"]):
            if "일자" not in rename_map.values():
                rename_map[col] = "일자"
        elif any(k in c_clean for k in ["거래처명", "고객사명", "거래처", "업체명"]):
            if "거래처명" not in rename_map.values():
                rename_map[col] = "거래처명"
        elif any(k in c_clean for k in ["품목번호", "품목코드", "품번"]):
            if "품목번호" not in rename_map.values():
                rename_map[col] = "품목번호"
        elif any(k in c_clean for k in ["품목명", "품명", "모델명"]):
            if "품목명" not in rename_map.values():
                rename_map[col] = "품목명"
        elif "규격" in c_clean or "사양" in c_clean:
            if "규격" not in rename_map.values():
                rename_map[col] = "규격"
        elif any(k in c_clean for k in ["출하수량", "판매수량", "수량"]):
            if "수량" not in rename_map.values():
                rename_map[col] = "수량"

    df_out = df_out.rename(columns=rename_map)
    return df_out.reset_index(drop=True)


def to_excel_bytes(sheets: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet_name, df_sheet in sheets.items():
            df_sheet.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return buf.getvalue()


if not erp_files:
    st.info("👈 왼쪽 사이드바에서 **ERP 출하 이력 파일(.xlsx / .csv)**을 올려주세요. (연도별로 나뉜 여러 파일을 한꺼번에 올려도 자동으로 합칩니다.)")
    st.markdown(
        """
        **자동 인식 대상 컬럼:** `일자`, `거래처명`, `품목번호`, `품목명`, `규격`, `수량` (금액 등 다른 열은 자동 무시)
        - 사이드바의 **목표 재고 개월 수 / 기준 기간 / 버퍼(%)**를 바꾸면 새로고침 없이 즉시 재계산됩니다.
        - 탭을 닫거나 새로고침하면 데이터는 메모리에서 자동 삭제됩니다.
        """
    )
    st.stop()

# ==========================================================
# ERP 데이터 로드 & 정제
# ==========================================================
dfs = []
for f in erp_files:
    try:
        temp = load_table(f)
        if "일자" in temp.columns and "품목명" in temp.columns and "수량" in temp.columns:
            dfs.append(temp)
        else:
            st.warning(f"⚠️ '{f.name}' 파일에서 필수 열(`일자`, `품목명`, `수량`)을 찾지 못해 건너뛰었습니다.")
    except Exception as e:
        st.error(f"❌ '{f.name}' 읽기 실패: {e}")

if not dfs:
    st.error("분석할 수 있는 ERP 출하 데이터가 없습니다. 파일의 컬럼명을 확인해 주세요.")
    st.stop()

df = pd.concat(dfs, ignore_index=True)
df["일자_dt"] = pd.to_datetime(df["일자"], errors="coerce")
df["수량_num"] = pd.to_numeric(df["수량"].astype(str).str.replace(",", ""), errors="coerce").fillna(0)
df = df.dropna(subset=["일자_dt"]).copy()
df = df[df["품목명"].notna()].copy()

for col in ["거래처명", "품목번호", "품목명", "규격"]:
    if col not in df.columns:
        df[col] = ""
    df[col] = df[col].fillna("").astype(str).str.strip()

df["연도"] = df["일자_dt"].dt.year

# 오늘보다 미래인 오타 날짜가 max_date를 망가뜨리지 않도록 안전 설정
today = pd.Timestamp.today().normalize()
valid_dates = df[df["일자_dt"] <= today]["일자_dt"]
max_date = valid_dates.max() if not valid_dates.empty else df["일자_dt"].max()
min_date = df["일자_dt"].min()
total_months = max(1, (max_date.year - min_date.year) * 12 + (max_date.month - min_date.month) + 1)

# 상단 핵심 지표
m1, m2, m3, m4 = st.columns(4)
m1.metric("데이터 기간", f"{min_date.strftime('%Y-%m')} ~ {max_date.strftime('%Y-%m')}")
m2.metric("총 분석 개월 수", f"{total_months}개월")
m3.metric("총 출하 건수", f"{len(df):,}행")
m4.metric("고유 품목 수", f"{df[['품목번호', '품목명', '규격']].drop_duplicates().shape[0]:,}개")

# ==========================================================
# 공통 집계 계산
# ==========================================================
item_cols = ["품목번호", "품목명", "규격"]

def period_sum(source_df, group_cols, months):
    cutoff = max_date - pd.DateOffset(months=months)
    sub = source_df[(source_df["일자_dt"] >= cutoff) & (source_df["일자_dt"] <= max_date)]
    return sub.groupby(group_cols)["수량_num"].sum()

t_sum = df.groupby(item_cols)["수량_num"].sum().rename("전체_총출하량")
s12 = period_sum(df, item_cols, 12).rename("최근12개월_출하량")
s6 = period_sum(df, item_cols, 6).rename("최근6개월_출하량")
s3 = period_sum(df, item_cols, 3).rename("최근3개월_출하량")

summary_item = pd.concat([t_sum, s12, s6, s3], axis=1).fillna(0).reset_index()
summary_item["월평균(전체)"] = (summary_item["전체_총출하량"] / total_months).round(1)
summary_item["월평균(최근12개월)"] = (summary_item["최근12개월_출하량"] / min(12, total_months)).round(1)
summary_item["월평균(최근6개월)"] = (summary_item["최근6개월_출하량"] / min(6, total_months)).round(1)
summary_item["월평균(최근3개월)"] = (summary_item["최근3개월_출하량"] / min(3, total_months)).round(1)

basis_map = {
    "최근 12개월": "월평균(최근12개월)",
    "최근 6개월": "월평균(최근6개월)",
    "최근 3개월": "월평균(최근3개월)",
    "전체 기간": "월평균(전체)",
}
selected_col = basis_map[avg_basis]
buffer_mult = 1 + (safety_buffer_pct / 100.0)
target_col = f"타깃필요재고({target_months}개월치)"
order_col = f"추가발주_수량(목표{target_months}개월)"

summary_item[f"기준_월평균({avg_basis})"] = summary_item[selected_col]
summary_item[target_col] = (summary_item[selected_col] * target_months * buffer_mult).apply(lambda x: int(math.ceil(x)))

# 품목별 주요 거래처 TOP 3 요약
buyer_agg = df.groupby(item_cols + ["거래처명"])["수량_num"].sum().reset_index()
buyer_agg = buyer_agg.sort_values(item_cols + ["수량_num"], ascending=[True, True, True, False])
top_buyers = (
    buyer_agg.groupby(item_cols)
    .apply(lambda sub: ", ".join([f"{r['거래처명']}({int(r['수량_num'])})" for _, r in sub.head(3).iterrows() if r["거래처명"]]))
    .rename("주요거래처(전체수량)")
    .reset_index()
)
summary_item = summary_item.merge(top_buyers, on=item_cols, how="left")

# 현재고 파일 매칭 (미업로드 시 기본값 0으로 계산)
if stock_file is not None:
    try:
        stock_df = load_table(stock_file)
        qty_candidates = [c for c in stock_df.columns if any(k in str(c) for k in ["현재고", "재고", "수량", "qty", "Qty"])]
        if "품목번호" in stock_df.columns and qty_candidates:
            q_col = qty_candidates[0]
            s_clean = stock_df[["품목번호", q_col]].copy()
            s_clean["품목번호"] = s_clean["품목번호"].fillna("").astype(str).str.strip()
            s_clean["현재고"] = pd.to_numeric(s_clean[q_col].astype(str).str.replace(",", ""), errors="coerce").fillna(0)
            s_grouped = s_clean.groupby("품목번호")["현재고"].sum().reset_index()
            summary_item = summary_item.merge(s_grouped, on="품목번호", how="left")
            summary_item["현재고"] = summary_item["현재고"].fillna(0).astype(int)
        else:
            st.sidebar.warning("현재고 파일에 `품목번호`와 `현재고(또는 재고/수량)` 열이 있는지 확인해 주세요.")
            summary_item["현재고"] = 0
    except Exception as e:
        st.sidebar.error(f"현재고 파일 처리 오류: {e}")
        summary_item["현재고"] = 0
else:
    summary_item["현재고"] = 0

# 목표재고 개월수 기준 추가발주 수량 열 생성 (항상 표시)
summary_item[order_col] = (summary_item[target_col] - summary_item["현재고"]).clip(lower=0).astype(int)

# 핵심 열을 앞쪽으로 배치
front_cols = [
    "품목번호", "품목명", "규격",
    f"기준_월평균({avg_basis})", target_col, "현재고", order_col,
    "주요거래처(전체수량)",
]
other_cols = [c for c in summary_item.columns if c not in front_cols]
summary_item = summary_item[front_cols + other_cols]
summary_item = summary_item.sort_values(by=order_col, ascending=False).reset_index(drop=True)

# 연도별 거래처-품목 피벗
pivot_cols = ["거래처명", "품목번호", "품목명", "규격"]
yearly_pivot = df.pivot_table(
    index=pivot_cols,
    columns="연도",
    values="수량_num",
    aggfunc="sum",
    fill_value=0,
).reset_index()

year_cols = [c for c in yearly_pivot.columns if isinstance(c, (int, float))]
yearly_pivot.columns = [f"{int(c)}년" if isinstance(c, (int, float)) else c for c in yearly_pivot.columns]
year_col_names = [f"{int(c)}년" for c in year_cols]
yearly_pivot["전체합계"] = yearly_pivot[year_col_names].sum(axis=1)
yearly_pivot["연평균"] = (yearly_pivot["전체합계"] / max(1, len(year_col_names))).round(1)
yearly_pivot = yearly_pivot.sort_values(by=["거래처명", "전체합계"], ascending=[True, False]).reset_index(drop=True)

# ==========================================================
# 3개 탭 화면 구성
# ==========================================================
tab1, tab2, tab3 = st.tabs(["📦 타깃 재고 & 추가발주", "📈 거래처·품목 5년 추이", "🏢 품목별 주요 바이어"])

with tab1:
    c1, c2 = st.columns([2, 1])
    with c1:
        item_kw = st.text_input("품목번호 / 품목명 / 규격 검색", key="t1_kw", placeholder="예: UHN808P, KT1080, 4TB")
    with c2:
        only_need_order = st.checkbox("추가 발주 필요 품목만 보기", value=False)

    view_item = summary_item.copy()
    if item_kw.strip():
        kw = item_kw.strip()
        view_item = view_item[
            view_item["품목번호"].str.contains(kw, case=False, na=False)
            | view_item["품목명"].str.contains(kw, case=False, na=False)
            | view_item["규격"].str.contains(kw, case=False, na=False)
        ]
    if only_need_order:
        view_item = view_item[view_item[order_col] > 0]

    st.dataframe(view_item, use_container_width=True, height=480)

    excel_bytes = to_excel_bytes({
        "타깃재고_품목요약": summary_item,
        "연도별_거래처_품목추이": yearly_pivot,
    })
    st.download_button(
        label="📥 전체 분석 결과 엑셀 다운로드",
        data=excel_bytes,
        file_name=f"ERP_재고및거래처분석_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

with tab2:
    col_a, col_b = st.columns(2)
    with col_a:
        buyer_kw = st.text_input("거래처명 검색", key="t2_buyer", placeholder="예: Tenpo, TECHNO")
    with col_b:
        model_kw = st.text_input("품목명 / 품목번호 / 규격 검색", key="t2_model", placeholder="예: UHN808P, EDR-HD45")

    view_pivot = yearly_pivot.copy()
    if buyer_kw.strip():
        view_pivot = view_pivot[view_pivot["거래처명"].str.contains(buyer_kw.strip(), case=False, na=False)]
    if model_kw.strip():
        mk = model_kw.strip()
        view_pivot = view_pivot[
            view_pivot["품목명"].str.contains(mk, case=False, na=False)
            | view_pivot["품목번호"].str.contains(mk, case=False, na=False)
            | view_pivot["규격"].str.contains(mk, case=False, na=False)
        ]

    if not view_pivot.empty and year_col_names:
        st.subheader("연도별 합계 출하량 추이")
        st.bar_chart(view_pivot[year_col_names].sum())

    st.subheader(f"거래처·품목별 상세 내역 ({len(view_pivot):,}건)")
    st.dataframe(view_pivot, use_container_width=True, height=420)

with tab3:
    b_model_kw = st.text_input("바이어 비중을 볼 품목명 / 품목번호 검색", key="t3_model", placeholder="예: UHN808P-H1-V3")
    b_view = buyer_agg.copy()
    if b_model_kw.strip():
        bk = b_model_kw.strip()
        b_view = b_view[
            b_view["품목명"].str.contains(bk, case=False, na=False)
            | b_view["품목번호"].str.contains(bk, case=False, na=False)
            | b_view["규격"].str.contains(bk, case=False, na=False)
        ]
    b_summary = b_view.groupby("거래처명")["수량_num"].sum().sort_values(ascending=False).reset_index()
    b_summary.columns = ["거래처명", "누적출하수량"]
    total_q = b_summary["누적출하수량"].sum()
    if total_q > 0:
        b_summary["비중(%)"] = (b_summary["누적출하수량"] / total_q * 100).round(1)
        st.bar_chart(b_summary.head(15).set_index("거래처명")["누적출하수량"])
    st.dataframe(b_summary, use_container_width=True, height=420)
