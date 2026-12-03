import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# 1. 페이지 기본 설정 (코드 맨 위에 한 번만 호출)
# ==============================================================================
st.set_page_config(
    page_title="지역별 고령층 디지털 소외 실태 분석",
    page_icon="📊",
    layout="wide",
)

# ==============================================================================
# 2. 상수 정의
# ==============================================================================
# 필요한 열 목록 (첫 번째 시트에서 해당 열만 로드)
Q7_COLS = [f"Q7_{i}" for i in range(1, 8)]
Q8_COLS = [f"Q8_{i}" for i in range(1, 10)]
NEEDED_COLS = ["TYP", "ADQ1", "ADQ101", "WT", "Q2K1_1_1"] + Q7_COLS + Q8_COLS + ["Q19_5", "Q25", "Q30"]

# ADQ101 지역코드 -> 지역명 매핑
REGION_MAP = {
    1: "서울특별시", 2: "부산광역시", 3: "대구광역시", 4: "인천광역시",
    5: "광주광역시", 6: "대전광역시", 7: "울산광역시", 8: "세종특별자치시",
    9: "경기도", 10: "강원도", 11: "충청북도", 12: "충청남도",
    13: "전라북도", 14: "전라남도", 15: "경상북도", 16: "경상남도",
    17: "제주특별자치도",
}
SMALL_SAMPLE_CODES = [8, 17]  # 표본이 적은 지역(세종, 제주): 이름 옆에 * 표시

# 정렬 기준 상수
SORT_BY_SKILL = "고령층 활용능력 낮은 순"
SORT_BY_AWARENESS = "교육 인지도 낮은 순"

# 그래프 1 비교 항목
ITEMS_5 = [
    "문2.<br>스마트폰 보유",
    "문7.<br>스마트폰 이용능력",
    "문8.<br>생활 활용능력",
    "문19.<br>키오스크 이용",
    "문25.<br>AI 이용경험",
]

# 문7·문8 세부 문항 라벨
Q7_DETAIL_ITEMS = [
    ("Q7_1", "1) 환경설정(소리/보안 등)"),
    ("Q7_2", "2) 무선랜(와이파이) 설정"),
    ("Q7_3", "3) 파일을 PC로 이동"),
    ("Q7_4", "4) 파일/사진 타인 전송"),
    ("Q7_5", "5) 앱 설치/삭제/업데이트"),
    ("Q7_6", "6) 악성코드 검사/치료"),
    ("Q7_7", "7) 스마트기기 문서 작성"),
]

Q8_DETAIL_ITEMS = [
    ("Q8_1", "1) 도구용 앱 이용"),
    ("Q8_2", "2) 비대면 원격회의 참여"),
    ("Q8_3", "3) 스마트가전/IoT 이용"),
    ("Q8_4", "4) 디지털콘텐츠 편집"),
    ("Q8_5", "5) 과제/업무 협업"),
    ("Q8_6", "6) 온라인 간편결제 구매"),
    ("Q8_7", "7) 내비게이션/지도/교통"),
    ("Q8_8", "8) 키오스크 이용"),
    ("Q8_9", "9) 공인/휴대폰 인증"),
]

# 그래프 위 도구 버튼(확대·저장 등)을 숨겨 범례와 겹치지 않게 함
CHART_CONFIG = {"displayModeBar": False}

# 통일 색상 팔레트
COLOR_GENERAL = "#2563EB"      # 일반국민
COLOR_ELDERLY = "#EF4444"      # 고령층
COLOR_NEVER_HEARD = "#F59E0B"  # 문30 '들어본 적 없다'
AGE_COLORS = {
    "50대": "#60A5FA",
    "60대": "#FBBF24",
    "70대 이상": "#EF4444",
}
QUADRANT_COLORS = {
    "교육 사각지대 (최우선 지원)": "#DC2626",
    "교육은 닿지만 활용 부족": "#F59E0B",
    "자력 활용, 교육 홍보 필요": "#3B82F6",
    "상대적 양호": "#16A34A",
}


# ==============================================================================
# 3. 데이터 로드 및 검증 함수
# ==============================================================================
@st.cache_data
def load_survey_data(uploaded_file):
    """
    엑셀 파일의 첫 번째 시트에서 필요한 열만 읽어 수치형으로 변환하는 단일 로딩 함수
    """
    df = pd.read_excel(
        uploaded_file,
        sheet_name=0,
        usecols=lambda col: col in NEEDED_COLS,
    )
    for col in df.columns:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def validate_survey(df, expected_typ, file_label):
    """
    필수 열 존재 여부와 TYP 값(일반국민=1, 고령층=7)을 검증하고,
    오류 시 안내 메시지를 출력한 뒤 실행을 중단한다.
    """
    missing_cols = [col for col in NEEDED_COLS if col not in df.columns]
    if missing_cols:
        st.error(f"{file_label} 파일에 필요한 열이 없습니다: {', '.join(missing_cols)}")
        st.stop()

    if not (df["TYP"] == expected_typ).all():
        st.error(
            f"{file_label} 파일이 올바르지 않습니다. (TYP 값이 모두 {expected_typ}이어야 합니다) "
            "일반국민 파일과 고령층 파일을 서로 바꿔 업로드하지 않았는지 확인해 주세요."
        )
        st.stop()


def prepare_elderly_age(elderly_df):
    """
    고령층 데이터에만 ADQ1 연령대 매핑(1=50대, 2=60대, 3=70대 이상)을 적용한다.
    """
    df = elderly_df.copy()
    df["연령대"] = df["ADQ1"].map({1: "50대", 2: "60대", 3: "70대 이상"})
    return df


# ==============================================================================
# 4. 공통 계산 함수 (계산 로직과 화면 출력 분리)
# ==============================================================================
def weighted_rate(condition, weight):
    """
    가중 비율(%) = (조건 충족 시 1, 미충족 시 0) × WT의 합 ÷ WT의 합 × 100
    공백·결측은 조건 미충족(0)으로 처리하여 전체 응답자 기준 분모에 포함한다.
    """
    c = pd.to_numeric(condition, errors="coerce").fillna(0)
    w = pd.to_numeric(weight, errors="coerce")
    valid = w.notna()
    if valid.sum() == 0 or w[valid].sum() == 0:
        return 0.0
    return float((c[valid] * w[valid]).sum() / w[valid].sum() * 100)


def q7_skill_score(df):
    """문7 스마트폰 이용능력: Q7_1~Q7_7 각각 3점 이상이면 1, 아니면 0 후 응답자별 평균"""
    return (df[Q7_COLS] >= 3).mean(axis=1)


def q8_skill_score(df):
    """문8 생활 활용능력: Q8_1~Q8_9 각각 3점 이상이면 1, 아니면 0 후 응답자별 평균"""
    return (df[Q8_COLS] >= 3).mean(axis=1)


def extract_five_metrics(df):
    """
    문2(Q2K1_1_1 == 1), 문7(Q7_1~Q7_7 >= 3 평균), 문8(Q8_1~Q8_9 >= 3 평균),
    문19(Q19_5 >= 3), 문25(Q25 == 1) 5개 항목의 가중 비율(%)을 리스트로 반환
    """
    wt = df["WT"]
    q2_rate = weighted_rate(df["Q2K1_1_1"] == 1, wt)
    q7_rate = weighted_rate(q7_skill_score(df), wt)
    q8_rate = weighted_rate(q8_skill_score(df), wt)
    q19_rate = weighted_rate(df["Q19_5"] >= 3, wt)
    q25_rate = weighted_rate(df["Q25"] == 1, wt)
    return [q2_rate, q7_rate, q8_rate, q19_rate, q25_rate]


def calc_q30_experience_rate(df):
    """문30 정보화교육 참여 경험률(Q30 == 1) 가중 비율(%) 계산"""
    return weighted_rate(df["Q30"] == 1, df["WT"])


def calc_q30_never_heard_rate(df):
    """문30 정보화교육 '들어본 적 없다'(Q30 == 4) 가중 비율(%) 계산"""
    return weighted_rate(df["Q30"] == 4, df["WT"])


def build_section1_data(general_df, elderly_df):
    """
    KPI 카드, 섹션 1 그래프(일반국민 vs 고령층, 고령층 연령대별), 문7·문8 세부 문항 데이터를 계산
    """
    gen_vals = extract_five_metrics(general_df)
    el_vals = extract_five_metrics(elderly_df)
    gen_edu_exp = calc_q30_experience_rate(general_df)
    el_edu_exp = calc_q30_experience_rate(elderly_df)

    # 일반국민 vs 고령층 비교 테이블
    comp_rows = [
        {"항목": item, "집단": "일반국민", "비율(%)": round(val, 1)}
        for item, val in zip(ITEMS_5, gen_vals)
    ] + [
        {"항목": item, "집단": "고령층", "비율(%)": round(val, 1)}
        for item, val in zip(ITEMS_5, el_vals)
    ]
    df_comp = pd.DataFrame(comp_rows)

    # 고령층 연령대별 비교 테이블
    age_rows = []
    for age_label in ["50대", "60대", "70대 이상"]:
        sub = elderly_df[elderly_df["연령대"] == age_label]
        vals = extract_five_metrics(sub)
        for item_name, val in zip(ITEMS_5, vals):
            age_rows.append({
                "항목": item_name,
                "연령대": age_label,
                "비율(%)": round(val, 1),
            })
    df_age = pd.DataFrame(age_rows)

    # 문7·문8 세부 문항별 비율 (고령층)
    wt_all = elderly_df["WT"]
    df_q7_sub = pd.DataFrame([
        {
            "세부 문항": label,
            "가능 비율(%)": round(weighted_rate(elderly_df[col] >= 3, wt_all), 1),
        }
        for col, label in Q7_DETAIL_ITEMS
    ])
    df_q8_sub = pd.DataFrame([
        {
            "세부 문항": label,
            "가능 비율(%)": round(weighted_rate(elderly_df[col] >= 3, wt_all), 1),
        }
        for col, label in Q8_DETAIL_ITEMS
    ])

    return {
        "gen_vals": gen_vals,
        "el_vals": el_vals,
        "gen_edu_exp": gen_edu_exp,
        "el_edu_exp": el_edu_exp,
        "df_comp": df_comp,
        "df_age": df_age,
        "df_q7_sub": df_q7_sub,
        "df_q8_sub": df_q8_sub,
    }


def summarize_by_region(general_df, elderly_df):
    """지역별 일반국민·고령층 문8 활용능력, 격차, 고령층 문30 '들어본 적 없다' 비율 집계"""
    rows = []
    for code, region_name in REGION_MAP.items():
        elderly_region = elderly_df[elderly_df["ADQ101"] == code]
        general_region = general_df[general_df["ADQ101"] == code]

        elderly_skill = weighted_rate(q8_skill_score(elderly_region), elderly_region["WT"])
        general_skill = weighted_rate(q8_skill_score(general_region), general_region["WT"])
        never_heard = calc_q30_never_heard_rate(elderly_region)

        display_name = region_name + ("*" if code in SMALL_SAMPLE_CODES else "")
        rows.append({
            "지역코드": code,
            "지역명": display_name,
            "고령층_표본수": len(elderly_region),
            "고령층_활용능력": elderly_skill,
            "일반국민_활용능력": general_skill,
            "격차": general_skill - elderly_skill,
            "들어본적없다_비율": never_heard,
        })
    return pd.DataFrame(rows)


def national_elderly_values(elderly_df):
    """산점도 기준선: 고령층 전체에 가중치를 적용해 계산한 전국값"""
    skill = weighted_rate(q8_skill_score(elderly_df), elderly_df["WT"])
    never_heard = calc_q30_never_heard_rate(elderly_df)
    return skill, never_heard


def get_region_order(summary_df, sort_criterion):
    """선택한 정렬 기준에 따른 지역 순서 리스트 반환 (그래프 2·3 공통 적용)"""
    if sort_criterion == SORT_BY_SKILL:
        sorted_df = summary_df.sort_values("고령층_활용능력", ascending=True)
    else:
        sorted_df = summary_df.sort_values("들어본적없다_비율", ascending=False)
    return sorted_df["지역명"].tolist()


def classify_quadrant(skill, never_heard, national_skill, national_never_heard):
    """전국 기준선 대비 4개 사분면 구역 분류"""
    if skill < national_skill:
        if never_heard > national_never_heard:
            return "교육 사각지대 (최우선 지원)"
        return "교육은 닿지만 활용 부족"
    if never_heard > national_never_heard:
        return "자력 활용, 교육 홍보 필요"
    return "상대적 양호"


# ==============================================================================
# 5. 그래프 생성 함수 (모두 Plotly 사용, 소수점 첫째 자리 % 레이블 통일)
# ==============================================================================
def draw_graph1_comparison(df_comp):
    """그래프 1-좌: 일반국민 vs 고령층 5대 문항 비교"""
    fig = px.bar(
        df_comp,
        x="항목",
        y="비율(%)",
        color="집단",
        barmode="group",
        text="비율(%)",
        color_discrete_map={"일반국민": COLOR_GENERAL, "고령층": COLOR_ELDERLY},
    )
    fig.update_traces(
        texttemplate="%{text:.1f}%",
        textposition="outside",
        textfont=dict(size=10.5),
    )
    fig.update_layout(
        height=440,
        yaxis=dict(range=[0, 115], title="비율 (%)"),
        xaxis=dict(title=""),
        legend=dict(title="", orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=20, r=20, t=40, b=20),
    )
    return fig


def draw_graph1_age(df_age):
    """그래프 1-우: 고령층 연령대별(50대·60대·70대 이상) 5대 문항 비교"""
    fig = px.bar(
        df_age,
        x="항목",
        y="비율(%)",
        color="연령대",
        barmode="group",
        text="비율(%)",
        color_discrete_map=AGE_COLORS,
    )
    fig.update_traces(
        texttemplate="%{text:.1f}%",
        textposition="outside",
        textfont=dict(size=10.5),
    )
    fig.update_layout(
        height=440,
        yaxis=dict(range=[0, 115], title="비율 (%)"),
        xaxis=dict(title=""),
        legend=dict(title="", orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=20, r=20, t=40, b=20),
    )
    return fig


def draw_detail_bar(df_sub, bar_color):
    """문7·문8 세부 문항별 가로 막대그래프"""
    fig = px.bar(
        df_sub,
        x="가능 비율(%)",
        y="세부 문항",
        orientation="h",
        text="가능 비율(%)",
    )
    fig.update_traces(
        texttemplate="%{text:.1f}%",
        textposition="outside",
        marker_color=bar_color,
    )
    fig.update_xaxes(range=[0, 108], title="가능 비율 (%)")
    fig.update_yaxes(title="")
    fig.update_layout(height=340, margin=dict(l=10, r=20, t=20, b=10))
    return fig


def apply_region_axis(fig, region_order):
    """가로 막대그래프 y축을 지정한 지역 순서로 고정(1위가 맨 위)"""
    fig.update_yaxes(
        categoryorder="array",
        categoryarray=region_order,
        autorange="reversed",
        title="",
    )


def draw_graph2(summary_df, region_order):
    """그래프 2: 지역별 문8 생활 활용능력 (일반국민 vs 고령층)"""
    fig = go.Figure()
    fig.add_trace(go.Bar(
        y=summary_df["지역명"],
        x=summary_df["일반국민_활용능력"],
        name="일반국민",
        orientation="h",
        marker_color=COLOR_GENERAL,
        text=[f"{v:.1f}%" for v in summary_df["일반국민_활용능력"]],
        textposition="outside",
        hovertemplate="%{y}<br>일반국민: %{x:.1f}%<extra></extra>",
    ))
    fig.add_trace(go.Bar(
        y=summary_df["지역명"],
        x=summary_df["고령층_활용능력"],
        name="고령층",
        orientation="h",
        marker_color=COLOR_ELDERLY,
        text=[
            f"{v:.1f}% (격차 {-gap:+.1f}%p)"
            for v, gap in zip(summary_df["고령층_활용능력"], summary_df["격차"])
        ],
        textposition="outside",
        customdata=summary_df["고령층_표본수"],
        hovertemplate="%{y}<br>고령층: %{x:.1f}%<br>고령층 표본 수: %{customdata}명<extra></extra>",
    ))
    fig.update_layout(
        barmode="group",
        height=620,
        xaxis=dict(range=[0, 125], title="생활 활용능력 (%)"),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=10, r=20, t=40, b=20),
        uniformtext_minsize=8,
    )
    apply_region_axis(fig, region_order)
    return fig


def draw_graph3(summary_df, region_order):
    """그래프 3: 지역별 고령층 정보화교육 '들어본 적 없다' 비율"""
    fig = go.Figure(go.Bar(
        y=summary_df["지역명"],
        x=summary_df["들어본적없다_비율"],
        orientation="h",
        marker_color=COLOR_NEVER_HEARD,
        text=[f"{v:.1f}%" for v in summary_df["들어본적없다_비율"]],
        textposition="outside",
        customdata=summary_df["고령층_표본수"],
        hovertemplate="%{y}<br>들어본 적 없다: %{x:.1f}%<br>고령층 표본 수: %{customdata}명<extra></extra>",
        name="들어본 적 없다",
        cliponaxis=False,
    ))
    fig.update_layout(
        height=620,
        xaxis=dict(range=[0, 118], title="'들어본 적 없다' 비율 (%)"),
        margin=dict(l=10, r=20, t=40, b=20),
        showlegend=False,
    )
    apply_region_axis(fig, region_order)
    return fig


def draw_graph4(summary_df, national_skill, national_never_heard):
    """그래프 4: 고령층 활용능력 vs 교육 미인지 산점도 (전국값 기준 4개 구역)"""
    plot_df = summary_df.copy()
    plot_df["구역"] = [
        classify_quadrant(s, n, national_skill, national_never_heard)
        for s, n in zip(plot_df["고령층_활용능력"], plot_df["들어본적없다_비율"])
    ]

    fig = px.scatter(
        plot_df,
        x="고령층_활용능력",
        y="들어본적없다_비율",
        color="구역",
        text="지역명",
        color_discrete_map=QUADRANT_COLORS,
        category_orders={"구역": list(QUADRANT_COLORS.keys())},
        custom_data=["고령층_표본수"],
    )
    fig.update_traces(
        textposition="top center",
        marker=dict(size=13, line=dict(width=1, color="white")),
        hovertemplate=(
            "%{text}<br>활용능력: %{x:.1f}%<br>들어본 적 없다: %{y:.1f}%"
            "<br>고령층 표본 수: %{customdata[0]}명<extra></extra>"
        ),
    )

    # 고령층 전체 가중 전국값 기준선
    fig.add_vline(
        x=national_skill,
        line_dash="dash",
        line_color="#6B7280",
        annotation_text=f"전국 평균 {national_skill:.1f}%",
        annotation_position="bottom right",
    )
    fig.add_hline(
        y=national_never_heard,
        line_dash="dash",
        line_color="#6B7280",
        annotation_text=f"전국 평균 {national_never_heard:.1f}%",
        annotation_position="top right",
    )

    # 4개 사분면 라벨 표시
    corner_labels = [
        (0.01, 0.99, "left", "top", "교육 사각지대 (최우선 지원)"),
        (0.01, 0.01, "left", "bottom", "교육은 닿지만 활용 부족"),
        (0.99, 0.99, "right", "top", "자력 활용, 교육 홍보 필요"),
        (0.99, 0.01, "right", "bottom", "상대적 양호"),
    ]
    for x, y, xanchor, yanchor, label in corner_labels:
        fig.add_annotation(
            x=x,
            y=y,
            xref="paper",
            yref="paper",
            xanchor=xanchor,
            yanchor=yanchor,
            showarrow=False,
            text=f"<b>{label}</b>",
            font=dict(size=12, color=QUADRANT_COLORS[label]),
        )

    x_min, x_max = plot_df["고령층_활용능력"].min(), plot_df["고령층_활용능력"].max()
    y_min, y_max = plot_df["들어본적없다_비율"].min(), plot_df["들어본적없다_비율"].max()
    fig.update_layout(
        height=580,
        xaxis=dict(title="고령층 생활 활용능력 (%)", range=[x_min - 3, x_max + 3]),
        yaxis=dict(title="정보화교육 '들어본 적 없다' 비율 (%)", range=[y_min - 6, y_max + 9]),
        legend=dict(title="", orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=20, r=20, t=50, b=20),
    )
    return fig, plot_df


# ==============================================================================
# 6. 메인 실행 함수 (화면 구성)
# ==============================================================================
def main():
    # --------------------------------------------------------------------------
    # [상단] 대시보드 제목 및 설명
    # --------------------------------------------------------------------------
    st.title("📊 지역별 고령층 디지털 소외 실태 분석")
    st.markdown(
        "스마트폰 보유율은 높지만 실제 활용 능력은 낮은 고령층의 디지털 격차를 확인하고, "
        "지역별로 교육이 필요한 곳에 교육 정보가 닿고 있는지 분석합니다."
    )

    # --------------------------------------------------------------------------
    # [사이드바] 통합 데이터 업로더 2개 & 그래프 2·3 정렬 라디오 버튼
    # --------------------------------------------------------------------------
    st.sidebar.header("실태조사 데이터 업로드")
    general_file = st.sidebar.file_uploader(
        "① 일반국민 실태조사 DATA (XLSX)", type=["xlsx"]
    )
    elderly_file = st.sidebar.file_uploader(
        "② 고령층 실태조사 DATA (XLSX)", type=["xlsx"]
    )

    st.sidebar.divider()
    st.sidebar.subheader("지역별 그래프 정렬 기준")
    sort_criterion = st.sidebar.radio(
        "정렬 기준을 선택하세요. (섹션 2 그래프에 동시 적용)",
        options=[SORT_BY_SKILL, SORT_BY_AWARENESS],
        index=0,
    )
    if sort_criterion == SORT_BY_SKILL:
        st.sidebar.caption("디지털 교육이 시급한 지역 순으로 정렬합니다.")
    else:
        st.sidebar.caption("교육 정보가 닿지 않는 지역('들어본 적 없다' 비율 높은 순)으로 정렬합니다.")

    # 자료 출처
    st.sidebar.divider()
    st.sidebar.subheader("자료 출처")
    st.sidebar.caption(
        "한국지능정보사회진흥원, 「2025년 디지털정보격차 실태조사」 원자료 (공공데이터포털)"
    )

    # 두 파일이 모두 업로드되지 않으면 안내 후 중단 (그래프 미출력)
    if general_file is None or elderly_file is None:
        st.info("사이드바에서 ① 일반국민 실태조사 DATA와 ② 고령층 실태조사 DATA(XLSX) 파일을 모두 업로드해 주세요.")
        return

    # --------------------------------------------------------------------------
    # [데이터 로드 및 검증]
    # --------------------------------------------------------------------------
    with st.spinner("실태조사 데이터를 불러오고 검증하는 중입니다..."):
        general_df = load_survey_data(general_file)
        elderly_df = load_survey_data(elderly_file)

    validate_survey(general_df, 1, "일반국민")
    validate_survey(elderly_df, 7, "고령층")
    elderly_df = prepare_elderly_age(elderly_df)

    # --------------------------------------------------------------------------
    # [지표 및 요약 데이터 일괄 계산]
    # --------------------------------------------------------------------------
    sec1_data = build_section1_data(general_df, elderly_df)
    summary_df = summarize_by_region(general_df, elderly_df)
    region_order = get_region_order(summary_df, sort_criterion)
    national_skill, national_never_heard = national_elderly_values(elderly_df)

    # --------------------------------------------------------------------------
    # [KPI 카드 5개 (한 줄 배치)]
    # --------------------------------------------------------------------------
    gen_vals = sec1_data["gen_vals"]
    el_vals = sec1_data["el_vals"]
    gen_edu_exp = sec1_data["gen_edu_exp"]
    el_edu_exp = sec1_data["el_edu_exp"]

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric(
        "문2. 스마트폰 보유율(고령층)",
        f"{el_vals[0]:.1f}%",
        delta=f"{el_vals[0] - gen_vals[0]:+.1f}%p (일반국민 대비)",
    )
    k2.metric(
        "문7. 스마트폰 이용능력(고령층)",
        f"{el_vals[1]:.1f}%",
        delta=f"{el_vals[1] - gen_vals[1]:+.1f}%p (일반국민 대비)",
        delta_color="normal",
    )
    k3.metric(
        "문8. 생활 활용능력(고령층)",
        f"{el_vals[2]:.1f}%",
        delta=f"{el_vals[2] - gen_vals[2]:+.1f}%p (일반국민 대비)",
        delta_color="normal",
    )
    k4.metric(
        "문25. AI 이용 경험률(고령층)",
        f"{el_vals[4]:.1f}%",
        delta=f"{el_vals[4] - gen_vals[4]:+.1f}%p (일반국민 대비)",
        delta_color="normal",
    )
    k5.metric(
        "문30. 정보화교육 참여 경험률(고령층)",
        f"{el_edu_exp:.1f}%",
        delta=f"{el_edu_exp - gen_edu_exp:+.1f}%p (일반국민 대비)",
        delta_color="normal",
    )

    st.divider()

    # --------------------------------------------------------------------------
    # [섹션 1] 일반국민 vs 고령층 디지털 활용 격차
    # --------------------------------------------------------------------------
    st.header("1. 일반국민 vs 고령층 디지털 활용 격차")
    left_col1, right_col1 = st.columns([1.1, 1.35], gap="large")

    with left_col1:
        st.subheader("일반국민 vs 고령층 비교")
        st.plotly_chart(draw_graph1_comparison(sec1_data["df_comp"]), use_container_width=True, config=CHART_CONFIG)
        st.caption("일반국민 표본에는 고령층(만 50세 이상) 응답자도 포함되어 있습니다.")

    with right_col1:
        st.subheader("고령층 연령대별 비교 (50대·60대·70대 이상)")
        st.plotly_chart(draw_graph1_age(sec1_data["df_age"]), use_container_width=True, config=CHART_CONFIG)
        st.caption(
            "연령대가 높아질수록 스마트폰 보유율 대비 이용능력·생활활용·키오스크·AI 경험 격차가 커집니다."
        )

    # 문7·문8 세부 문항 expander
    with st.expander("[상세 보기] 문7(스마트폰 이용능력) 및 문8(생활 활용능력) 세부 문항별 비율"):
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**[문7] 스마트폰 이용 능력 세부 현황 (고령층)**")
            st.plotly_chart(
                draw_detail_bar(sec1_data["df_q7_sub"], COLOR_GENERAL),
                use_container_width=True,
                config=CHART_CONFIG,
            )
        with c2:
            st.markdown("**[문8] 생활 활용 능력 세부 현황 (고령층)**")
            st.plotly_chart(
                draw_detail_bar(sec1_data["df_q8_sub"], COLOR_NEVER_HEARD),
                use_container_width=True,
                config=CHART_CONFIG,
            )

    st.divider()

    # --------------------------------------------------------------------------
    # [섹션 2] 지역별 고령층 활용능력과 교육 인지도
    # --------------------------------------------------------------------------
    st.header("2. 지역별 고령층 활용능력과 교육 인지도")
    left_col2, right_col2 = st.columns(2, gap="large")

    with left_col2:
        st.subheader("지역별 생활 활용능력 (일반국민 vs 고령층)")
        st.plotly_chart(draw_graph2(summary_df, region_order), use_container_width=True, config=CHART_CONFIG)
        st.caption("일반국민 표본에는 고령층(만 50세 이상) 응답자도 포함되어 있습니다.")

    with right_col2:
        st.subheader("지역별 고령층 정보화교육 '들어본 적 없다' 비율")
        st.plotly_chart(draw_graph3(summary_df, region_order), use_container_width=True, config=CHART_CONFIG)

    st.divider()

    # --------------------------------------------------------------------------
    # [섹션 3] 교육 우선 지원 지역 도출
    # --------------------------------------------------------------------------
    st.header("3. 교육 우선 지원 지역 도출")
    fig4, quadrant_df = draw_graph4(summary_df, national_skill, national_never_heard)
    st.plotly_chart(fig4, use_container_width=True, config=CHART_CONFIG)

    blind_spots = (
        quadrant_df[quadrant_df["구역"] == "교육 사각지대 (최우선 지원)"]
        .sort_values("고령층_활용능력")["지역명"]
        .tolist()
    )
    blind_spots_text = ", ".join(blind_spots) if blind_spots else "해당 지역 없음"
    st.markdown(f"**교육 사각지대 (최우선 지원) 지역:** {blind_spots_text}")

    # --------------------------------------------------------------------------
    # [하단 안내문] 표본 수 주의 경고, 가중 비율 안내, 자료 출처
    # --------------------------------------------------------------------------
    sample_counts = summary_df.set_index("지역코드")["고령층_표본수"]
    st.warning(
        f"세종특별자치시({sample_counts[8]}명)와 제주특별자치도({sample_counts[17]}명)는 "
        "고령층 응답자 수가 적어 해석 시 주의가 필요합니다. (그래프에 * 표시)"
    )
    st.caption("지역 단위 가중 비율은 전국 단위로 설계된 가중치를 지역별로 적용한 참고용 추정치입니다.")
    st.caption("자료 출처: 한국지능정보사회진흥원, 2025년 디지털정보격차 실태조사")


if __name__ == "__main__":
    main()