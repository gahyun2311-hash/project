"""
신규 주문 투입 가부 판단용 Streamlit 앱

- 신규 주문 엑셀 업로드
- 기존 통합 파이프라인(4.integrated_pipeline.py + 5.process_merged_orders.py) 실행
- merged_orders_processed.xlsx 에서 업로드한 주문만 필터링하여
  '주문투입가부(최종)' 및 관련 지표를 화면에 표시

실행 방법:
    streamlit run streamlit_new_order_app.py
"""

import os
import runpy
from pathlib import Path
from io import BytesIO

import pandas as pd
import streamlit as st
import altair as alt

# 프로젝트 기본 경로 (다른 스크립트와 동일하게 고정)
BASE_DIR = r"C:\Users\user\Desktop\프로젝트"

# 기존 파이프라인이 사용하는 파일 경로 (4.integrated_pipeline.py 기준)
INPUT_FILE_FIXED = os.path.join(
    BASE_DIR,
    "input_new_orders_60_251201_251203_OSA_null_yields_dates_missing_on_width_thick_hot.xlsx",
)
MERGED_PROCESSED_FILE = os.path.join(BASE_DIR, "merged_orders_processed.xlsx")
OLD_ORDER_FILE_FIXED = os.path.join(BASE_DIR, "old_order.xlsx")
PREDICTION_LOG_FILE = os.path.join(BASE_DIR, "prediction_log.txt")


def run_script(path: str):
    """주어진 파이썬 스크립트를 별도 모듈처럼 실행"""
    if not os.path.exists(path):
        st.error(f"[오류] 스크립트를 찾을 수 없습니다: {path}")
        return

    try:
        with st.spinner(f"{os.path.basename(path)} 실행 중..."):
            runpy.run_path(path, run_name="__main__")
        st.success(f"[완료] {os.path.basename(path)} 실행 완료")
    except Exception as e:
        st.error(f"[오류] {os.path.basename(path)} 실행 중 예외 발생: {e}")
        import traceback

        st.exception(e)


def save_uploaded_file_to_input_path(uploaded_file) -> Path:
    """
    업로드된 신규 주문 엑셀을 기존 파이프라인이 기대하는 고정 경로로 저장
    (4.integrated_pipeline.py 의 input_file 경로를 그대로 활용)
    """
    os.makedirs(BASE_DIR, exist_ok=True)
    dest_path = Path(INPUT_FILE_FIXED)

    # 업로드 파일을 바로 고정 경로로 덮어쓰기
    with open(dest_path, "wb") as f:
        f.write(uploaded_file.getbuffer())

    return dest_path


def save_uploaded_old_order_to_path(uploaded_file) -> Path:
    """
    업로드된 기존 투입 오더 엑셀을 old_order.xlsx 경로로 저장
    (4.integrated_pipeline.py 의 old_order_file 경로를 그대로 활용)
    """
    os.makedirs(BASE_DIR, exist_ok=True)
    dest_path = Path(OLD_ORDER_FILE_FIXED)

    with open(dest_path, "wb") as f:
        f.write(uploaded_file.getbuffer())

    return dest_path


def find_width_column(df: pd.DataFrame):
    """폭(주문폭/제품폭 등) 관련 컬럼 자동 탐색"""
    for col in df.columns:
        col_str = str(col)
        if "폭" in col_str:
            return col
    for name in ["주문폭", "제품폭", "폭", "width", "WIDTH"]:
        if name in df.columns:
            return name
    return None


def run_full_pipeline():
    """4.integrated_pipeline.py 기반 통합 파이프라인 실행

    4.integrated_pipeline.py 안에서
      - 전처리
      - ML 예측
      - old_order 병합
      - merged_orders 처리(기존 5.process_merged_orders.py 역할 포함)
    까지 모두 수행하여 최종적으로 merged_orders_processed.xlsx 를 생성합니다.
    """
    # 작업 디렉토리를 프로젝트 폴더로 변경
    try:
        os.chdir(BASE_DIR)
    except Exception as e:
        st.warning(f"[경고] 작업 디렉토리 변경 실패: {e}")

    integrated_path = os.path.join(BASE_DIR, "4.integrated_pipeline.py")

    # 4.integrated_pipeline.py 내부에서 이미 merged_orders 처리(기존 5번 스크립트 기능)를
    # 수행하고 merged_orders_processed.xlsx 를 생성하므로, 여기서는 4번만 실행하면 됩니다.
    run_script(integrated_path)


def load_results_for_uploaded_orders(uploaded_df: pd.DataFrame) -> pd.DataFrame:
    """
    merged_orders_processed.xlsx 에서 업로드한 주문(오더번호 기준)만 필터링
    """
    if not os.path.exists(MERGED_PROCESSED_FILE):
        st.error(f"[오류] 결과 파일을 찾을 수 없습니다: {MERGED_PROCESSED_FILE}")
        return pd.DataFrame()

    try:
        df_all = pd.read_excel(MERGED_PROCESSED_FILE)
    except Exception as e:
        st.error(f"[오류] 결과 파일 읽기 실패: {e}")
        return pd.DataFrame()

    if "오더번호" not in uploaded_df.columns:
        st.error("업로드한 엑셀에 '오더번호' 컬럼이 없습니다. 기존 포맷을 확인해주세요.")
        return pd.DataFrame()
    if "오더번호" not in df_all.columns:
        st.error("결과 파일에 '오더번호' 컬럼이 없습니다. 파이프라인 결과를 확인해주세요.")
        return pd.DataFrame()

    uploaded_orders = (
        uploaded_df["오더번호"].astype(str).str.strip().unique().tolist()
    )
    df_all["오더번호_key"] = df_all["오더번호"].astype(str).str.strip()

    df_result = df_all[df_all["오더번호_key"].isin(uploaded_orders)].copy()
    df_result.drop(columns=["오더번호_key"], inplace=True, errors="ignore")

    return df_result


def parse_ml_log() -> pd.DataFrame:
    """
    prediction_log.txt 에서 ML 성능 지표를 파싱하여 DataFrame으로 반환
    - task: 실수율 / 불량율
    - model: RandomForest / GradientBoosting / XGBoost / LightGBM / CatBoost
    - R2, MAE, RMSE
    - is_best: 해당 task에서 최고 성능 모델 여부
    """
    if not os.path.exists(PREDICTION_LOG_FILE):
        return pd.DataFrame()

    try:
        with open(PREDICTION_LOG_FILE, "r", encoding="utf-8") as f:
            lines = f.readlines()
    except Exception:
        return pd.DataFrame()

    records = []
    best_model_by_task = {}
    current_task = None
    current_model = None

    for raw in lines:
        line = raw.strip()
        if not line:
            continue

        # 어떤 타겟(실수율/불량율)을 학습 중인지 구분
        if "실수율 예측 모델 학습" in line:
            current_task = "실수율"
            current_model = None
            continue
        if "불량율 예측 모델 학습" in line:
            current_task = "불량율"
            current_model = None
            continue

        # 모델별 학습 시작 로그
        if "Random Forest 학습 중" in line:
            current_model = "RandomForest"
            continue
        if "Gradient Boosting 학습 중" in line:
            current_model = "GradientBoosting"
            continue
        if "XGBoost 학습 중" in line:
            current_model = "XGBoost"
            continue
        if "LightGBM 학습 중" in line:
            current_model = "LightGBM"
            continue
        if "CatBoost 학습 중" in line:
            current_model = "CatBoost"
            continue

        # 성능 지표 로그 (R², MAE, RMSE)
        if "R²:" in line and current_task and current_model:
            # 예: R²: 0.9000, MAE: 0.0123, RMSE: 0.0345
            try:
                parts = line.replace("R²:", "R2:").split(",")
                vals = {}
                for p in parts:
                    if ":" in p:
                        k, v = p.split(":", 1)
                        vals[k.strip()] = float(v.strip())
                records.append(
                    {
                        "task": current_task,
                        "model": current_model,
                        "R2": vals.get("R2"),
                        "MAE": vals.get("MAE"),
                        "RMSE": vals.get("RMSE"),
                    }
                )
            except Exception:
                # 파싱 실패 시 해당 줄은 무시
                pass
            continue

        # 최고 성능 모델 정보
        if "최고 성능 모델:" in line and current_task:
            # 예: 최고 성능 모델: RandomForest
            try:
                best_name = line.split("최고 성능 모델:")[-1].strip()
                best_model_by_task[current_task] = best_name
            except Exception:
                pass

    if not records:
        return pd.DataFrame()

    df = pd.DataFrame(records)
    if not df.empty:
        df["is_best"] = df.apply(
            lambda r: r["model"] == best_model_by_task.get(r["task"]), axis=1
        )
    return df


def show_ml_metrics_page():
    """ML 성능 측정 결과 전용 페이지"""
    st.title("ML 성능 측정 결과")
    st.markdown(
        """
        파이프라인 실행 시 생성되는 `prediction_log.txt`에서  
        **실수율 / 불량율 예측 모델의 성능 지표(R², MAE, RMSE)**를 정리해 보여줍니다.
        """
    )

    if not os.path.exists(PREDICTION_LOG_FILE):
        st.info(
            "아직 파이프라인이 한 번도 실행되지 않아 `prediction_log.txt` 파일이 없습니다.\n\n"
            "- 왼쪽 사이드바의 **신규 주문 분석** 페이지에서 파이프라인을 한 번 실행한 뒤 다시 확인해주세요."
        )
        return

    df_metrics = parse_ml_log()
    if df_metrics.empty:
        st.warning(
            "`prediction_log.txt`에서 ML 성능 정보를 찾지 못했습니다.\n\n"
            "- 최근에 파이프라인이 정상적으로 실행되었는지,\n"
            "- `4.integrated_pipeline.py`의 ML 학습 단계가 오류 없이 완료되었는지 확인해주세요."
        )
    else:
        st.subheader("모델별 성능 요약 (표)")

        # 보기 좋게 컬럼명/정렬 변경
        df_display = df_metrics.copy()
        df_display["타겟"] = df_display["task"]
        df_display["모델"] = df_display["model"]
        df_display["R²"] = df_display["R2"]
        df_display["최고모델여부"] = df_display["is_best"].map(
            {True: "최고 모델", False: ""}
        )
        df_display = df_display[
            ["타겟", "모델", "R²", "MAE", "RMSE", "최고모델여부"]
        ].sort_values(["타겟", "R²"], ascending=[True, False])

        st.dataframe(
            df_display,
            use_container_width=True,
            column_config={
                "타겟": st.column_config.Column(width=80),
                "모델": st.column_config.Column(width=140),
                "R²": st.column_config.NumberColumn(format="%.4f", width=80),
                "MAE": st.column_config.NumberColumn(format="%.4f", width=90),
                "RMSE": st.column_config.NumberColumn(format="%.4f", width=90),
                "최고모델여부": st.column_config.Column(width=110),
            },
        )

        st.markdown("---")
        st.subheader("모델별 성능 비교 그래프")

        # 공통 색상/순서 설정 (파스텔 톤)
        target_order = ["실수율", "불량율"]
        target_colors = ["#AECBFA", "#FFD8B5"]  # 파스텔 블루(실수율), 파스텔 오렌지(불량율)

        base_chart = alt.Chart(df_metrics).encode(
            # X축 라벨(모델 이름) 아래에 실수율/불량율 막대 두 개가 같이 올라오도록 설정
            # labelAngle=90 으로 X축 라벨을 세로(90도 회전)로 표시
            x=alt.X(
                "model:N",
                title="ML 모델",
                axis=alt.Axis(labelAngle=90),
            ),
            # xOffset은 task별로 자동 그룹핑만 사용하고, range는 Vega-Lite 기본값에 맡김
            # → 각 모델 라벨 중심을 기준으로 실수율/불량율 막대가 나란히 올라가게 됨
            xOffset=alt.XOffset("task:N", sort=target_order),
            color=alt.Color(
                "task:N",
                title="타겟",
                scale=alt.Scale(domain=target_order, range=target_colors),
                sort=target_order,
            ),
            tooltip=[
                alt.Tooltip("task:N", title="타겟"),
                alt.Tooltip("model:N", title="모델"),
            ],
        )

        # 1) R² 그래프
        st.markdown("**R² (결정계수)**")
        chart_r2 = (
            base_chart.mark_bar(size=20)
            .encode(
                y=alt.Y("R2:Q", title="R²"),
                tooltip=base_chart.encoding.tooltip
                + [alt.Tooltip("R2:Q", title="R²", format=".4f")],
            )
            .properties(height=260)
        )
        st.altair_chart(chart_r2, use_container_width=True)

        # 2) MAE / 3) RMSE 그래프를 좌우 나란히 배치
        col_left, col_right = st.columns(2)

        # 2) MAE 그래프 (왼쪽)
        with col_left:
            st.markdown("**MAE (Mean Absolute Error)**")
            chart_mae = (
                base_chart.mark_bar(size=20)
                .encode(
                    y=alt.Y("MAE:Q", title="MAE"),
                    tooltip=base_chart.encoding.tooltip
                    + [alt.Tooltip("MAE:Q", title="MAE", format=".4f")],
                )
                .properties(height=260)
            )
            st.altair_chart(chart_mae, use_container_width=True)

        # 3) RMSE 그래프 (오른쪽)
        with col_right:
            st.markdown("**RMSE (Root Mean Squared Error)**")
            chart_rmse = (
                base_chart.mark_bar(size=20)
                .encode(
                    y=alt.Y("RMSE:Q", title="RMSE"),
                    tooltip=base_chart.encoding.tooltip
                    + [alt.Tooltip("RMSE:Q", title="RMSE", format=".4f")],
                )
                .properties(height=260)
            )
            st.altair_chart(chart_rmse, use_container_width=True)

    with st.expander("원본 로그 내용 보기 (prediction_log.txt)"):
        try:
            with open(PREDICTION_LOG_FILE, "r", encoding="utf-8") as f:
                log_text = f.read()
            st.text_area(
                "로그 내용", log_text, height=400, label_visibility="collapsed"
            )
        except Exception as e:
            st.error(f"로그 파일을 읽는 중 오류가 발생했습니다: {e}")


def main():
    st.set_page_config(
        page_title="전기강판 신규 주문 투입 가부 판단 대시보드",
        layout="wide",
    )

    st.title("전기강판 신규 주문 투입 가부 판단 대시보드")
    st.markdown(
        """
        신규 주문 엑셀을 업로드하면,
        **전처리 → ML 예측 → merged_orders 후처리** 파이프라인을 실행하여
        각 주문의 **'주문투입가부(최종)'** 및 필요한 경우 **수정 주문량 제안**을 보여줍니다.
        """
    )

    # 페이지 선택 (신규 주문 분석 / ML 성능 측정 결과)
    page = st.sidebar.radio(
        "페이지 선택",
        ["신규 주문 분석", "ML 성능 측정 결과"],
    )

    if page == "ML 성능 측정 결과":
        show_ml_metrics_page()
        return

    # 아래는 "신규 주문 분석" 페이지 내용
    st.sidebar.header("1. 신규 주문 업로드")
    uploaded_file = st.sidebar.file_uploader(
        "신규 주문 엑셀 파일 (.xlsx)", type=["xlsx"]
    )

    st.sidebar.header("2. 기존 투입 오더 업로드")
    uploaded_old_order_file = st.sidebar.file_uploader(
        "기존 투입 오더 엑셀 파일 (.xlsx)", type=["xlsx"], key="old_order_uploader"
    )

    run_button = st.sidebar.button("투입 가능 여부 분석 실행", type="primary")

    # 기존 투입 오더 업로드 시 Grade별 분포 그래프 표시
    if uploaded_old_order_file is not None:
        st.subheader("기존 투입 오더 분석 (Grade 기준)")
        try:
            df_old = pd.read_excel(uploaded_old_order_file)
        except Exception as e:
            st.error(f"[오류] 기존 투입 오더 엑셀을 읽는 데 실패했습니다: {e}")
            df_old = None

        if df_old is not None:
            # Grade 컬럼 존재 여부 확인
            if "Grade" not in df_old.columns:
                st.info("기존 투입 오더에 'Grade' 컬럼이 없어 Grade별 분석을 수행할 수 없습니다.")
            else:
                # 공통 색상/순서 정의
                pastel_colors = [
                    "#AEC6CF",  # 파스텔 블루
                    "#FFB3BA",  # 파스텔 레드
                    "#FFDFBA",  # 파스텔 오렌지
                    "#FFFFBA",  # 파스텔 옐로우
                    "#Baffc9",  # 파스텔 그린
                    "#BDB2FF",  # 파스텔 퍼플
                ]
                grade_order = ["Hyper NO", "HNO", "MNO", "LNO"]

                # 좌/우 그래프 사이에 구분선이 들어가도록 3열 레이아웃 사용
                col_left, col_mid, col_right = st.columns([1, 0.04, 1])

                # 가운데 세로 연한 실선
                with col_mid:
                    st.markdown(
                        "<div style='border-left: 1px solid #eeeeee; height: 380px; margin: 0 auto;'></div>",
                        unsafe_allow_html=True,
                    )

                # 1) 왼쪽: Grade별 총 주문량 분포 (파스텔 톤 색상)
                with col_left:
                    if "주문량" in df_old.columns:
                        qty_by_grade = (
                            df_old.groupby("Grade")["주문량"]
                            .sum()
                            .reset_index()
                            .rename(columns={"주문량": "총주문량"})
                        )
                        # 천톤 단위 변환
                        qty_by_grade["총주문량(천톤)"] = qty_by_grade["총주문량"] / 1000.0
                        st.markdown("**Grade별 총 주문량**")
                        qty_chart = (
                            alt.Chart(qty_by_grade)
                            .mark_bar()
                            .encode(
                                x=alt.X(
                                    "Grade:N",
                                    title="Grade",
                                    sort=grade_order,
                                ),
                                y=alt.Y(
                                    "총주문량(천톤):Q",
                                    title="총 주문량 (천톤)",
                                    axis=alt.Axis(format=".1f"),
                                ),
                                color=alt.Color(
                                    "Grade:N",
                                    scale=alt.Scale(
                                        domain=grade_order,
                                        range=pastel_colors,
                                    ),
                                    legend=None,
                                ),
                                tooltip=[
                                    alt.Tooltip("Grade:N", title="Grade"),
                                    alt.Tooltip("총주문량(천톤):Q", title="총 주문량 (천톤)", format=".1f"),
                                ],
                            )
                            .properties(height=340)
                        )
                        st.altair_chart(qty_chart, use_container_width=True)
                        # 그래프 간 여백 확보
                        st.markdown("<div style='height: 20px;'></div>", unsafe_allow_html=True)
                    else:
                        st.info("'주문량' 컬럼이 없어 Grade별 주문량 분포를 표시할 수 없습니다.")

                # 2) 오른쪽: 코팅 타입별 총 주문량 그래프
                with col_right:
                    if "코팅" in df_old.columns and "주문량" in df_old.columns:
                        st.markdown("**코팅 타입별 총 주문량**")
                        coating_qty = (
                            df_old.groupby("코팅")["주문량"]
                            .sum()
                            .reset_index()
                            .rename(columns={"주문량": "총주문량"})
                        )
                        coating_qty["총주문량(천톤)"] = coating_qty["총주문량"] / 1000.0

                        coating_chart = (
                            alt.Chart(coating_qty)
                            .mark_bar()
                            .encode(
                                x=alt.X("코팅:N", title="코팅 타입", sort="ascending"),
                                y=alt.Y(
                                    "총주문량(천톤):Q",
                                    title="",
                                    axis=alt.Axis(format=".1f"),
                                ),
                                color=alt.Color(
                                    "코팅:N",
                                    scale=alt.Scale(range=pastel_colors),
                                    legend=None,
                                ),
                                tooltip=[
                                    alt.Tooltip("코팅:N", title="코팅 타입"),
                                    alt.Tooltip("총주문량(천톤):Q", title="총 주문량 (천톤)", format=".1f"),
                                ],
                            )
                            .properties(height=340)
                        )
                        st.altair_chart(coating_chart, use_container_width=True)
                        # 그래프 간 여백 확보
                        st.markdown("<div style='height: 20px;'></div>", unsafe_allow_html=True)
                    else:
                        st.info("코팅 또는 주문량 컬럼이 없어 코팅 타입별 주문량 그래프를 표시할 수 없습니다.")

                # 3) 아래: 출강목표 × 주문폭 구간 표
                # 상단 그래프 영역과 표 영역을 구분하는 연한 선
                st.markdown(
                    "<hr style='border: 1px solid #eeeeee; margin: 10px 0 20px 0;' />",
                    unsafe_allow_html=True,
                )
                width_col = find_width_column(df_old)
                if width_col is None:
                    st.info("폭(주문폭/제품폭 등) 관련 컬럼을 찾을 수 없어 폭 구간 표를 표시할 수 없습니다.")
                elif "출강목표" not in df_old.columns:
                    st.info("'출강목표' 컬럼이 없어 폭 구간 표를 표시할 수 없습니다.")
                else:
                    df_width = df_old.copy()
                    df_width[width_col] = pd.to_numeric(df_width[width_col], errors="coerce")
                    df_width = df_width.dropna(subset=[width_col])

                    if df_width.empty:
                        st.info("유효한 폭 데이터가 없어 폭 구간 표를 표시할 수 없습니다.")
                    else:
                        min_w = int(df_width[width_col].min())
                        max_w = int(df_width[width_col].max())

                        # 100mm 단위 구간 생성 (예: 900~1000, 1000~1100, ...)
                        start = (min_w // 100) * 100
                        end = ((max_w + 99) // 100) * 100
                        bins = list(range(start, end + 100, 100))
                        labels = [f"{b}~{b+100}" for b in bins[:-1]]

                        df_width["폭구간"] = pd.cut(
                            df_width[width_col],
                            bins=bins,
                            labels=labels,
                            right=False,
                            include_lowest=True,
                        )

                        if "주문량" in df_width.columns:
                            pivot = pd.pivot_table(
                                df_width,
                                index="출강목표",
                                columns="폭구간",
                                values="주문량",
                                aggfunc="sum",
                                fill_value=0,
                            )
                        else:
                            # 주문량이 없으면 건수 기준
                            pivot = pd.pivot_table(
                                df_width,
                                index="출강목표",
                                columns="폭구간",
                                values=width_col,
                                aggfunc="count",
                                fill_value=0,
                            )

                        pivot = pivot.sort_index(axis=1)

                        # 화면 표시용: 출강목표는 넓게, 주문폭 구간(열)은 좁게
                        display_pivot = pivot.reset_index()  # 출강목표를 일반 컬럼으로 변환
                        column_cfg = {
                            # 출강목표는 약간 넓게, 인덱스는 더 좁게 설정
                            "출강목표": st.column_config.Column(width=180),
                            "index": st.column_config.Column(width=60),
                        }
                        for col in display_pivot.columns:
                            if col != "출강목표":
                                # 주문폭 구간(예: 900~1000 등)은 좁게
                                column_cfg[col] = st.column_config.Column(width=90)

                        st.markdown("**출강목표 × 주문폭 구간 표 (100mm 단위)**")
                        st.dataframe(
                            display_pivot,
                            use_container_width=True,
                            column_config=column_cfg,
                        )

    if run_button:
        if uploaded_file is None:
            st.warning("먼저 신규 주문 엑셀 파일을 업로드해주세요.")
            return

        # 업로드 파일을 기존 파이프라인 입력 경로로 저장
        with st.spinner("신규 주문 파일 저장 중..."):
            dest_path = save_uploaded_file_to_input_path(uploaded_file)
        st.success(f"업로드 파일을 아래 경로로 저장했습니다:\n`{dest_path}`")

        # 기존 투입 오더 엑셀도 업로드된 경우 old_order.xlsx 경로로 저장
        if uploaded_old_order_file is not None:
            with st.spinner("기존 투입 오더 파일 저장 중..."):
                old_dest_path = save_uploaded_old_order_to_path(uploaded_old_order_file)
            st.success(f"기존 투입 오더 파일을 아래 경로로 저장했습니다:\n`{old_dest_path}`")

        # 업로드 원본도 메모리에 보관 (나중에 결과 매칭에 사용)
        try:
            uploaded_df = pd.read_excel(uploaded_file)
        except Exception as e:
            st.error(f"[오류] 업로드한 엑셀을 읽는 데 실패했습니다: {e}")
            return

        st.sidebar.write("파이프라인 실행 중입니다. 시간이 다소 걸릴 수 있습니다.")
        run_full_pipeline()

        st.subheader("업로드 주문에 대한 투입 가부 결과")

        df_result = load_results_for_uploaded_orders(uploaded_df)
        if df_result.empty:
            st.warning("업로드한 주문과 매칭되는 결과가 없습니다. 입력 포맷과 '오더번호'를 확인해주세요.")
            return

        # 핵심 컬럼만 먼저 요약 테이블로 표시 (수정주문량1/2는 요약에서 제외)
        key_cols = [
            "사소",
            "오더번호",
            "출강목표",
            "Grade",
            "주문량",
            "코팅",
            "코팅집약여부",
            "주문량충족여부",
            "주문투입가부(최종)",
        ]
        summary_cols = [c for c in key_cols if c in df_result.columns]

        st.markdown("#### 핵심 요약")
        # 표시용으로 컬럼명을 조금 줄여서 공간 확보
        display_df = df_result[summary_cols].rename(
            columns={
                "코팅집약여부": "코팅집약",
                "주문량충족여부": "주문량충족",
            }
        )

        # 표 형태로 다시 보여주기 위해 기본 st.dataframe 사용
        # (Streamlit 환경에서 HTML 렌더링이 제한적이라, 커스텀 HTML 대신 기본 표 컴포넌트 사용)
        st.dataframe(
            display_df,
            use_container_width=True,
            column_config={
                "주문투입가부(최종)": st.column_config.Column(width=650),
            },
        )

        # 엑셀 다운로드 버튼 추가 (전체 결과 기준)
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
            df_result.to_excel(writer, index=False, sheet_name="results")
        buffer.seek(0)

        st.download_button(
            label="결과 엑셀 다운로드",
            data=buffer,
            file_name="new_orders_result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        # 상세 데이터 탭
        with st.expander("상세 데이터 보기"):
            st.dataframe(df_result, use_container_width=True)

    else:
        st.info("왼쪽 사이드바에서 신규 주문 엑셀 파일을 업로드하고, '투입 가능 여부 분석 실행' 버튼을 눌러주세요.")


if __name__ == "__main__":
    main()


