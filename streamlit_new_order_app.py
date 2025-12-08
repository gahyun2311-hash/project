"""
신규 주문 투입 가부 판단용 Streamlit 앱

- 신규 주문 엑셀 업로드
- 기존 통합 파이프라인(7.integrated_pipeline_with_email.py) 실행
- output\\merged_orders_processed_OS_A.xlsx 에서 업로드한 주문만 필터링하여
  '주문투입가부(최종)' 및 관련 지표를 화면에 표시

실행 방법:
    streamlit run streamlit_new_order_app.py
"""

import os
import runpy
from pathlib import Path
from io import BytesIO
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
from dotenv import load_dotenv

import pandas as pd
import streamlit as st
import altair as alt

# 프로젝트 기본 경로 (다른 스크립트와 동일하게 고정)
BASE_DIR = r"C:\Users\user\Desktop\프로젝트"

# .env 파일에서 환경 변수 로드
env_path = os.path.join(BASE_DIR, '.env')
load_dotenv(dotenv_path=env_path)

# 이메일 전송 관련 설정
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587  # STARTTLS 사용
SMTP_SSL_PORT = 465  # SSL 직접 연결 (더 안정적)
SENDER_EMAIL = "gahyun2311@gmail.com"  # Gmail 주소
APP_PASSWORD = os.getenv("APP_PASSWORD")  # .env 파일에서 앱 비밀번호 가져오기

# 기존 파이프라인이 사용하는 파일 경로 (7.integrated_pipeline_with_email.py 기준)
INPUT_FILE_FIXED = os.path.join(
    BASE_DIR,
    "input_new_orders_60_251201_251203_OSA_null_yields_dates_missing_on_width_thick_hot.xlsx",
)
# 7.integrated_pipeline_with_email.py의 최종 아웃풋(OS 진도 A만 추출한 결과)을 사용
#   - processed_output_file_os_a = os.path.join(OUTPUT_DIR, "merged_orders_processed_OS_A.xlsx")
MERGED_PROCESSED_FILE = os.path.join(BASE_DIR, "output", "merged_orders_processed_OS_A.xlsx")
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
    (7.integrated_pipeline_with_email.py 의 input_file 경로를 그대로 활용)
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
    (7.integrated_pipeline_with_email.py 의 old_order_file 경로를 그대로 활용)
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
    """7.integrated_pipeline_with_email.py 기반 통합 파이프라인 실행

    7.integrated_pipeline_with_email.py 안에서
      - 전처리
      - ML 예측
      - old_order 병합
      - merged_orders 처리(기존 5.process_merged_orders.py 역할 포함)
      - 이메일 전송
    까지 모두 수행하여 최종적으로 output\\merged_orders_processed_OS_A.xlsx 를 생성합니다.
    """
    # 작업 디렉토리를 프로젝트 폴더로 변경
    try:
        os.chdir(BASE_DIR)
    except Exception as e:
        st.warning(f"[경고] 작업 디렉토리 변경 실패: {e}")

    integrated_path = os.path.join(BASE_DIR, "7.integrated_pipeline_with_email.py")

    # 7.integrated_pipeline_with_email.py 내부에서 이미 merged_orders 처리(기존 5번 스크립트 기능)를
    # 수행하고 merged_orders_processed.xlsx 를 생성하므로, 여기서는 7번만 실행하면 됩니다.
    run_script(integrated_path)


def load_results_for_uploaded_orders(uploaded_df: pd.DataFrame) -> pd.DataFrame:
    """
    output\\merged_orders_processed_OS_A.xlsx 에서 업로드한 주문(오더번호 기준)만 필터링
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


def send_email_with_excel(to_email: str, excel_file_path: str, df_result: pd.DataFrame) -> str:
    """
    Gmail SMTP를 사용하여 이메일을 전송하는 함수.
    
    Parameters
    ----------
    to_email : str
        수신자 이메일 주소
    excel_file_path : str
        첨부할 엑셀 파일 경로
    df_result : pd.DataFrame
        결과 데이터프레임 (본문에 표로 삽입)
    
    Returns
    -------
    str : 전송 상태 메시지
    """
    if not APP_PASSWORD:
        return "오류: APP_PASSWORD가 .env 파일에 설정되지 않았습니다."
    
    try:
        # 이메일 구성
        msg = MIMEMultipart()
        msg["From"] = SENDER_EMAIL
        msg["To"] = to_email
        msg["Subject"] = "전기강판 신규 주문 투입 가부"
        
        # 본문 작성
        body = """안녕하세요,

포스코 전기강판 신규 주문 투입 가부 안내드립니다.

문의 사항이 있으실 경우, 이 이메일에 회신해 주시면 신속하게 답변 드리겠습니다.

감사합니다."""
        
        # 표시할 컬럼 목록
        display_columns = [
            '사소', 'OS진도', '오더번호', '주문접수일', '품종코드', '주문폭',
            '주문두께', '주문량', '제품규격', '출강목표', '고객사', '코팅',
            'Grade', '주문투입가부(최종)'
        ]
        
        # 사용 가능한 컬럼만 선택
        available_columns = []
        for col in display_columns:
            if col in df_result.columns:
                available_columns.append(col)
            elif col == 'OS진도' and 'OS 진도' in df_result.columns:
                available_columns.append('OS 진도')
            else:
                # 유사한 컬럼명 찾기
                for df_col in df_result.columns:
                    if str(df_col).strip().lower() == str(col).strip().lower():
                        available_columns.append(df_col)
                        break
        
        if available_columns:
            df_display = df_result[available_columns].copy()
        else:
            df_display = df_result.copy()
        
        # HTML 테이블로 변환
        html_table = df_display.to_html(index=False, classes='table', table_id='excel_table', 
                                       border=1, escape=False)
        
        # HTML 스타일 추가
        styled_table = f"""
        <style>
        table {{
            border-collapse: collapse;
            width: 100%;
            margin: 20px 0;
            table-layout: auto;
        }}
        th, td {{
            border: 1px solid #ddd;
            padding: 8px;
            text-align: left;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }}
        th {{
            background-color: #4CAF50;
            color: white;
        }}
        tr:nth-child(even) {{
            background-color: #f2f2f2;
        }}
        </style>
        {html_table}
        """
        
        # 본문에 표 삽입
        body_html = body.replace("\n", "<br>")
        body_with_table = body_html.replace("안내드립니다.", f"안내드립니다.<br><br>{styled_table}")
        msg.attach(MIMEText(body_with_table, "html"))
        
        # 엑셀 파일 첨부
        if os.path.exists(excel_file_path):
            with open(excel_file_path, "rb") as attachment:
                part = MIMEBase("application", "octet-stream")
                part.set_payload(attachment.read())
            
            encoders.encode_base64(part)
            filename = os.path.basename(excel_file_path)
            part.add_header(
                "Content-Disposition",
                f"attachment; filename= {filename}",
            )
            msg.attach(part)
        
        # SMTP 연결 및 전송
        server = None
        connection_methods = [
            ("SSL", SMTP_SSL_PORT, True),
            ("STARTTLS", SMTP_PORT, False)
        ]
        
        for method_name, port, use_ssl in connection_methods:
            try:
                app_password_clean = APP_PASSWORD.replace(" ", "")
                
                if use_ssl:
                    server = smtplib.SMTP_SSL(SMTP_SERVER, port, timeout=30, local_hostname='localhost')
                else:
                    server = smtplib.SMTP(SMTP_SERVER, port, timeout=30, local_hostname='localhost')
                    server.ehlo()
                    server.starttls()
                    server.ehlo()
                
                server.login(SENDER_EMAIL, app_password_clean)
                server.sendmail(SENDER_EMAIL, to_email, msg.as_string())
                server.quit()
                server = None
                
                return f"메일 전송 완료: {to_email}"
                
            except smtplib.SMTPAuthenticationError as e:
                if server:
                    try:
                        server.quit()
                    except:
                        pass
                return f"메일 전송 실패: 인증 실패 - 이메일 주소 또는 앱 비밀번호를 확인하세요."
            except Exception as e:
                if server:
                    try:
                        server.quit()
                    except:
                        pass
                server = None
                continue
        
        return "메일 전송 실패: 모든 연결 방법 시도 실패"
        
    except Exception as e:
        return f"메일 전송 실패: 예상치 못한 오류 - {str(e)}"


def parse_ml_log() -> pd.DataFrame:
    """
    prediction_log.txt 에서 ML 성능 지표를 파싱하여 DataFrame으로 반환
    - task: 실수율 / 정품율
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

        # 어떤 타겟(실수율/정품율)을 학습 중인지 구분
        if "실수율 예측 모델 학습" in line:
            current_task = "실수율"
            current_model = None
            continue
        if "정품율 예측 모델 학습" in line:
            current_task = "정품율"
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


def show_old_order_analysis_page():
    """기존 투입 오더 분석 전용 페이지"""
    st.markdown("---")
   
    
    st.sidebar.header("기존 투입 오더 업로드")
    # 디폴트 파일 경로 표시
    if os.path.exists(OLD_ORDER_FILE_FIXED):
        st.sidebar.markdown(
            f'<div style="font-size: 0.75em; color: #1f77b4; background-color: #e3f2fd; padding: 0.5em; border-radius: 0.25em; margin-bottom: 0.5em;">디폴트 파일: <code style="font-size: 0.9em;">{OLD_ORDER_FILE_FIXED}</code><br>파일을 업로드하지 않으면 위 경로의 파일이 사용됩니다.</div>',
            unsafe_allow_html=True,
        )
    else:
        st.sidebar.markdown(
            f'<div style="font-size: 0.75em; color: #d32f2f; background-color: #ffebee; padding: 0.5em; border-radius: 0.25em; margin-bottom: 0.5em;">디폴트 파일이 없습니다: <code style="font-size: 0.9em;">{OLD_ORDER_FILE_FIXED}</code><br>파일을 업로드해주세요.</div>',
            unsafe_allow_html=True,
        )
    
    uploaded_old_order_file = st.sidebar.file_uploader(
        "기존 투입 오더 엑셀 파일 (.xlsx) - 선택사항", type=["xlsx"], key="old_order_uploader_analysis"
    )
    
    # 업로드된 파일이 있으면 세션 상태에 저장
    if uploaded_old_order_file is not None:
        st.session_state["uploaded_old_order_file_shared"] = uploaded_old_order_file
    
    # 세션 상태의 파일 정보 표시
    if st.session_state.get("uploaded_old_order_file_shared") is not None:
        st.sidebar.markdown(
            f'<div style="font-size: 0.75em; color: #1f77b4; background-color: #e3f2fd; padding: 0.5em; border-radius: 0.25em; margin-top: 0.5em; margin-bottom: 0.5em;">📎 다른 페이지에서 업로드된 파일이 연동되어 있습니다.</div>',
            unsafe_allow_html=True,
        )
    
    # 세션 상태의 파일을 우선 사용, 없으면 디폴트 파일 사용
    old_order_file_to_use = None
    if st.session_state.get("uploaded_old_order_file_shared") is not None:
        old_order_file_to_use = st.session_state["uploaded_old_order_file_shared"]
    elif uploaded_old_order_file is not None:
        old_order_file_to_use = uploaded_old_order_file
    elif os.path.exists(OLD_ORDER_FILE_FIXED):
        old_order_file_to_use = OLD_ORDER_FILE_FIXED
    
    if old_order_file_to_use is not None:
        st.subheader("📊 기존 투입 오더 분석 (Grade 기준)")
        try:
            if isinstance(old_order_file_to_use, str):
                # 파일 경로인 경우
                df_old = pd.read_excel(old_order_file_to_use)
                st.markdown(
                    f'<div style="font-size: 0.85em; color: #1f77b4; background-color: #e3f2fd; padding: 0.5em; border-radius: 0.25em; margin-bottom: 1em;">디폴트 파일 사용: <code style="font-size: 0.9em;">{old_order_file_to_use}</code></div>',
                    unsafe_allow_html=True,
                )
            else:
                # 업로드된 파일인 경우
                df_old = pd.read_excel(old_order_file_to_use)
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
                        st.markdown("#### Grade별 총 주문량")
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
                        st.markdown("#### 코팅 타입별 총 주문량")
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

                        st.markdown("#### 출강목표 × 주문폭 구간 표 (100mm 단위)")
                        st.dataframe(
                            display_pivot,
                            use_container_width=True,
                            column_config=column_cfg,
                        )
    else:
        st.info("왼쪽 사이드바에서 기존 투입 오더 엑셀 파일을 업로드하거나 디폴트 파일을 준비해주세요.")


def show_ml_metrics_page():
    """ML 성능 측정 결과 전용 페이지"""
    st.markdown("---")
    st.subheader("📈 ML 성능 측정 결과")
    st.markdown(
        """
        **실수율 / 정품율 예측 모델의 성능 지표(R², MAE, RMSE)**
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
            "- `7.integrated_pipeline_with_email.py`의 ML 학습 단계가 오류 없이 완료되었는지 확인해주세요."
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

        # 그래프에 사용할 데이터를 표와 동일하게 보장 (중복 제거 및 정렬)
        # 표에서 사용하는 df_display와 동일한 데이터 소스를 사용하되, 그래프용으로 변환
        df_graph = df_metrics.copy()
        # 중복 제거: 같은 task와 model 조합이 여러 개 있을 경우 최신 값만 사용
        df_graph = df_graph.drop_duplicates(subset=["task", "model"], keep="last")
        
        # 공통 색상/순서 설정 (파스텔 톤)
        target_order = ["실수율", "정품율"]
        target_colors = ["#AECBFA", "#FFD8B5"]  # 파스텔 블루(실수율), 파스텔 오렌지(정품율)

        base_chart = alt.Chart(df_graph).encode(
            # X축 라벨(모델 이름) 아래에 실수율/정품율 막대 두 개가 같이 올라오도록 설정
            # labelAngle=90 으로 X축 라벨을 세로(90도 회전)로 표시
            x=alt.X(
                "model:N",
                title="ML 모델",
                axis=alt.Axis(labelAngle=90),
            ),
            # xOffset은 task별로 자동 그룹핑만 사용하고, range는 Vega-Lite 기본값에 맡김
            # → 각 모델 라벨 중심을 기준으로 실수율/정품율 막대가 나란히 올라가게 됨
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
        # R² 값의 최대값을 계산하여 Y축 범위를 동적으로 설정
        # 그래프에 사용하는 df_graph의 실제 최대값 사용 (표와 동일한 데이터 소스)
        if not df_graph.empty and "R2" in df_graph.columns:
            max_r2 = df_graph["R2"].max()
            min_r2 = df_graph["R2"].min()
            # 최대값의 1.1배 정도까지 표시되도록 여유 공간 확보
            # R² 값이 1.0을 넘을 수 있으므로 실제 최대값을 반영
            y_max = max(1.0, max_r2 * 1.1) if max_r2 > 0 else 1.0
            # 최소값이 음수일 경우를 대비해 하한선도 설정
            y_min = min(0.0, min_r2 * 1.1) if min_r2 < 0 else 0.0
        else:
            y_min = 0.0
            y_max = 1.0
        
        # 각 task별로 R²가 최대인 모델 찾기
        best_models = df_graph.loc[df_graph.groupby("task")["R2"].idxmax()] if not df_graph.empty else pd.DataFrame()
        
        # 막대 그래프
        chart_r2_bars = (
            base_chart.mark_bar(size=30)
            .encode(
                y=alt.Y(
                    "R2:Q",
                    title="R² (결정계수)",
                    scale=alt.Scale(domain=[y_min, y_max], nice=False),
                ),
                tooltip=base_chart.encoding.tooltip
                + [alt.Tooltip("R2:Q", title="R²", format=".4f")],
            )
            .properties(height=260)
        )
        
        # 최고 성능 모델에 빨간 체크 표시 추가
        if not best_models.empty:
            # 체크 표시를 막대 위에 표시하기 위해 R² 값에 약간의 오프셋 추가
            # MAE, RMSE 그래프와 유사한 간격을 위해 비율을 줄임
            best_models_with_offset = best_models.copy()
            # 체크+Best 라벨이 막대와 겹치지 않도록 조금 더 위로 올림
            best_models_with_offset["R2_offset"] = best_models_with_offset["R2"] + (y_max - y_min) * 0.05
            
            chart_r2_checks = (
                alt.Chart(best_models_with_offset)
                .mark_text(
                    text="✓Best",
                    fontSize=14,
                    color="red",
                    fontWeight="bold",
                    align="center",
                    baseline="middle",
                )
                .encode(
                    x=alt.X(
                        "model:N",
                        title="ML 모델",
                        axis=alt.Axis(labelAngle=90),
                    ),
                    xOffset=alt.XOffset("task:N", sort=target_order),
                    y=alt.Y(
                        "R2_offset:Q",
                        title="R² (결정계수)",
                        scale=alt.Scale(domain=[y_min, y_max], nice=False),
                    ),
                    tooltip=[
                        alt.Tooltip("task:N", title="타겟"),
                        alt.Tooltip("model:N", title="모델"),
                        alt.Tooltip("R2:Q", title="R²", format=".4f"),
                    ],
                )
            )
            # 막대 그래프와 체크 표시를 레이어로 결합
            chart_r2 = alt.layer(chart_r2_bars, chart_r2_checks).resolve_scale()
        else:
            chart_r2 = chart_r2_bars
        
        st.altair_chart(chart_r2, use_container_width=True)

        # 2) MAE / 3) RMSE 그래프를 좌우 나란히 배치
        col_left, col_right = st.columns(2)

        # 2) MAE 그래프 (왼쪽)
        with col_left:
            st.markdown("**MAE (Mean Absolute Error)**")
            # MAE Y축 범위 계산
            if not df_graph.empty and "MAE" in df_graph.columns:
                max_mae = df_graph["MAE"].max()
                min_mae = df_graph["MAE"].min()
                mae_y_max = max_mae * 1.1 if max_mae > 0 else 0.01
                mae_y_min = 0.0
            else:
                mae_y_min = 0.0
                mae_y_max = 0.01
            
            # 각 task별로 MAE가 최소인 모델 찾기 (MAE는 낮을수록 좋음)
            best_mae_models = df_graph.loc[df_graph.groupby("task")["MAE"].idxmin()] if not df_graph.empty else pd.DataFrame()
            
            # 막대 그래프
            chart_mae_bars = (
                base_chart.mark_bar(size=20)
                .encode(
                    y=alt.Y(
                        "MAE:Q",
                        title="MAE",
                        scale=alt.Scale(domain=[mae_y_min, mae_y_max], nice=False),
                    ),
                    tooltip=base_chart.encoding.tooltip
                    + [alt.Tooltip("MAE:Q", title="MAE", format=".4f")],
                )
                .properties(height=260)
            )
            
            # 최고 성능 모델에 빨간 체크 표시 추가
            if not best_mae_models.empty:
                best_mae_models_with_offset = best_mae_models.copy()
                # 체크+Best 라벨이 막대와 겹치지 않도록 조금 더 위로 올림
                best_mae_models_with_offset["MAE_offset"] = best_mae_models_with_offset["MAE"] + (mae_y_max - mae_y_min) * 0.05
                
                chart_mae_checks = (
                    alt.Chart(best_mae_models_with_offset)
                    .mark_text(
                        text="✓Best",
                        fontSize=14,
                        color="red",
                        fontWeight="bold",
                        align="center",
                        baseline="middle",
                    )
                    .encode(
                        x=alt.X(
                            "model:N",
                            title="ML 모델",
                            axis=alt.Axis(labelAngle=90),
                        ),
                        xOffset=alt.XOffset("task:N", sort=target_order),
                        y=alt.Y(
                            "MAE_offset:Q",
                            title="MAE",
                            scale=alt.Scale(domain=[mae_y_min, mae_y_max], nice=False),
                        ),
                        tooltip=[
                            alt.Tooltip("task:N", title="타겟"),
                            alt.Tooltip("model:N", title="모델"),
                            alt.Tooltip("MAE:Q", title="MAE", format=".4f"),
                        ],
                    )
                )
                chart_mae = alt.layer(chart_mae_bars, chart_mae_checks).resolve_scale()
            else:
                chart_mae = chart_mae_bars
            
            st.altair_chart(chart_mae, use_container_width=True)

        # 3) RMSE 그래프 (오른쪽)
        with col_right:
            st.markdown("**RMSE (Root Mean Squared Error)**")
            # RMSE Y축 범위 계산
            if not df_graph.empty and "RMSE" in df_graph.columns:
                max_rmse = df_graph["RMSE"].max()
                min_rmse = df_graph["RMSE"].min()
                rmse_y_max = max_rmse * 1.1 if max_rmse > 0 else 0.02
                rmse_y_min = 0.0
            else:
                rmse_y_min = 0.0
                rmse_y_max = 0.02
            
            # 각 task별로 RMSE가 최소인 모델 찾기 (RMSE는 낮을수록 좋음)
            best_rmse_models = df_graph.loc[df_graph.groupby("task")["RMSE"].idxmin()] if not df_graph.empty else pd.DataFrame()
            
            # 막대 그래프
            chart_rmse_bars = (
                base_chart.mark_bar(size=20)
                .encode(
                    y=alt.Y(
                        "RMSE:Q",
                        title="RMSE",
                        scale=alt.Scale(domain=[rmse_y_min, rmse_y_max], nice=False),
                    ),
                    tooltip=base_chart.encoding.tooltip
                    + [alt.Tooltip("RMSE:Q", title="RMSE", format=".4f")],
                )
                .properties(height=260)
            )
            
            # 최고 성능 모델에 빨간 체크 표시 추가
            if not best_rmse_models.empty:
                best_rmse_models_with_offset = best_rmse_models.copy()
                # 체크+Best 라벨이 막대와 겹치지 않도록 조금 더 위로 올림
                best_rmse_models_with_offset["RMSE_offset"] = best_rmse_models_with_offset["RMSE"] + (rmse_y_max - rmse_y_min) * 0.05
                
                chart_rmse_checks = (
                    alt.Chart(best_rmse_models_with_offset)
                    .mark_text(
                        text="✓Best",
                        fontSize=14,
                        color="red",
                        fontWeight="bold",
                        align="center",
                        baseline="middle",
                    )
                    .encode(
                        x=alt.X(
                            "model:N",
                            title="ML 모델",
                            axis=alt.Axis(labelAngle=90),
                        ),
                        xOffset=alt.XOffset("task:N", sort=target_order),
                        y=alt.Y(
                            "RMSE_offset:Q",
                            title="RMSE",
                            scale=alt.Scale(domain=[rmse_y_min, rmse_y_max], nice=False),
                        ),
                        tooltip=[
                            alt.Tooltip("task:N", title="타겟"),
                            alt.Tooltip("model:N", title="모델"),
                            alt.Tooltip("RMSE:Q", title="RMSE", format=".4f"),
                        ],
                    )
                )
                chart_rmse = alt.layer(chart_rmse_bars, chart_rmse_checks).resolve_scale()
            else:
                chart_rmse = chart_rmse_bars
            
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
        page_title="⚙️전기강판 신규 주문 투입 가부 판단 대시보드",
        layout="wide",
    )

    # 세션 상태 초기화: 신규 주문 분석 결과 보존용
    if "new_order_result_df" not in st.session_state:
        st.session_state["new_order_result_df"] = None
    
    # 세션 상태 초기화: 기존 투입 오더 파일 공유용
    if "uploaded_old_order_file_shared" not in st.session_state:
        st.session_state["uploaded_old_order_file_shared"] = None

    # 앱 전체 포인트 컬러를 레드에서 블루로 변경
    st.markdown(
        """
        <style>
        /* 앱 전체 포인트 컬러를 블루로 변경 - 모든 레드 색상을 블루로 */
        
        /* 라디오 버튼 선택 원 (가장 중요) */
        input[type="radio"]:checked {
            border-color: #1f77b4 !important;
            background-color: #1f77b4 !important;
        }
        input[type="radio"]:checked::before {
            background-color: #1f77b4 !important;
        }
        input[type="radio"]:checked::after {
            background-color: #1f77b4 !important;
        }
        
        /* Baseweb 라디오 버튼 */
        div[data-baseweb="radio"] input[type="radio"]:checked {
            border-color: #1f77b4 !important;
            background-color: #1f77b4 !important;
        }
        div[data-baseweb="radio"] input[type="radio"]:checked::after {
            background-color: #1f77b4 !important;
        }
        
        /* 체크박스 선택 색상 */
        input[type="checkbox"]:checked {
            background-color: #1f77b4 !important;
            border-color: #1f77b4 !important;
        }
        input[type="checkbox"]:checked::before {
            background-color: #1f77b4 !important;
        }
        
        /* 링크 색상 */
        a {
            color: #1f77b4 !important;
        }
        a:hover {
            color: #1565a0 !important;
        }
        
        /* Streamlit의 모든 레드 포인트 컬러를 블루로 변경 */
        [style*="rgb(255, 75, 75)"],
        [style*="#FF4B4B"],
        [style*="rgb(250, 0, 0)"] {
            color: #1f77b4 !important;
            background-color: #1f77b4 !important;
            border-color: #1f77b4 !important;
        }
        
        /* 사이드바의 모든 primary 버튼 타겟팅 */
        div[data-testid="stSidebar"] button[kind="primary"],
        div[data-testid="stSidebar"] button[kind="primaryFormSubmit"],
        div[data-testid="stSidebar"] button[type="submit"],
        div[data-testid="stSidebar"] .stButton > button[kind="primary"],
        div[data-testid="stSidebar"] .stButton > button[type="submit"],
        div[data-testid="stSidebar"] button.st-emotion-cache-1n76uvr {
            background-color: #4A90E2 !important;
            border-color: #4A90E2 !important;
            color: white !important;
        }
        div[data-testid="stSidebar"] button[kind="primary"]:hover,
        div[data-testid="stSidebar"] button[kind="primaryFormSubmit"]:hover,
        div[data-testid="stSidebar"] button[type="submit"]:hover,
        div[data-testid="stSidebar"] .stButton > button[kind="primary"]:hover,
        div[data-testid="stSidebar"] .stButton > button[type="submit"]:hover {
            background-color: #357ABD !important;
            border-color: #357ABD !important;
        }
        div[data-testid="stSidebar"] button[kind="primary"]:focus,
        div[data-testid="stSidebar"] button[kind="primaryFormSubmit"]:focus,
        div[data-testid="stSidebar"] button[type="submit"]:focus,
        div[data-testid="stSidebar"] .stButton > button[kind="primary"]:focus,
        div[data-testid="stSidebar"] .stButton > button[type="submit"]:focus {
            background-color: #4A90E2 !important;
            border-color: #4A90E2 !important;
        }
        
        /* 표의 텍스트 가운데 정렬 및 줄바꿈 방지 - 강력한 전역 스타일 */
        /* 모든 표 요소에 적용 */
        div[data-testid="stDataFrame"],
        div[data-testid="stDataFrame"] *,
        div[data-testid="stDataFrame"] table,
        div[data-testid="stDataFrame"] table th,
        div[data-testid="stDataFrame"] table td,
        div[data-testid="stDataFrame"] th,
        div[data-testid="stDataFrame"] td,
        .stDataFrame,
        .stDataFrame *,
        .stDataFrame table,
        .stDataFrame table th,
        .stDataFrame table td,
        .stDataFrame th,
        .stDataFrame td,
        table.dataframe,
        table.dataframe th,
        table.dataframe td,
        div[data-baseweb="table"],
        div[data-baseweb="table"] *,
        div[data-baseweb="table"] table,
        div[data-baseweb="table"] th,
        div[data-baseweb="table"] td,
        div[data-baseweb="table"] table th,
        div[data-baseweb="table"] table td,
        table,
        table th,
        table td {
            text-align: center !important;
        }
        div[data-testid="stDataFrame"] th,
        div[data-testid="stDataFrame"] td,
        div[data-testid="stDataFrame"] table th,
        div[data-testid="stDataFrame"] table td,
        div[data-testid="stDataFrame"] table th *,
        div[data-testid="stDataFrame"] table td *,
        .stDataFrame th,
        .stDataFrame td,
        .stDataFrame table th,
        .stDataFrame table td,
        .stDataFrame table th *,
        .stDataFrame table td *,
        table.dataframe th,
        table.dataframe td,
        table.dataframe th *,
        table.dataframe td *,
        div[data-baseweb="table"] th,
        div[data-baseweb="table"] td,
        div[data-baseweb="table"] table th,
        div[data-baseweb="table"] table td,
        div[data-baseweb="table"] th *,
        div[data-baseweb="table"] td *,
        th,
        td,
        th *,
        td * {
            text-align: center !important;
            white-space: nowrap !important;
            vertical-align: middle !important;
            overflow: hidden !important;
            text-overflow: ellipsis !important;
        }
        /* Streamlit의 동적 생성 요소에도 적용 */
        [class*="dataframe"],
        [class*="dataframe"] th,
        [class*="dataframe"] td,
        [class*="dataframe"] * {
            text-align: center !important;
            white-space: nowrap !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.title("⚙️전기강판 신규 주문 투입 가부 판단 대시보드")
    st.markdown(
        """
        신규 주문 리스트를 업로드하면, **전처리 → ML 예측 → merged_orders 후처리** 파이프라인을 실행하여,<br>
        각 주문의 주문투입가부(최종) 및 수정 주문량을 제안해줍니다.
        """,
        unsafe_allow_html=True,
    )

    # 페이지 선택 (신규 주문 분석 / 기존 주문 분석 / ML 성능 측정 결과)
    st.sidebar.header("페이지 선택")
    page = st.sidebar.radio(
        "",
        ["📋 신규 주문 분석", "📊 기존 주문 분석", "📈 ML 성능 측정 결과"],
        label_visibility="collapsed",
    )
    
    # 페이지 선택 영역과 다음 영역 구분
    st.sidebar.markdown("<hr style='margin: 10px 0; border: 1px solid #e0e0e0;' />", unsafe_allow_html=True)

    if page == "📊 기존 주문 분석":
        show_old_order_analysis_page()
        return
    
    if page == "📈 ML 성능 측정 결과":
        show_ml_metrics_page()
        return

    # 아래는 "신규 주문 분석" 페이지 내용
    st.sidebar.header("1. 신규 주문 업로드")
    uploaded_file = st.sidebar.file_uploader(
        "신규 주문 엑셀 파일 (.xlsx)", type=["xlsx"]
    )

    st.sidebar.header("2. 기존 투입 오더 업로드")
    # 디폴트 파일 경로 표시
    if os.path.exists(OLD_ORDER_FILE_FIXED):
        st.sidebar.markdown(
            f'<div style="font-size: 0.75em; color: #1f77b4; background-color: #e3f2fd; padding: 0.5em; border-radius: 0.25em; margin-bottom: 0.5em;">디폴트 파일: <code style="font-size: 0.9em;">{OLD_ORDER_FILE_FIXED}</code><br>파일을 업로드하지 않으면 위 경로의 파일이 사용됩니다.</div>',
            unsafe_allow_html=True,
        )
    else:
        st.sidebar.markdown(
            f'<div style="font-size: 0.75em; color: #d32f2f; background-color: #ffebee; padding: 0.5em; border-radius: 0.25em; margin-bottom: 0.5em;">디폴트 파일이 없습니다: <code style="font-size: 0.9em;">{OLD_ORDER_FILE_FIXED}</code><br>파일을 업로드해주세요.</div>',
            unsafe_allow_html=True,
        )
    
    uploaded_old_order_file = st.sidebar.file_uploader(
        "기존 투입 오더 엑셀 파일 (.xlsx) - 선택사항", type=["xlsx"], key="old_order_uploader"
    )
    
    # 업로드된 파일이 있으면 세션 상태에 저장
    if uploaded_old_order_file is not None:
        st.session_state["uploaded_old_order_file_shared"] = uploaded_old_order_file
    
    # 세션 상태의 파일 정보 표시
    if st.session_state.get("uploaded_old_order_file_shared") is not None:
        st.sidebar.markdown(
            f'<div style="font-size: 0.75em; color: #1f77b4; background-color: #e3f2fd; padding: 0.5em; border-radius: 0.25em; margin-top: 0.5em; margin-bottom: 0.5em;">📎 다른 페이지에서 업로드된 파일이 연동되어 있습니다.</div>',
            unsafe_allow_html=True,
        )

    run_button = st.sidebar.button("투입 가능 여부 분석 실행", type="primary")

    if run_button:
        if uploaded_file is None:
            st.warning("먼저 신규 주문 엑셀 파일을 업로드해주세요.")
            return

        # 업로드 파일을 기존 파이프라인 입력 경로로 저장
        with st.spinner("신규 주문 파일 저장 중..."):
            dest_path = save_uploaded_file_to_input_path(uploaded_file)
        st.success(f"업로드 파일을 아래 경로로 저장했습니다:\n`{dest_path}`")

        # 기존 투입 오더 엑셀 처리
        # 세션 상태의 파일을 우선 사용, 없으면 현재 업로드된 파일 사용, 없으면 디폴트 파일 사용
        old_order_file_to_save = None
        if st.session_state.get("uploaded_old_order_file_shared") is not None:
            old_order_file_to_save = st.session_state["uploaded_old_order_file_shared"]
        elif uploaded_old_order_file is not None:
            old_order_file_to_save = uploaded_old_order_file
        
        if old_order_file_to_save is not None:
            with st.spinner("기존 투입 오더 파일 저장 중..."):
                old_dest_path = save_uploaded_old_order_to_path(old_order_file_to_save)
            st.success(f"기존 투입 오더 파일을 아래 경로로 저장했습니다:\n`{old_dest_path}`")
        elif os.path.exists(OLD_ORDER_FILE_FIXED):
            st.markdown(
                f'<div style="font-size: 0.85em; color: #1f77b4; background-color: #e3f2fd; padding: 0.5em; border-radius: 0.25em; margin-bottom: 1em;">기존 투입 오더 디폴트 파일 사용: <code style="font-size: 0.9em;">{OLD_ORDER_FILE_FIXED}</code></div>',
                unsafe_allow_html=True,
            )

        # 업로드 원본도 메모리에 보관 (나중에 결과 매칭에 사용)
        try:
            uploaded_df = pd.read_excel(uploaded_file)
        except Exception as e:
            st.error(f"[오류] 업로드한 엑셀을 읽는 데 실패했습니다: {e}")
            return

        st.sidebar.markdown("파이프라인 실행 중입니다.<br>시간이 다소 걸릴 수 있습니다.", unsafe_allow_html=True)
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

        # 엑셀 다운로드 섹션
        st.markdown("---")
        st.markdown("#### 📊 결과 엑셀 다운로드")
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

        # 이메일 전송 섹션
        st.markdown("---")
        st.markdown("#### 📧 결과 이메일 전송")
        email_address = st.text_input(
            "이메일 주소를 입력하세요",
            placeholder="example@email.com",
            key="email_input_new"
        )
        
        if email_address:
            # 임시 엑셀 파일 저장 (이메일 첨부용)
            temp_excel_path = os.path.join(BASE_DIR, "output", "temp_new_orders_result.xlsx")
            os.makedirs(os.path.dirname(temp_excel_path), exist_ok=True)
            df_result.to_excel(temp_excel_path, index=False)
            
            if st.button("이메일 전송", key="send_email_new"):
                with st.spinner("이메일 전송 중..."):
                    result_message = send_email_with_excel(email_address, temp_excel_path, df_result)
                    if "완료" in result_message:
                        st.success(result_message)
                    else:
                        st.error(result_message)
            
            # 임시 파일 정리 (선택사항)
            # if os.path.exists(temp_excel_path):
            #     os.remove(temp_excel_path)

        # 상세 데이터 탭
        with st.expander("상세 데이터 보기"):
            st.dataframe(df_result, use_container_width=True)

        # 세션에 결과 저장 (페이지 전환 후에도 유지)
        st.session_state["new_order_result_df"] = df_result

    # 버튼을 누르지 않았더라도, 이전 분석 결과가 있으면 다시 표시
    elif st.session_state.get("new_order_result_df") is not None:
        df_result = st.session_state["new_order_result_df"]

        st.markdown("---")
        st.subheader("📋신규 주문에 대한 투입 가부 검토 결과")

        # 핵심 컬럼만 먼저 요약 테이블로 표시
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
        display_df = df_result[summary_cols].rename(
            columns={
                "코팅집약여부": "코팅집약",
                "주문량충족여부": "주문량충족",
            }
        )

        st.dataframe(
            display_df,
            use_container_width=True,
            column_config={
                "주문투입가부(최종)": st.column_config.Column(width=650),
            },
        )

        # 엑셀 다운로드 섹션
        st.markdown("---")
        st.markdown("#### 📊 결과 엑셀 다운로드")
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

        # 이메일 전송 섹션
        st.markdown("---")
        st.markdown("#### 📧 결과 이메일 전송")
        email_address_prev = st.text_input(
            "이메일 주소를 입력하세요",
            placeholder="example@email.com",
            key="email_input_prev"
        )
        
        if email_address_prev:
            # 임시 엑셀 파일 저장 (이메일 첨부용)
            temp_excel_path = os.path.join(BASE_DIR, "output", "temp_new_orders_result.xlsx")
            os.makedirs(os.path.dirname(temp_excel_path), exist_ok=True)
            df_result.to_excel(temp_excel_path, index=False)
            
            if st.button("이메일 전송", key="send_email_prev"):
                with st.spinner("이메일 전송 중..."):
                    result_message = send_email_with_excel(email_address_prev, temp_excel_path, df_result)
                    if "완료" in result_message:
                        st.success(result_message)
                    else:
                        st.error(result_message)
            
            # 임시 파일 정리 (선택사항)
            # if os.path.exists(temp_excel_path):
            #     os.remove(temp_excel_path)

        with st.expander("상세 데이터 보기"):
            st.dataframe(df_result, use_container_width=True)

    else:
        st.info("왼쪽 사이드바에서 신규 주문 엑셀 파일을 업로드하고, '투입 가능 여부 분석 실행' 버튼을 눌러주세요.")


if __name__ == "__main__":
    main()



