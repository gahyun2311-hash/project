"""
merged_orders.xlsx 파일 처리 스크립트

요구사항:
1. OS 진도가 A, H, C, D가 아닌 주문은 전부 삭제
2. 동일 사소 & 동일 출강 목표끼리만 그룹핑 가능
3. 공통 조건: 최대한 군집들의 주문량의 합이 300의 배수가 되도록 분류
   - Grade가 Hyper NO or HNO일 경우 주문폭 차이가 최대 80mm인 주문끼리 군집화
   - Grade가 MNO일 경우 주문폭 차이가 최대 20mm인 주문끼리 군집화
   - Grade가 LNO일 경우 주문폭 차이가 최대 50mm인 주문끼리 군집화
"""

import pandas as pd
import numpy as np
from collections import defaultdict
import sys

# 출강목표-Grade 매핑 정의
target_to_grade = {
    'Y001130A3SN103': 'Hyper NO',
    'Y001030FYSN103': 'Hyper NO',
    'Y001030FYSN104': 'Hyper NO',
    'Y001030FYXX003': 'Hyper NO',
    'Y001030FYSN101': 'Hyper NO',
    'Y001030FYSN105': 'Hyper NO',
    'Y001030LYSN102': 'Hyper NO',
    'Y001019LYSN101': 'Hyper NO',
    'Y001030L3XX001': 'Hyper NO',
    'Y003025J3XX001': 'HNO',
    'Y002015J3XX001': 'HNO',
    'Y001013L3XX001': 'HNO',
    'Y002025L5SN101': 'MNO',
    'Y002015Y6XX001': 'MNO',
    'Y002015Y8XX002': 'LNO',
    'Y003035Y8SN101': 'LNO',
    'Y002015YAXX001': 'LNO',
    'Y002010YAXX001': 'LNO',
}

# Grade별 주문폭 차이 제한
grade_width_diff = {
    'Hyper NO': 80,
    'HNO': 80,
    'MNO': 20,
    'LNO': 50,
}

def is_in_multiple_range(total, low_unit, high_unit, max_k=50):
    """
    설계대기량 합계(total)가 [k*low_unit, k*high_unit] 구간(어떤 k에 대해서든)
    안에 있는지 확인하는 범용 함수.
    예) total=1199, low_unit=280, high_unit=320 인 경우
        4배수 기준 구간 1120~1280에 포함되므로 True.
    """
    try:
        total_val = float(total)
    except (TypeError, ValueError):
        return False

    if total_val <= 0:
        return False

    for k in range(1, max_k + 1):
        low = low_unit * k
        high = high_unit * k
        if low <= total_val <= high:
            return True
        # total이 현재 구간 하한보다 작으면 이후 k에서도 만족 불가
        if total_val < low:
            break
    return False

def is_in_grade_range(total, grade):
    """
    Grade별 설계대기량 배수 범위 기준:
      - Hyper NO, HNO: 280~320의 배수 범위
      - MNO, LNO:      290~310의 배수 범위 (더 엄격)
    """
    if grade in ['Hyper NO', 'HNO']:
        return is_in_multiple_range(total, 280, 320)
    elif grade in ['MNO', 'LNO']:
        return is_in_multiple_range(total, 290, 310)
    # 정의되지 않은 Grade는 보수적으로 False 처리
    return False

def compute_adjusted_design_wait(total_cluster, original_design, grade, max_k=50):
    """
    수정 설계대기량 계산:
      - 한 오더의 설계대기량만 조정한다고 가정
      - 군집 내 다른 오더는 그대로 두고,
        해당 오더의 설계대기량을 얼마나 바꾸면 군집 합이
        Grade별 허용 배수 구간에 들어가는지 계산
      - 기존 설계대기량과의 차이가 최소가 되도록 선택
    """
    try:
        orig = float(original_design)
        total_val = float(total_cluster)
    except (TypeError, ValueError):
        # 숫자로 변환 불가 시 조정하지 않음
        return original_design

    if orig <= 0 or total_val <= 0:
        return original_design

    # 이 오더를 제외한 나머지 합
    base = total_val - orig

    # Grade별 기준 설정
    if grade in ['Hyper NO', 'HNO']:
        low_unit, high_unit = 280, 320
    elif grade in ['MNO', 'LNO']:
        low_unit, high_unit = 290, 310
    else:
        # 정의되지 않은 Grade는 조정하지 않음
        return original_design

    best_val = orig
    best_diff = float('inf')

    for k in range(1, max_k + 1):
        low = low_unit * k
        high = high_unit * k

        # 새로운 합(base + new_val)이 [low, high]에 들어가야 함
        target_low = low - base
        target_high = high - base

        # 유효한 구간이 아니면 스킵
        if target_high <= 0:
            continue

        # 기존 값과 가장 가까운 new_val 선택
        if orig < target_low:
            cand = target_low
        elif orig > target_high:
            cand = target_high
        else:
            cand = orig  # 이미 구간 안이면 그대로 두는 것이 최선

        if cand <= 0:
            continue

        diff = abs(cand - orig)
        if diff < best_diff:
            best_diff = diff
            best_val = cand

    return best_val

def get_grade_from_target(target):
    """출강목표로부터 Grade를 반환"""
    if pd.isna(target):
        return None
    target_str = str(target).strip()
    return target_to_grade.get(target_str, None)

def find_os_column(df):
    """OS 진도 컬럼 찾기"""
    for col in df.columns:
        col_str = str(col).lower()
        if 'os' in col_str and ('진도' in col_str or 'progress' in col_str):
            return col
        elif '진도' in col_str:
            return col
    # 직접적인 컬럼명 시도
    possible_names = ['OS 진도', 'OS진도', 'os진도', 'OS_진도', '진도']
    for name in possible_names:
        if name in df.columns:
            return name
    return None

def find_width_column(df):
    """주문폭 컬럼 찾기"""
    for col in df.columns:
        col_str = str(col).lower()
        if '주문폭' in col_str or ('width' in col_str and 'order' in col_str):
            return col
        elif '폭' in col_str and '주문' in col_str:
            return col
    possible_names = ['주문폭', '제품폭', '폭', 'width']
    for name in possible_names:
        if name in df.columns:
            return name
    return None

def cluster_orders(group_df, grade, width_col, quantity_col):
    """
    동일 사소 & 동일 출강목표 그룹 내에서 주문을 군집화
    목표: 280~320 범위에 들어가는 군집을 최대화하여 "주문량충족여부"가 "X"인 주문 수를 최소화
    
    Args:
        group_df: 동일 사소 & 출강목표를 가진 주문들의 DataFrame
        grade: Grade (Hyper NO, HNO, MNO, LNO)
        width_col: 주문폭 컬럼명
        quantity_col: 주문량 컬럼명
    
    Returns:
        군집 번호가 추가된 DataFrame
    """
    if grade not in grade_width_diff:
        # Grade가 없으면 모든 주문을 하나의 군집으로
        group_df = group_df.copy()
        group_df['군집번호'] = 1
        return group_df
    
    max_width_diff = grade_width_diff[grade]
    
    # 주문폭이 없는 경우 처리
    if width_col not in group_df.columns or group_df[width_col].isna().all():
        group_df = group_df.copy()
        group_df['군집번호'] = 1
        return group_df
    
    group_df = group_df.copy()
    
    # 주문량이 없는 경우 0으로 처리
    if quantity_col not in group_df.columns:
        group_df[quantity_col] = 0
    
    group_df[quantity_col] = pd.to_numeric(group_df[quantity_col], errors='coerce').fillna(0)
    group_df[width_col] = pd.to_numeric(group_df[width_col], errors='coerce')
    
    # Grade별 범위 설정
    if grade in ['Hyper NO', 'HNO']:
        low_unit, high_unit = 280, 320
    elif grade in ['MNO', 'LNO']:
        low_unit, high_unit = 290, 310
    else:
        low_unit, high_unit = 280, 320  # 기본값
    
    # 주문량이 작은 순서대로 정렬 (작은 주문들을 조합해서 범위 내로 만들기)
    group_df = group_df.sort_values(by=[quantity_col, width_col], ascending=[True, True])
    group_df = group_df.reset_index(drop=True)
    
    # 군집화 알고리즘: 280~320 범위 최적화 그리디 방식
    # 각 군집은 (대표폭, 주문량합계, 주문인덱스리스트)로 표현
    clusters = []  # [(width, total_qty, [indices]), ...]
    cluster_assignments = [-1] * len(group_df)  # 각 주문이 속한 군집 번호 (-1은 미할당)
    
    # 폭이 없는 주문들을 먼저 처리
    for i, row in group_df.iterrows():
        width = row[width_col]
        if pd.isna(width):
            cluster_num = len(clusters) + 1
            clusters.append((None, row[quantity_col], [i]))
            cluster_assignments[i] = cluster_num
    
    # 폭이 있는 주문들을 처리
    for i, row in group_df.iterrows():
        # 이미 할당된 주문은 건너뛰기
        if cluster_assignments[i] != -1:
            continue
        
        width = row[width_col]
        quantity = row[quantity_col]
        
        if pd.isna(width):
            continue
        
        # 기존 군집 중에 추가 가능한 군집 찾기
        best_cluster_idx = None
        best_in_range = False  # 범위 내 여부
        best_score = float('inf')  # 범위 내가 아닐 경우 점수
        best_improvement = -float('inf')
        
        for cluster_idx, (cluster_width, cluster_qty, cluster_indices) in enumerate(clusters):
            # 폭이 None인 군집은 건너뛰기
            if cluster_width is None:
                continue
            
            # 폭 차이 체크
            if abs(width - cluster_width) <= max_width_diff:
                new_total = cluster_qty + quantity
                
                # 범위 내 여부 확인
                new_in_range = is_in_grade_range(new_total, grade)
                current_in_range = is_in_grade_range(cluster_qty, grade)
                
                # 우선순위 1: 범위 내에 들어가는 경우
                if new_in_range:
                    # 현재도 범위 내면 유지, 아니면 개선
                    if not current_in_range or new_in_range:
                        if best_cluster_idx is None or not best_in_range:
                            best_cluster_idx = cluster_idx
                            best_in_range = True
                            best_score = 0
                            best_improvement = float('inf')
                        # 이미 범위 내 후보가 있으면 더 나은 것을 선택 (더 큰 합계가 더 좋음)
                        elif best_in_range and new_total > clusters[best_cluster_idx][1]:
                            best_cluster_idx = cluster_idx
                            best_score = 0
                # 우선순위 2: 범위 내는 아니지만 개선되는 경우
                elif not best_in_range:
                    # 300의 배수에 가까워지는지 확인
                    remainder = new_total % 300
                    score = min(remainder, 300 - remainder)
                    
                    # 현재 군집의 상태
                    current_remainder = cluster_qty % 300
                    current_score = min(current_remainder, 300 - current_remainder)
                    
                    # 개선 정도 계산
                    improvement = current_score - score
                    
                    # 범위에 더 가까워지는지 확인 (280~320 또는 290~310)
                    # 현재 합계와 새 합계가 범위에 얼마나 가까운지
                    current_dist = float('inf')
                    new_dist = float('inf')
                    
                    for k in range(1, 51):
                        low = low_unit * k
                        high = high_unit * k
                        if cluster_qty < high:
                            current_dist = min(current_dist, abs(cluster_qty - low), abs(cluster_qty - high))
                        if new_total < high:
                            new_dist = min(new_dist, abs(new_total - low), abs(new_total - high))
                        if cluster_qty >= high and new_total >= high:
                            break
                    
                    # 범위에 더 가까워지거나, 300의 배수에 가까워지는 것을 선택
                    if new_dist < current_dist or (new_dist == current_dist and (score < best_score or (score == best_score and improvement > best_improvement))):
                        best_score = score
                        best_improvement = improvement
                        best_cluster_idx = cluster_idx
        
        # 기존 군집에 추가하거나 새 군집 생성
        # 범위 내에 들어가거나, 개선이 있거나, 300의 배수에 매우 가까워지면 추가
        if best_cluster_idx is not None and (best_in_range or best_improvement > 0 or best_score < 50):
            # 기존 군집에 추가
            cluster_num = best_cluster_idx + 1
            old_width, old_qty, old_indices = clusters[best_cluster_idx]
            clusters[best_cluster_idx] = (old_width, old_qty + quantity, old_indices + [i])
            cluster_assignments[i] = cluster_num
        else:
            # 새 군집 생성
            cluster_num = len(clusters) + 1
            clusters.append((width, quantity, [i]))
            cluster_assignments[i] = cluster_num
    
    # 모든 주문이 할당되었는지 확인
    if -1 in cluster_assignments:
        # 할당되지 않은 주문들을 별도 군집으로
        for i, assignment in enumerate(cluster_assignments):
            if assignment == -1:
                cluster_num = len(clusters) + 1
                width = group_df.loc[i, width_col]
                quantity = group_df.loc[i, quantity_col]
                clusters.append((width, quantity, [i]))
                cluster_assignments[i] = cluster_num
    
    group_df['군집번호'] = cluster_assignments
    return group_df

def main():
    input_file = r"C:\Users\user\Desktop\프로젝트\merged_orders.xlsx"
    output_file = r"C:\Users\user\Desktop\프로젝트\merged_orders_processed.xlsx"
    report_file = r"C:\Users\user\Desktop\프로젝트\processing_report.txt"
    
    print("=" * 80)
    print("merged_orders.xlsx 처리 시작")
    print("=" * 80)
    
    # 1. 데이터 로드
    print("\n[1단계] 데이터 로드...")
    try:
        df = pd.read_excel(input_file)
        print(f"  원본 데이터 행 수: {len(df)}")
        print(f"  컬럼: {list(df.columns)}")
    except Exception as e:
        print(f"  오류 발생: {e}")
        return
    
    # 2. OS 진도 컬럼 찾기
    print("\n[2단계] OS 진도 컬럼 찾기...")
    os_col = find_os_column(df)
    if os_col is None:
        print("  경고: OS 진도 컬럼을 찾을 수 없습니다. 모든 행을 유지합니다.")
        os_col = None
    else:
        print(f"  OS 진도 컬럼: {os_col}")
        print(f"  OS 진도 값: {df[os_col].unique()}")
    
    # 3. OS 진도 필터링 (A, H, C, D만 유지)
    print("\n[3단계] OS 진도 필터링...")
    if os_col is not None:
        before_count = len(df)
        valid_os = ['A', 'H', 'C', 'D']
        df = df[df[os_col].isin(valid_os)].copy()
        after_count = len(df)
        print(f"  필터링 전: {before_count}행")
        print(f"  필터링 후: {after_count}행")
        print(f"  삭제된 행: {before_count - after_count}행")
    else:
        print("  OS 진도 컬럼이 없어 필터링을 건너뜁니다.")
    
    # 4. 필수 컬럼 확인
    print("\n[4단계] 필수 컬럼 확인...")
    required_cols = ['사소', '출강목표', '주문량']
    missing_cols = [col for col in required_cols if col not in df.columns]
    if missing_cols:
        print(f"  오류: 필수 컬럼이 없습니다: {missing_cols}")
        return
    
    width_col = find_width_column(df)
    if width_col is None:
        print("  경고: 주문폭 컬럼을 찾을 수 없습니다. 폭 차이 제한 없이 군집화합니다.")
        width_col = '주문폭'  # 가상의 컬럼명
    
    print(f"  주문폭 컬럼: {width_col if width_col in df.columns else '없음'}")
    
    # 5. Grade 컬럼 추가
    print("\n[5단계] Grade 컬럼 추가...")
    df['Grade'] = df['출강목표'].apply(get_grade_from_target)
    grade_counts = df['Grade'].value_counts()
    print(f"  Grade 분포:")
    for grade, count in grade_counts.items():
        print(f"    {grade}: {count}행")
    
    # 6. 군집화
    print("\n[6단계] 군집화 시작...")
    df['군집번호'] = 0
    
    # 동일 사소 & 동일 출강목표별로 그룹화
    grouped = df.groupby(['사소', '출강목표'])
    
    all_clustered = []
    total_groups = len(grouped)
    current_group = 0
    
    for (saso, target), group_df in grouped:
        current_group += 1
        grade = get_grade_from_target(target)
        
        if current_group % 10 == 0:
            print(f"  처리 중: {current_group}/{total_groups} 그룹...")
        
        clustered_group = cluster_orders(group_df, grade, width_col, '주문량')
        all_clustered.append(clustered_group)
    
    df_clustered = pd.concat(all_clustered, ignore_index=True)
    
    print(f"  군집화 완료: 총 {df_clustered['군집번호'].nunique()}개 군집 생성")
    
    # 7. 군집별 설계대기량 합계 확인 (280~320 범위 체크)
    print("\n[7단계] 군집별 설계대기량 합계 확인...")
    
    # 설계대기량 컬럼 확인
    design_wait_col = '설계대기량'
    if design_wait_col not in df_clustered.columns:
        print(f"  경고: '{design_wait_col}' 컬럼이 없습니다. 주문량을 사용합니다.")
        design_wait_col = '주문량'
    
    # 설계대기량을 숫자로 변환 (NaN은 0으로 처리)
    df_clustered[design_wait_col] = pd.to_numeric(df_clustered[design_wait_col], errors='coerce').fillna(0)
    
    # 군집별 설계대기량 합계 계산 (Grade까지 포함해서 그룹화)
    cluster_summary = df_clustered.groupby(['사소', '출강목표', '군집번호', 'Grade'])[design_wait_col].sum().reset_index()
    cluster_summary.columns = ['사소', '출강목표', '군집번호', 'Grade', '설계대기량_합계']
    
    # Grade별 배수 범위 체크
    cluster_summary['280_320범위여부'] = cluster_summary.apply(
        lambda r: is_in_grade_range(r['설계대기량_합계'], r['Grade']),
        axis=1
    )
    cluster_summary['300의배수여부'] = (cluster_summary['설계대기량_합계'] % 300 == 0)
    
    print(f"  (Hyper NO/HNO: 280~320 배수, MNO/LNO: 290~310 배수 기준)")
    print(f"  기준 만족 군집: {cluster_summary['280_320범위여부'].sum()}개")
    print(f"  기준 미만/초과 군집: {(~cluster_summary['280_320범위여부']).sum()}개")
    print(f"  300의 배수인 군집: {cluster_summary['300의배수여부'].sum()}개")
    
    # 범위 내 군집들의 설계대기량 합계 통계
    in_range = cluster_summary[cluster_summary['280_320범위여부']]
    if len(in_range) > 0:
        print(f"  범위 내 군집 설계대기량 합계: 최소={in_range['설계대기량_합계'].min():.2f}, 최대={in_range['설계대기량_합계'].max():.2f}, 평균={in_range['설계대기량_합계'].mean():.2f}")
    
    # 7-1. 코팅집약여부 컬럼 추가 (먼저 계산)
    print("\n[7-1단계] 코팅집약여부 컬럼 추가...")
    if '코팅' in df_clustered.columns:
        # 코팅별 주문량 합 계산
        coating_sum = (
            df_clustered
            .groupby(['사소', '코팅'])['주문량']
            .sum()
            .reset_index()
        )
        coating_sum_dict = {
            (row['사소'], row['코팅']): row['주문량']
            for _, row in coating_sum.iterrows()
        }

        def determine_coating_cluster(row):
            key = (row['사소'], row['코팅'])
            total_qty = coating_sum_dict.get(key, 0)
            # 600톤을 넘으면 코팅 집약 가능(O), 아니면 X
            return 'O' if total_qty > 600 else 'X'

        df_clustered['코팅집약여부'] = df_clustered.apply(determine_coating_cluster, axis=1)

        # 코팅집약여부가 'X'(600톤 이하)인 경우, 600톤을 넘기기 위해 필요한 최소 추가 주문량을 계산
        # → 수정주문량2 컬럼에 10톤 단위로 올림 반영
        def calc_adjusted_qty2(row):
            if row.get('코팅집약여부') != 'X':
                return pd.NA
            key = (row['사소'], row['코팅'])
            total_qty = coating_sum_dict.get(key, 0)
            needed = max(0, 600 - total_qty)
            if needed <= 0:
                return pd.NA
            # 10톤 단위로 올림 (예: 1 → 10, 11 → 20)
            return (int((needed + 9) // 10) * 10)

        df_clustered['수정주문량2'] = df_clustered.apply(calc_adjusted_qty2, axis=1)
    else:
        print("  경고: '코팅' 컬럼을 찾을 수 없어 코팅집약여부/수정주문량2를 계산하지 못했습니다.")
        df_clustered['코팅집약여부'] = pd.NA
        df_clustered['수정주문량2'] = pd.NA
    
    # 7-2. 주문량충족여부 컬럼 추가 (코팅집약여부가 "O"인 경우만 계산)
    print("\n[7-2단계] 주문량충족여부 컬럼 추가...")
    
    # 군집별 280~320 범위 여부를 딕셔너리로 생성
    cluster_range_dict = {}
    for _, row in cluster_summary.iterrows():
        key = (row['사소'], row['출강목표'], row['군집번호'])
        cluster_range_dict[key] = row['280_320범위여부']
    
    # 각 주문에 대해 주문량충족여부 결정 (코팅집약여부가 "O"인 경우만 계산)
    def determine_input_status(row):
        # 코팅집약여부가 "X"이거나 없는 경우 주문량충족여부 계산하지 않음
        coating_status = row.get('코팅집약여부')
        if pd.isna(coating_status) or coating_status != 'O':
            return pd.NA
        
        os_status = str(row[os_col]) if os_col and os_col in row.index else None
        
        # OS 상태가 C, D인 경우 "O"
        if os_status in ['C', 'D']:
            return 'O'
        
        # OS 상태가 나머지인 경우, 설계대기량 합계가 280~320 범위인지 확인
        if os_status in ['A', 'H']:
            key = (row['사소'], row['출강목표'], row['군집번호'])
            is_in_range = cluster_range_dict.get(key, False)
            return 'O' if is_in_range else 'X'
        
        # OS 상태가 없는 경우도 280~320 범위 여부 확인
        key = (row['사소'], row['출강목표'], row['군집번호'])
        is_in_range = cluster_range_dict.get(key, False)
        return 'O' if is_in_range else 'X'
    
    df_clustered['주문량충족여부'] = df_clustered.apply(determine_input_status, axis=1)
    
    # 7-3. 수정 설계대기량 및 수정주문량 계산 (투입 불가 'X' 대상)
    print("\n[7-3단계] 수정 설계대기량 및 수정주문량 계산...")
    
    # 군집별 합계·Grade 딕셔너리 (설계대기량 기준)
    cluster_total_dict = {}
    cluster_grade_dict = {}
    for _, row in cluster_summary.iterrows():
        key = (row['사소'], row['출강목표'], row['군집번호'])
        cluster_total_dict[key] = row['설계대기량_합계']
        cluster_grade_dict[key] = row['Grade']
    
    def calc_adjusted_design(row):
        # 코팅집약여부가 "O"가 아니면 원래 설계대기량 유지
        coating_status = row.get('코팅집약여부')
        if pd.isna(coating_status) or coating_status != 'O':
            return row.get('설계대기량')
        
        # 투입 가능(O)이면 원래 설계대기량 유지
        if row.get('주문량충족여부') != 'X':
            return row.get('설계대기량')
        
        key = (row['사소'], row['출강목표'], row['군집번호'])
        total = cluster_total_dict.get(key)
        grade = cluster_grade_dict.get(key, row.get('Grade'))
        
        if total is None or pd.isna(total):
            return row.get('설계대기량')
        
        return compute_adjusted_design_wait(total, row.get('설계대기량'), grade)
    
    # 수정 설계대기량 컬럼 계산
    df_clustered['수정 설계대기량'] = df_clustered.apply(calc_adjusted_design, axis=1)
    
    # 수정주문량1 = 수정 설계대기량 * 실수율 * 정품율
    # → "주문량충족여부"가 'X'인 오더에 대해서만 계산, 10톤 단위로 반올림
    if '실수율' in df_clustered.columns and '정품율' in df_clustered.columns:
        base_design = pd.to_numeric(df_clustered['수정 설계대기량'], errors='coerce').fillna(0)
        base_yield = pd.to_numeric(df_clustered['실수율'], errors='coerce').fillna(0)
        base_quality = pd.to_numeric(df_clustered['정품율'], errors='coerce').fillna(0)
        raw_adjusted_qty = base_design * base_yield * base_quality
        # 10단위로 반올림 (예: 213.4 → 210, 216 → 220)
        df_clustered['수정주문량1'] = (raw_adjusted_qty / 10).round() * 10
        # 투입 가능(O)이거나 코팅집약여부가 "X"인 오더는 수정주문량1을 비워둠
        mask = (df_clustered['주문량충족여부'] != 'X') | (df_clustered['코팅집약여부'] != 'O')
        df_clustered.loc[mask, '수정주문량1'] = pd.NA
    else:
        df_clustered['수정주문량1'] = pd.NA
    
    # 7-4. 주문투입가부(최종) 컬럼 추가
    print("\n[7-4단계] 주문투입가부(최종) 컬럼 추가...")
    
    def determine_final_input_status(row):
        # OS 진도가 "C" 또는 "D"인 경우 NULL 반환
        os_status = str(row[os_col]) if os_col and os_col in row.index else None
        if os_status in ['C', 'D']:
            return pd.NA
        
        coating_status = row.get('코팅집약여부')
        
        # 코팅집약여부가 "X"인 경우
        if pd.isna(coating_status) or coating_status == 'X':
            return '코팅 집약 불가로 주문 투입 불가'
        
        # 코팅집약여부가 "O"인 경우 주문량충족여부 확인
        input_status = row.get('주문량충족여부')
        
        # 주문량충족여부가 "O"인 경우
        if not pd.isna(input_status) and input_status == 'O':
            return '주문 투입 가능'
        
        # 주문량충족여부가 "X"인 경우
        if not pd.isna(input_status) and input_status == 'X':
            original_qty = row.get('주문량', '')
            # 주문량을 숫자로 변환 시도
            try:
                if not pd.isna(original_qty):
                    original_qty = float(original_qty)
                    if original_qty == int(original_qty):
                        original_qty = int(original_qty)
            except (ValueError, TypeError):
                pass
            
            adjusted_qty1 = row.get('수정주문량1', '')
            if pd.isna(adjusted_qty1):
                adjusted_qty1 = ''
            else:
                try:
                    adjusted_qty1 = float(adjusted_qty1)
                    if adjusted_qty1 == int(adjusted_qty1):
                        adjusted_qty1 = int(adjusted_qty1)
                except (ValueError, TypeError):
                    adjusted_qty1 = str(adjusted_qty1)
            return f'주문 집약 불가로 주문 투입 불가. 주문량을 {original_qty} -> {adjusted_qty1}로 변경시 주문 투입 가능'
        
        # 주문량충족여부가 없는 경우 (코팅집약여부가 "O"이지만 주문량충족여부 계산 안 됨)
        return '주문 투입 불가'
    
    df_clustered['주문투입가부(최종)'] = df_clustered.apply(determine_final_input_status, axis=1)
    
    # 통계 출력
    coating_status_counts = df_clustered['코팅집약여부'].value_counts()
    print(f"  코팅집약여부 분포:")
    for status, count in coating_status_counts.items():
        print(f"    {status}: {count}행")
    
    input_status_counts = df_clustered['주문량충족여부'].value_counts(dropna=False)
    print(f"\n  주문량충족여부 분포:")
    for status, count in input_status_counts.items():
        status_str = '계산 안 됨' if pd.isna(status) else str(status)
        print(f"    {status_str}: {count}행")
    
    # 코팅집약여부별 주문량충족여부 분포
    if '코팅집약여부' in df_clustered.columns:
        print(f"\n  코팅집약여부별 주문량충족여부 분포:")
        coating_input_crosstab = pd.crosstab(df_clustered['코팅집약여부'], df_clustered['주문량충족여부'], dropna=False)
        print(coating_input_crosstab.to_string())
    
    # OS 상태별 주문량충족여부 분포
    if os_col and os_col in df_clustered.columns:
        print(f"\n  OS 상태별 주문량충족여부 분포:")
        os_input_crosstab = pd.crosstab(df_clustered[os_col], df_clustered['주문량충족여부'], dropna=False)
        print(os_input_crosstab.to_string())
    
    # 주문투입가부(최종) 분포
    final_status_counts = df_clustered['주문투입가부(최종)'].value_counts(dropna=False)
    print(f"\n  주문투입가부(최종) 분포:")
    for status, count in final_status_counts.items():
        status_str = 'NULL (OS 진도 C/D)' if pd.isna(status) else str(status)
        print(f"    {status_str}: {count}행")
    
    # 8. 결과 저장
    print("\n[8단계] 결과 저장...")
    try:
        df_clustered.to_excel(output_file, index=False)
        print(f"  저장 완료: {output_file}")
    except PermissionError:
        # 기존 파일을 그대로 덮어쓰는 정책 유지: 새 파일은 만들지 않고 사용자에게 안내만 함
        print(f"  오류: '{output_file}' 파일에 접근할 수 없습니다 (PermissionError).")
        print("  엑셀에서 해당 파일을 모두 닫은 후 스크립트를 다시 실행해주세요.")
    except Exception as e:
        print(f"  오류 발생: {e}")
        print("  파일 저장을 건너뜁니다.")
    
    # 9. 리포트 생성
    print("\n[9단계] 리포트 생성...")
    # 리포트용 범위 내 군집 정보
    in_range = cluster_summary[cluster_summary['280_320범위여부']]
    
    with open(report_file, 'w', encoding='utf-8') as f:
        f.write("=" * 80 + "\n")
        f.write("merged_orders.xlsx 처리 리포트\n")
        f.write("=" * 80 + "\n\n")
        
        f.write(f"원본 파일: {input_file}\n")
        f.write(f"처리 일시: {pd.Timestamp.now()}\n\n")
        
        f.write("-" * 80 + "\n")
        f.write("1. 기본 정보\n")
        f.write("-" * 80 + "\n")
        f.write(f"원본 데이터 행 수: {len(df)}\n")
        if os_col:
            f.write(f"OS 진도 필터링 후 행 수: {len(df_clustered)}\n")
        f.write(f"최종 데이터 행 수: {len(df_clustered)}\n")
        f.write(f"생성된 군집 수: {df_clustered['군집번호'].nunique()}\n\n")
        
        f.write("-" * 80 + "\n")
        f.write("2. Grade별 분포\n")
        f.write("-" * 80 + "\n")
        for grade, count in grade_counts.items():
            f.write(f"{grade}: {count}행\n")
        f.write("\n")
        
        f.write("-" * 80 + "\n")
        f.write("3. 군집화 결과 (설계대기량 합계 기준)\n")
        f.write("-" * 80 + "\n")
        f.write(f"280~320 범위인 군집: {cluster_summary['280_320범위여부'].sum()}개\n")
        f.write(f"280~320 범위가 아닌 군집: {(~cluster_summary['280_320범위여부']).sum()}개\n")
        f.write(f"300의 배수인 군집: {cluster_summary['300의배수여부'].sum()}개\n")
        if len(in_range) > 0:
            f.write(f"범위 내 군집 설계대기량 합계: 최소={in_range['설계대기량_합계'].min():.2f}, 최대={in_range['설계대기량_합계'].max():.2f}, 평균={in_range['설계대기량_합계'].mean():.2f}\n")
        f.write("\n")
        
        f.write("-" * 80 + "\n")
        f.write("4. 군집별 상세 정보 (설계대기량 합계)\n")
        f.write("-" * 80 + "\n")
        f.write(cluster_summary.to_string(index=False))
        f.write("\n\n")
        
        f.write("-" * 80 + "\n")
        f.write("5. 코팅집약여부 분포\n")
        f.write("-" * 80 + "\n")
        coating_status_counts = df_clustered['코팅집약여부'].value_counts()
        for status, count in coating_status_counts.items():
            f.write(f"{status}: {count}행\n")
        f.write("\n")
        
        f.write("-" * 80 + "\n")
        f.write("6. 주문량충족여부 분포\n")
        f.write("-" * 80 + "\n")
        input_status_counts = df_clustered['주문량충족여부'].value_counts(dropna=False)
        for status, count in input_status_counts.items():
            status_str = '계산 안 됨' if pd.isna(status) else str(status)
            f.write(f"{status_str}: {count}행\n")
        f.write("\n")
        
        if '코팅집약여부' in df_clustered.columns:
            f.write("-" * 80 + "\n")
            f.write("7. 코팅집약여부별 주문량충족여부 분포\n")
            f.write("-" * 80 + "\n")
            coating_input_crosstab = pd.crosstab(df_clustered['코팅집약여부'], df_clustered['주문량충족여부'], dropna=False)
            f.write(coating_input_crosstab.to_string())
            f.write("\n\n")
        
        if os_col and os_col in df_clustered.columns:
            f.write("-" * 80 + "\n")
            f.write("8. OS 상태별 주문량충족여부 분포\n")
            f.write("-" * 80 + "\n")
            os_input_crosstab = pd.crosstab(df_clustered[os_col], df_clustered['주문량충족여부'], dropna=False)
            f.write(os_input_crosstab.to_string())
            f.write("\n\n")
        
        f.write("-" * 80 + "\n")
        f.write("9. 주문투입가부(최종) 분포\n")
        f.write("-" * 80 + "\n")
        final_status_counts = df_clustered['주문투입가부(최종)'].value_counts(dropna=False)
        for status, count in final_status_counts.items():
            status_str = 'NULL (OS 진도 C/D)' if pd.isna(status) else str(status)
            f.write(f"{status_str}: {count}행\n")
        f.write("\n")
    
    print(f"  리포트 저장 완료: {report_file}")
    
    print("\n" + "=" * 80)
    print("처리 완료!")
    print("=" * 80)

if __name__ == "__main__":
    main()



