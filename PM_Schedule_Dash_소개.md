# PM Schedule Dash 대시보드 소개

## 개요

PM Schedule Dash 대시보드는 PM(Preventive Maintenance) 일정 관리를 위한 웹 기반 대시보드입니다. Dash 프레임워크를 사용하여 개발되었으며, 실시간 데이터 시각화와 분석 기능을 제공합니다.

---

## 주요 기능

### 1. SI 그룹 PM Schedule
- SI 그룹별 PM Schedule 시각화
- LCL 이상 설비 현황 모니터링
- RF TIME 및 사용율 분석
- 그룹별 그래프 (3열 배치)

### 2. HK 그룹 PM Schedule
- HK 그룹별 PM Schedule 시각화
- LCL 이상 설비 현황 모니터링
- RF TIME 및 사용율 분석
- 그룹별 그래프 (3열 배치)

### 3. PM 상태 관리
- APPR, WAPPR, COMP 상태 표시
- APPR 상태 설비 초록색 강조
- 상태별 필터링 기능

### 4. 데이터 조회 및 다운로드
- 전체 데이터 조회
- PRC_GROUP별 필터링
- STATUS별 필터링
- CSV/Excel 다운로드

---

## 기술 스택

### 프레임워크
- **Dash**: 웹 애플리케이션 프레임워크
- **Dash Bootstrap Components**: UI 컴포넌트
- **Plotly**: 대화형 그래프

### 데이터 처리
- **Pandas**: 데이터 처리 및 분석
- **NumPy**: 수치 계산
- **BigDataQuery**: 데이터베이스 쿼리

### 시각화
- **Plotly Graph Objects**: 그래프 생성
- **Matplotlib**: 폰트 설정

---

## 데이터 소스

### 1. ems_ds.ems_mat_cbm_pm_code
- CBM PM 코드 데이터
- asset, cbm_item_id별 가장 최신 데이터
- LCL, UCL, accum_value 정보

### 2. fab.m_tpss_station_master
- 스테이션 마스터 데이터
- station별 고유 데이터
- PRC_GROUP 정보

### 3. mos_kh_smi.onefab_pm_current_status
- PM 상태 데이터
- eqp_id별 최신 상태
- APPR, WAPPR, COMP 상태

---

## 설치 및 실행

### 설치
```bash
pip install -r requirements.txt
```

### 실행
```bash
python pm_schedule_dash.py
```

### 접속 주소
- **Local URL**: `http://localhost:5000`
- **Network URL**: `http://[현재 IP]:5000`

---

## 화면 구성

### 1. 메인 화면
- 제목: PM Schedule Dashboard
- 페이지 선택 탭 (SI 그룹 / HK 그룹)
- 데이터 요약 정보

### 2. LCL 이상 설비 현황
- PRC_GROUP, EQP ID, LCL, RF TIME, UCL, STATUS 컬럼
- 총 사용율% 계산
- 필터링 및 정렬 기능
- 색상 강조 (90% 이상: 빨간색, 미만: 파란색, APPR: 초록색)

### 3. 그룹별 그래프
- PRC_GROUP별 막대 그래프
- APPR 상태: 초록색
- 그 외 상태: 하늘색
- UCL/LCL 라인 표시

### 4. 전체 데이터 조회 및 다운로드
- PRC_GROUP 필터
- STATUS 필터
- CSV/Excel 다운로드

---

## 주요 기능 상세

### LCL 이상 설비 현황
- LCL 이상인 설비 자동 식별
- 총 사용율% 자동 계산
- 색상 강조로 중요 설비 식별
- 필터링 및 정렬 기능

### 그래프 시각화
- PRC_GROUP별 막대 그래프
- APPR 상태 설비 초록색 강조
- UCL/LCL 라인 표시
- 대화형 그래프 (Plotly)

### 데이터 필터링
- PRC_GROUP별 필터링
- STATUS별 필터링 (전체, APPR, WAPPR, COMP)
- 테이블 내 필터링 및 정렬

---

## 성능 최적화

### 캐싱
- 10분 캐시 TTL
- 데이터베이스 쿼리 최소화
- 빠른 페이지 전환

### SQL 최적화
- eqp_id별 최신 데이터만 가져오기
- update_time으로 정렬
- 필요한 데이터만 필터링

---

## 배포

### 로컬 실행
```bash
python pm_schedule_dash.py
```

### 클라우드 배포
- Streamlit Cloud
- AWS EC2
- Google Cloud Run
- Azure App Service

---

## 파일 구조

```
pm_schedule/
├── pm_schedule_dash.py      # 메인 대시보드 파일
├── requirements.txt          # 의존성 패키지
├── README.md                 # 프로젝트 설명
├── .streamlit/
│   └── config.toml          # Streamlit 설정
└── check_status.py          # 상태 확인 유틸리티
```

---

## 의존성

```
dash
dash-bootstrap-components
plotly
pandas
bigdataquery
numpy
openpyxl
```

---

## 라이선스

Copyright © 2026

---

## 연락처

문의사항은 개발팀에 문의해 주세요.