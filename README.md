# TUB Voting Dashboard + PPTX Alignment

Azure Technical Update Briefing(TUB) 월간 PPTX에서 **Voting Dashboard(Excel)** 결과를 읽어 선정된 슬라이드만 추출하고, 담당자(Area)별로 PowerPoint Section을 자동 구성하는 도구 모음.

## 워크플로우

```
Voting Dashboard (Excel)          PPTX (원본)
       │                              │
       └──── tub_agent.py ────────────┘
                   │
                   ▼
         _sectioned.pptx
   (Opening → IH → CH → YJ → MH → Closeout)
```

1. **Voting Dashboard (Excel)** 에서 투표 결과 확인 → C열에 담당자(IH/CH/YJ/MH)가 지정된 항목 = 선정
2. **PPTX 필터링** — 비선정 슬라이드 삭제
3. **Section 구성** — Area(IH / CH / YJ / MH)별 재정렬 + PowerPoint Section 생성

## 설치

```bash
pip install -r requirements.txt
```

## 사용법

### 기본 실행 (Excel 자동 탐색)

PPTX와 같은 폴더에 `*Voting*Dashboard*.xlsx`가 있으면 자동으로 찾습니다.

```bash
python tub_agent.py "2026_04 - Azure-TUB - 복사본.pptx"
```

### Excel / 시트 직접 지정

```bash
python tub_agent.py "2026_04 - Azure-TUB - 복사본.pptx" \
  --excel "Azure_TUB_Voting Dashboard.xlsx" \
  --sheet "2026-04_result"
```

### 출력 경로 지정

```bash
python tub_agent.py input.pptx --output result.pptx
```

### 미리보기 (dry-run)

슬라이드 삭제는 되돌릴 수 없고 제목 매칭은 exact match이므로, 먼저 dry-run으로
분류 결과와 매칭 실패 항목을 확인하는 것을 권장합니다.

```bash
python tub_agent.py input.pptx --dry-run
```

출력의 `⚠ 매칭 실패` 목록은 **Excel에서 선정됐지만 PPTX에서 해당 슬라이드를
찾지 못한 항목**입니다. 항목이 있으면 제목 불일치로 내용이 누락되므로,
Excel 또는 슬라이드 제목을 맞춘 뒤 다시 실행하세요.

## 출력

- `*_sectioned.pptx` — 비선정 삭제 + Area별 Section 정렬 완료된 PPTX

## 동작 상세

### Excel 파싱 (`tub_agent.py`)
- `_result` 접미사가 있는 시트를 자동 선택 (최신 우선)
- C열(Area)에 담당자 코드(IH/CH/YJ/MH)가 지정된 행 = 선정 항목
- 해당 C열 값이 그대로 담당 Area로 사용됨

### 슬라이드 분류
- **Opening**: 표지 ~ Agenda (포함)
- **IH / CH / YJ / MH**: Excel 선정 항목 + 해당 카테고리 헤더
- **Closeout**: Thank You / Q&A
- **삭제**: 위 어디에도 해당하지 않는 슬라이드

### Section 순서
`Opening → IH → CH → YJ → MH → Closeout`
