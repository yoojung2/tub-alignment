# tub-alignment

Azure Technical Update Briefing(TUB) 월간 PPTX를 Voting Dashboard(Excel) 결과에 따라
필터링하고 담당자별 PowerPoint Section으로 재구성하는 단일 스크립트 도구.

## 프로젝트 구조

```
tub_agent.py       전체 로직 (Excel 파싱 → 분류 → 삭제 → 재정렬 → Section XML)
requirements.txt   python-pptx, openpyxl, lxml
README.md          사용법
```

의존성이 적은 단일 파일 도구입니다. 새 파일이나 패키지 구조를 만들기 전에 기존
스크립트에 추가하는 것으로 충분한지 먼저 검토하세요.

## 핵심 도메인 규칙

- Excel 데이터는 **4행부터**. A열=제목/카테고리 헤더, **C열=담당자 코드**
- C열에 `IH`/`CH`/`YJ`/`MH` 중 하나가 있는 행만 **선정** 항목
- 시트 선택: 이름에 `_result`가 있고 `source`가 없는 시트 중 마지막(최신)
- 최종 섹션 순서: `Opening → IH → CH → YJ → MH → Closeout`
- 발표자 변경은 `SECTION_ORDER`만 수정 (`PRESENTERS`는 자동 파생)
- 카테고리 추가는 `KNOWN_CATEGORIES`만 수정

## 반드시 지킬 것

**슬라이드 삭제는 비가역적이고 제목 매칭은 exact match입니다.**
공백·대시 종류 같은 사소한 차이로 선정 항목이 조용히 사라질 수 있으므로:

- 매칭·분류 로직을 수정하면 반드시 **매칭 실패 리포트가 여전히 정확한지** 확인
- 실패를 숨기는 `except: pass` 패턴을 새로 추가하지 말 것
- 새 분류 규칙을 넣을 때는 `--dry-run` 출력에 그 결과가 드러나야 함
- **원본 PPTX는 절대 덮어쓰지 않음** — 항상 `_sectioned.pptx`로 저장

## OOXML 조작

python-pptx는 슬라이드 삭제/재정렬/섹션 API가 없어 lxml로 직접 조작합니다:

- 삭제 → `p:sldIdLst`에서 `p:sldId` 제거 + `drop_rel`
- 재정렬 → `p:sldId` 전부 detach 후 새 순서로 append
- 섹션 → `p:extLst/p:ext[@uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"]` 아래 `p14:sectionLst`

이 부분을 수정할 때는 네임스페이스(`p14`)와 `EXT_URI` 상수를 그대로 사용하세요.
임의의 URI나 접두사를 쓰면 PowerPoint가 섹션을 인식하지 못합니다.

## 검증 방법

실제 TUB 자료는 리포에 커밋하지 않습니다. 변경 사항은 합성 픽스처로 확인하세요:

1. `openpyxl`로 `_result` 시트를 가진 Excel 생성 (4행부터 데이터, C열에 담당자 코드)
2. `python-pptx`로 Opening / 카테고리 / 선정 / 비선정 / Thank You 슬라이드를 가진 PPTX 생성
3. `python tub_agent.py <deck>.pptx --dry-run` 으로 분류표와 매칭 실패 리포트 확인
4. 옵션 없이 실행해 섹션별 장수와 최종 슬라이드 순서 확인

의도적으로 슬라이드가 없는 선정 항목을 하나 넣어 **매칭 실패 리포트가 이를
잡아내는지** 반드시 확인하세요.

## 코드 스타일

- 콘솔 출력은 한국어, 코드 주석·식별자는 기존 스타일을 따름
- 사용자 대상 메시지는 무엇이 삭제/유지되는지 명확히 표시
- 새 CLI 옵션은 `argparse`에 추가하고 README에도 함께 문서화

## 커밋 / PR

- 커밋 메시지는 Conventional Commits (`feat:`, `fix:`, `docs:`)
- 기본 브랜치는 `master`
- 동작이 바뀌면 README를 같은 커밋/PR에서 함께 갱신
