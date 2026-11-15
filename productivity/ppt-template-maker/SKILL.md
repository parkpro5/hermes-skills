---
name: "ppt-template-maker"
description: "첨부한 PPT 서식이나 샘플 PPT를 분석해 디자인을 플레이스홀더 기반 템플릿 .pptx로 만든다. '서식화', '템플릿화', 'PPT 템플릿 만들어줘' 요청에 사용."
---

# PPT 템플릿 메이커

첨부한 PPT(공식 서식 또는 예전에 실제로 쓴 PPT)의 디자인을 분석해, **플레이스홀더(placeholder)로 구성된 템플릿 .pptx 한 파일**로 만든다. 슬라이드 복제가 아니라 슬라이드 마스터 레이아웃에 진짜 플레이스홀더를 만들어, PowerPoint에서 "새 슬라이드 → 레이아웃 선택"으로 바로 쓸 수 있게 한다.

이 스킬은 `scripts/`의 스크립트만으로 독립 동작한다(다른 스킬 불필요).

## 패키지 구성
```
ppt-template-maker/
├─ SKILL.md
└─ scripts/
   ├─ inspect_template.py   서식 분석 보고서(슬라이드 분류, 가변/고정, 변환 적합도)
   ├─ auto_convert.py       플레이스홀더 서식 생성(roles 내장, --demo로 데모 덱)
   ├─ cleanup_template.py   변환 후처리(고아 플레이스홀더 제거, 레이아웃 슬림화·삭제·이름 변경)
   ├─ render_check.py       pptx 전체 렌더링 → contact_sheet.png
   └─ tpl_analysis.py, pptx_lib.py, make_placeholder_template.py,
      build_deck.py, verify_deck.py, analyze_template.py, fix_dangling.py   (내부 모듈·검증)
```
이하 `$S`는 이 스킬의 `scripts` 폴더 경로다.

## 준비
- Python 3, `python-pptx`, `lxml`, `Pillow`(`pip install python-pptx pillow --break-system-packages`), LibreOffice(`soffice`), poppler(`pdftoppm`).
- 원본 파일은 덮어쓰지 않고 항상 복사본으로 작업한다.
- soffice·pdftoppm이 없으면 렌더링 검증을 건너뛰고 그 사실을 보고한다.

## 작업 순서

### 1. 접수
- 첨부 pptx를 확인한다. pptx가 아니면(.ppt, .potx, pdf 등) 한 줄로 안내한다(.ppt는 soffice로 pptx 변환 후 진행).
- 모르면 묻지 말고 기본값으로 진행: 템플릿 이름은 첨부 파일명 기반, 폰트는 원본 유지.

### 2. 분석
```
python3 $S/inspect_template.py 첨부.pptx --intent repeat --outdir insp
```
슬라이드를 표지/목차/구분/본문/마무리로 분류하고 같은 디자인끼리 묶어 바뀌는 칸(가변)과 고정 문구를 찾는다. `insp/source_contact_sheet.png`를 직접 열어 본다. "확신이 낮은 판단"은 변환 후 눈으로 확인한다.

### 3. 변환
```
python3 $S/auto_convert.py 첨부.pptx --mode placeholder --out 서식이름.pptx --demo
```
- 결과: 서식 pptx(roles 내장), `.roles.json`, 데모 덱(`*_demo.pptx`), 미리보기.
- 이 스킬은 `--mode placeholder`만 쓴다. 한 번만 쓸 문서이거나 SmartArt·회전 글자·복잡한 그룹이 많아 모양이 크게 틀어지면 변환을 강행하지 말고 이유를 보고하고 `--mode duplicate`(슬라이드 복제)를 대안으로 제안한다.

### 4. 후처리 (거의 항상 필요)
실제 사용한 문서는 한 장에만 맞는 요소(스크린샷 그림, 번호 표시, 단계 설명 칸, 출처 정리 칸)가 레이아웃에 고정으로 딸려 온다. 변환 결과의 레이아웃별 플레이스홀더를 점검해 정리한다.
```
python3 $S/cleanup_template.py 서식이름.pptx 서식이름_clean.pptx \
  --slim "본문" --drop-layout "본문 2" --trim-agenda --rename "본문=본문(설명용)"
```
- `--slim NAME`: 해당 레이아웃에서 그림·번호·단계 도형과 여분 플레이스홀더를 빼고 제목·본문·쪽번호만 남긴다.
- `--drop-layout NAME`: 특정 장에만 맞는 전용 레이아웃(예: 출처 정리)과 그 샘플 슬라이드를 삭제한다.
- `--trim-agenda`: 목차 N개 레이아웃에서 줄어든 항목의 여분 칸을 제거한다.
- 고아 플레이스홀더 제거(레이아웃에 없는 idx를 가진 샘플 슬라이드 칸)는 항상 수행한다.
- 레이아웃 이름은 python-pptx로 먼저 목록을 출력해 보고 정한다.
- 샘플 슬라이드의 제목·본문은 원본 문구가 아니라 "제목을 입력하세요" 같은 안내 문구로 바꾼다.

### 5. 검증 (최대 3회 수정)
1. **전달할 최종 템플릿 파일 자체를 렌더링**한다: `python3 $S/render_check.py 서식이름_clean.pptx r 4` → `r/contact_sheet.png`를 눈으로 확인. 데모 덱만 보고 끝내지 않는다(사용자는 템플릿 파일을 직접 연다).
2. 레이아웃을 수정·삭제했다면 **그 레이아웃을 쓰는 샘플 슬라이드를 반드시 다시 점검**한다. 고아 플레이스홀더는 위치 정보가 없어 본문과 겹친다.
3. 모든 레이아웃으로 슬라이드를 하나씩 만든 데모 덱도 렌더링해 원본 contact sheet와 비교한다(위치 어긋남, 글자 넘침, 장식 누락, 폰트 대체).
4. 목차 N개 레이아웃에 줄어든 항목의 여분 플레이스홀더가 남지 않았는지 확인한다.
5. 고칠 수 있으면 고치고, 수정할 때마다 최종 파일을 다시 렌더링해 확인한 뒤 전달한다. 3회 후에도 남은 문제는 숨기지 않고 보고한다.

### 6. 전달
파일명은 `<서식이름>_template.pptx`.
- **템플릿 pptx**(이 한 파일만 공유하면 된다), 데모 pptx, 미리보기 이미지.
- 레이아웃 목록 표: 레이아웃 이름 / 플레이스홀더 구성 / 용도.
- 사용법 한 줄: "PowerPoint에서 새 슬라이드 → 레이아웃 선택".
- 보고 항목: 사용한 방식, 고정 요소로 남은 것(그룹 글자 등), 정리하며 뺀 것, 확인하지 못한 것.

## 주의와 한계
- 원본 파일을 덮어쓰지 않는다. 로고·푸터·페이지 번호는 레이아웃에 이미 있으므로 슬라이드에 중복 추가하지 않는다.
- 그룹 안의 글자는 플레이스홀더로 바꾸지 못하고 고정 요소가 된다.
- 한글 폰트(맑은 고딕, Pretendard 등)가 서버에 없으면 렌더링은 대체 폰트로 보인다. 파일 안의 폰트 지정이 맞으면 통과로 본다.
- 그라디언트·투명도 글자는 LibreOffice에서 안 보일 수 있다(원본도 동일).
- 검증은 LibreOffice와 python-pptx 기준이다. 중요한 서식은 PowerPoint에서도 열어 확인하도록 안내한다.
