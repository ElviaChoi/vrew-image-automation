# 🎬 Vrew Image Automation

Vrew에서 장면별 이미지 삽입과 적용 범위 변경을 자동화하는 Windows용 Python 스크립트입니다.

현재 지원 기능:
- 대사 검색 후 해당 클립에 이미지 삽입
- 이미지를 `현재 클립부터 끝까지` 자동 적용
- `start_clip`, `end_clip` 값을 이용한 직접 범위 입력
- 왼쪽 패널 divider 기준 보정으로 패널 폭 변화 일부 대응

## ✅ Requirements

- Windows
- Python 3.x
- Vrew 실행 중
- 해상도, 배율, Vrew 창 크기, 패널 레이아웃이 설정값과 크게 다르지 않은 환경

## 📁 Files

- `main.py`: 자동화 실행 스크립트
- `config.example.json`: 좌표, 타이밍, 범위 적용 설정
- `create_xlsx_template.mjs`: 엑셀 템플릿 생성 스크립트
- `scenes.template.xlsx`: 입력 템플릿 예시
- `images/`: 이미지 파일 폴더

## 📊 Excel Template

엑셀 열 구성:
- `dialog_start`: Vrew에서 찾을 대사
- `image_path`: `images` 폴더 안 파일명 또는 절대경로
- `start_clip`: 적용 범위 시작 클립 번호
- `end_clip`: 적용 범위 끝 클립 번호

동작 방식:
- `start_clip`, `end_clip` 둘 다 있으면 해당 범위를 직접 입력
- `end_clip`가 비어 있으면 다음 행의 `start_clip - 1`로 자동 계산
- 마지막 행이고 `end_clip`도 비어 있으면 `현재 클립부터 끝까지` 적용

예시:

| dialog_start | image_path | start_clip | end_clip |
| --- | --- | --- | --- |
| 숙종대왕 재위 말년 | scene1.png | 2 | 8 |
| 건너면 초가집 서너 채가 | scene2.png | 9 | |
| 봄이라 하기엔 바람이 | scene3.png | 33 | |

위 예시는 다음과 같이 해석됩니다:
- 첫 번째 이미지: `2-8`
- 두 번째 이미지: `9-32`
- 세 번째 이미지: 끝까지

## ▶️ Usage

GUI 실행:

```powershell
python .\main.py
```

또는

```powershell
python .\main.py gui
```

폴더에서 바로 실행:

- `run_gui.bat` 더블클릭
- `launch_gui.pyw` 더블클릭
- `run_gui.vbs` 더블클릭

이미지 삽입만:

```powershell
python .\main.py run --config .\config.example.json --csv .\scenes.template.xlsx --mode insert
```

범위 재정리만:

```powershell
python .\main.py run --config .\config.example.json --csv .\scenes.template.xlsx --mode range
```

삽입과 범위 적용을 한 번에:

```powershell
python .\main.py run --config .\config.example.json --csv .\scenes.template.xlsx --mode full
```

좌표 측정:

```powershell
python .\main.py coords
```

## ⚙️ Configuration Notes

`config.example.json`의 좌표값은 특정 PC 환경 기준 예시입니다.

다른 환경에서는 아래 값을 다시 맞춰야 할 수 있습니다:
- `target_clip_click`
- `range_apply.panel_divider_x`
- `range_apply.apply_range_menu_click`
- `range_apply.apply_current_to_end_click`
- `range_apply.direct_input_menu_click`
- `range_apply.direct_input_field_click`
- `range_apply.direct_input_apply_click`

## ⚠️ Limitations

- 현재 좌표 기반 자동화이므로 다른 PC에서는 재보정이 필요할 수 있습니다.
- 해상도, 디스플레이 배율, Vrew UI 변경에 영향을 받습니다.
- 이미지 삽입 기준으로 설계되어 있으며, 영상 파일 자동화는 별도 작업이 필요합니다.

## 🛑 Safety

실행 중 `Esc` 키를 누르면 자동화를 중단합니다. `pyautogui` failsafe도 켜져 있으므로, 자동화가 이상하게 동작할 때 마우스를 화면 맨 왼쪽 위로 빠르게 옮겨도 중단됩니다.
