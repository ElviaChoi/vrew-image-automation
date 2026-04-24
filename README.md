# Vrew Image Automation

현재 버전은 아래 흐름을 자동화합니다.

- `Ctrl+F`로 대사 검색
- 대상 클립 선택
- 이미지 붙여넣기
- 왼쪽 패널 이미지 항목 선택
- `적용 범위 변경`
- `end_clip`가 있으면 `직접 입력`
- 없으면 `현재 클립부터 끝까지`

## 실행

```powershell
& 'C:\Users\user\anaconda3\python.exe' .\main.py run --config .\config.example.json --csv .\scenes.template.xlsx
```

## 좌표 측정

```powershell
& 'C:\Users\user\anaconda3\python.exe' .\main.py coords
```

Vrew 창을 띄운 상태에서 원하는 위치에 마우스를 올리고 `Enter`를 누르면 `relative_x`, `relative_y`가 출력됩니다.

## 엑셀 템플릿

`scenes.template.xlsx` 열 구성:

- `dialog_start`: Vrew에서 찾을 대사
- `image_path`: `images` 폴더 안 파일명 또는 절대 경로
- `start_clip`: 적용 범위 시작 클립 번호
- `end_clip`: 적용 범위 끝 클립 번호

예:

| dialog_start | image_path | start_clip | end_clip |
| --- | --- | --- | --- |
| 숙종대왕 재위 말년 | scene1.png | 2 | 8 |
| 건너면 초가집 서너 채가 | scene2.png | 9 | 32 |

`start_clip`, `end_clip`를 비워두면 기존처럼 `현재 클립부터 끝까지`를 적용합니다.

## 이미지 폴더

기본 경로:

- `C:\Users\user\Desktop\vrew-image-automation\images`

엑셀의 `image_path`에는 보통 파일명만 넣으면 됩니다.

## 주요 설정

`config.example.json`에서 자주 조정하는 값:

- `target_clip_click`: 검색 후 대상 클립 선택 위치
- `range_apply.panel_divider_x`: 왼쪽 패널 조절 바 x
- `range_apply.select_image_offset_from_divider_x`: 조절 바 기준 이미지 항목 x 보정
- `range_apply.apply_range_menu_click`: `적용 범위 변경` 클릭 위치
- `range_apply.apply_current_to_end_click`: `현재 클립부터 끝까지` 클릭 위치

## 주의

- 현재 자동화는 내 PC 환경 기준 좌표를 사용합니다.
- 해상도, 배율, Vrew 창 크기, 패널 폭이 바뀌면 일부 좌표를 다시 맞춰야 할 수 있습니다.
- `pyautogui` 특성상 마우스를 화면 맨 왼쪽 위로 급하게 옮기면 즉시 중단됩니다.
