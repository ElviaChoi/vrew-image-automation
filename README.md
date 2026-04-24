# Vrew 이미지 자동화 초안

현재 버전은 가장 쉬운 흐름만 구현합니다.

- `Ctrl+F`로 대사 검색
- `Enter`로 검색 결과 선택
- 이미지 파일을 Windows 클립보드에 올림
- `Ctrl+V`로 Vrew에 붙여넣기
- 필요하면 고정 좌표로 길이 드래그

기본 설정은 `현재 활성 창을 Vrew로 간주`합니다.
즉 실행 직전에 Vrew 창을 맨 앞으로 띄워두면 제목 검색이 실패해도 동작할 수 있습니다.

## 준비

실행 Python:

```powershell
C:\Users\user\anaconda3\python.exe
```

패키지는 이미 설치된 상태입니다.

## 파일

- `main.py`: 실행 스크립트
- `config.example.json`: 좌표/대기시간 설정
- `scenes.example.csv`: CSV 예시
- `scenes.template.xlsx`: 엑셀 템플릿

## 이미지 폴더

`scenes.template.xlsx`와 같은 폴더 아래에 `images` 폴더를 만들고 이미지를 넣는 방식이 가장 편합니다.

예:

- `C:\Users\user\Desktop\vrew\images\scene1.png`
- `C:\Users\user\Desktop\vrew\images\scene2.png`

엑셀 `image_path` 칸에는 전체 경로 대신 파일명만 적으면 됩니다.

- `scene1.png`
- `scene2.png`

전체 경로를 직접 적고 싶으면 그것도 그대로 사용할 수 있습니다.

## 좌표 측정

```powershell
& 'C:\Users\user\anaconda3\python.exe' .\main.py coords
```

Vrew 창을 띄운 상태에서 마우스를 원하는 위치에 올리고 `Enter`를 누르면 `relative_x`, `relative_y`가 출력됩니다.
이 숫자는 `Vrew 창의 왼쪽 위 기준 상대좌표`이므로, 창을 옮겨도 같은 위치를 다시 클릭할 수 있습니다.

현재 검색 단계는 좌표를 쓰지 않습니다.
`Ctrl+F` 후 검색어를 넣고 `Enter`로 선택한 뒤 바로 `Ctrl+V` 하도록 동작합니다.

## 실행

```powershell
& 'C:\Users\user\anaconda3\python.exe' .\main.py run --config .\config.example.json --csv .\scenes.template.xlsx
```

실행하면 3초 대기 후 Vrew 창을 찾아 자동화합니다.

## 주의

- `pyautogui` 특성상 마우스를 화면 맨 왼쪽 위로 급하게 옮기면 즉시 중단됩니다.
- 첫 버전은 상대좌표 기반이라 창 이동에는 대응하지만, Vrew 창 크기, 배율, 레이아웃이 바뀌면 좌표를 다시 맞춰야 합니다.
- `drag.enabled`는 기본값이 `false`입니다. 먼저 검색과 붙여넣기만 확인한 뒤 켜는 편이 좋습니다.
