import argparse
import csv
import json
import sys
import time
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

import pyautogui
import pygetwindow as gw
import pyperclip
import win32clipboard
from openpyxl import load_workbook
from PIL import Image


pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.15


@dataclass
class SceneItem:
    dialog_start: str
    image_path: Path


def resolve_image_path(input_path: Path, raw_value: str) -> Path:
    candidate = Path(raw_value)
    if candidate.is_absolute():
        return candidate

    base_dir = input_path.parent
    images_dir = base_dir / "images"

    if raw_value.startswith(".\\") or raw_value.startswith("./"):
        return (base_dir / raw_value).resolve()

    return (images_dir / raw_value).resolve()


def load_config(path: Path) -> dict:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def load_scene_items(path: Path) -> list[SceneItem]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return load_scene_items_from_csv(path)
    if suffix in {".xlsx", ".xlsm"}:
        return load_scene_items_from_xlsx(path)
    raise ValueError(f"지원하지 않는 입력 파일 형식입니다: {path.suffix}")


def load_scene_items_from_csv(path: Path) -> list[SceneItem]:
    items: list[SceneItem] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for idx, row in enumerate(reader, start=2):
            dialog_start = (row.get("dialog_start") or "").strip()
            image_path = (row.get("image_path") or "").strip()
            if not dialog_start or not image_path:
                raise ValueError(f"{path} {idx}행: dialog_start, image_path가 모두 필요합니다.")
            items.append(
                SceneItem(
                    dialog_start=dialog_start,
                    image_path=resolve_image_path(path, image_path),
                )
            )
    return items


def load_scene_items_from_xlsx(path: Path) -> list[SceneItem]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active
    header = [sheet.cell(row=1, column=1).value, sheet.cell(row=1, column=2).value]
    if header != ["dialog_start", "image_path"]:
        raise ValueError(f"{path} 첫 행은 dialog_start, image_path 이어야 합니다.")

    items: list[SceneItem] = []
    row = 2
    while True:
        dialog_value = sheet.cell(row=row, column=1).value
        image_value = sheet.cell(row=row, column=2).value

        if dialog_value is None and image_value is None:
            break

        dialog_start = str(dialog_value or "").strip()
        image_path = str(image_value or "").strip()
        if not dialog_start or not image_path:
            raise ValueError(f"{path} {row}행: dialog_start, image_path가 모두 필요합니다.")

        items.append(
            SceneItem(
                dialog_start=dialog_start,
                image_path=resolve_image_path(path, image_path),
            )
        )
        row += 1

    return items


def find_vrew_window(keyword: str):
    candidates = []
    for window in gw.getAllWindows():
        title = getattr(window, "title", "")
        if title and keyword.lower() in title.lower():
            candidates.append(window)
    if not candidates:
        raise RuntimeError(f"'{keyword}'가 포함된 Vrew 창을 찾지 못했습니다.")
    return candidates[0]


def get_target_window(config: dict):
    if config.get("use_active_window", True):
        window = gw.getActiveWindow()
        if window is None:
            raise RuntimeError("현재 활성 창을 가져오지 못했습니다. Vrew 창을 맨 앞으로 띄운 뒤 다시 시도하세요.")
        return window
    return find_vrew_window(config["vrew_window_keyword"])


def get_window_origin(window) -> tuple[int, int]:
    return window.left, window.top


def relative_to_absolute(point: dict | None, window) -> tuple[int, int] | None:
    if not point:
        return None
    origin_x, origin_y = get_window_origin(window)
    return origin_x + point["x"], origin_y + point["y"]


def activate_vrew(config: dict) -> None:
    window = get_target_window(config)
    if window.isMinimized:
        window.restore()
        time.sleep(0.3)
    window.activate()
    time.sleep(config["timing"]["after_activate"])


def click_point(point: dict | None, window, pause: float = 0.2) -> None:
    absolute = relative_to_absolute(point, window)
    if not absolute:
        return
    pyautogui.click(*absolute)
    time.sleep(pause)


def hotkey(*keys: str, pause: float = 0.2) -> None:
    pyautogui.hotkey(*keys)
    time.sleep(pause)


def type_search_text(text: str, pause: float = 0.2) -> None:
    pyperclip.copy(text)
    hotkey("ctrl", "a", pause=0.05)
    hotkey("ctrl", "v", pause=0.05)
    time.sleep(pause)


def load_image_to_clipboard(image_path: Path) -> None:
    if not image_path.exists():
        raise FileNotFoundError(f"이미지 파일을 찾을 수 없습니다: {image_path}")

    image = Image.open(image_path).convert("RGB")
    output = BytesIO()
    image.save(output, "BMP")
    data = output.getvalue()[14:]
    output.close()

    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_DIB, data)
    finally:
        win32clipboard.CloseClipboard()


def search_dialog(dialog_text: str, config: dict) -> None:
    window = get_target_window(config)
    hotkey("ctrl", "f", pause=config["timing"]["after_open_search"])
    type_search_text(dialog_text, pause=config["timing"]["after_paste_search_text"])
    pyautogui.press("enter")
    time.sleep(config["timing"]["after_search_enter"])
    click_point(config.get("target_clip_click"), window, pause=config["timing"]["after_result_click"])


def paste_image(config: dict) -> None:
    hotkey("ctrl", "v", pause=config["timing"]["after_paste_image"])


def extend_image_to_end(config: dict) -> None:
    range_cfg = config.get("range_apply")
    if not range_cfg or not range_cfg.get("enabled"):
        return

    window = get_target_window(config)
    select_point = range_cfg.get("select_image_click") or config.get("drag", {}).get("select_image_click")
    if not select_point:
        return

    divider_x = range_cfg.get("panel_divider_x")
    offset_x = range_cfg.get("select_image_offset_from_divider_x")
    if divider_x is not None and offset_x is not None:
        current_window_divider_x = divider_x
        select_point = {
            "x": current_window_divider_x + offset_x,
            "y": select_point["y"],
        }

    time.sleep(config["timing"].get("before_range_apply", 0.3))
    click_point(select_point, window, pause=range_cfg.get("after_select_pause", 0.2))
    absolute = relative_to_absolute(select_point, window)
    pyautogui.rightClick(*absolute)
    time.sleep(range_cfg.get("after_context_open_pause", 0.2))
    click_point(range_cfg.get("apply_range_menu_click"), window, pause=range_cfg.get("submenu_open_pause", 0.15))
    click_point(range_cfg.get("apply_current_to_end_click"), window, pause=0.05)
    time.sleep(config["timing"].get("after_range_apply", 0.6))


def drag_image_length(config: dict) -> None:
    window = get_target_window(config)
    drag_cfg = config.get("drag")
    if not drag_cfg or not drag_cfg.get("enabled"):
        return

    select_point = relative_to_absolute(drag_cfg.get("select_image_click"), window)
    start = relative_to_absolute(drag_cfg["handle_start"], window)
    end = relative_to_absolute(drag_cfg["drag_to"], window)
    duration = drag_cfg.get("duration", 0.25)
    time.sleep(config["timing"]["before_drag"])
    if select_point:
        pyautogui.click(*select_point)
        time.sleep(0.2)
    pyautogui.moveTo(*start)
    pyautogui.dragTo(*end, duration=duration, button="left")
    time.sleep(config["timing"]["after_drag"])


def process_scene(item: SceneItem, config: dict, index: int, total: int) -> None:
    print(f"[{index}/{total}] 검색: {item.dialog_start}")
    search_dialog(item.dialog_start, config)

    print(f"[{index}/{total}] 클립보드 로드: {item.image_path}")
    load_image_to_clipboard(item.image_path)

    print(f"[{index}/{total}] 붙여넣기")
    paste_image(config)

    if config.get("range_apply", {}).get("enabled"):
        print(f"[{index}/{total}] 적용 범위 변경")
        extend_image_to_end(config)

    if config.get("drag", {}).get("enabled"):
        print(f"[{index}/{total}] 길이 드래그")
        drag_image_length(config)


def run(config_path: Path, csv_path: Path) -> None:
    config = load_config(config_path)
    items = load_scene_items(csv_path)

    print("5초 후 시작합니다. 바로 Vrew 창으로 전환하세요.")
    time.sleep(5)
    activate_vrew(config)

    total = len(items)
    for idx, item in enumerate(items, start=1):
        process_scene(item, config, idx, total)
        time.sleep(config["timing"]["between_items"])

    print("완료")


def print_mouse_position() -> None:
    print("좌표 측정 모드입니다.")
    print("Vrew 창을 맨 앞으로 띄운 상태에서, 마우스를 원하는 위치에 올린 뒤 Enter를 누르세요.")
    print("종료하려면 q 입력 후 Enter를 누르세요.")
    while True:
        command = input("> ").strip().lower()
        if command == "q":
            print("종료")
            return
        try:
            window = find_vrew_window("Vrew")
        except RuntimeError:
            window = gw.getActiveWindow()
            if window is None:
                print("활성 창을 찾지 못했습니다. Vrew 창을 클릭한 뒤 다시 Enter를 누르세요.")
                continue
        x, y = pyautogui.position()
        origin_x, origin_y = get_window_origin(window)
        relative_x = x - origin_x
        relative_y = y - origin_y
        print(f"relative_x={relative_x}, relative_y={relative_y}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Vrew 이미지 자동 붙여넣기 초안")
    subparsers = parser.add_subparsers(dest="command", required=True)

    run_parser = subparsers.add_parser("run", help="CSV 기준으로 Vrew 자동화를 실행합니다.")
    run_parser.add_argument("--config", default="config.example.json")
    run_parser.add_argument("--csv", default="scenes.example.csv")

    subparsers.add_parser("coords", help="좌표 측정 모드")
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    if args.command == "coords":
        print_mouse_position()
        return

    run(Path(args.config), Path(args.csv))


if __name__ == "__main__":
    main()
