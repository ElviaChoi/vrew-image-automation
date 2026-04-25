import argparse
import csv
import json
import time
import ctypes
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
ESC_KEY = 0x1B


class AutomationStopped(Exception):
    pass


def is_stop_requested() -> bool:
    return bool(ctypes.windll.user32.GetAsyncKeyState(ESC_KEY) & 0x8000)


def ensure_not_stopped() -> None:
    if is_stop_requested():
        raise AutomationStopped("Esc key pressed")


def wait_with_stop_check(seconds: float, interval: float = 0.05) -> None:
    end_time = time.time() + max(seconds, 0)
    while time.time() < end_time:
        ensure_not_stopped()
        time.sleep(min(interval, end_time - time.time()))


@dataclass
class SceneItem:
    dialog_start: str
    image_path: Path
    start_clip: int | None = None
    end_clip: int | None = None


def resolve_image_path(input_path: Path, raw_value: str) -> Path:
    candidate = Path(raw_value)
    if candidate.is_absolute():
        return candidate

    base_dir = input_path.parent
    images_dir = base_dir / "images"

    if raw_value.startswith(".\\") or raw_value.startswith("./"):
        return (base_dir / raw_value).resolve()

    return (images_dir / raw_value).resolve()


def parse_optional_clip_number(value) -> int | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    return int(text)


def load_config(path: Path) -> dict:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def load_scene_items(path: Path) -> list[SceneItem]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return load_scene_items_from_csv(path)
    if suffix in {".xlsx", ".xlsm"}:
        return load_scene_items_from_xlsx(path)
    raise ValueError(f"Unsupported input file type: {path.suffix}")


def load_scene_items_from_csv(path: Path) -> list[SceneItem]:
    items: list[SceneItem] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for idx, row in enumerate(reader, start=2):
            dialog_start = (row.get("dialog_start") or "").strip()
            image_path = (row.get("image_path") or "").strip()
            if not dialog_start or not image_path:
                raise ValueError(f"{path} row {idx}: dialog_start and image_path are required.")
            items.append(
                SceneItem(
                    dialog_start=dialog_start,
                    image_path=resolve_image_path(path, image_path),
                    start_clip=parse_optional_clip_number(row.get("start_clip")),
                    end_clip=parse_optional_clip_number(row.get("end_clip")),
                )
            )
    return items


def load_scene_items_from_xlsx(path: Path) -> list[SceneItem]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active

    headers: dict[str, int] = {}
    for col in range(1, sheet.max_column + 1):
        value = sheet.cell(row=1, column=col).value
        if value is not None:
            headers[str(value).strip()] = col

    required = {"dialog_start", "image_path"}
    if not required.issubset(headers.keys()):
        raise ValueError(f"{path} must include dialog_start and image_path columns.")

    items: list[SceneItem] = []
    row = 2
    while True:
        dialog_value = sheet.cell(row=row, column=headers["dialog_start"]).value
        image_value = sheet.cell(row=row, column=headers["image_path"]).value
        start_value = sheet.cell(row=row, column=headers["start_clip"]).value if "start_clip" in headers else None
        end_value = sheet.cell(row=row, column=headers["end_clip"]).value if "end_clip" in headers else None

        if dialog_value is None and image_value is None and start_value is None and end_value is None:
            break

        dialog_start = str(dialog_value or "").strip()
        image_path = str(image_value or "").strip()
        if not dialog_start or not image_path:
            raise ValueError(f"{path} row {row}: dialog_start and image_path are required.")

        items.append(
            SceneItem(
                dialog_start=dialog_start,
                image_path=resolve_image_path(path, image_path),
                start_clip=parse_optional_clip_number(start_value),
                end_clip=parse_optional_clip_number(end_value),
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
        raise RuntimeError(f"Could not find a window containing '{keyword}'.")
    return candidates[0]


def get_target_window(config: dict):
    if config.get("use_active_window", True):
        window = gw.getActiveWindow()
        if window is None:
            raise RuntimeError("Could not read the active window. Bring Vrew to the front and try again.")
        return window
    return find_vrew_window(config["vrew_window_keyword"])


def get_window_origin(window) -> tuple[int, int]:
    return window.left, window.top


def relative_to_absolute(point: dict | None, window) -> tuple[int, int] | None:
    if not point:
        return None
    origin_x, origin_y = get_window_origin(window)
    return origin_x + point["x"], origin_y + point["y"]


def click_point(point: dict | None, window, pause: float = 0.2) -> None:
    ensure_not_stopped()
    absolute = relative_to_absolute(point, window)
    if not absolute:
        return
    pyautogui.click(*absolute)
    wait_with_stop_check(pause)


def hotkey(*keys: str, pause: float = 0.2) -> None:
    ensure_not_stopped()
    pyautogui.hotkey(*keys)
    wait_with_stop_check(pause)


def activate_vrew(config: dict) -> None:
    ensure_not_stopped()
    window = get_target_window(config)
    if window.isMinimized:
        window.restore()
        wait_with_stop_check(0.3)
    window.activate()
    wait_with_stop_check(config["timing"]["after_activate"])


def type_search_text(text: str, pause: float = 0.2) -> None:
    pyperclip.copy(text)
    hotkey("ctrl", "a", pause=0.05)
    hotkey("ctrl", "v", pause=0.05)
    wait_with_stop_check(pause)


def load_image_to_clipboard(image_path: Path) -> None:
    if not image_path.exists():
        raise FileNotFoundError(f"Image file not found: {image_path}")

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
    ensure_not_stopped()
    pyautogui.press("enter")
    wait_with_stop_check(config["timing"]["after_search_enter"])
    click_point(config.get("target_clip_click"), window, pause=config["timing"]["after_result_click"])


def paste_image(config: dict) -> None:
    hotkey("ctrl", "v", pause=config["timing"]["after_paste_image"])


def resolve_end_clip(item: SceneItem, next_item: SceneItem | None) -> int | None:
    if item.end_clip is not None:
        return item.end_clip
    if next_item is not None and next_item.start_clip is not None:
        return next_item.start_clip - 1
    return None


def extend_image_range(
    item: SceneItem,
    config: dict,
    next_item: SceneItem | None = None,
    force_current_to_end: bool = False,
) -> None:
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
        select_point = {
            "x": divider_x + offset_x,
            "y": select_point["y"],
        }

    wait_with_stop_check(config["timing"].get("before_range_apply", 0.3))
    click_point(select_point, window, pause=range_cfg.get("after_select_pause", 0.2))
    absolute = relative_to_absolute(select_point, window)
    ensure_not_stopped()
    pyautogui.rightClick(*absolute)
    wait_with_stop_check(range_cfg.get("after_context_open_pause", 0.2))
    click_point(range_cfg.get("apply_range_menu_click"), window, pause=range_cfg.get("submenu_open_pause", 0.15))

    effective_end_clip = resolve_end_clip(item, next_item)

    if not force_current_to_end and item.start_clip is not None and effective_end_clip is not None:
        click_point(range_cfg.get("direct_input_menu_click"), window, pause=0.05)
        wait_with_stop_check(range_cfg.get("after_direct_input_open_pause", 0.2))
        range_text = f"{item.start_clip}-{effective_end_clip}"
        click_point(range_cfg.get("direct_input_field_click"), window, pause=0.05)
        pyperclip.copy(range_text)
        hotkey("ctrl", "a", pause=0.05)
        hotkey("ctrl", "v", pause=0.05)
        if range_cfg.get("submit_direct_input_with_enter", True):
            ensure_not_stopped()
            pyautogui.press("enter")
        else:
            click_point(range_cfg.get("direct_input_apply_click"), window, pause=0.05)
    else:
        click_point(range_cfg.get("apply_current_to_end_click"), window, pause=0.05)

    wait_with_stop_check(config["timing"].get("after_range_apply", 0.6))


def drag_image_length(config: dict) -> None:
    drag_cfg = config.get("drag")
    if not drag_cfg or not drag_cfg.get("enabled"):
        return

    window = get_target_window(config)
    select_point = relative_to_absolute(drag_cfg.get("select_image_click"), window)
    start = relative_to_absolute(drag_cfg["handle_start"], window)
    end = relative_to_absolute(drag_cfg["drag_to"], window)
    duration = drag_cfg.get("duration", 0.25)
    wait_with_stop_check(config["timing"]["before_drag"])
    if select_point:
        ensure_not_stopped()
        pyautogui.click(*select_point)
        wait_with_stop_check(0.2)
    ensure_not_stopped()
    pyautogui.moveTo(*start)
    pyautogui.dragTo(*end, duration=duration, button="left")
    wait_with_stop_check(config["timing"]["after_drag"])


def process_scene(
    item: SceneItem,
    config: dict,
    index: int,
    total: int,
    mode: str,
    next_item: SceneItem | None = None,
) -> None:
    ensure_not_stopped()
    print(f"[{index}/{total}] Search: {item.dialog_start}")
    search_dialog(item.dialog_start, config)

    if mode in {"full", "insert"}:
        print(f"[{index}/{total}] Clipboard load: {item.image_path}")
        load_image_to_clipboard(item.image_path)

        print(f"[{index}/{total}] Paste")
        paste_image(config)

    if config.get("range_apply", {}).get("enabled"):
        effective_end_clip = resolve_end_clip(item, next_item)
        if mode == "range" and item.start_clip is None:
            print(f"[{index}/{total}] Skip range update: missing start_clip")
        else:
            print(f"[{index}/{total}] Range apply")
            if item.start_clip is not None and effective_end_clip is not None and mode != "insert":
                print(f"[{index}/{total}] Range value: {item.start_clip}-{effective_end_clip}")
            extend_image_range(
                item,
                config,
                next_item=next_item,
                force_current_to_end=(mode == "insert"),
            )

    if config.get("drag", {}).get("enabled"):
        print(f"[{index}/{total}] Drag length")
        drag_image_length(config)


def run(config_path: Path, csv_path: Path, mode: str) -> None:
    config = load_config(config_path)
    items = load_scene_items(csv_path)

    print("Starting in 5 seconds. Switch back to Vrew now. Press Esc to stop.")
    wait_with_stop_check(5)
    activate_vrew(config)

    total = len(items)
    for idx, item in enumerate(items, start=1):
        next_item = items[idx] if idx < total else None
        process_scene(item, config, idx, total, mode, next_item=next_item)
        wait_with_stop_check(config["timing"]["between_items"])

    print("Done")


def print_mouse_position() -> None:
    print("Coordinate mode")
    print("Bring Vrew to the front, move the mouse to the target, then press Enter.")
    print("Type q and press Enter to quit.")
    while True:
        command = input("> ").strip().lower()
        if command == "q":
            print("Exit")
            return
        try:
            window = find_vrew_window("Vrew")
        except RuntimeError:
            window = gw.getActiveWindow()
            if window is None:
                print("No active window found. Click Vrew and try again.")
                continue
        x, y = pyautogui.position()
        origin_x, origin_y = get_window_origin(window)
        print(f"relative_x={x - origin_x}, relative_y={y - origin_y}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Vrew image automation")
    subparsers = parser.add_subparsers(dest="command", required=True)

    run_parser = subparsers.add_parser("run", help="Run the Vrew automation.")
    run_parser.add_argument("--config", default="config.example.json")
    run_parser.add_argument("--csv", default="scenes.template.xlsx")
    run_parser.add_argument("--mode", choices=["full", "insert", "range"], default="full")

    subparsers.add_parser("coords", help="Show relative mouse coordinates.")
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    if args.command == "coords":
        print_mouse_position()
        return

    try:
        run(Path(args.config), Path(args.csv), args.mode)
    except AutomationStopped:
        print("Stopped by Esc key")


if __name__ == "__main__":
    main()
