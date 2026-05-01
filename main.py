import argparse
import csv
import json
import time
import ctypes
import threading
import sys
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
import tkinter as tk

import pyautogui
import pygetwindow as gw
import pyperclip
import win32clipboard
from openpyxl import load_workbook
from PIL import Image


pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.15
ESC_KEY = 0x1B
STOP_REQUESTED = threading.Event()
GUI_MODE_OPTIONS = (
    ("전체 실행", "full"),
    ("이미지 삽입만", "insert"),
    ("범위 적용만", "range"),
)
GUI_MODE_LABEL_TO_VALUE = dict(GUI_MODE_OPTIONS)


class AutomationStopped(Exception):
    pass


def clear_stop_request() -> None:
    STOP_REQUESTED.clear()


def request_stop() -> None:
    STOP_REQUESTED.set()


def is_stop_requested() -> bool:
    return STOP_REQUESTED.is_set() or bool(ctypes.windll.user32.GetAsyncKeyState(ESC_KEY) & 0x8000)


def ensure_not_stopped() -> None:
    if is_stop_requested():
        raise AutomationStopped("Esc 키가 눌렸습니다.")


def wait_with_stop_check(seconds: float, interval: float = 0.05) -> None:
    end_time = time.time() + max(seconds, 0)
    while time.time() < end_time:
        ensure_not_stopped()
        time.sleep(min(interval, end_time - time.time()))


def log_message(message: str, logger=None) -> None:
    print(message)
    if logger is not None:
        logger(message)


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
    logger=None,
) -> None:
    ensure_not_stopped()
    log_message(f"[{index}/{total}] 대사 검색: {item.dialog_start}", logger)
    search_dialog(item.dialog_start, config)

    if mode in {"full", "insert"}:
        log_message(f"[{index}/{total}] 클립보드 로드: {item.image_path}", logger)
        load_image_to_clipboard(item.image_path)

        log_message(f"[{index}/{total}] 붙여넣기", logger)
        paste_image(config)

    if config.get("range_apply", {}).get("enabled"):
        effective_end_clip = resolve_end_clip(item, next_item)
        if mode == "range" and item.start_clip is None:
            log_message(f"[{index}/{total}] 범위 변경 건너뜀: start_clip 없음", logger)
        else:
            log_message(f"[{index}/{total}] 범위 적용", logger)
            if item.start_clip is not None and effective_end_clip is not None and mode != "insert":
                log_message(f"[{index}/{total}] 범위 값: {item.start_clip}-{effective_end_clip}", logger)
            extend_image_range(
                item,
                config,
                next_item=next_item,
                force_current_to_end=(mode == "insert"),
            )

    if config.get("drag", {}).get("enabled"):
        log_message(f"[{index}/{total}] 길이 드래그", logger)
        drag_image_length(config)


def run(config_path: Path, csv_path: Path, mode: str, logger=None, start_delay: float = 5.0) -> None:
    clear_stop_request()
    config = load_config(config_path)
    items = load_scene_items(csv_path)

    log_message(
        f"{start_delay:g}초 후 시작합니다. 지금 Vrew 창으로 전환하세요. 중지하려면 Esc를 누르세요.",
        logger,
    )
    wait_with_stop_check(start_delay)
    activate_vrew(config)

    total = len(items)
    for idx, item in enumerate(items, start=1):
        next_item = items[idx] if idx < total else None
        process_scene(item, config, idx, total, mode, next_item=next_item, logger=logger)
        wait_with_stop_check(config["timing"]["between_items"])

    log_message("완료", logger)


def print_mouse_position() -> None:
    print("좌표 측정 모드")
    print("Vrew를 앞으로 띄운 뒤, 마우스를 원하는 위치에 올리고 Enter를 누르세요.")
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
                print("활성 창을 찾지 못했습니다. Vrew를 클릭한 뒤 다시 시도하세요.")
                continue
        relative_x, relative_y = get_relative_mouse_position(window)
        print(f"relative_x={relative_x}, relative_y={relative_y}")


def get_relative_mouse_position(window=None) -> tuple[int, int]:
    if window is None:
        try:
            window = find_vrew_window("Vrew")
        except RuntimeError:
            window = gw.getActiveWindow()
            if window is None:
                raise RuntimeError("활성 창을 찾지 못했습니다. Vrew를 클릭한 뒤 다시 시도하세요.")
    x, y = pyautogui.position()
    origin_x, origin_y = get_window_origin(window)
    return x - origin_x, y - origin_y


class AutomationGUI:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Vrew 이미지 자동화")
        self.root.geometry("860x620")
        self.root.minsize(820, 580)

        default_dir = Path(__file__).resolve().parent
        self.config_var = tk.StringVar(value=str(default_dir / "config.example.json"))
        self.csv_var = tk.StringVar(value=str(default_dir / "scenes.template.xlsx"))
        self.mode_var = tk.StringVar(value=GUI_MODE_OPTIONS[0][0])
        self.delay_var = tk.StringVar(value="5")
        self.status_var = tk.StringVar(value="대기 중")
        self.worker: threading.Thread | None = None

        self._configure_style()
        self._build_layout()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def _configure_style(self) -> None:
        self.root.configure(bg="#f3f6fb")
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("App.TFrame", background="#f3f6fb")
        style.configure("Card.TFrame", background="#ffffff")
        style.configure("Header.TLabel", background="#f3f6fb", foreground="#1f2a44", font=("Malgun Gothic", 17, "bold"))
        style.configure("SubHeader.TLabel", background="#f3f6fb", foreground="#5b6780", font=("Malgun Gothic", 9))
        style.configure("Section.TLabelframe", background="#ffffff", borderwidth=1, relief="solid")
        style.configure("Section.TLabelframe.Label", background="#ffffff", foreground="#23314d", font=("Malgun Gothic", 10, "bold"))
        style.configure("TLabel", background="#ffffff", foreground="#263247", font=("Malgun Gothic", 9))
        style.configure("TEntry", fieldbackground="#ffffff", padding=6)
        style.configure("TCombobox", padding=4)
        style.configure("Primary.TButton", padding=(14, 8), font=("Malgun Gothic", 9, "bold"))
        style.configure("Secondary.TButton", padding=(12, 8))
        style.configure("Status.TLabel", background="#f3f6fb", foreground="#4a5670", font=("Malgun Gothic", 9))

    def _build_layout(self) -> None:
        container = ttk.Frame(self.root, padding=18, style="App.TFrame")
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(2, weight=1)

        header = ttk.Frame(container, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text="Vrew 이미지 자동화", style="Header.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            header,
            text="장면 파일 선택, 모드 설정, 좌표 캡처, 실행 로그 확인을 한 화면에서 처리합니다.",
            style="SubHeader.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(4, 0))

        top = ttk.Frame(container, style="App.TFrame")
        top.grid(row=1, column=0, sticky="ew", pady=(0, 14))
        top.columnconfigure(0, weight=3)
        top.columnconfigure(1, weight=2)

        files_card = ttk.LabelFrame(top, text="파일 선택", style="Section.TLabelframe", padding=14)
        files_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        files_card.columnconfigure(1, weight=1)

        ttk.Label(files_card, text="설정 파일").grid(row=0, column=0, sticky="w", pady=(0, 10))
        ttk.Entry(files_card, textvariable=self.config_var).grid(row=0, column=1, sticky="ew", pady=(0, 10))
        ttk.Button(files_card, text="찾아보기", command=self.browse_config, style="Secondary.TButton").grid(row=0, column=2, padx=(8, 0), pady=(0, 10))

        ttk.Label(files_card, text="장면 파일").grid(row=1, column=0, sticky="w")
        ttk.Entry(files_card, textvariable=self.csv_var).grid(row=1, column=1, sticky="ew")
        ttk.Button(files_card, text="찾아보기", command=self.browse_csv, style="Secondary.TButton").grid(row=1, column=2, padx=(8, 0))

        control_card = ttk.LabelFrame(top, text="실행 설정", style="Section.TLabelframe", padding=14)
        control_card.grid(row=0, column=1, sticky="nsew")
        control_card.columnconfigure(1, weight=1)

        ttk.Label(control_card, text="실행 모드").grid(row=0, column=0, sticky="w")
        mode_box = ttk.Combobox(
            control_card,
            textvariable=self.mode_var,
            values=[label for label, _ in GUI_MODE_OPTIONS],
            state="readonly",
            width=16,
        )
        mode_box.grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=(0, 10))

        ttk.Label(control_card, text="시작 지연(초)").grid(row=1, column=0, sticky="w")
        ttk.Entry(control_card, textvariable=self.delay_var, width=10).grid(row=1, column=1, sticky="w", padx=(10, 0), pady=(0, 14))

        buttons = ttk.Frame(control_card, style="Card.TFrame")
        buttons.grid(row=2, column=0, columnspan=2, sticky="ew")
        buttons.columnconfigure((0, 1), weight=1)

        self.run_button = ttk.Button(buttons, text="실행", command=self.start_run, style="Primary.TButton")
        self.run_button.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.stop_button = ttk.Button(buttons, text="중지", command=self.stop_run, style="Secondary.TButton")
        self.stop_button.grid(row=0, column=1, sticky="ew", padx=(6, 0))

        utility_buttons = ttk.Frame(control_card, style="Card.TFrame")
        utility_buttons.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        utility_buttons.columnconfigure((0, 1), weight=1)
        ttk.Button(utility_buttons, text="좌표 캡처", command=self.capture_coords, style="Secondary.TButton").grid(row=0, column=0, sticky="ew", padx=(0, 6))
        ttk.Button(utility_buttons, text="폴더 열기", command=self.open_workdir, style="Secondary.TButton").grid(row=0, column=1, sticky="ew", padx=(6, 0))

        log_card = ttk.LabelFrame(container, text="실행 로그", style="Section.TLabelframe", padding=14)
        log_card.grid(row=2, column=0, sticky="nsew")
        log_card.columnconfigure(0, weight=1)
        log_card.rowconfigure(0, weight=1)

        self.log_widget = scrolledtext.ScrolledText(
            log_card,
            wrap="word",
            height=20,
            state="disabled",
            font=("Consolas", 10),
            bg="#0f172a",
            fg="#dbe7ff",
            insertbackground="#dbe7ff",
            relief="flat",
            padx=10,
            pady=10,
        )
        self.log_widget.grid(row=0, column=0, sticky="nsew")

        footer = ttk.Frame(container, style="App.TFrame")
        footer.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        footer.columnconfigure(0, weight=1)
        ttk.Label(footer, textvariable=self.status_var, style="Status.TLabel").grid(row=0, column=0, sticky="w")

    def browse_config(self) -> None:
        selected = filedialog.askopenfilename(
            title="설정 파일 선택",
            filetypes=[("JSON 파일", "*.json"), ("모든 파일", "*.*")],
            initialdir=str(Path(self.config_var.get()).parent),
        )
        if selected:
            self.config_var.set(selected)

    def browse_csv(self) -> None:
        selected = filedialog.askopenfilename(
            title="장면 파일 선택",
            filetypes=[("Excel/CSV 파일", "*.xlsx *.xlsm *.csv"), ("모든 파일", "*.*")],
            initialdir=str(Path(self.csv_var.get()).parent),
        )
        if selected:
            self.csv_var.set(selected)

    def append_log(self, message: str) -> None:
        self.root.after(0, self._append_log_on_main_thread, message)

    def _append_log_on_main_thread(self, message: str) -> None:
        self.log_widget.configure(state="normal")
        self.log_widget.insert("end", message + "\n")
        self.log_widget.see("end")
        self.log_widget.configure(state="disabled")

    def set_running_state(self, running: bool) -> None:
        run_state = "disabled" if running else "normal"
        self.run_button.configure(state=run_state)
        self.stop_button.configure(state="normal" if running else "disabled")
        self.status_var.set("실행 중" if running else "대기 중")

    def validate_inputs(self) -> tuple[Path, Path, float]:
        config_path = Path(self.config_var.get()).expanduser()
        csv_path = Path(self.csv_var.get()).expanduser()
        if not config_path.exists():
            raise FileNotFoundError(f"설정 파일을 찾을 수 없습니다: {config_path}")
        if not csv_path.exists():
            raise FileNotFoundError(f"장면 파일을 찾을 수 없습니다: {csv_path}")
        try:
            start_delay = float(self.delay_var.get())
        except ValueError as exc:
            raise ValueError("시작 지연 시간은 숫자로 입력해야 합니다.") from exc
        if start_delay < 0:
            raise ValueError("시작 지연 시간은 0 이상이어야 합니다.")
        return config_path, csv_path, start_delay

    def get_selected_mode(self) -> str:
        selected = self.mode_var.get()
        mode = GUI_MODE_LABEL_TO_VALUE.get(selected)
        if mode is None:
            raise ValueError("실행 모드를 다시 선택하세요.")
        return mode

    def start_run(self) -> None:
        if self.worker and self.worker.is_alive():
            self.append_log("이미 자동화가 실행 중입니다.")
            return
        try:
            config_path, csv_path, start_delay = self.validate_inputs()
        except Exception as exc:
            messagebox.showerror("입력 오류", str(exc))
            return

        clear_stop_request()
        self.set_running_state(True)
        self.append_log("자동화 실행을 시작합니다.")
        self.worker = threading.Thread(
            target=self._run_worker,
            args=(config_path, csv_path, self.get_selected_mode(), start_delay),
            daemon=True,
        )
        self.worker.start()

    def _run_worker(self, config_path: Path, csv_path: Path, mode: str, start_delay: float) -> None:
        try:
            run(config_path, csv_path, mode, logger=self.append_log, start_delay=start_delay)
        except AutomationStopped:
            self.append_log("중지되었습니다.")
        except Exception as exc:
            self.append_log(f"오류: {exc}")
            self.root.after(0, lambda: messagebox.showerror("자동화 오류", str(exc)))
        finally:
            self.root.after(0, lambda: self.set_running_state(False))

    def stop_run(self) -> None:
        request_stop()
        self.append_log("중지 요청을 보냈습니다. 필요하면 Esc 키도 눌러주세요.")

    def capture_coords(self) -> None:
        try:
            relative_x, relative_y = get_relative_mouse_position()
        except Exception as exc:
            messagebox.showerror("좌표 캡처 실패", str(exc))
            return
        text = f"relative_x={relative_x}, relative_y={relative_y}"
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.append_log(text)

    def open_workdir(self) -> None:
        Path(self.csv_var.get()).expanduser().parent.mkdir(parents=True, exist_ok=True)
        import subprocess

        subprocess.Popen(["explorer", str(Path(self.csv_var.get()).expanduser().parent)])

    def on_close(self) -> None:
        request_stop()
        self.root.destroy()

    def run(self) -> None:
        self.root.mainloop()


def start_gui() -> None:
    app = AutomationGUI()
    app.run()


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Vrew 이미지 자동화")
    subparsers = parser.add_subparsers(dest="command", required=True)

    run_parser = subparsers.add_parser("run", help="Vrew 자동화를 실행합니다.")
    run_parser.add_argument("--config", default="config.example.json")
    run_parser.add_argument("--csv", default="scenes.template.xlsx")
    run_parser.add_argument("--mode", choices=["full", "insert", "range"], default="full")

    subparsers.add_parser("coords", help="상대 마우스 좌표를 표시합니다.")
    subparsers.add_parser("gui", help="데스크톱 GUI를 실행합니다.")
    return parser


def main() -> None:
    if len(sys.argv) == 1:
        start_gui()
        return

    parser = build_parser()
    args = parser.parse_args()

    if args.command == "coords":
        print_mouse_position()
        return

    if args.command == "gui":
        start_gui()
        return

    try:
        run(Path(args.config), Path(args.csv), args.mode)
    except AutomationStopped:
        print("Esc 키로 중지되었습니다.")


if __name__ == "__main__":
    main()
