"""Small Korean desktop entry point using the existing strict conversion pipeline."""

import argparse
import json
import logging
import os
import queue
import sys
import threading
from datetime import datetime
from functools import partial
from pathlib import Path
from typing import TYPE_CHECKING

# Permit both direct source execution and the frozen executable.
if not getattr(sys, "frozen", False):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from cli_utils import reserve_unused_path
from delivery_review import Readiness
from document_profiles import PROFILES, RenderOptions
from input_safety import ConversionRejection, InputLimitError, RejectionCode
from md_to_word import IBReportConverter
from review_screen import save_screen, screen

if TYPE_CHECKING:
    from tools.report_jobs import Task

AUTO_PROFILE = "자동 (문서의 YAML 설정 사용)"

REJECTION_GUIDANCE = {
    RejectionCode.ASSET_OUTSIDE_ROOT: (
        "이미지 또는 로고가 Markdown 파일의 폴더 밖에 있습니다. "
        "문서에 필요한 이미지, 기관 파일과 로고를 Markdown 파일과 같은 폴더나 "
        "그 하위 폴더로 복사하고 상대 경로로 지정하세요. "
        "기관 파일 안의 로고 경로는 기관 파일의 위치를 기준으로 적으세요."
    ),
    RejectionCode.LIMIT_INPUT_BYTES: (
        "Markdown 파일의 바이트 수가 입력 한도를 넘었습니다. "
        "입력 내용을 줄이거나 여러 Markdown 파일로 나누세요."
    ),
    RejectionCode.LIMIT_TABLE_CELLS: (
        "표 하나의 칸 수가 한도를 넘었습니다. 머리행을 포함한 행 수 × 열 수로 계산하며, "
        "HTML 표는 병합을 펼친 칸 수를 셉니다. 표를 줄이거나 여러 표 또는 문서로 나누세요."
    ),
    RejectionCode.LIMIT_LIST_DEPTH: (
        "목록의 중첩 단계 수가 한도를 넘었습니다. "
        "들여쓰기 단계를 줄이거나 목록을 여러 부분으로 나누세요."
    ),
    RejectionCode.LIMIT_IMAGE_BYTES: (
        "이미지 또는 로고 하나의 바이트 수가 한도를 넘었습니다. "
        "Base64 이미지도 디코딩한 크기를 검사합니다. "
        "이미지를 압축하거나 크기를 줄이거나 여러 이미지로 나누세요."
    ),
    RejectionCode.LIMIT_IMAGE_PIXELS: (
        "이미지 또는 로고 하나의 픽셀 수(가로 × 세로)가 한도를 넘었습니다. "
        "이미지의 해상도를 낮추거나 여러 이미지로 나누세요."
    ),
}


def conversion_error_message(error: BaseException) -> str:
    """Explain documented failures in Korean while retaining the engine details.

    Args:
        error: Conversion failure, possibly wrapping a documented rejection.

    Returns:
        Korean causes and remedies followed by the original error message.
    """
    explanations: list[str] = []
    current: BaseException | None = error
    visited: set[int] = set()
    while current is not None and id(current) not in visited:
        visited.add(id(current))
        if isinstance(current, ConversionRejection):
            for code in current.codes:
                guidance = REJECTION_GUIDANCE[RejectionCode(code)]
                if isinstance(current, InputLimitError):
                    guidance += f" 한도: {current.limit:,}, 측정값: {current.measured:,}."
                explanation = f"[{code}] {guidance}"
                if explanation not in explanations:
                    explanations.append(explanation)
        current = current.__cause__
    return "\n\n".join([*explanations, str(error)])


def application_root() -> Path:
    """Return the portable folder, independent of the working directory."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def convert_document(source: str, output_dir: str, profile: str | None = None) -> Path:
    """Preserve the saved-path API for callers building sample bundles."""
    return _convert_with_review(source, output_dir, profile)[0]


def _convert_with_review(
    source: str, output_dir: str, profile: str | None, *, external: bool = False
) -> tuple[Path, Readiness]:
    """Convert one Markdown document without replacing an existing result.

    The destination name is reserved by creating it exclusively before the
    conversion; a process killed between the reservation and the save leaves an
    empty file under the reserved name.

    Args:
        source: Input Markdown path; companion files resolve relative to it.
        output_dir: Destination folder.
        profile: Explicit profile override, or None to preserve YAML choices.

    Returns:
        Actual saved path and the Korean pre-delivery review.
    """
    if not source.strip():
        raise ValueError("먼저 Markdown (.md) 파일을 선택하세요.")
    if not output_dir.strip():
        raise ValueError("저장 폴더를 선택하세요.")
    input_path = Path(source).resolve()
    if input_path.suffix.lower() != ".md":
        raise ValueError("입력 파일은 Markdown (.md) 형식이어야 합니다.")
    if profile is not None and profile not in PROFILES:
        raise ValueError(f"알 수 없는 문서 유형: {profile}")
    destination = Path(output_dir).resolve()
    destination.mkdir(parents=True, exist_ok=True)
    # Reserve the name by creating it exclusively: a check for an existing file
    # followed by a later save lets two windows writing the same name at once
    # both see "not there", and the second save would replace the first.
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    suffix = "-external.docx" if external else ".docx"
    output = reserve_unused_path(destination / f"{input_path.stem}{suffix}", stamp)
    try:
        converter = IBReportConverter(
            str(input_path),
            str(output),
            RenderOptions(profile=profile, strict=True, term_tags=False if external else None),
            review=True,
        )
        saved = Path(converter.convert()).resolve()
    except BaseException:
        # The reservation is still the empty file created above.
        output.unlink(missing_ok=True)
        raise
    if saved != output.resolve():
        # Saved under the engine's locked-file fallback name; the reservation
        # was never written.
        output.unlink(missing_ok=True)
    if converter.readiness is None:
        raise RuntimeError("검토 결과를 확인할 수 없습니다.")
    return saved, converter.readiness


class QueueLogHandler(logging.Handler):
    """Send engine warnings to the GUI without accessing Tk from a worker."""

    def __init__(self, messages: queue.Queue):
        super().__init__(logging.WARNING)
        self.messages = messages

    def emit(self, record: logging.LogRecord) -> None:
        self.messages.put(("log", self.format(record)))


def launch_gui(self_test: bool = False) -> None:
    """Open the Korean file chooser and conversion window."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from tkinter.scrolledtext import ScrolledText

    # report_jobs loads tkinter; a conversion without a window must not need it.
    from tools.report_jobs import Task, dialog

    root_path = application_root()
    window = tk.Tk()
    if self_test:
        window.withdraw()
    window.title("IB 문서변환기 — 작성 및 검토")
    window.geometry("860x650")
    window.minsize(690, 530)
    frame = ttk.Frame(window, padding=20)
    frame.pack(fill="both", expand=True)
    frame.columnconfigure(1, weight=1)
    frame.rowconfigure(7, weight=1)
    source = tk.StringVar()
    destination = tk.StringVar(value=str(root_path / "출력"))
    profile = tk.StringVar(value=AUTO_PROFILE)
    copies = ("내부 검토본", "외부용 사본 (태그·계산 속성 제외)")
    copy_mode = tk.StringVar(value=copies[0])
    status = tk.StringVar(value="예제 .md 파일을 복사해 수정한 뒤 선택하세요.")
    messages: queue.Queue = queue.Queue()
    log_handler = QueueLogHandler(messages)
    logging.getLogger().addHandler(log_handler)
    busy = False

    def choose_source() -> None:
        selected = filedialog.askopenfilename(
            title="Markdown 파일 선택",
            initialdir=str(root_path / "예제"),
            filetypes=[("Markdown 문서", "*.md")],
        )
        if selected:
            source.set(selected)

    def choose_destination() -> None:
        selected = filedialog.askdirectory(title="저장 폴더 선택", initialdir=destination.get())
        if selected:
            destination.set(selected)

    def open_path(path: Path) -> None:
        try:
            if not path.exists():
                raise FileNotFoundError(f"파일 또는 폴더가 없습니다: {path}")
            if sys.platform == "win32":
                os.startfile(str(path))
            else:
                raise OSError("파일 열기 기능은 Windows에서 지원됩니다.")
        except OSError as exc:
            messagebox.showerror("열기 실패", str(exc), parent=window)

    def show_guide() -> None:
        guide = root_path / "시작하기.html"
        if not guide.exists():
            guide = root_path / "docs" / "distribution" / "시작하기.html"
        open_path(guide)

    def work(values: "tuple[str, str, str | None] | Task", external: bool) -> None:
        try:
            if isinstance(values, Task):
                docx, review_path, summary = values.run()
                if docx:
                    messages.put(("document", str(docx)))
                messages.put(("log", str(review_path.parent)))
                messages.put(("page", str(review_path)))
                messages.put(("done", summary))
                return
            saved, readiness = _convert_with_review(*values, external=external)
            messages.put(("log", str(saved)))
            messages.put(("document", str(saved)))
            page = saved.with_suffix(".review.html")
            try:
                save_screen(page, screen(readiness, saved.name, external=external))
            except OSError:
                messages.put(
                    ("log", "별도 검토 화면을 저장하지 못했습니다. 아래 요약을 확인하세요.")
                )
            else:
                messages.put(("page", str(page)))
            messages.put(("done", readiness["summary"]))
        except Exception as exc:
            messages.put(("error", conversion_error_message(exc)))

    def convert(task: "Task | None" = None) -> None:
        nonlocal busy
        if busy:
            return
        values = task or (
            source.get(),
            destination.get(),
            None if profile.get() == AUTO_PROFILE else profile.get(),
        )
        busy = True
        word_button.configure(state="disabled")
        review_button.configure(state="disabled")
        convert_button.configure(state="disabled")
        data_button.configure(state="disabled")
        compare_button.configure(state="disabled")
        status.set("처리 중입니다. 완료될 때까지 기다려 주세요.")
        append_log("작업 시작: " + (task.fields["source"] if task else source.get()))
        threading.Thread(
            target=work, args=(values, copy_mode.get() == copies[1]), daemon=True
        ).start()

    def append_log(text: str) -> None:
        log.configure(state="normal")
        log.insert("end", text + "\n")
        log.see("end")
        log.configure(state="disabled")

    def poll() -> None:
        nonlocal busy
        while not messages.empty():
            kind, value = messages.get_nowait()
            if kind in {"page", "document"}:
                button = review_button if kind == "page" else word_button
                button.configure(state="normal", command=partial(open_path, Path(value)))
                continue
            append_log(value)
            if kind in {"done", "error"}:
                busy = False
                convert_button.configure(state="normal")
                data_button.configure(state="normal")
                compare_button.configure(state="normal")
                status.set(
                    "작업 완료 · " + value.splitlines()[0]
                    if kind == "done"
                    else "변환 실패 — 아래 원인을 확인하세요."
                )
                if kind == "error":
                    messagebox.showerror("변환 실패", value, parent=window)
        window.after(100, poll)

    def close() -> None:
        if busy:
            messagebox.showinfo("변환 중", "변환이 끝난 뒤 창을 닫아 주세요.", parent=window)
            return
        logging.getLogger().removeHandler(log_handler)
        window.destroy()

    head = ttk.Frame(frame)
    head.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 18))
    ttk.Label(head, text="IB 보고서 작성 및 검토", font=("맑은 고딕", 17, "bold")).pack(side="left")
    compare_button = ttk.Button(
        head,
        text="버전 비교",
        command=lambda: dialog(window, True, destination.get(), False, convert),
    )
    compare_button.pack(side="right")
    data_button = ttk.Button(
        head,
        text="원자료로 메모 작성",
        command=lambda: dialog(
            window, False, destination.get(), copy_mode.get() == copies[1], convert
        ),
    )
    data_button.pack(side="right", padx=8)
    ttk.Label(frame, text="입력 파일").grid(row=1, column=0, sticky="w", padx=(0, 12))
    ttk.Entry(frame, textvariable=source).grid(row=1, column=1, sticky="ew", pady=6)
    ttk.Button(frame, text="파일 선택", command=choose_source).grid(row=1, column=2, padx=(8, 0))
    ttk.Label(frame, text="저장 폴더").grid(row=2, column=0, sticky="w")
    ttk.Entry(frame, textvariable=destination).grid(row=2, column=1, sticky="ew", pady=6)
    ttk.Button(frame, text="폴더 선택", command=choose_destination).grid(
        row=2, column=2, padx=(8, 0)
    )
    ttk.Label(frame, text="문서 유형").grid(row=3, column=0, sticky="w")
    options = ttk.Frame(frame)
    options.grid(row=3, column=1, columnspan=2, sticky="ew", pady=6)
    options.columnconfigure(2, weight=1)
    ttk.Combobox(
        options, textvariable=profile, values=[AUTO_PROFILE, *PROFILES], state="readonly", width=24
    ).grid(row=0, column=0, sticky="w")
    ttk.Label(options, text="사본").grid(row=0, column=1, padx=(14, 6))
    ttk.Combobox(options, textvariable=copy_mode, state="readonly", values=copies, width=31).grid(
        row=0, column=2, sticky="ew"
    )
    ttk.Label(
        frame,
        text="자동: YAML profile 사용 · 유형을 직접 고르면 YAML보다 우선합니다.\n엄격 모드: 누락·렌더링 오류가 있으면 저장하지 않습니다. 기존 결과는 새 이름으로 보존합니다.",
        wraplength=720,
    ).grid(row=4, column=0, columnspan=3, sticky="w", pady=10)
    buttons = ttk.Frame(frame)
    buttons.grid(row=5, column=0, columnspan=3, sticky="w", pady=8)
    convert_button = ttk.Button(buttons, text="Word로 변환", command=convert)
    convert_button.pack(side="left", padx=(0, 8))
    word_button = ttk.Button(buttons, text="Word 열기", state="disabled")
    word_button.pack(side="left", padx=(0, 8))
    review_button = ttk.Button(buttons, text="검토 결과 보기", state="disabled")
    review_button.pack(side="left", padx=(0, 8))
    ttk.Button(buttons, text="시작하기", command=show_guide).pack(side="left", padx=(0, 8))
    ttk.Button(
        buttons, text="출력 폴더 열기", command=lambda: open_path(Path(destination.get()))
    ).pack(side="left")
    ttk.Label(frame, textvariable=status, wraplength=720).grid(
        row=6, column=0, columnspan=3, sticky="w", pady=8
    )
    log = ScrolledText(frame, height=12, wrap="word", state="disabled", font=("맑은 고딕", 10))
    log.grid(row=7, column=0, columnspan=3, sticky="nsew")
    window.protocol("WM_DELETE_WINDOW", close)
    window.after(100, poll)
    if self_test:
        window.update_idletasks()
        close()
        return
    window.mainloop()


def main() -> int:
    """Launch the GUI, or perform a repeatable frozen-bundle smoke conversion."""
    parser = argparse.ArgumentParser()
    parser.add_argument("--convert", metavar="MARKDOWN")
    parser.add_argument("--output-dir")
    parser.add_argument("--profile", choices=list(PROFILES))
    parser.add_argument("--external", action="store_true")
    parser.add_argument("--result-json", type=Path)
    parser.add_argument("--review-html", type=Path, help="새 오프라인 검토 화면 저장 경로")
    parser.add_argument("--self-test-ui", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.self_test_ui:
        try:
            launch_gui(self_test=True)
            result = {"ok": True, "tk_widgets": "constructed and destroyed while withdrawn"}
        except Exception as exc:
            result = {"ok": False, "error": str(exc)}
        if args.result_json:
            args.result_json.write_text(
                json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        return 0 if result["ok"] else 1
    if args.convert:
        if not args.output_dir or not args.result_json:
            parser.error("--convert requires --output-dir and --result-json")
        try:
            saved, readiness = _convert_with_review(
                args.convert, args.output_dir, args.profile, external=args.external
            )
            result = {"ok": True, "saved_path": str(saved), "delivery_readiness": readiness}
            if args.review_html:
                page = args.review_html.resolve()
                if page.suffix.lower() != ".html" or page.parent != saved.parent:
                    raise ValueError("검토 화면은 Word 파일과 같은 폴더의 새 HTML 경로여야 합니다.")
                save_screen(page, screen(readiness, saved.name, external=args.external))
                result["review_html"] = str(page)
        except Exception as exc:
            result = {"ok": False, "error": str(exc)}
        args.result_json.write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        return 0 if result["ok"] else 1
    launch_gui()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
