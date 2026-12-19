"""Optional Windows workflows share the strict data and revision entry points."""

from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime
from functools import partial
from pathlib import Path
from tkinter import StringVar, Tk, Toplevel, filedialog, messagebox, ttk

from revision_history import History
from revision_review import Material, Request, review
from scripts.data_report import generate


@dataclass(frozen=True, slots=True)
class Task:
    fields: dict[str, str]
    destination: Path
    external: bool
    compare: bool

    def path(self, name: str) -> Path | None:
        value = self.fields.get(name)
        return Path(value) if value else None

    def run(self) -> tuple[Path | None, Path, str]:
        """Run off the Tk thread. Never create output below a user-supplied manifest path."""
        values = self.fields
        source = Path(values["source"])
        if self.compare:
            previous = Material(
                Path(values["previous"]), self.path("previous_draft"), self.path("previous_pages")
            )
            current = Material(source, self.path("draft"), self.path("pages"))
            history = History(self.destination, values["id"], int(values["version"]))
            result = review(Request(current, previous, self.path("policy")), history)
            return None, history.folder / "review.html", result["summary"]
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
        result_dir = self.destination / ("memo-" + stamp)
        outcome = generate(
            source,
            result_dir,
            workbook=self.path("workbook"),
            institution=self.path("institution"),
            presentation=self.path("presentation"),
            document_checks=self.path("checks"),
            external=self.external,
        )
        summary = outcome["delivery_readiness"]["summary"]
        counts = (result_dir / "review.txt").read_text("utf-8").split("\n\n", 1)[0]
        return (
            Path(outcome["document"]),
            result_dir / "render/review.html",
            summary + "\n" + counts,
        )


_DATA = (
    ("source", "원자료 명세 *", "*.json"),
    ("workbook", "Excel 통합문서", "*.xlsx"),
    ("presentation", "보고서 구성", "*.json"),
    ("institution", "기관 디자인·고지", "*.yaml *.yml"),
    ("checks", "필수 항목·용어", "*.json"),
)
_COMPARE = (
    ("previous", "이전 결과 폴더 *", "folder"),
    ("source", "현재 결과 폴더 *", "folder"),
    ("previous_draft", "이전 일반 원고", "*.md"),
    ("draft", "현재 일반 원고", "*.md"),
    ("previous_pages", "이전 페이지 기록", "*.json"),
    ("pages", "현재 페이지 기록", "*.json"),
    ("policy", "수정 규칙", "*.json"),
    ("id", "문서 ID *", ""),
    ("version", "검토 순번 *", ""),
)


def dialog(
    parent: Tk, compare: bool, destination: str, external: bool, start: Callable[[Task], None]
) -> None:
    """Collect trusted operator paths rather than following file names in the JSON."""
    popup = Toplevel(parent)
    title = "버전 비교" if compare else "원자료로 메모 작성"
    popup.title(title)
    popup.transient(parent)
    popup.grab_set()
    frame = ttk.Frame(popup, padding=22)
    frame.pack(fill="both", expand=True)
    frame.columnconfigure(1, weight=1)
    ttk.Label(frame, text=title, font=("맑은 고딕", 15, "bold")).grid(
        row=0, column=0, columnspan=3, sticky="w"
    )
    note = (
        "데이터 메모는 작업 폴더를, 일반 문서는 결과 폴더와 당시 원고를 선택하세요."
        if compare
        else "셀을 지정한 명세라면 Excel도 선택하세요. 수식은 재계산하지 않습니다."
    )
    ttk.Label(frame, text=note, wraplength=600).grid(
        row=1, column=0, columnspan=3, sticky="w", pady=(4, 14)
    )
    fields = _COMPARE if compare else _DATA
    variables: dict[str, StringVar] = {}

    def choose(key: str, label: str, kind: str) -> None:
        selected = (
            filedialog.askdirectory(parent=popup, title=label)
            if kind == "folder"
            else filedialog.askopenfilename(parent=popup, title=label, filetypes=[(label, kind)])
        )
        if selected:
            variables[key].set(selected)

    for i, (key, label, kind) in enumerate(fields, 2):
        variable = StringVar(master=popup, value="1" if key == "version" else "")
        variables[key] = variable
        ttk.Label(frame, text=label).grid(row=i, column=0, sticky="w")
        ttk.Entry(frame, textvariable=variable, width=51).grid(
            row=i, column=1, sticky="ew", padx=10, pady=5
        )
        if kind:
            ttk.Button(frame, text="선택", command=partial(choose, key, label, kind)).grid(
                row=i, column=2
            )

    def submit() -> None:
        values = {k: v.get().strip() for k, v in variables.items()}
        if not destination.strip() or any(not values[k] for k, t, _ in fields if "*" in t):
            messagebox.showerror("입력 확인", "저장 폴더와 * 항목을 입력하세요.", parent=popup)
            return
        popup.destroy()
        start(Task(values, Path(destination), external, compare))

    mode = "내부 검토 이력" if compare else "외부용 사본" if external else "내부 검토본"
    ttk.Label(frame, text=f"{mode} · 저장 위치: {destination}", wraplength=500).grid(
        row=len(fields) + 2, column=0, columnspan=2, sticky="w", pady=(14, 0)
    )
    ttk.Button(frame, text="비교" if compare else "작성", command=submit).grid(
        row=len(fields) + 2, column=2, pady=(14, 0)
    )
