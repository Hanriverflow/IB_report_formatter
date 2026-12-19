"""Internal provenance for a single, reproducible drafting run."""

import json
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path

from content_checks import mask_identifiers
from data_draft import Draft, draft
from data_excel import Workbook, read_workbook
from data_metrics import Calculation, calculate
from data_spec import Brief, Cell, Evidence, read_brief
from data_units import convert, original
from input_safety import read_input_file
from report_layout import Presentation, read_presentation


@dataclass(frozen=True, slots=True)
class Prepared:
    brief: Brief
    book: Workbook
    calculation: Calculation
    document: Draft
    presentation: Presentation | None = None
    institution: bytes | None = None

    def _record(self, item: Evidence) -> dict[str, str]:
        origin = item.origin
        record = {
            "source": item.source,
            "unit": item.unit,
            "raw": format(original(item, self.book), "f"),
        }
        if isinstance(origin, Cell):
            record.update(
                sheet=origin.sheet,
                cell=origin.address,
                kind="cached_formula" if origin in self.book.cached else "numeric_cell",
            )
        else:
            record.update(kind="quotation", location=origin.location)
        return record

    def ledger(self) -> str:
        """Keep cell locations and calculation dependencies outside the Markdown and DOCX."""
        brief, calc = self.brief, self.calculation
        trace = {
            "subject": brief.subject,
            "sources": dict(brief.sources),
            "inputs": {key: self._record(spec) for key, spec in brief.inputs.items()},
            "compared": {key: self._record(spec) for key, spec in brief.compare.items()},
            "display": {key: value.label for key, value in calc.figures.items()},
        }
        entry: dict[str, object] = {
            "scope": "internal_only",
            "template": brief.template,
            "as_of": brief.as_of.isoformat(),
            "brief_sha256": brief.digest,
            "draft_sha256": sha256(self.document.markdown.encode("utf-8")).hexdigest(),
            "workbook_sha256": self.book.digest,
            "evidence": mask_identifiers(trace),
            "formulas": list(calc.checks),
            "chart_keys": list(self.document.plotted),
            "comparison": "matched" if calc.compared else "not_requested",
        }
        if self.presentation is not None:
            entry["presentation_sha256"] = self.presentation.digest
            entry["basis"] = self.presentation.basis
            entry["layout_advice"] = self.presentation.layout.advice
        if self.institution is not None:
            entry["institution_sha256"] = sha256(self.institution).hexdigest()
        return json.dumps(entry, ensure_ascii=False, indent=2) + "\n"

    def save(self, destination: Path) -> Path | None:
        """Reserve a new job. Never replace the user's inputs or previous outputs."""
        destination.mkdir(parents=True, exist_ok=False)
        if self.institution is not None:
            with (destination / "institution.yaml").open("xb") as stream:
                stream.write(self.institution)
        for filename, text in (
            ("draft.md", self.document.markdown),
            ("source-ledger.json", self.ledger()),
            ("summary.txt", "\n".join(self.document.statements) + "\n"),
        ):
            with (destination / filename).open("x", encoding="utf-8", newline="\n") as stream:
                stream.write(text)
        if not self.brief.compare:
            return None
        # Only the supplied comparison sources, never a copy of the draft's terms.
        expected = {
            key: convert(item, self.book, self.calculation.figures[key].unit).text
            for key, item in self.brief.compare.items()
        }
        baseline = destination / "known-terms.json"
        with baseline.open("x", encoding="utf-8", newline="\n") as stream:
            json.dump(expected, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
        return baseline


def prepare(
    source: Path,
    workbook: Path | None = None,
    *,
    presentation: Path | None = None,
    institution: Path | None = None,
) -> Prepared:
    """Check the complete job before creating any output directory."""
    brief = read_brief(source)
    book = read_workbook(brief, workbook)
    calc = calculate(brief, book)
    plan = read_presentation(presentation, set(calc.figures)) if presentation else None
    design = read_input_file(institution) if institution else None
    return Prepared(
        brief, book, calc, draft(brief, calc, plan, branded=bool(institution)), plan, design
    )
