# Plans, records and open decisions

Read when you need why something is the way it is, or what is still open. Candidate work is not an active requirement until the owner approves it.

## Plans

Current plan: `docs/implementation-plan-20260914.md`. Verification: `docs/verification-20260914.md`. Older bidirectional plans are historical, not active requirements.

Production-quality follow-up: `docs/improvement-plan-20260915.md` and `docs/verification-20260915.md`.

Next-step research roadmap (owner decisions D1–D5 and candidate work E1–E17; not active requirements until approved): `docs/improvement-roadmap-20260929.md`.

Review of the hangeul-gosu HWPX project (candidate content checks H1–H15 and owner decisions HD1–HD7; §10 is the 2026-12-10 re-review of gosu 3.8.0 with the owner's work order; an item is an active requirement only once its turn in that order starts; §10.6 records what was done on 2026-12-10 and what waits for an owner decision: H7–H9; H11 followed once HD7 was decided): `docs/hangeul-gosu-review-20261208.md`.

Candidate work after the hangeul-gosu order (P1–P13 and owner decisions HD8–HD10; P1–P3 were done on 2026-12-10, the rest is not an active requirement until approved): `docs/improvement-plan-20261210.md`.

Whole-project review of 2026-12-20 (fixes F1–F11 on `claude/review-20261220`; candidates Q1–Q11 and owner decisions HD11–HD16 are not active requirements until approved): `docs/improvement-plan-20261220.md`, verification `docs/verification-review-20261220.md`.

Word pages read on macOS, font slots, check quality P6–P10 and ordinary Markdown in a report (2026-12-20): verification `docs/verification-word-pages-20261220.md`. Its owner decisions HD17–HD30 and candidates W1–W16 (page size, English fixed wording, table widths, term-sheet page breaks, where term values apply, the legacy numbered-heading rule) are not active requirements until approved.

## Records

- Input-loss, save-safety and performance hardening: `docs/verification-20260929.md`.
- Term-sheet profile and term variables: design `docs/term-sheet-design-20260929.md`, plan `docs/term-sheet-plan-20260929.md` (§2 decisions override the design), verification `docs/verification-term-sheet-20260929.md`.
- Asset path restriction, input limits, Word schema gate, snapshot and property tests (roadmap E1–E3): verification `docs/verification-20261110.md`.
- IB table rules (roadmap E6: totals/subtotal rows, per-table negative style, owner decision D4): verification `docs/verification-ib-table-rules-20261114.md`.
- Document properties and DRAFT watermark (roadmap E8): verification `docs/verification-document-properties-20261114.md`.
- Office-letter precision (roadmap E7: attachments, `이하 빈칸`, item symbols): verification `docs/verification-office-letter-20261114.md`.
- Table and figure numbers and cross-references (roadmap E5): verification `docs/verification-captions-crossrefs-20261114.md`.
- Alt-text warnings (roadmap E9, alt text only; no colour-contrast check): verification `docs/verification-alt-text-warning-20261114.md`.
- A footnote referenced more than once (Word could not open the document): verification `docs/verification-footnote-rereference-20261114.md`.
- IB/consulting chart style (roadmap E10): verification `docs/verification-charts-20261114.md`.
- Converted-document fixes (financial date headers, inline `<sup>`/`<sub>`, stand-in `image` captions, converter banner and covers in `--converted-term-sheet`): verification `docs/verification-converted-realcase-20261208.md`.
- Unresolved markers in the runner's result (hangeul-gosu H1): verification `docs/verification-unresolved-markers-20261209.md`.
- Office-letter notation and defined short names in the runner's result (hangeul-gosu H3, H4; owner decisions HD1–HD5 of 2026-12-09): verification `docs/verification-content-checks-20261209.md`.
- Totals rows compared with the rows above them in the runner's result (owner decision HD2): verification `docs/verification-table-totals-20261210.md`.
- Room for spaced dates in table columns (hangeul-gosu H2, owner decision HD1): verification `docs/verification-date-widths-20261210.md`.
- Warning for photos that hold where they were taken (hangeul-gosu H10, owner decision HD6): verification `docs/verification-photo-location-20261210.md`.
- Changes between two renders and locked wording in the runner's result (hangeul-gosu H6): verification `docs/verification-revision-checks-20261210.md`.
- Authoring skills' procedure for each kind of request and handoff note (hangeul-gosu H14): verification `docs/verification-skill-procedures-20261210.md`.
- Declared term groups and required items in the runner's result (hangeul-gosu H12, H13): verification `docs/verification-declared-checks-20261210.md`.
- Genre-neutral prose points in the runner's result (hangeul-gosu H5, owner decision HD5): verification `docs/verification-prose-style-20261210.md`.
- Fonts a document names, in the runner's result (hangeul-gosu H15): verification `docs/verification-fonts-used-20261210.md`.
- Resident registration numbers in the runner's result (hangeul-gosu H11, owner decision HD7): verification `docs/verification-identifier-shapes-20261210.md`.
- Page-break separators, short tables kept on one page, upright figure captions, `참고`/`NOTE` callouts without an icon (owner's commit of 2026-11-25): verification `docs/verification-pagination-20261210.md`.
- First pre-delivery safeguards R1–R7 (including P4, P5 and P12; later roadmap items remain proposals): `docs/verification-delivery-20261219.md`.
- Data-backed memos, revision review and decision memos (R8–R26): the records are linked in `workflows.md`.
