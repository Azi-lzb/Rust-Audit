XLSX-only source imported from the local aspose-rea-xlsx research snapshot based on bb139457595e168be6f0c61cafaa4ceb25e707d1. The source checkout may have local changes. This crate omits BIFF conversion, CLI, worker, and BetterOffice bridge.

Range import and legacy notes come from REA handoff 5f8a2aa534add8646cb74fe54fcbf5a43367427b. The three package helpers used by notes are kept with the XLSX note module in this crate.

Worksheet batch and external-reference support comes from REA handoff 6cbbd961025bac7561fdd58df96a3b2051c491b6.

Formula text comparison targets the Simplified Chinese Excel reference
(`zh-CN`) with case ignored. Windows uses `CompareStringEx`. On Linux the
calculator normalizes text to NFC and compares embedded weights for the
qualified characters, including common and traditional Han, Latin, Greek,
Cyrillic, fullwidth forms and common punctuation. Text outside this profile
can return a structured calculation error so Audit can try BetterOffice.
The portable implementation requires no system locale or dynamic collation
library. It does not claim Excel parity for other locale profiles.

On Windows, run `python crates/aspose-rea-xlsx/tools/generate_zh_cn_collation.py`
to regenerate the data through the public NLS API. The generator verifies
composed sort keys before writing the table. The fixture
`fixtures/zh_cn_excel_com.tsv` records independent Excel COM formula
comparisons, including characters the portable profile must reject.
