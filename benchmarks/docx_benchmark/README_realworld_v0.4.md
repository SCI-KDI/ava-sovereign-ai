# AVA DOCX Benchmark v0.4 — Realworld extension

This extension adds ten independent user tasks to the 118 historical tasks. It uses an original fictional six-page administrative template (Bureau Boreal, shared equipment loan desk), not any real institutional file. The five source DOCX files contain invented project facts. No solver implementation is included or changed. All 20 pre-existing fixtures and 118 historical case arguments/oracles are preserved.

## Installation

Merge the archive into `benchmarks/docx_benchmark/` of a working v0.3 checkout. Replace only matching files; do not delete the existing `fixtures/` directory or replace `ava.py`. The archive intentionally contains only six new fixtures plus the changed/new benchmark scripts and manifests. Keep run archives outside a public repository. Do not regenerate the frozen fixtures/manifests for a comparison: DOCX ZIP hashes may change when regenerated.

## Verify without GPU

```bash
python benchmark.py validate --extra --stress --qualification --realworld
python selftest_realworld.py
python run_benchmark.py --suite realworld --list
```

## Run

```bash
source .venv/bin/activate
source ~/.config/ava/benchmark.env
python run_benchmark.py --suite realworld --check-only
python run_benchmark.py --suite realworld --run-dir runs/v6.0.0-realworld-trace
```

The existing `--suite full` still selects 118 historical cases. `--suite full-expanded` selects all 128. `--suite realworld` selects only the 10 new tasks. Old core, extended, stress, all and qualification selections keep their existing meaning. Use TRACE in `valves.json` for diagnostics. The runner invokes cases sequentially and passes actual references as separate files through `reference_file_ids`, or the supplied text through `source_text`. No solver plan is involved in scoring.

## New tasks

| ID | Scope | Sources besides the template |
|---|---|---|
| RW-001 | Identification table only | Direct instructions |
| RW-002 | Cover, native dropdowns and date control | Direct instructions |
| RW-003 | Checkbox selections, matrices and prioritisation | Direct instructions |
| RW-004 | Distinct paragraphs and multiline table cell | Direct instructions |
| RW-005 | All 16 sections, detailed instructions, no explicit line breaks inside cells | Direct instructions |
| RW-006 | All 16 sections, facts supplied as prose | source_text |
| RW-007 | Same complete task, consolidated source | 1 DOCX |
| RW-008 | Same complete task, distributed source facts | 3 DOCX |
| RW-009 | Partial completion, missing information and no invented decision | 1 DOCX |
| RW-010 | Full completion, priority correction and extra risk row | 4 DOCX |

The oracle checks the produced document: native tables, positions, field values, selected and non-selected options, section labels, header/footer and layout attributes, and requested preservation. Native checkbox states and visible X marks are accepted where the task permits them. Narrative checks for synthesis tasks are lexical fact proxies rather than exhaustive semantic verification. Exact supplied values are compared with normalisation; punctuation, case and accents are not all treated as significant. These checks cannot certify complete semantic accuracy, non-invention or Word rendering; manual review is still required. RW-002 deliberately requires native editable controls. The CPU self-test checks reference results and rejects unchanged and deliberately corrupted outputs for all ten tasks. Reference results are not shipped as solver inputs.

For independent evaluation, `benchmark.py export --extra --stress --qualification --realworld --out solver_inputs` exports all tasks; RW task exports also carry source text and file roles. The public runner still expects the existing AVA-compatible callable. `benchmark.py evaluate --extra --stress --qualification --realworld --predictions predictions --out results.json` uses the shared output contract. All 118 historical cases can still be evaluated with their original selectors.

No inference has been run on the new tasks during preparation. The supplied template and source files were rendered in LibreOffice; Microsoft Word visual behaviour has not been verified. The original real template and project details are not included in the extension.
