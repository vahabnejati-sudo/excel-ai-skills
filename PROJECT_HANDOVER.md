# Excel Professional Master handover

## Branch and recovery baseline

Continue on `rebuild/raw-data-first` in [draft PR #10](https://github.com/vahabnejati-sudo/excel-ai-skills/pull/10), based on remote head `3367ea28e10b66702416d02157252677057bea4d`. GitHub and the fetched branch agreed on the head. The old Cloud workspace and its backup were unavailable. The reported sixth local commit, `d8ca6fd`, did not resolve in this checkout or in GitHub's commit lookup. The individual lost commit contents could not be recovered. Recovery used the capabilities requested by the maintainer and the files present in the current branch.

| Present at `3367ea2` | Added during recovery |
|---|---|
| Ten fixture generators and package audit with historical 72-file pass | Explicit list of the 72 expected paths and a failing check for missing, extra or repeated files |
| Roadmap, acceptance matrix, consulting build/advice/repair routes | Dedicated data-analysis route and Persian shipment inspection/sorting workbook |
| Baseline generation benchmarks and Excel COM smoke script | Explicit `NOT RUN` JSON path and CI skip-evidence check |
| X14 and X16 acceptance criteria | Targeted finance-copy repair rehearsal and X16 natural-language rehearsal record |

Baseline evidence: [Skill checks](https://github.com/vahabnejati-sudo/excel-ai-skills/actions/runs/46819564491) and [Website checks](https://github.com/vahabnejati-sudo/excel-ai-skills/actions/runs/46819564579). Track pending acceptance in the [roadmap](references/reconstruction-roadmap.md) and [acceptance matrix](references/acceptance-matrix.md).

## Persian shipment inspection and sorting

Download `sorting-inspection-fa-blank.xlsx` and `sorting-inspection-fa-synthetic.xlsx` from the `sorting-inspection-fa` artifact on the [PR checks](https://github.com/vahabnejati-sudo/excel-ai-skills/pull/10/checks), or generate them with the commands in the [shipment and sorting example](references/shipment-sorting-example.md).

- Enter one inspection per shipment and one row per sorting run. Preserve text identifiers, including leading zeros. Match each run to its exact shipment ID. Use the inspection table's calculated columns for the per-shipment figures and the report sheet for totals.
- Reported figures cover the recorded rows. The received weight is counted once per inspection. The rate uses the received weight of shipments with logged sorting runs. Record only the incremental waste in each run and split runs when crew size changes. Net minutes are elapsed less stops, and person-hours are net minutes multiplied by headcount and divided by 60. Unknown metrics and zero denominators appear blank. Measured zero is numeric.
- The synthetic reconciliation is 175 kg of receipts, 150 kg with recorded sorting, 7 kg of waste (4.67%), 85 net minutes and 220/60 person-hours. The sample includes an inspected shipment without runs, a measured zero waste, and a zero-weight shipment with an undefined rate.
- The data received from the maintainer stopped during the row for «لیمو». The five-column reference sheet in the blank workbook is ready for the complete 60-material table. The shared example uses only labeled synthetic materials. No approval limits or lot release judgments were inferred.

## Reproduce the recovery checks

- Run `python -m unittest discover -s tests -v`, `node --test tests/calendar.test.mjs`, and `python scripts/audit_project.py`.
- Generate the same fixture directories as in [Skill checks workflow](.github/workflows/test.yml) and run [inventory and package QA](references/acceptance-matrix.md#a-automated-package-qa). The recovery inventory and package audit passed locally for all 72 paths.
- Run `python scripts/check_finance_repair.py finance-repair` using a new output directory. The seeded net-sales sign fault in `گزارش!B17` changed the value from 1,050 to 1,150. The repair restored 1,050 from the synthetic transaction amounts. Only the target cell was changed in the defective copy. The generated original remained intact and all restored package parts matched it. The repair JSON and repaired example are in the `draft-recovery-evidence` CI artifact.
- Review the [X16 rehearsal](references/x16-evaluation.md). No fresh blind acceptance evaluation was conducted.

## Pending gates

Microsoft Excel Desktop X01–X15 are `NOT RUN`. Linux evidence covers package structure, independently computed expected values and synthetic repair preservation. Opening, recalculating, expanding native tables, printing and rendering in Excel still need target-client evidence. The benchmark harness remains opt-in on Windows with Excel. X16 blind acceptance is `NOT RUN`. Merge and release require separate maintainer approval.

## P03 continuation

The raw-data profiler now supports read-only XLSX intake through an explicitly selected worksheet and A1 rectangle. Use the existing JSON schema and inspect the reported source coordinates, cell types, raw values and issues before analysis. Mapped formula cells require separate review of the calculation and cache. For examples and supported input, see [Raw data engine](references/raw-data-engine.md#read-only-xlsx-preflight).

Local preflight on the synthetic sorting workbook read four inspection records, including the explicit zero-weight shipment, and reconciled the received weight to 175 kg.

## Industrial skill scope

Start with the [industrial workflows guide](references/industrial-workflows.md) for advice, analysis, custom XLSX construction, or repair. The consulting engine now accepts an analysis mode and recognizes maintenance, procurement, logistics, HSE and utilities with domain-specific prerequisites. The Persian shipment workbook is linked as one worked application. A regression builds a Persian procurement workbook with the bespoke generator and checks that 100 ordered less 10 cancelled and 50 received leaves 40 open. This test checks the package and cached result.
