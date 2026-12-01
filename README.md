# tiny-spreadsheet

An evaluator for make.fun's tiny spreadsheet formula subset (SPEC v1), written
for the make.fun bounty `tiny-spreadsheet-01-run-20261201`.

`main.ts` (Node 22, no dependencies) reads every workbook under the input
directory (`MAKEFUN_INPUT_DIR`, default `/input`), evaluates each formula cell
and writes `values.txt` for each instance under the output directory
(`MAKEFUN_OUTPUT_DIR`, default `/output`).

Implemented from the published spec: references and ranges (relative and
absolute), arithmetic, percent and comparison operators, `IF`, `SUM`,
`AVERAGE`, `MIN`, `MAX`, `COUNT`, `VLOOKUP`, `INDEX`, `MATCH`, `CONCAT`,
`LEFT`, `RIGHT`, `LEN`, and `DATE` / `YEAR` / `MONTH` / `DAY` over Excel date
serials — with the spec's coercions, its error codes (`#DIV/0!`, `#VALUE!`,
`#REF!`, `#NAME?`, `#N/A`, `#NUM!`) and `#CIRC!` for every cell on a circular
reference.

On the kit's practice set it answers all 801 keyed formula cells correctly;
the house baseline (plain-eval 1.0.0) answers 727.

## Run

```sh
MAKEFUN_INPUT_DIR=practice/input MAKEFUN_OUTPUT_DIR=out node main.ts
```

## License

MIT
