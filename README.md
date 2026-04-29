# route-compare

Compare two Excel-based route/prefix lists. Find exact matches, find overlaps,
audit the malformed entries, and produce a colour-coded report a network
engineer can actually read.

Single-file Python script. Standard library plus `pandas` and `openpyxl`.

## Why

Two teams hand you two route lists in two slightly different formats and ask
whether they agree. Or you are migrating between platforms and need to know
which prefixes the new side is missing. Or you are auditing a route table
against a documented set of advertisements and need to flag anything extra,
anything missing, and anything that nearly-but-not-quite matches.

The "nearly-but-not-quite" case is the interesting one. `10.20.0.0/16` and
`10.20.5.0/24` are not the same prefix, but they overlap, and that overlap
usually matters. A naive `set(A) ^ set(B)` will not tell you that. This tool
will.

For background and a longer write-up, see the companion blog post:
[Comparing Route Tables Between Two Sources](https://michealgarner.co.uk/blog/comparing-route-tables-between-two-sources-a-small-python-tool-for-audits-and-mi/).

## Features

- Reads two Excel files. File A is treated as a single column with no header;
  File B has a header row with a `prefix` column (configurable).
- Canonicalises every prefix through Python's `ipaddress` module — `10.0.0.5/24`,
  `10.0.0.0 /24`, and `10.0.0.0/24` all become `10.0.0.0/24`.
- Treats bare addresses as host routes (`/32` for IPv4, `/128` for IPv6).
- Pulls valid prefixes out of messy cells — `"see prefix 10.5.0.0/16 (legacy)"`
  yields `10.5.0.0/16`.
- Detects exact matches, one-sided entries, and overlaps where one prefix
  contains, is contained by, or partially overlaps the other.
- Preserves invalid rows on dedicated audit sheets with a parser error message.
- Outputs a colour-coded multi-sheet `.xlsx` (green = exact match,
  red = one-sided, amber = overlaps the other side) plus parallel CSVs.
- Configurable source labels (`--label-a OldEdge --label-b NewEdge`) — the
  report substitutes them everywhere.
- Auto-skips the pairwise overlap sheet when the comparison would be too
  expensive (with a configurable threshold).

## Install

Python 3.10 or newer.

```bash
git clone https://github.com/MichealGarner/route-compare.git
cd route-compare
python3 -m venv .venv
source .venv/bin/activate              # Linux / macOS
# .venv\Scripts\activate                # Windows PowerShell
pip install -r requirements.txt
```

Confirm:

```bash
python route_compare.py --help
```

## Try it

Two small example spreadsheets are included under `example/` so you can run
the tool end-to-end without any real data:

```bash
python route_compare.py \
  --file-a example/A.xlsx \
  --file-b example/B.xlsx \
  --label-a OldEdge \
  --label-b NewEdge \
  --output example_diff.xlsx
```

The fixtures are designed to exercise every status type — exact matches,
one-sided entries with no overlap, both directions of overlap (A contains B
and B inside A), an IPv6 pair, a regex-fallback case (a prefix buried in
commentary), and invalid rows for the audit sheet. Open `example_diff.xlsx`
in Excel to see the colour-coded result.

## Quickstart

```bash
python route_compare.py --file-a old-edge.xlsx --file-b new-edge.xlsx
```

That writes `route_prefix_comparison.xlsx` plus six CSVs to the current
directory.

With friendly labels and a custom output name:

```bash
python route_compare.py \
  --file-a old-edge.xlsx \
  --file-b new-edge.xlsx \
  --label-a OldEdge \
  --label-b NewEdge \
  --output edge-migration-diff.xlsx
```

## Usage

```
python route_compare.py [-h] --file-a FILE --file-b FILE [--output FILE]
                        [--label-a LABEL] [--label-b LABEL]
                        [--prefix-col NAME]
                        [--no-overlap-pairs] [--overlap-pair-limit N]
                        [-v]
```

| Flag | Default | Description |
|---|---|---|
| `--file-a` | *required* | Excel source A. Single column of prefixes, no header. |
| `--file-b` | *required* | Excel source B. Has a header row with a `prefix` column. |
| `--output` | `route_prefix_comparison.xlsx` | Output filename. CSV files share the stem. |
| `--label-a` | `A` | Friendly name for source A — substituted into headers, sheet names, status strings. |
| `--label-b` | `B` | Friendly name for source B. |
| `--prefix-col` | `prefix` | Preferred column name in file B (case-insensitive). Falls back to first column. |
| `--no-overlap-pairs` | off | Skip the pairwise overlap sheet entirely. |
| `--overlap-pair-limit` | `2_000_000` | Skip pairwise overlaps if `len(A) * len(B)` exceeds this. |
| `-v`, `--verbose` | off | Debug-level logging. |

## Input formats

**File A.** Single column. No header row. One prefix per cell. Blank cells are
ignored. Cells the parser cannot interpret land on the `Invalid_<label_a>`
sheet for audit.

**File B.** Header row required. The tool looks for a column named `prefix`
(case-insensitive) and falls back to the first column if not found. Override
with `--prefix-col Network`.

Acceptable cell formats (both files):

- `10.0.0.0/24`
- `10.0.0.0 /24` (whitespace tolerated)
- `10.0.0.5/24` (host bits silently masked off → `10.0.0.0/24`)
- `10.0.0.5` (bare address → `10.0.0.5/32`)
- `2001:db8::/32`
- `2001:db8::1` (→ `2001:db8::1/128`)
- `"see prefix 10.0.0.0/24 (legacy)"` (regex fallback extracts `10.0.0.0/24`)

## Output

A single `.xlsx` file with six sheets, plus a CSV per sheet alongside it.

| Sheet | Contents |
|---|---|
| `Comparison` | One row per canonical prefix in `A ∪ B`. Columns: `Prefix`, `In A`, `In B`, `Overlaps other side?`, `Status`. Row colour = green/red/amber. Header frozen. |
| `<label_a>_normalised` | Every unique prefix from A: original cell, canonical form, exact-match flag, overlap flag against B. |
| `<label_b>_normalised` | Same, for B. |
| `Invalid_<label_a>` | Cells from A the parser could not interpret, with original value and error message. |
| `Invalid_<label_b>` | Same, for B. |
| `Overlaps_pairs` | Every (A, B) prefix pair where the two networks overlap, with the relation (`EQUAL`, `A_CONTAINS_B`, `A_WITHIN_B`, `PARTIAL_OVERLAP`). Skipped if too expensive. |

## Worked example

Suppose A contains `10.0.0.0/24, 10.0.1.0/24, 10.20.0.0/16, 192.168.5.0/24`
and B contains `10.0.0.0/24, 10.0.1.5, 10.20.5.0/24, 172.16.0.0/12`.

The comparison sheet:

| Prefix | In A | In B | Overlaps? | Status |
|---|---|---|---|---|
| `10.0.0.0/24` | true | true | false | Exact match in both (green) |
| `10.0.1.0/24` | true | false | true | Only in A (overlaps B) (amber) |
| `10.0.1.5/32` | false | true | true | Only in B (overlaps A) (amber) |
| `10.20.0.0/16` | true | false | true | Only in A (overlaps B) (amber) |
| `10.20.5.0/24` | false | true | true | Only in B (overlaps A) (amber) |
| `172.16.0.0/12` | false | true | false | Only in B (red) |
| `192.168.5.0/24` | true | false | false | Only in A (red) |

The Overlaps_pairs sheet:

| A | B | Relation |
|---|---|---|
| `10.0.0.0/24` | `10.0.0.0/24` | EQUAL |
| `10.0.1.0/24` | `10.0.1.5/32` | A_CONTAINS_B |
| `10.20.0.0/16` | `10.20.5.0/24` | A_CONTAINS_B |

## Performance

Exact-match comparison is set-membership and effectively free.

Overlap detection is `O(|A| × |B|)` in the current implementation. For two
sources of a few thousand prefixes each it runs in under a second. For tens of
thousands per side it gets slow; the pairwise overlap sheet auto-skips at
`|A| × |B| > 2_000_000` by default. Raise the limit with
`--overlap-pair-limit` or skip pairwise output entirely with
`--no-overlap-pairs`.

For genuinely large datasets, swap the overlap step for a Patricia trie
([`pytricia`](https://pypi.org/project/pytricia/)) or a `netaddr.IPSet`. See
[Future work](#future-work).

## Future work

- Patricia-trie-based overlap detection for large tables.
- Adapters for non-Excel input: FortiGate `get router info routing-table all`,
  Cisco `show ip route`, BGP table dumps. The comparison engine does not care
  where prefixes come from.
- Provenance: carry source row indexes through to the report so duplicates and
  their locations can be traced back.
- Optional summary sheet with counts and percentages.

## Development

The script is a single file. To poke at it:

```bash
pip install -r requirements.txt
python route_compare.py --help
```

There are no tests yet. If you add some, `pytest` is the obvious choice — the
juicy targets are `normalise_prefix()` (input-classification correctness) and
`overlap_relation()` (pure ip_network logic).

## License

See [LICENSE](LICENSE).
