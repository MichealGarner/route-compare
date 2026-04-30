# route-compare

Compare two route/prefix lists in any common format — Cisco, Juniper, Fortinet,
Palo Alto, Excel, CSV, plaintext. Find exact matches, find overlaps, audit the
malformed entries, and produce a colour-coded report a network engineer can
actually read.

Two-file Python project. Standard library plus `pandas` and `openpyxl`.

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

- **Multi-format input.** Reads vendor route table dumps directly — paste
  the output of `show ip route` (Cisco IOS / IOS-XE / NX-OS), `show route`
  (Junos), `get router info routing-table all` (FortiOS), or `show routing
  route` (PAN-OS) into a text file and point the tool at it. Excel, CSV, and
  plaintext (one prefix per line, also tolerates comma-separated) are also
  accepted. The two files don't have to be in the same format — compare a
  Cisco edge against a Juniper aggregate, or an Excel CMDB extract against
  a live FortiGate dump.
- **Auto-detection.** The format of each file is detected from extension +
  content sniffing. Override with `--format-a` / `--format-b` if the wrong
  parser is picked.
- **Canonicalisation.** Every prefix is normalised through Python's
  `ipaddress` module — `10.0.0.5/24`, `10.0.0.0 /24`, and `10.0.0.0/24` all
  become `10.0.0.0/24`. Bare addresses become host routes (`/32` for IPv4,
  `/128` for IPv6).
- **Robust prefix extraction.** Pulls valid prefixes out of messy cells —
  `"see prefix 10.5.0.0/16 (legacy)"` yields `10.5.0.0/16`.
- **Overlap detection.** Detects exact matches, one-sided entries, and
  overlaps where one prefix contains, is contained by, or partially
  overlaps the other.
- **Audit trail.** Preserves invalid rows on dedicated audit sheets with a
  parser error message.
- **Colour-coded output.** Multi-sheet `.xlsx` (green = exact match,
  red = one-sided, amber = overlaps the other side) plus parallel CSVs.
- **Configurable labels.** `--label-a OldEdge --label-b NewEdge` — the
  report substitutes them everywhere.
- **Performance guard rails.** Auto-skips the pairwise overlap sheet when
  the comparison would be too expensive (configurable threshold).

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

Sample fixtures for every supported format are included under `example/`:

| File | Format |
|---|---|
| `example/A.xlsx`, `example/B.xlsx` | Excel |
| `example/cisco_show_ip_route.txt` | Cisco IOS / IOS-XE |
| `example/juniper_show_route.txt` | Junos |
| `example/fortinet_routing_table.txt` | FortiOS |
| `example/paloalto_show_routing_route.txt` | PAN-OS |
| `example/plaintext_prefixes.txt` | Plaintext |

Compare two of them — formats can be mixed:

```bash
python route_compare.py \
  --file-a example/cisco_show_ip_route.txt \
  --file-b example/juniper_show_route.txt \
  --label-a CiscoEdge --label-b JuniperEdge \
  --output cisco_vs_juniper.xlsx
```

Or the original Excel pair:

```bash
python route_compare.py \
  --file-a example/A.xlsx \
  --file-b example/B.xlsx \
  --label-a OldEdge --label-b NewEdge \
  --output example_diff.xlsx
```

Open the resulting `.xlsx` in Excel to see the colour-coded result, or look
at the parallel CSV files for a quick text-based read.

## Quickstart

```bash
python route_compare.py --file-a old-edge.xlsx --file-b new-edge.txt
```

That auto-detects the format of each file and writes
`route_prefix_comparison.xlsx` plus six CSVs to the current directory.

With friendly labels and a custom output name:

```bash
python route_compare.py \
  --file-a cisco-edge.txt \
  --file-b juniper-edge.txt \
  --label-a CiscoEdge \
  --label-b JuniperEdge \
  --output edge-migration-diff.xlsx
```

## Usage

```
python route_compare.py [-h] --file-a FILE --file-b FILE
                        [--format-a FMT] [--format-b FMT]
                        [--output FILE]
                        [--label-a LABEL] [--label-b LABEL]
                        [--prefix-col NAME]
                        [--no-overlap-pairs] [--overlap-pair-limit N]
                        [-v]
```

| Flag | Default | Description |
|---|---|---|
| `--file-a` | *required* | Source A. Any supported format. |
| `--file-b` | *required* | Source B. Any supported format. |
| `--format-a` | `auto` | Format of A: `auto`, `excel`, `csv`, `plaintext`, `cisco`, `juniper`, `fortinet`, `paloalto`. |
| `--format-b` | `auto` | Format of B (same options). |
| `--output` | `route_prefix_comparison.xlsx` | Output filename. CSV files share the stem. |
| `--label-a` | `A` | Friendly name for source A — substituted into headers, sheet names, status strings. |
| `--label-b` | `B` | Friendly name for source B. |
| `--prefix-col` | `prefix` | Preferred column name for tabular inputs (Excel/CSV), case-insensitive. Falls back to common aliases (`network`, `destination`, `route`, `subnet`, `cidr`, `address`) and then to the first column. |
| `--no-overlap-pairs` | off | Skip the pairwise overlap sheet entirely. |
| `--overlap-pair-limit` | `2_000_000` | Skip pairwise overlaps if `len(A) * len(B)` exceeds this. |
| `-v`, `--verbose` | off | Debug-level logging. |

## Input formats

The format of each file is auto-detected. If detection picks the wrong
parser (rare, but possible on pared-down CLI captures), force it with
`--format-a` / `--format-b`.

### Vendor route tables

Paste the output of the relevant CLI command into a text file. The parsers
ignore the legend / header / VRF lines and extract the destination prefix
from each route line.

| Format | Command | Detection signature |
|---|---|---|
| `cisco` | `show ip route` / `show ipv6 route` | `Codes:` legend + `directly connected` or `[admin/metric]` |
| `juniper` | `show route` | `+ = Active Route` marker or `inet.0:` table header |
| `fortinet` | `get router info routing-table all` (and the IPv6 equivalent) | `Routing table for VRF=N` header |
| `paloalto` | `show routing route` | `flags:` legend or `VIRTUAL ROUTER:` block |

### Excel / CSV

Header row optional. The tool looks for a column matching `prefix`
(case-insensitive), then the common aliases above, then falls back to the
first column. Override with `--prefix-col Network`.

### Plaintext

One prefix per line is the canonical form. Comma-, semicolon-, and
whitespace-separated values on the same line are also accepted. Lines
starting with `#` or `;` are treated as comments.

### Acceptable cell / line formats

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

For genuinely large datasets (full Internet BGP tables and the like), swap
the overlap step for a Patricia trie ([`pytricia`](https://pypi.org/project/pytricia/))
or a `netaddr.IPSet`. See [IMPROVEMENTS.md](IMPROVEMENTS.md).

## Future work

A ranked list of follow-up enhancements lives in
[IMPROVEMENTS.md](IMPROVEMENTS.md). The top three:

1. `--ignore-defaults` — suppress the noisy "overlaps the other side"
   status that fires whenever `0.0.0.0/0` exists on the opposite side.
2. VRF awareness — vendor dumps often contain multiple route tables in one
   file; right now they're flattened.
3. Trie-based overlap engine — replace the `O(N×M)` linear scan with
   `pytricia` for full-table-scale comparisons.

## Development

Two files: `route_compare.py` (CLI + comparison engine) and `parsers.py`
(format detection + per-vendor parsers).

```bash
pip install -r requirements.txt
python route_compare.py --help
```

### Tests

A smoke suite for the parsers lives in `test_parsers.py`, with vendor
fixtures under `example/`.

```bash
pytest -q                  # if you have pytest
python test_parsers.py     # otherwise — same tests, different runner
```

## License

See [LICENSE](LICENSE).
