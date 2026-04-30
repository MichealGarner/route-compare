#!/usr/bin/env python3
"""
Route/prefix comparison tool.

Compares prefixes between two route tables in any supported format
(Cisco IOS/IOS-XE, Junos, FortiOS, PAN-OS, Excel, CSV, plaintext),
normalises them using ipaddress, detects exact matches and overlaps,
preserves invalid entries for audit, and writes a colour-coded Excel
report plus CSV exports.

Usage (minimum):
    python route_compare.py --file-a A.xlsx --file-b B.xlsx
    python route_compare.py --file-a cisco.txt --file-b juniper.txt
    python route_compare.py --file-a A.xlsx --file-b paloalto.txt \\
        --label-a OldEdge --label-b NewEdge

The format of each file is auto-detected by default. Override with
``--format-a`` / ``--format-b`` if detection picks the wrong parser.

For full help:
    python route_compare.py --help
"""
from __future__ import annotations

import argparse
import ipaddress
import logging
import re
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Optional, Union

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows

from parsers import SUPPORTED_FORMATS, load_prefixes

# Public type alias — avoid the private ipaddress._BaseNetwork.
IPNetwork = Union[ipaddress.IPv4Network, ipaddress.IPv6Network]

log = logging.getLogger("route_compare")


# -------------------------
# Status (stable identifier + human display)
# -------------------------
class Status(str, Enum):
    EXACT_BOTH = "EXACT_BOTH"
    ONLY_A = "ONLY_A"
    ONLY_B = "ONLY_B"
    ONLY_A_OVERLAPS_B = "ONLY_A_OVERLAPS_B"
    ONLY_B_OVERLAPS_A = "ONLY_B_OVERLAPS_A"


def status_display(status: Status, label_a: str, label_b: str) -> str:
    """Render a Status as a human-friendly string substituted with source labels."""
    return {
        Status.EXACT_BOTH: "Exact match in both",
        Status.ONLY_A: f"Only in {label_a}",
        Status.ONLY_B: f"Only in {label_b}",
        Status.ONLY_A_OVERLAPS_B: f"Only in {label_a} (overlaps {label_b})",
        Status.ONLY_B_OVERLAPS_A: f"Only in {label_b} (overlaps {label_a})",
    }[status]


# -------------------------
# Normalisation
# -------------------------
# Regex extracts plausible IP/prefix tokens from messy cells.
# Validation/canonicalisation is handled by ipaddress (the authority).
CANDIDATE_RE = re.compile(r"([0-9A-Fa-f:.]+(?:\s*/\s*\d{1,3})?)")


@dataclass(frozen=True)
class NormaliseResult:
    original: str
    network: Optional[IPNetwork]
    error: Optional[str]

    @property
    def normalised(self) -> Optional[str]:
        return str(self.network) if self.network is not None else None


def _try_parse(token: str) -> Optional[IPNetwork]:
    """Parse a single token as an ip_network. Returns None on failure."""
    token = token.replace(" ", "")
    if not token:
        return None
    if "/" not in token:
        # Treat bare addresses as host routes.
        token = f"{token}/32" if "." in token else f"{token}/128"
    try:
        return ipaddress.ip_network(token, strict=False)
    except (ValueError, ipaddress.AddressValueError, ipaddress.NetmaskValueError):
        return None


def normalise_prefix(value) -> NormaliseResult:
    """Extract and canonicalise a prefix from a (possibly messy) cell value."""
    if pd.isna(value):
        return NormaliseResult("", None, "NaN/blank")
    s = str(value).strip()
    if not s:
        return NormaliseResult(s, None, "Blank")

    # Fast path: whole cell parses cleanly.
    net = _try_parse(s)
    if net is not None:
        return NormaliseResult(s, net, None)

    # Fallback: extract candidate tokens and try each.
    for c in CANDIDATE_RE.findall(s):
        net = _try_parse(c)
        if net is not None:
            return NormaliseResult(s, net, None)

    return NormaliseResult(s, None, "No valid IP/prefix found")


# -------------------------
# Helpers
# -------------------------
def find_prefix_column(df: pd.DataFrame, preferred_name: str = "prefix") -> str:
    """Return a column matching preferred_name (case-insensitive); else the first column."""
    preferred = preferred_name.strip().lower()
    for c in df.columns:
        if str(c).strip().lower() == preferred:
            return c
    return df.columns[0]


def to_network_index(networks: pd.Series) -> dict[str, IPNetwork]:
    """Deduplicate networks. Returns {canonical_str: ip_network}."""
    out: dict[str, IPNetwork] = {}
    for n in networks.dropna():
        out[str(n)] = n
    return out


def overlaps_any(net: IPNetwork, others: list[IPNetwork]) -> bool:
    """True if net overlaps any network in others. O(len(others))."""
    return any(net.overlaps(o) for o in others)


def overlap_relation(a: IPNetwork, b: IPNetwork) -> str:
    if a == b:
        return "EQUAL"
    if a.supernet_of(b):
        return "A_CONTAINS_B"
    if a.subnet_of(b):
        return "A_WITHIN_B"
    return "PARTIAL_OVERLAP"


def read_excel_safe(path: Path, **kwargs) -> pd.DataFrame:
    """pd.read_excel with friendly errors instead of stack traces.

    Retained for backwards compatibility. New code should call
    ``parsers.load_prefixes`` instead, which handles every supported format.
    """
    try:
        return pd.read_excel(path, engine="openpyxl", **kwargs)
    except FileNotFoundError as e:
        raise SystemExit(f"ERROR: file not found: {path}") from e
    except Exception as e:  # malformed file, locked file, etc.
        raise SystemExit(f"ERROR: could not read {path}: {e}") from e


def load_prefixes_safe(path: Path, fmt: str, prefix_col: str) -> tuple[pd.Series, str]:
    """Format-agnostic loader with friendly errors instead of stack traces."""
    try:
        return load_prefixes(path, fmt=fmt, prefix_col=prefix_col)
    except FileNotFoundError as e:
        raise SystemExit(f"ERROR: file not found: {path}") from e
    except ValueError as e:
        raise SystemExit(f"ERROR: {e}") from e
    except Exception as e:  # malformed file, locked file, etc.
        raise SystemExit(f"ERROR: could not read {path}: {e}") from e


# -------------------------
# Excel writing
# -------------------------
def autosize_columns(ws, max_width: int = 60) -> None:
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)


def write_df(ws, df: pd.DataFrame, header_fill, header_font) -> None:
    for r in dataframe_to_rows(df, index=False, header=True):
        ws.append(r)
    if df.empty:
        return
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
    ws.freeze_panes = "A2"


def fill_rows_by_status(ws, status_col_index_1based: int,
                        fills_by_status: dict[str, PatternFill]) -> None:
    for row in ws.iter_rows(min_row=2):
        status_val = row[status_col_index_1based - 1].value
        fill = fills_by_status.get(str(status_val))
        if fill is None:
            continue
        for cell in row:
            cell.fill = fill


def safe_sheet_name(name: str) -> str:
    """Excel sheet names are <= 31 chars and have a small set of forbidden chars."""
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", name)
    return cleaned[:31]


# -------------------------
# Main pipeline
# -------------------------
def build_outputs(
    file_a: Path,
    file_b: Path,
    output_xlsx: Path,
    prefix_col_name: str = "prefix",
    label_a: str = "A",
    label_b: str = "B",
    format_a: str = "auto",
    format_b: str = "auto",
    write_overlap_pairs: bool = True,
    overlap_pair_limit: int = 2_000_000,
) -> None:
    log.info("Reading %s (format=%s)", file_a, format_a)
    a_raw, fmt_a_used = load_prefixes_safe(file_a, format_a, prefix_col_name)
    log.info("  -> %s parser produced %d raw entries", fmt_a_used, len(a_raw))

    log.info("Reading %s (format=%s)", file_b, format_b)
    b_raw, fmt_b_used = load_prefixes_safe(file_b, format_b, prefix_col_name)
    log.info("  -> %s parser produced %d raw entries", fmt_b_used, len(b_raw))

    a_results = a_raw.apply(normalise_prefix)
    b_results = b_raw.apply(normalise_prefix)

    A_net = a_results.apply(lambda r: r.network)
    A_norm = a_results.apply(lambda r: r.normalised)
    A_err = a_results.apply(lambda r: r.error)
    B_net = b_results.apply(lambda r: r.network)
    B_norm = b_results.apply(lambda r: r.normalised)
    B_err = b_results.apply(lambda r: r.error)

    # canonical-string -> ip_network. Each network parsed exactly once.
    A_index = to_network_index(A_net)
    B_index = to_network_index(B_net)
    A_set, A_nets = set(A_index.keys()), list(A_index.values())
    B_set, B_nets = set(B_index.keys()), list(B_index.values())

    # Combined index for the comparison sheet.
    all_index: dict[str, IPNetwork] = {**A_index, **B_index}
    all_strs = sorted(
        all_index.keys(),
        key=lambda s: (
            all_index[s].version,
            all_index[s].network_address,
            all_index[s].prefixlen,
        ),
    )

    rows = []
    for p in all_strs:
        net = all_index[p]
        in_a = p in A_set
        in_b = p in B_set
        if in_a and in_b:
            status = Status.EXACT_BOTH
        elif in_a:
            status = Status.ONLY_A_OVERLAPS_B if overlaps_any(net, B_nets) else Status.ONLY_A
        else:
            status = Status.ONLY_B_OVERLAPS_A if overlaps_any(net, A_nets) else Status.ONLY_B
        rows.append({
            "Prefix": p,
            f"In {label_a}": in_a,
            f"In {label_b}": in_b,
            "Overlaps other side?": status in (Status.ONLY_A_OVERLAPS_B, Status.ONLY_B_OVERLAPS_A),
            "Status": status_display(status, label_a, label_b),
        })
    comparison_df = pd.DataFrame(rows)

    # Invalid entries (audit trail).
    invalid_a_df = pd.DataFrame({"Original": a_raw.astype(str), "Error": A_err}) \
        .loc[A_norm.isna()].reset_index(drop=True)
    invalid_b_df = pd.DataFrame({"Original": b_raw.astype(str), "Error": B_err}) \
        .loc[B_norm.isna()].reset_index(drop=True)

    # Per-source normalised views.
    a_norm_df = pd.DataFrame({"Original": a_raw.astype(str), "Normalised": A_norm}) \
        .dropna(subset=["Normalised"]).drop_duplicates(subset=["Normalised"]).reset_index(drop=True)
    a_norm_df[f"Exact in {label_b}?"] = a_norm_df["Normalised"].apply(
        lambda x: "Yes" if x in B_set else "No")
    a_norm_df[f"Overlaps {label_b}?"] = a_norm_df["Normalised"].apply(
        lambda x: "Yes" if overlaps_any(A_index[x], B_nets) else "No")

    b_norm_df = pd.DataFrame({"Original": b_raw.astype(str), "Normalised": B_norm}) \
        .dropna(subset=["Normalised"]).drop_duplicates(subset=["Normalised"]).reset_index(drop=True)
    b_norm_df[f"Exact in {label_a}?"] = b_norm_df["Normalised"].apply(
        lambda x: "Yes" if x in A_set else "No")
    b_norm_df[f"Overlaps {label_a}?"] = b_norm_df["Normalised"].apply(
        lambda x: "Yes" if overlaps_any(B_index[x], A_nets) else "No")

    # Pairwise overlaps (optional, auto-skip if too large).
    overlaps_pairs_df: Optional[pd.DataFrame] = None
    if write_overlap_pairs:
        est = len(A_nets) * len(B_nets)
        if est <= overlap_pair_limit:
            pairs = []
            for a in A_nets:
                for b in B_nets:
                    if a.overlaps(b):
                        pairs.append({
                            f"{label_a}": str(a),
                            f"{label_b}": str(b),
                            "Relation": overlap_relation(a, b),
                        })
            overlaps_pairs_df = pd.DataFrame(pairs)
            if not overlaps_pairs_df.empty:
                overlaps_pairs_df = overlaps_pairs_df.sort_values(
                    by=[f"{label_a}", f"{label_b}"]
                ).reset_index(drop=True)
        else:
            log.warning(
                "Skipping pairwise overlaps: %d x %d = %d > limit %d",
                len(A_nets), len(B_nets), est, overlap_pair_limit,
            )
            overlaps_pairs_df = pd.DataFrame([{
                "Note": (
                    f"Skipped pairwise overlaps: {len(A_nets)} x {len(B_nets)} "
                    f"= {est} comparisons exceeds limit {overlap_pair_limit}."
                ),
            }])

    # -------------------------
    # Write workbook + CSVs
    # -------------------------
    wb = Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    green_fill = PatternFill("solid", fgColor="C6EFCE")
    red_fill = PatternFill("solid", fgColor="FFC7CE")
    amber_fill = PatternFill("solid", fgColor="FFF2CC")

    fills_by_status = {
        status_display(Status.EXACT_BOTH, label_a, label_b): green_fill,
        status_display(Status.ONLY_A, label_a, label_b): red_fill,
        status_display(Status.ONLY_B, label_a, label_b): red_fill,
        status_display(Status.ONLY_A_OVERLAPS_B, label_a, label_b): amber_fill,
        status_display(Status.ONLY_B_OVERLAPS_A, label_a, label_b): amber_fill,
    }

    ws_cmp = wb.create_sheet("Comparison")
    write_df(ws_cmp, comparison_df, header_fill, header_font)
    fill_rows_by_status(ws_cmp, status_col_index_1based=5, fills_by_status=fills_by_status)
    autosize_columns(ws_cmp)

    sheets = [
        (safe_sheet_name(f"{label_a}_normalised"), a_norm_df),
        (safe_sheet_name(f"{label_b}_normalised"), b_norm_df),
        (safe_sheet_name(f"Invalid_{label_a}"), invalid_a_df),
        (safe_sheet_name(f"Invalid_{label_b}"), invalid_b_df),
    ]
    for name, df in sheets:
        ws = wb.create_sheet(name)
        write_df(ws, df, header_fill, header_font)
        autosize_columns(ws)

    if overlaps_pairs_df is not None:
        ws_ov = wb.create_sheet("Overlaps_pairs")
        write_df(ws_ov, overlaps_pairs_df, header_fill, header_font)
        autosize_columns(ws_ov)

    wb.save(output_xlsx)

    out_stem = output_xlsx.with_suffix("")
    la, lb = label_a.lower(), label_b.lower()
    comparison_df.to_csv(f"{out_stem}_comparison.csv", index=False)
    a_norm_df.to_csv(f"{out_stem}_{la}_normalised.csv", index=False)
    b_norm_df.to_csv(f"{out_stem}_{lb}_normalised.csv", index=False)
    invalid_a_df.to_csv(f"{out_stem}_invalid_{la}.csv", index=False)
    invalid_b_df.to_csv(f"{out_stem}_invalid_{lb}.csv", index=False)
    if overlaps_pairs_df is not None:
        overlaps_pairs_df.to_csv(f"{out_stem}_overlaps_pairs.csv", index=False)

    log.info("Written %s", output_xlsx)
    log.info("%s valid: %d | %s invalid: %d", label_a, len(A_set), label_a, len(invalid_a_df))
    log.info("%s valid: %d | %s invalid: %d", label_b, len(B_set), label_b, len(invalid_b_df))
    log.info("Comparison rows: %d", len(comparison_df))


# -------------------------
# CLI
# -------------------------
def parse_args(argv: Optional[list[str]] = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description=(
            "Compare two route tables in any supported format "
            "(Cisco, Juniper, Fortinet, Palo Alto, Excel, CSV, plaintext). "
            "Format is auto-detected by default."
        )
    )
    p.add_argument("--file-a", required=True,
                   help="Source A (any supported format).")
    p.add_argument("--file-b", required=True,
                   help="Source B (any supported format).")
    p.add_argument("--format-a", default="auto", choices=SUPPORTED_FORMATS,
                   help="Format of file A (default: auto-detect).")
    p.add_argument("--format-b", default="auto", choices=SUPPORTED_FORMATS,
                   help="Format of file B (default: auto-detect).")
    p.add_argument("--output", default="route_prefix_comparison.xlsx",
                   help="Output Excel filename. CSV files share the stem.")
    p.add_argument("--label-a", default="A", help="Friendly name for source A.")
    p.add_argument("--label-b", default="B", help="Friendly name for source B.")
    p.add_argument("--prefix-col", default="prefix",
                   help="Preferred column name for tabular inputs (Excel/CSV), "
                        "case-insensitive. Falls back to common aliases "
                        "(network, destination, route, subnet, cidr, address) "
                        "and then to the first column.")
    p.add_argument("--no-overlap-pairs", action="store_true",
                   help="Skip the pairwise overlap sheet entirely.")
    p.add_argument("--overlap-pair-limit", type=int, default=2_000_000,
                   help="Max len(A) * len(B) before pairwise overlaps are skipped.")
    p.add_argument("-v", "--verbose", action="store_true", help="Verbose logging.")
    return p.parse_args(argv)


def main(argv: Optional[list[str]] = None) -> int:
    args = parse_args(argv)
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
    )

    file_a = Path(args.file_a)
    file_b = Path(args.file_b)
    output = Path(args.output)

    for f in (file_a, file_b):
        if not f.exists():
            log.error("File not found: %s", f)
            return 2

    build_outputs(
        file_a=file_a,
        file_b=file_b,
        output_xlsx=output,
        prefix_col_name=args.prefix_col,
        label_a=args.label_a,
        label_b=args.label_b,
        format_a=args.format_a,
        format_b=args.format_b,
        write_overlap_pairs=not args.no_overlap_pairs,
        overlap_pair_limit=args.overlap_pair_limit,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
