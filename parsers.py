#!/usr/bin/env python3
"""
Multi-format route table parsers for route_compare.

Each parser reads a vendor route-table dump (or a generic Excel/CSV/plaintext
file) and returns a pandas Series of *raw* prefix strings — one per route
entry. Validation and canonicalisation are deferred to the existing
``normalise_prefix()`` pipeline in ``route_compare.py``, so parsers here can be
permissive: anything that looks like an IPv4/IPv6 prefix is fine.

Supported formats
-----------------
- excel       .xlsx / .xlsm / .xls (header auto-detected; first column or any
              column called "prefix"/"network"/"destination"/...)
- csv         comma- or tab-separated; uses a "prefix" (or similar) column if
              present, otherwise falls back to plaintext extraction
- plaintext   one prefix per line, also tolerates comma/whitespace separated
- cisco       IOS / IOS-XE / NX-OS ``show ip route`` and ``show ipv6 route``
- juniper     Junos ``show route``
- fortinet    FortiOS ``get router info routing-table all`` (and IPv6 variant)
- paloalto    PAN-OS ``show routing route``

Format detection
----------------
``detect_format(path)`` first checks the file extension, then sniffs the head
of the file for vendor-specific signatures (Cisco "Codes:" legend, Junos
"+ = Active Route" marker, Palo Alto "destination  nexthop" header, FortiOS
"Routing table for VRF=" header, etc.). Plaintext is the fallback.

The dispatcher ``load_prefixes(path, fmt="auto")`` returns a tuple of
``(Series, format_used)``.
"""
from __future__ import annotations

import logging
import re
from pathlib import Path
from typing import Tuple

import pandas as pd

log = logging.getLogger("route_compare.parsers")

SUPPORTED_FORMATS = (
    "auto",
    "excel",
    "csv",
    "plaintext",
    "cisco",
    "juniper",
    "fortinet",
    "paloalto",
)

# Column-name heuristics for tabular inputs (Excel/CSV).
_PREFIX_COL_CANDIDATES = (
    "prefix",
    "network",
    "destination",
    "route",
    "subnet",
    "cidr",
    "address",
)

# Loose CIDR token. Validation happens later via ``ipaddress``, so this only
# needs to recognise *plausible* prefix-shaped substrings.
_PREFIX_RE_V4 = r"\d{1,3}(?:\.\d{1,3}){3}(?:/\d{1,2})?"
_PREFIX_RE_V6 = r"[0-9A-Fa-f]{0,4}(?::[0-9A-Fa-f]{0,4}){2,7}(?:/\d{1,3})?"
PREFIX_TOKEN = re.compile(rf"({_PREFIX_RE_V4}|{_PREFIX_RE_V6})")


# ---------------------------------------------------------------------------
# File reading helpers
# ---------------------------------------------------------------------------
def _read_text(path: Path, max_bytes: int = 50 * 1024 * 1024) -> str:
    """Read up to ``max_bytes`` from a file, decoding as text (best-effort)."""
    with path.open("rb") as f:
        raw = f.read(max_bytes)
    for enc in ("utf-8", "utf-8-sig", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", errors="replace")


# ---------------------------------------------------------------------------
# Format detection
# ---------------------------------------------------------------------------
def detect_format(path: Path) -> str:
    """Best-effort format detection by extension + content sniffing."""
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"):
        return "excel"

    head = _read_text(path, max_bytes=64 * 1024)
    head_low = head.lower()

    # Juniper signatures
    if "+ = active route" in head_low:
        return "juniper"
    if re.search(r"\binet6?\.\d+:\s*\d+\s+destinations", head, re.I):
        return "juniper"

    # Palo Alto signatures
    if re.search(r"flags:\s*A:active", head, re.I):
        return "paloalto"
    if "VIRTUAL ROUTER:" in head:
        return "paloalto"
    if re.search(r"^\s*destination\s+nexthop\s+metric\s+flags", head, re.I | re.M):
        return "paloalto"

    # Fortinet signatures
    if re.search(r"Routing\s+table\s+for\s+VRF\s*=\s*\d+", head, re.I):
        return "fortinet"
    if re.search(r"^get\s+router\s+info6?\s+routing-table", head, re.I | re.M):
        return "fortinet"

    # Cisco signatures (after the more specific vendors above, since Fortinet
    # also uses a "Codes:" legend).
    if re.search(r"^Codes\s*:", head, re.M) and (
        "directly connected" in head_low or re.search(r"\[\d+/\d+\]", head)
    ):
        return "cisco"

    if suffix in (".csv", ".tsv"):
        return "csv"

    return "plaintext"


# ---------------------------------------------------------------------------
# Tabular parsers (Excel / CSV)
# ---------------------------------------------------------------------------
def _select_prefix_column(df: pd.DataFrame, prefix_col: str) -> int | None:
    """Return the index of the best-matching prefix column, or None."""
    target = prefix_col.strip().lower()
    cols_low = [str(c).strip().lower() for c in df.columns]
    if target in cols_low:
        return cols_low.index(target)
    for cand in _PREFIX_COL_CANDIDATES:
        if cand in cols_low:
            return cols_low.index(cand)
    return None


def parse_excel(path: Path, prefix_col: str = "prefix") -> pd.Series:
    """Read an Excel file and return raw prefix strings.

    Tries to honour a header row: if one of the column names matches
    ``prefix_col`` (case-insensitive) or one of the common aliases
    (``network``, ``destination``, ``route``, ``subnet``, ``cidr``,
    ``address``), that column is used. Otherwise the file is re-read with
    no header and the first column is used.
    """
    df = pd.read_excel(path, engine="openpyxl")
    idx = _select_prefix_column(df, prefix_col)
    if idx is None:
        df = pd.read_excel(path, engine="openpyxl", header=None)
        idx = 0
    return df.iloc[:, idx].reset_index(drop=True).astype(str)


def parse_csv(path: Path, prefix_col: str = "prefix") -> pd.Series:
    """Read a CSV/TSV. Use a recognisable prefix column if present;
    otherwise fall back to plaintext extraction over the whole file."""
    sep = "\t" if path.suffix.lower() == ".tsv" else ","
    try:
        df = pd.read_csv(path, sep=sep, dtype=str, keep_default_na=False)
    except Exception as e:  # pragma: no cover - defensive
        log.warning("CSV parse fell back to plaintext for %s: %s", path.name, e)
        return parse_plaintext(path)

    idx = _select_prefix_column(df, prefix_col)
    if idx is not None:
        return df.iloc[:, idx].reset_index(drop=True).astype(str)
    # No matching column -> treat the whole file as plaintext.
    return parse_plaintext(path)


# ---------------------------------------------------------------------------
# Plaintext parser
# ---------------------------------------------------------------------------
def parse_plaintext(path: Path) -> pd.Series:
    """Read a plain text file. One prefix per line is the canonical form,
    but comma/semicolon/whitespace separated values on the same line are
    also tolerated. ``#`` and ``;`` start line comments.
    """
    text = _read_text(path)
    items: list[str] = []
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith("#") or line.startswith(";"):
            continue
        for token in re.split(r"[,;\s]+", line):
            token = token.strip()
            if token:
                items.append(token)
    return pd.Series(items, dtype=object)


# ---------------------------------------------------------------------------
# Vendor parsers
# ---------------------------------------------------------------------------
def _is_codes_continuation(line: str) -> bool:
    """A 'Codes:' legend continuation line: indented, contains ' - ' separators,
    no route-line markers like '[X/Y]', 'via ', or 'directly connected'."""
    if " - " not in line:
        return False
    if re.search(r"\[\d+/\d+\]|\bvia\b|directly connected", line, re.I):
        return False
    return True


def parse_cisco(path: Path) -> pd.Series:
    """Parse Cisco IOS / IOS-XE / NX-OS ``show ip route`` / ``show ipv6 route``.

    Approach: skip the ``Codes:`` legend block, ``Gateway of last resort``,
    parent classful summaries (``... is variably subnetted``), and indented
    ``via`` continuation lines. On a route line, the destination prefix is
    the first CIDR-shaped token (everything that follows — admin/metric in
    brackets, ``via <next-hop>``, interface, age — is metadata we ignore).
    """
    text = _read_text(path)
    items: list[str] = []
    in_codes_block = False

    for raw_line in text.splitlines():
        line = raw_line.rstrip()
        if not line.strip():
            in_codes_block = False
            continue

        if re.match(r"^\s*Codes\s*:", line):
            in_codes_block = True
            continue
        if in_codes_block:
            if _is_codes_continuation(line):
                continue
            in_codes_block = False  # fall through and parse this line

        low = line.lower()
        if "gateway of last resort" in low:
            continue
        if "ipv6 routing table" in low or low.startswith("ip route table"):
            continue
        if "is variably subnetted" in low or "is subnetted" in low:
            continue
        # Cisco IPv6 wraps next-hop onto an indented "via ..." continuation.
        if re.match(r"^\s+via\s", line):
            continue

        m = PREFIX_TOKEN.search(line)
        if not m:
            continue
        items.append(m.group(1))

    return pd.Series(items, dtype=object)


def parse_juniper(path: Path) -> pd.Series:
    """Parse Junos ``show route``.

    Junos route entries are multi-line: the destination prefix sits at
    column 0 and continuation lines (next-hop, AS path, BGP attrs) are
    indented. We therefore only look at lines that start at column 0 (or
    with the ``+``/``-``/``*`` active-route markers).
    """
    text = _read_text(path)
    items: list[str] = []

    for raw_line in text.splitlines():
        if not raw_line.strip():
            continue
        # Continuation lines start with whitespace.
        if raw_line[0].isspace():
            continue
        low = raw_line.lower().lstrip()
        # Skip table headers / legends.
        if low.startswith("+ ") or "= active route" in low:
            continue
        if re.match(r"^inet6?\.\d+:", low):
            continue
        if low.startswith("routing table:") or low.startswith("restart complete"):
            continue
        # Strip Junos active-route prefix markers.
        line = raw_line.lstrip("+-* \t")
        m = PREFIX_TOKEN.search(line)
        if not m:
            continue
        items.append(m.group(1))

    return pd.Series(items, dtype=object)


def parse_fortinet(path: Path) -> pd.Series:
    """Parse FortiOS ``get router info routing-table all`` (and the IPv6
    equivalent). The format is essentially the same as Cisco but with a
    ``Routing table for VRF=N`` header and the occasional FortiOS quirk."""
    text = _read_text(path)
    items: list[str] = []
    in_codes_block = False

    for raw_line in text.splitlines():
        line = raw_line.rstrip()
        if not line.strip():
            in_codes_block = False
            continue

        if re.match(r"^\s*Codes\s*:", line):
            in_codes_block = True
            continue
        if in_codes_block:
            if _is_codes_continuation(line):
                continue
            in_codes_block = False

        low = line.lower()
        if "routing table for vrf" in low:
            continue
        if low.startswith("ipv6 routing table"):
            continue
        if "is variably subnetted" in low or "is subnetted" in low:
            continue
        if re.match(r"^\s+via\s", line):
            continue

        m = PREFIX_TOKEN.search(line)
        if not m:
            continue
        items.append(m.group(1))

    return pd.Series(items, dtype=object)


def parse_paloalto(path: Path) -> pd.Series:
    """Parse PAN-OS ``show routing route``.

    Output looks like::

        flags: A:active, ?:loose, C:connect, ...

        VIRTUAL ROUTER: default (id 1)
          ==========
          destination          nexthop          metric flags  age      interface ...
          0.0.0.0/0            10.0.0.1         10     A S    1234567  ethernet1/1
          10.0.0.0/24          0.0.0.0          0      A C    1234567  ethernet1/2

    We track an ``in_table`` state: data rows are between the ``destination``
    header line and the next blank line / new ``VIRTUAL ROUTER:`` block.
    """
    text = _read_text(path)
    items: list[str] = []
    in_table = False

    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            in_table = False
            continue
        if re.match(r"^destination\s+nexthop", line, re.I):
            in_table = True
            continue
        if line.startswith("===") or line.startswith("---"):
            continue
        if line.lower().startswith("flags:") or line.lower().startswith("virtual router"):
            in_table = False
            continue
        if line.lower().startswith("total"):
            in_table = False
            continue

        if in_table:
            first = line.split()[0]
            if PREFIX_TOKEN.fullmatch(first):
                items.append(first)
                continue
            # Fallback: scan the whole line.
            m = PREFIX_TOKEN.search(line)
            if m:
                items.append(m.group(1))
        else:
            # Be lenient if the file is a raw table dump without a recognisable
            # header — still pick up anything that starts with a prefix.
            m = PREFIX_TOKEN.match(line)
            if m:
                items.append(m.group(1))

    return pd.Series(items, dtype=object)


# ---------------------------------------------------------------------------
# Dispatcher
# ---------------------------------------------------------------------------
PARSERS = {
    "excel": parse_excel,
    "csv": parse_csv,
    "plaintext": parse_plaintext,
    "cisco": parse_cisco,
    "juniper": parse_juniper,
    "fortinet": parse_fortinet,
    "paloalto": parse_paloalto,
}


def load_prefixes(
    path: Path,
    fmt: str = "auto",
    prefix_col: str = "prefix",
) -> Tuple[pd.Series, str]:
    """Load raw prefix strings from a file.

    Parameters
    ----------
    path
        File to read.
    fmt
        One of :data:`SUPPORTED_FORMATS`. ``"auto"`` runs :func:`detect_format`.
    prefix_col
        Preferred column name for tabular inputs (Excel/CSV).

    Returns
    -------
    (Series, format_used)
        ``Series`` of raw prefix strings (one per route entry in source order),
        plus the format string actually used (handy when ``fmt="auto"``).
    """
    if not path.exists():
        raise FileNotFoundError(path)
    if fmt == "auto":
        fmt = detect_format(path)
        log.info("Detected format for %s: %s", path.name, fmt)
    if fmt not in PARSERS:
        raise ValueError(
            f"Unsupported format: {fmt!r}. Supported: {sorted(PARSERS)}"
        )
    parser = PARSERS[fmt]
    if fmt in ("excel", "csv"):
        return parser(path, prefix_col=prefix_col), fmt
    return parser(path), fmt
