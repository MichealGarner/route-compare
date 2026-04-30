"""
Smoke tests for the multi-format parsers.

Run with:
    pytest -q
or, without pytest:
    python test_parsers.py
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from parsers import (
    SUPPORTED_FORMATS,
    PREFIX_TOKEN,
    detect_format,
    load_prefixes,
    parse_cisco,
    parse_fortinet,
    parse_juniper,
    parse_paloalto,
    parse_plaintext,
)

EXAMPLES = Path(__file__).parent / "example"


# ---------------------------------------------------------------------------
# detect_format
# ---------------------------------------------------------------------------
def test_detect_cisco():
    assert detect_format(EXAMPLES / "cisco_show_ip_route.txt") == "cisco"


def test_detect_juniper():
    assert detect_format(EXAMPLES / "juniper_show_route.txt") == "juniper"


def test_detect_fortinet():
    assert detect_format(EXAMPLES / "fortinet_routing_table.txt") == "fortinet"


def test_detect_paloalto():
    assert detect_format(EXAMPLES / "paloalto_show_routing_route.txt") == "paloalto"


def test_detect_plaintext():
    assert detect_format(EXAMPLES / "plaintext_prefixes.txt") == "plaintext"


def test_detect_excel_by_extension(tmp_path: Path):
    fake = tmp_path / "anything.xlsx"
    fake.write_bytes(b"PK")  # detect_format only looks at the extension for .xlsx
    assert detect_format(fake) == "excel"


# ---------------------------------------------------------------------------
# Per-vendor expected prefixes
# ---------------------------------------------------------------------------
EXPECTED_CISCO = [
    "0.0.0.0/0",
    "10.0.0.0/24",
    "10.0.0.1/32",
    "10.0.1.0/24",
    "10.0.1.1/32",
    "10.10.0.0/16",
    "172.16.0.0/16",
    "192.168.10.0/24",
    "192.168.20.0/24",
    "192.168.30.0/24",
]

EXPECTED_JUNIPER = [
    "0.0.0.0/0",
    "10.0.0.0/24",
    "10.0.0.1/32",
    "10.0.1.0/24",
    "10.0.1.1/32",
    "10.10.0.0/16",
    "172.16.0.0/16",
    "192.168.10.0/24",
    "192.168.20.0/24",
    "2001:db8::/64",
    "2001:db8::1/128",
]

EXPECTED_FORTINET = [
    "0.0.0.0/0",
    "10.0.0.0/24",
    "10.0.1.0/24",
    "10.10.0.0/16",
    "172.16.0.0/16",
    "192.168.10.0/24",
    "192.168.20.0/24",
    "192.168.99.0/24",
]

EXPECTED_PALOALTO = [
    "0.0.0.0/0",
    "10.0.0.0/24",
    "10.0.0.1/32",
    "10.0.1.0/24",
    "10.10.0.0/16",
    "172.16.0.0/16",
    "192.168.10.0/24",
    "192.168.20.0/24",
]


def _as_list(s: pd.Series) -> list[str]:
    return list(s.astype(str))


def test_parse_cisco():
    got = _as_list(parse_cisco(EXAMPLES / "cisco_show_ip_route.txt"))
    assert got == EXPECTED_CISCO, got


def test_parse_juniper():
    got = _as_list(parse_juniper(EXAMPLES / "juniper_show_route.txt"))
    assert got == EXPECTED_JUNIPER, got


def test_parse_fortinet():
    got = _as_list(parse_fortinet(EXAMPLES / "fortinet_routing_table.txt"))
    assert got == EXPECTED_FORTINET, got


def test_parse_paloalto():
    got = _as_list(parse_paloalto(EXAMPLES / "paloalto_show_routing_route.txt"))
    assert got == EXPECTED_PALOALTO, got


def test_parse_plaintext_includes_comma_separated():
    got = _as_list(parse_plaintext(EXAMPLES / "plaintext_prefixes.txt"))
    assert got == [
        "0.0.0.0/0",
        "10.0.0.0/24",
        "10.0.1.0/24",
        "10.10.0.0/16",
        "172.16.0.0/16",
        "192.168.10.0/24",
        "192.168.20.0/24",
        "192.168.99.0/24",
    ], got


# ---------------------------------------------------------------------------
# load_prefixes dispatcher with auto-detection
# ---------------------------------------------------------------------------
def test_load_prefixes_auto_cisco():
    series, fmt = load_prefixes(EXAMPLES / "cisco_show_ip_route.txt")
    assert fmt == "cisco"
    assert _as_list(series) == EXPECTED_CISCO


def test_load_prefixes_auto_juniper():
    series, fmt = load_prefixes(EXAMPLES / "juniper_show_route.txt")
    assert fmt == "juniper"
    assert _as_list(series) == EXPECTED_JUNIPER


def test_load_prefixes_explicit_format_overrides_detection():
    # Pretend the Cisco file is plaintext — the parser should still produce
    # something (the plaintext parser is permissive); we just check it runs
    # without raising and returns at least the obvious prefixes.
    series, fmt = load_prefixes(
        EXAMPLES / "cisco_show_ip_route.txt", fmt="plaintext"
    )
    assert fmt == "plaintext"
    items = set(series)
    assert "10.0.0.0/24" in items
    assert "172.16.0.0/16" in items


# ---------------------------------------------------------------------------
# Minor sanity checks on the regex
# ---------------------------------------------------------------------------
def test_prefix_token_matches_v4_and_v6():
    assert PREFIX_TOKEN.search("foo 10.1.2.3/24 bar").group(1) == "10.1.2.3/24"
    assert PREFIX_TOKEN.search("foo 2001:db8::/64 bar").group(1) == "2001:db8::/64"


def test_supported_formats_complete():
    for fmt in ("cisco", "juniper", "fortinet", "paloalto", "excel", "csv", "plaintext"):
        assert fmt in SUPPORTED_FORMATS


# ---------------------------------------------------------------------------
# Allow `python test_parsers.py` for users without pytest installed.
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    import sys
    import traceback

    failures = 0
    tests = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    for t in tests:
        try:
            # Manually create tmp_path for the one test that needs it.
            if "tmp_path" in t.__code__.co_varnames:
                import tempfile
                with tempfile.TemporaryDirectory() as d:
                    t(Path(d))
            else:
                t()
            print(f"PASS  {t.__name__}")
        except AssertionError as e:
            failures += 1
            print(f"FAIL  {t.__name__}: {e}")
        except Exception:
            failures += 1
            print(f"ERROR {t.__name__}:")
            traceback.print_exc()
    sys.exit(1 if failures else 0)
