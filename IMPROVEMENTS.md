# route-compare: improvement ideas

Ranked roughly by *value to a network engineer per hour of work to build*.
Top of the list is what I would tackle next.

## Just shipped

- Multi-format input — Cisco IOS / IOS-XE / NX-OS, Junos, FortiOS, PAN-OS,
  Excel, CSV, plaintext. Auto-detected from extension + content sniff, with
  `--format-a` / `--format-b` overrides.
- New `parsers.py` module + `test_parsers.py` smoke suite with vendor
  fixtures under `example/`.

## Easy wins (an hour or two each)

1. **Default-route filter.** `--ignore-defaults` to skip `0.0.0.0/0` and
   `::/0`. The Cisco-vs-Juniper run we just did flags `192.168.30.0/24` as
   *"overlaps JuniperEdge"* purely because `0.0.0.0/0` is on the Juniper
   side. That's almost always noise — overlap with the default route isn't
   useful information. Add it as a flag (default off, or default on with an
   `--include-defaults` escape hatch).
2. **IPv4 / IPv6 split.** `--family v4|v6|both` plus separate sheets in the
   output. Most engineers care about one stack at a time during an audit,
   and the current report mixes them.
3. **VRF awareness.** Cisco and Fortinet emit `Routing table for VRF=X`
   blocks; Junos has multiple tables (`inet.0`, `red.inet.0`, `mgmt_junos.inet.0`);
   PAN-OS has `VIRTUAL ROUTER:`. Right now all VRFs are flattened. Add a
   `--vrf <name>` filter to extract just one, or a per-VRF report mode.
4. **Console summary.** A short summary line at the end (and a `--summary`
   mode that prints *only* that and nothing else): `EXACT 9 | ONLY_A 1 |
   ONLY_B 2 | OVERLAPS 3`. Makes the tool usable in CI / Jenkins / pipeline
   diff jobs.
5. **JSON / NDJSON output.** Same content as the comparison sheet, but
   machine-readable — drops cleanly into a Slack/Teams notifier or a
   git-diff-style CI gate.
6. **Treat the Excel header more leniently.** Today `--prefix-col` is for
   file B only; file A is forced to "no header, single column". Now that
   the parser auto-detects header rows, this asymmetry can go.

## Bigger features (a day each)

7. **Trie / radix-tree overlap engine.** `parsers.overlaps_any` is O(M)
   per prefix today, so the comparison sheet is O(N×M). For a full Internet
   table (≈1M routes) that's an hour-plus. Replace the linear scan with
   `pytricia` or `py-radix` for O(prefix-length) lookup. Pure-Python fallback
   if the C extension isn't installed.
8. **Pre-aggregation diff.** Optional `--aggregate` step that runs
   `ipaddress.collapse_addresses` on each side before comparing. Surfaces
   the *semantic* diff: A having `10.0.0.0/24 + 10.0.1.0/24` and B having
   `10.0.0.0/23` would currently show three "overlaps" rows; aggregated,
   it's an exact match.
9. **Coverage analysis.** "X% of A's address space is covered by B" —
   compute the integer-IP coverage ratio per side. Useful for migration
   audits where you want to know how complete the new side is.
10. **HTML report.** A self-contained, sortable HTML report alongside the
    Excel output. Way easier to share via Slack or paste into a Jira ticket
    than an `.xlsx`.
11. **Containment hierarchy view.** Tree view (parent → child) of supernet/
    subnet relationships per side. Helps spot accidental summarisation
    differences.
12. **Multi-source comparison.** `--file C.txt --file D.txt ...` with an
    N-way diff matrix instead of just A-vs-B. The current data structures
    almost support this already.

## Robustness / quality

13. **Tests beyond the smoke suite.** Property-based tests with `hypothesis`
    (random networks, random overlap relationships) for `overlap_relation`
    and `overlaps_any`. The current 16 tests are happy-path only.
14. **More vendor variants.** NX-OS sometimes wraps onto multiple lines per
    route in `show ip route detail`; ASA/FTD output is similar to IOS but
    not identical; SR Linux and Arista EOS are also worth covering. Add
    fixtures + parsers as users request them.
15. **Proper logging of dropped lines.** When the parser skips a line in a
    vendor output, log it at DEBUG level so users running with `-v` can see
    what was ignored. Today the parsers silently skip continuation lines
    — fine until someone hits an edge case the tests don't cover.
16. **Type-check + lint config.** `mypy` is happy with the codebase as-is;
    locking that in via a `pyproject.toml` config plus a `ruff` ruleset
    would prevent regressions. Five-minute job.
17. **Streaming for huge files.** `_read_text` reads up to 50 MB into RAM.
    A full Internet table dump can be larger; switch to line-by-line
    iteration for the vendor parsers.

## "Only if someone asks" features

18. **Capture next-hop / protocol metadata.** You said prefix-only is fine
    for now, but the architecture leaves room for a future `--with-metadata`
    mode that surfaces "same prefix, different next-hop" rows. Most useful
    during an active migration when you want to know if traffic actually
    *reroutes* or just gets a duplicate entry.
19. **Direct device fetch.** Instead of pasting CLI output into a file,
    accept `--source ssh://user@router` and run the right `show` command
    via Netmiko / Scrapli. Big quality-of-life jump but adds a network
    dependency and a credential surface.
20. **Web UI.** Drag-and-drop two files, get the report in the browser.
    Nice demo but probably not worth the maintenance burden.
