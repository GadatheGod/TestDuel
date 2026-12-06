<div align="center">
<img src="assets/banner.svg" alt="TestDuel — XML vs XLSX facing off with clash sparks and a diff counter" width="100%"/>
</div>

# TestDuel

**See what broke between two test runs.**

TestDuel compares two JUnit XML reports and shows new failures, recovered tests, slower passing tests, and added or removed tests. JUnit comparison runs locally on Python 3.10+ with zero dependencies.

## Try it

From the repository root, run:

```sh
python3 testduel.py examples/before.xml examples/after.xml
```

```text
BROKE    checkout::test_apply_coupon  (passed -> failure)
FIXED    checkout::test_charge_card  (failure -> passed)
SLOWER   checkout::test_create_order  (0.200s -> 0.840s (+0.640s))
REMOVED  checkout::test_legacy_receipt  (passed)
ADDED    checkout::test_refund_order  (passed)
4 -> 4 tests | 1 added, 1 broke, 1 fixed, 1 removed, 1 slower
```

## Compare your own reports

Generate JUnit XML in your test runner, then pass the baseline report first and the current report second. For example, pytest accepts `--junitxml=current.xml`.

```sh
python3 testduel.py baseline.xml current.xml --fail-on-regression
```

- `--fail-on-regression` exits 1 when a previously passing or skipped test fails or errors, or when an added test fails or errors. Invalid input exits 2.
- A passing test is marked slower when it takes at least 0.1 seconds longer and at least 1.5 times as long. Set `--min-increase` and `--ratio` to tune both thresholds.
- Test identity uses the class and test name. If the class is missing, TestDuel uses the enclosing suite names. Reports with duplicate identities produce an error.

## Compare Excel workbooks

```sh
python3 -m pip install "openpyxl>=3.1,<4"
python3 testduel.py baseline.xlsx current.xlsx
```

TestDuel matches worksheets by name and compares cell values and formulas by Excel address. It reports added and removed worksheets by name. Worksheet order, formatting, charts, and cached formula results are ignored. Formula expressions are compared as saved. A valid comparison exits 0 even when differences are found. Invalid input or a missing XLSX dependency exits 2.

## License

MIT
