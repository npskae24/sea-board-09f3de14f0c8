# Sea board — sea.feilogistics.app

Public, read-only GitHub Pages board for FEI Logistics sea shipments (export and import). The generator lives in this repo. The live site stays on GitHub Pages.

The custom domain is `sea.feilogistics.app` via the `CNAME` file. DNS for that host and the GitHub Pages custom-domain setting are configured separately.

## Daily build

From the repository root, with the ledger workbook and a private config file that stays **outside** this repo:

```bash
git pull
python3 tools/build_board.py LEDGER.xlsx --private-config /path/outside/repo.json
git add -A
git commit -m "Sea board daily rebuild"
git push
```

Python 3.11+ and `openpyxl` are required (`pip install openpyxl`). The builder writes `index.html` (and keeps `CNAME` / `.nojekyll`) in the repo root unless `--out` is set.

Empty or missing `Sea export` / `Sea import` sheets render a short empty state. `Departed (last 7 days)` and `Arrived (last 7 days)` appear as collapsed sub-lists when those sheets have rows. `Removed per K` and `Notes` are never published.

## Private config

`--private-config` must point at a JSON file outside the repository. Commit only the fake example at `examples/private-config.example.json`.

```json
{
  "denylist": [
    "example customer",
    "example person"
  ],
  "rewrites": [
    {
      "find": "ExamplePerson",
      "replace": "CoLoaderX"
    }
  ]
}
```

- `denylist`: customer and person names. Any clause that contains a listed name is dropped.
- `rewrites`: whole-word replacements applied before the denylist (for example a co-loader label).

The public page never shows customer names, person names, emails, prices, PO numbers, booking numbers, B/L numbers, or container numbers. Those ledger columns are not read. Free-text cells are also scrubbed for `@`, price patterns, 4-letter + 7-digit container IDs, and booking / B/L shaped tokens. Yellow highlighting means a value is unknown or unverified.

## Tests

```bash
python3 tests/test_build_board.py
```

The test builds a site from fake ledger rows and checks that both Export and Import render, and that denylisted names, `@`, prices, and container / booking / B/L tokens do not appear.
