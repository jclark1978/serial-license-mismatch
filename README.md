# serial-license-mismatch

An agent skill (Claude, FortiAgent, or any agent that can run Python). It reads a Fortinet asset/products export and builds an **Asset Summary** sheet:

1. **Asset Report**: one row per serial, with its common expiration date and quarter
2. **Asset Count**: count per model, with End of Order, Last Service Extension and End of Support dates from Fortinet's lifecycle feed
3. **Renewal Schedule**: serial count per quarter
4. **Licenses Expiring Off-Cycle**: licenses whose expiration differs from the rest of their serial

## Requirements
- Python 3.8+
- `openpyxl` (`pip install openpyxl`)
- Optional outbound HTTPS to `raw.githubusercontent.com`, for lifecycle dates

## Run it
```
python3 scripts/slm.py "Products_12_2_2026.xlsx" --customer "Acme Corp" --out-dir out
```
Output: `out/Acme Corp-Products_12_02_2026.xlsx`. stdout is one JSON object with counts only, so it is safe to hand back to a model. See `SKILL.md` for the agent workflow and exit codes.

| Option | Use |
|---|---|
| `--serial-only` | Continue with an export that has no per-license rows (Tables 1 to 3 only) |
| `--replace` | Replace an existing Asset Summary sheet |
| `--lifecycle-csv PATH` | Use a local copy of `fortinet-eol/data/hardware/all.csv` (offline) |
| `--no-lifecycle` | Skip lifecycle dates |

## Data handling
Customer exports contain serial numbers. The script processes them locally, wherever it runs. It sends no customer data over the network; the only request is a GET of a public CSV. **Do not commit customer files.** `.gitignore` blocks `*.xlsx`, `*.xls` and `*.csv`.

## Package
`./package.sh` builds `dist/serial-license-mismatch.tgz` (SKILL.md, README, scripts, tests) for platforms that import a skill as one archive.

## Test
```
python3 tests/make_fixture.py /tmp/fx
python3 scripts/slm.py /tmp/fx/fixture_full_products_1_5_2026.xlsx --customer Test --out-dir /tmp/fx --no-lifecycle
```
The fixtures use synthetic serials only.

## Rollback
`legacy/SKILL.v1.md` is the original instruction-only version of the skill. In it, the agent wrote its own code on every run. The real-customer example section was removed. To revert, restore it as the skill's SKILL.md.
