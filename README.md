# SATUSEHAT Practitioner Lookup

Reads NIKs from `nakes-oratio.xlsx`, searches the SATUSEHAT `Practitioner` API, and saves the results to `practitioner_ihs.csv`.

## Requirements

- [uv](https://docs.astral.sh/uv/) (`brew install uv`)
- SATUSEHAT `client_id` and `client_secret` for the environment you use

## Setup

For a new project:

```bash
uv init satusehat_practitioner
cd satusehat_practitioner
uv python pin 3.12
uv add requests openpyxl python-dotenv
```

If the project already has `pyproject.toml`, run `uv sync` instead.

Create `.env` in the project folder:

```
BASE_URL=https://api-satusehat-stg.dto.kemkes.go.id
CLIENT_ID=your-client-id
CLIENT_SECRET=your-client-secret
```

`BASE_URL` is the host only, without `/fhir-r4/v1` or `/oauth2/v1`.

| Environment | BASE_URL |
|---|---|
| Staging (sandbox, dummy NIKs) | `https://api-satusehat-stg.dto.kemkes.go.id` |
| Production (real data) | `https://api-satusehat.kemkes.go.id` |

## Input

Put `nakes-oratio.xlsx` in the project folder. The script reads the first sheet and needs a `NIK` column. A `Nama` column is optional.

Format the NIK column as **Text** before entering values. Excel keeps only 15 digits of a number, so a 16-digit NIK stored as a number is corrupted and gets skipped.

## Run

```bash
uv run get_practitioner.py
```

## Output

`practitioner_ihs.csv` is overwritten on every run.

| Column | Description |
|---|---|
| `nik` | Practitioner NIK |
| `nama` | Name from Excel, or from the API if Excel has none |
| `ihs_practitioner_id` | SATUSEHAT IHS ID, empty if the lookup failed |
| `keterangan` | Reason for failure, empty on success |

## Troubleshooting

| Problem | Fix |
|---|---|
| `Authentication failed (401)` | Check `BASE_URL` and that the credentials match that environment. Wait 1 minute before retrying. |
| `No 'NIK' column found` | Add a `NIK` header on the first sheet. |
| `not found` | Check the NIK and the environment. |
| `NotOpenSSLWarning` | Use a newer Python: `uv python pin 3.12 && uv sync` |

## Data protection

NIK is personal data. Do not commit or share these files without authorization. Add to `.gitignore`:

```
.env
.venv/
*.xlsx
*.csv
```