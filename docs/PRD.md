# Product Requirements Document (PRD)

## Title
FastAPI endpoint: Upload product spreadsheet, map columns via OpenAI, return normalized Excel

## Summary
Provide a single POST endpoint `/upload` that accepts an uploaded product spreadsheet (Excel `.xlsx`). The endpoint will map the unknown input columns to a fixed target schema using OpenAI (with a heuristic fallback), transform all rows to the target schema using `pandas`, and return a downloadable `.xlsx` containing the mapped products.

## Target columns (final Excel)
- nummer product (SKU)
- naam product
- omschrijving product
- verkoopprijs
- link artikel
- link afbeelding
- btw klasse
- categorie naam
- sub_cat
- sub_sub_cat
- Categories

## Supported input
- Primary: `.xlsx` (first sheet) and `.csv` (first table/sheet). The endpoint will detect file type and use `pandas.read_excel` or `pandas.read_csv` accordingly.

## High-level flow
1. Receive uploaded file via multipart form POST to `/upload` (field name: `file`).
2. Detect file type and read into a `pandas.DataFrame` using `openpyxl` engine for `.xlsx` or `pandas.read_csv()` for `.csv`.
3. Extract input column names and up to 3 sample rows.
4. Call OpenAI API (if `OPENAI_API_KEY` is set) with a prompt that lists target columns, input columns, and sample rows; ask for a JSON mapping from target column -> source column name or `null`.
5. Parse OpenAI response. If mapping is missing or `null` for any target, apply local heuristics/fuzzy matching to determine mapping.
6. Create a new DataFrame with the exact target column order and copy/transform values from the source columns. Preserve one row per input row.
7. Write the resulting DataFrame to an in-memory `.xlsx` file and return as a streaming response with `Content-Disposition: attachment; filename="products_mapped.xlsx"`.

## Endpoint spec
- POST `/upload`
  - Request: multipart form with file field `file` (Excel `.xlsx` or CSV `.csv`). Optional: `sheet` parameter to select sheet name/index for Excel files.
  - Response: `200 OK` with file bytes and `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet` content type.
  - Errors: `400` for invalid file or empty sheet, `500` for internal errors, `502` for OpenAI errors (if using OpenAI).

## OpenAI usage
- Environment variable: `OPENAI_API_KEY` (required to enable OpenAI mapping). If missing, the service uses heuristics only.
- Prompt shape: include the target column list, the list of input column names, and up to 3 sample rows as JSON or tabular text. Request a JSON-only response mapping each target to one source column or `null`.
- Security: do not log full file contents or API key. Only send minimal sample rows and column names to OpenAI.

## Heuristic fallback rules
- Case-insensitive substring matching ("sku", "artikelnummer" → `nummer product (SKU)`).
- Fuzzy matching (Levenshtein / ratio) for close names.
- Type-based checks: numeric columns likely `verkoopprijs`; URL pattern → `link artikel`/`link afbeelding`.
- Accept multiple synonyms for common fields (`prijs`, `price` → `verkoopprijs`).

## Non-functional requirements
- Do not persist uploaded files to disk by default; process in memory.
- Support files up to a moderate size (e.g., 10–20 MB); return 413 for larger uploads if needed.
- Keep latency reasonable; OpenAI calls may add latency.

## Example `curl` usage
```bash
curl -F "file=@Zwijger\ 21052026\ CS\ en\ Arcoroc.xlsx" http://localhost:8000/upload -o products_mapped.xlsx
```

## Example Python usage
```python
import requests
with open('Zwijger 21052026 CS en Arcoroc.xlsx','rb') as f:
    r = requests.post('http://localhost:8000/upload', files={'file': f})
    open('products_mapped.xlsx','wb').write(r.content)
```

## Environment & dependencies
- Python 3.10+
- fastapi
- uvicorn
- pandas
- openpyxl
- python-multipart
- openai (optional; only if using OpenAI mapping)

## Next steps
- Scaffold `main.py` with `/upload` endpoint and basic pandas processing.
- Implement OpenAI prompt and parsing logic, with heuristics fallback.
- Add tests and update `README.md` with run instructions.

---

Created: 2026-08-18
