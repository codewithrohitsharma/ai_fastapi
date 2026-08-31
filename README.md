# Product Spreadsheet Mapper

A FastAPI service that maps unknown product spreadsheet columns to a fixed target schema using OpenAI (with intelligent heuristic fallback).

## Features

- **Upload Support**: Accept Excel (`.xlsx`) and CSV (`.csv`) files
- **Smart Column Mapping**: Uses OpenAI to intelligently map columns, with fallback to fuzzy matching heuristics
- **Normalized Output**: Returns a properly formatted Excel file with mapped columns
- **In-Memory Processing**: No files persisted to disk
- **Comprehensive Error Handling**: Detailed error messages and proper HTTP status codes

## Target Schema

The output Excel file will contain these columns in this exact order:

1. nummer product (SKU)
2. naam product
3. omschrijving product
4. verkoopprijs
5. link artikel
6. link afbeelding
7. btw klasse
8. categorie naam
9. sub_cat
10. sub_sub_cat
11. Categories

## Installation

### Prerequisites
- Python 3.10 or higher
- pip

### Setup

1. **Clone/navigate to the project directory:**
   ```bash
   cd c:\phython\ai_fastapi
   ```

2. **Activate virtual environment (if using one):**
   ```bash
   # Windows
   venv\Scripts\activate
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Configure environment (optional):**
   ```bash
   # Copy example file
   cp .env.example .env
   
   # Edit .env and add your OpenAI API key (optional)
   # If not set, the service will use heuristics only
   ```

## Running the Application

### Development Server

```bash
python main.py
```

Or with uvicorn directly:

```bash
uvicorn main:app --reload --host 0.0.0.0 --port 8000
```

The API will be available at: `http://localhost:8000`

### API Documentation

Once running, visit:
- Interactive docs: `http://localhost:8000/docs`
- ReDoc: `http://localhost:8000/redoc`

## Usage

### Using Python

```python
import requests

with open('Zwijger 21052026 CS en Arcoroc.xlsx', 'rb') as f:
    response = requests.post('http://localhost:8000/upload', files={'file': f})
    
    if response.status_code == 200:
        with open('products_mapped.xlsx', 'wb') as out:
            out.write(response.content)
        print("Mapped file saved as products_mapped.xlsx")
    else:
        print(f"Error: {response.text}")
```

### Using cURL

```bash
curl -F "file=@Zwijger 21052026 CS en Arcoroc.xlsx" \
     http://localhost:8000/upload \
     -o products_mapped.xlsx
```

### Using PowerShell

```powershell
$file = "Zwijger 21052026 CS en Arcoroc.xlsx"
$uri = "http://localhost:8000/upload"
$response = Invoke-WebRequest -Uri $uri -Method Post -Form @{ file = Get-Item -Path $file }
[System.IO.File]::WriteAllBytes("products_mapped.xlsx", $response.Content)
```

## API Endpoints

### POST /upload

**Description:** Upload a product spreadsheet and get normalized Excel with mapped columns.

**Parameters:**
- `file` (form-data, required): Excel (.xlsx) or CSV (.csv) file
- `sheet` (query string, optional): Sheet name or index for Excel files (default: first sheet)

**Response:**
- **200 OK**: Excel file with mapped columns
  - Content-Type: `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
  - Content-Disposition: `attachment; filename="products_mapped.xlsx"`

**Errors:**
- **400 Bad Request**: Invalid file or empty sheet
- **500 Internal Server Error**: Processing error
- **502 Bad Gateway**: OpenAI API error (if using OpenAI)

### GET /

**Description:** API information and available endpoints.

**Response:** JSON with API details and target columns

### GET /health

**Description:** Health check endpoint.

**Response:** JSON with service status and OpenAI availability

## Column Mapping Logic

### OpenAI Mapping (if API key provided)

1. Sends target columns, input columns, and sample rows to OpenAI
2. Requests JSON mapping for intelligent matching
3. Falls back to heuristics for unmapped columns

### Heuristic Mapping (automatic fallback)

Uses multiple strategies to map columns:

1. **Exact Case-Insensitive Match**: Checks for exact column names
2. **Synonym Matching**: Common synonyms for each target column
3. **Fuzzy Matching**: Levenshtein distance matching with 70% threshold
4. **Type-based Detection** (future enhancement): Numeric → price, URL pattern → links

**Example Mappings:**
- "sku", "artikelnummer", "article number" → `nummer product (SKU)`
- "prijs", "price", "selling price" → `verkoopprijs`
- "link artikel", "product url" → `link artikel`

## Configuration

### Environment Variables

- `OPENAI_API_KEY`: OpenAI API key (optional)
  - If not set: Service uses heuristics only
  - If set: Uses OpenAI for intelligent mapping with heuristic fallback
- `USE_WOOCOMMERCE`: Set to `true` to populate `link afbeelding` from WooCommerce (default: `false`)
- `WOOCOMMERCE_URL`: Base URL of the WooCommerce site, for example `https://shop.example.com`
- `WOOCOMMERCE_CONSUMER_KEY`: WooCommerce REST API consumer key
- `WOOCOMMERCE_CONSUMER_SECRET`: WooCommerce REST API consumer secret
- `WOOCOMMERCE_TIMEOUT`: WooCommerce request timeout in seconds (default: `10`)

### WooCommerce Image Enrichment

When enabled, the upload endpoint looks up each mapped `nummer product (SKU)` through
the WooCommerce REST API. It checks product image names beginning with the SKU, such
as `9203_image_1.jpg`, and writes the selected image URL to `link afbeelding`.

The `_image_1` image is preferred. If it is unavailable, the lowest numbered matching
image is selected. Missing products and images leave the output cell blank and do not
fail the complete upload. WooCommerce credentials must be stored in `.env` or the
process environment and are never written to logs.

## Development

### Adding New Features

1. Update the target columns in `TARGET_COLUMNS`
2. Add corresponding synonyms in `heuristic_mapping()`
3. Extend the OpenAI prompt if needed
4. Test with sample files

### Running Tests

Create a test file or use the provided example:

```bash
python -c "
import requests
import os

files = {'file': open('Zwijger 21052026 CS en Arcoroc.xlsx', 'rb')}
response = requests.post('http://localhost:8000/upload', files=files)
print(f'Status: {response.status_code}')
print(f'Headers: {response.headers}')
"
```

## Troubleshooting

### Module Not Found Errors

```bash
pip install -r requirements.txt --upgrade
```

### OpenAI Errors

- Check that `OPENAI_API_KEY` is set correctly in `.env`
- Verify API key has proper permissions
- Service will continue with heuristics if OpenAI fails

### File Upload Issues

- Maximum recommended file size: 10-20 MB
- Ensure file has data in the first sheet/table
- Check file format is `.xlsx` or `.csv`

## Performance

- **Small files** (< 1 MB): < 1 second (without OpenAI)
- **Medium files** (1-10 MB): 1-3 seconds (without OpenAI)
- **With OpenAI**: Add 2-5 seconds depending on API latency

## Security

- No files are persisted to disk
- Only minimal sample data (3 rows) sent to OpenAI
- Column names and sample data only (no sensitive processing)
- API key not logged

## License

Proprietary

## Support

For issues or feature requests, contact the development team.

---

**Created:** 2026-08-18  
**Last Updated:** 2026-08-18
