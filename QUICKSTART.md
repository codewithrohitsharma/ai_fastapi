# Quick Start Guide

Get the Product Spreadsheet Mapper running in minutes.

## 1. Install Dependencies

```bash
# Navigate to project directory
cd c:\phython\ai_fastapi

# Activate virtual environment (if using one)
venv\Scripts\activate

# Install requirements
pip install -r requirements.txt
```

## 2. (Optional) Configure OpenAI API

If you want to use OpenAI for intelligent column mapping:

```bash
# Copy the example environment file
copy .env.example .env

# Edit .env and add your OpenAI API key
# OPENAI_API_KEY=sk-...
```

**Note:** Without OpenAI key, the service will use intelligent heuristics (still very good for most cases).

## 3. Start the Server

```bash
# Run the application
python main.py
```

You should see output like:
```
INFO:     Uvicorn running on http://0.0.0.0:8000
```

## 4. Test the API

In another terminal/PowerShell window:

```bash
# Quick test with your example file
curl -F "file=@Zwijger 21052026 CS en Arcoroc.xlsx" http://localhost:8000/upload -o products_mapped.xlsx
```

Or use Python:

```bash
python test_api.py
```

## 5. View API Documentation

Open your browser to:
- **Interactive Docs**: http://localhost:8000/docs
- **ReDoc**: http://localhost:8000/redoc

## API Example

### Python

```python
import requests

# Upload file and get mapped result
with open('your_file.xlsx', 'rb') as f:
    response = requests.post('http://localhost:8000/upload', files={'file': f})

if response.status_code == 200:
    with open('mapped_output.xlsx', 'wb') as out:
        out.write(response.content)
    print("Success!")
else:
    print(f"Error: {response.text}")
```

### PowerShell

```powershell
$file = "your_file.xlsx"
$response = Invoke-WebRequest -Uri "http://localhost:8000/upload" `
                              -Method Post `
                              -Form @{ file = Get-Item -Path $file }
[System.IO.File]::WriteAllBytes("mapped_output.xlsx", $response.Content)
```

### cURL

```bash
curl -F "file=@your_file.xlsx" http://localhost:8000/upload -o mapped_output.xlsx
```

## Troubleshooting

### "Module not found" error
```bash
pip install -r requirements.txt --upgrade
```

### API won't start
- Check port 8000 is not in use
- Ensure Python 3.10+: `python --version`

### File upload fails
- File must be .xlsx or .csv
- File must have data in first sheet/table
- Check file size is reasonable (< 20MB)

### Want to use different port?
```bash
uvicorn main:app --host 0.0.0.0 --port 5000
```

## Next Steps

- Read [README.md](README.md) for detailed documentation
- Check [docs/PRD.md](docs/PRD.md) for complete requirements
- Review [test_api.py](test_api.py) for test examples

Happy mapping! 🚀
