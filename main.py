import os
import json
import re
import pandas as pd
from io import BytesIO
from html.parser import HTMLParser
from typing import Optional, Dict, List
from urllib.parse import unquote, urljoin, urlparse
from fastapi import FastAPI, UploadFile, File, HTTPException, Query
from fastapi.responses import StreamingResponse
from dotenv import load_dotenv
from openai import OpenAI
from fuzzywuzzy import fuzz
import logging

# Load environment variables
load_dotenv()

# Setup logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Target schema columns (final Excel)
TARGET_COLUMNS = [
    "nummer product (SKU)",
    "naam product",
    "omschrijving product",
    "verkoopprijs",
    "link artikel",
    "link afbeelding",
    "btw klasse",
    "categorie naam",
    "sub_cat",
    "sub_sub_cat",
    "Categories",
]

TARGET_COLUMN_MEANINGS = {
    "nummer product (SKU)": "Product Number (SKU)",
    "naam product": "Product Name",
    "omschrijving product": "Product Description",
    "verkoopprijs": "Selling Price",
    "link artikel": "Product Link",
    "link afbeelding": "Image Link",
    "btw klasse": "VAT Class",
    "categorie naam": "Category Name",
    "sub_cat": "Sub Category",
    "sub_sub_cat": "Sub-Sub Category",
    "Categories": "Categories",
}

# Initialize FastAPI app
app = FastAPI(title="Product Spreadsheet Mapper")

# Initialize OpenAI client if API key is available
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
openai_client = OpenAI(api_key=OPENAI_API_KEY) if OPENAI_API_KEY else None
USE_OPENAI_MAPPING = os.getenv("USE_OPENAI_MAPPING", "true").strip().lower() not in {"0", "false", "no"}
WOOCOMMERCE_URL = os.getenv("WOOCOMMERCE_URL", "").rstrip("/")
WOOCOMMERCE_CONSUMER_KEY = os.getenv("WOOCOMMERCE_CONSUMER_KEY")
WOOCOMMERCE_CONSUMER_SECRET = os.getenv("WOOCOMMERCE_CONSUMER_SECRET")
USE_WOOCOMMERCE = os.getenv("USE_WOOCOMMERCE", "false").strip().lower() in {"1", "true", "yes"}
WOOCOMMERCE_TIMEOUT = float(os.getenv("WOOCOMMERCE_TIMEOUT", "10"))
IMAGE_DIRECTORY_URL = os.getenv(
    "IMAGE_DIRECTORY_URL",
    "https://awakeinfotech.info/hodz/wp-content/uploads/2026/excel-images/",
).rstrip("/") + "/"
USE_IMAGE_DIRECTORY = os.getenv("USE_IMAGE_DIRECTORY", "true").strip().lower() in {
    "1", "true", "yes"
}
IMAGE_DIRECTORY_TIMEOUT = float(os.getenv("IMAGE_DIRECTORY_TIMEOUT", "15"))


def get_file_extension(filename: str) -> str:
    """Get file extension from filename."""
    return filename.rsplit(".", 1)[-1].lower() if "." in filename else ""


def read_file_to_dataframe(
    file_content: bytes, filename: str, sheet: Optional[str] = None
) -> pd.DataFrame:
    """Read Excel or CSV file into DataFrame."""
    extension = get_file_extension(filename)
    
    # First, read without header to detect actual header row
    if extension == "xlsx":
        df_raw = pd.read_excel(
            BytesIO(file_content),
            sheet_name=sheet or 0,
            engine="openpyxl",
            header=None
        )
    elif extension == "csv":
        df_raw = pd.read_csv(BytesIO(file_content), header=None)
    else:
        raise ValueError(f"Unsupported file type: {extension}")
    
    # Find the header row - look for a row with mostly non-null string values
    header_row_idx = 0
    for idx in range(min(10, len(df_raw))):  # Check first 10 rows
        row = df_raw.iloc[idx]
        non_null_count = row.notna().sum()
        # If row has many non-null values, it's likely the header
        if non_null_count > len(df_raw.columns) * 0.3:  # At least 30% filled
            header_row_idx = idx
            break
    
    # Now read with correct header row
    if extension == "xlsx":
        df = pd.read_excel(
            BytesIO(file_content),
            sheet_name=sheet or 0,
            engine="openpyxl",
            header=header_row_idx
        )
    elif extension == "csv":
        df = pd.read_csv(BytesIO(file_content), header=header_row_idx)
    
    # Remove rows that are completely empty
    df = df.dropna(how='all')
    
    if df.empty:
        raise ValueError("Input file is empty or has no data rows")
    
    return df


def get_sample_rows(df: pd.DataFrame, num_samples: int = 3) -> List[Dict]:
    """Get sample rows from DataFrame."""
    num_to_sample = min(num_samples, len(df))
    samples = df.head(num_to_sample).to_dict(orient="records")
    return samples


def call_openai_for_mapping(
    input_columns: List[str], sample_rows: List[Dict]
) -> Optional[Dict[str, Optional[str]]]:
    """Call OpenAI to get column mapping."""
    if not openai_client:
        logger.info("OpenAI API key not set, using heuristics only")
        return None

    if not USE_OPENAI_MAPPING:
        logger.info("USE_OPENAI_MAPPING disabled; using heuristics only")
        return None

    prompt = f"""You are a data mapping expert for product spreadsheets.

Your task is to map each target column in the final output to the most appropriate source column in the uploaded spreadsheet.

TARGET COLUMNS WITH THEIR MEANINGS:
{json.dumps(TARGET_COLUMN_MEANINGS, indent=2)}

IMPORTANT MAPPING RULES:
1. Match by semantic meaning, not only by exact header text.
2. If a source column contains values like "Selling Price", "Product Name", "Product Description", "SKU", "Category Name", etc., map it to the matching target column.
3. If a source column is an obvious match for the meaning, choose it even if the wording is slightly different.
4. Use null only when no column in the uploaded spreadsheet matches the target meaning well enough.
5. Examples:
   - If source column says "Selling Price" or "Price" or "Sales Price", map it to "verkoopprijs".
   - If source column says "Product Name" or "Product Title" or "Name", map it to "naam product".
   - If source column says "SKU", "Article Number", or "Product Code", map it to "nummer product (SKU)".
   - If source column says "Description" or "Product Description", map it to "omschrijving product".

TARGET COLUMNS (final structure):
{json.dumps(TARGET_COLUMNS, indent=2)}

INPUT COLUMNS IN THE UPLOADED FILE:
{json.dumps(input_columns, indent=2)}

SAMPLE ROW VALUES:
{json.dumps(sample_rows, indent=2)}

Return ONLY valid JSON in this exact shape:
{json.dumps({col: None for col in TARGET_COLUMNS}, indent=2)}

Do not include markdown fences, comments, or any extra text. Use the real source column names exactly as they appear in the uploaded file."""

    try:
        response = openai_client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.2,
            max_tokens=1000,
        )

        response_text = response.choices[0].message.content
        if response_text is None:
            return None

        response_text = response_text.strip()
        if response_text.startswith("```"):
            response_text = response_text.strip("`")
            if response_text.lower().startswith("json"):
                response_text = response_text[4:]
            response_text = response_text.strip()

        # Extract JSON object if the model included extra text
        match = re.search(r"\{.*\}", response_text, re.DOTALL)
        if match:
            response_text = match.group(0)

        mapping = json.loads(response_text)
        if not isinstance(mapping, dict):
            raise ValueError("OpenAI response is not a JSON object")

        normalized_mapping = {col: mapping.get(col) for col in TARGET_COLUMNS}
        logger.info(f"OpenAI mapping: {normalized_mapping}")
        return normalized_mapping

    except Exception as e:
        logger.error(f"Error calling OpenAI: {e}")
        return None


def normalize_column_name(value: Optional[str]) -> str:
    """Normalize a column name for matching."""
    if value is None:
        return ""
    normalized = str(value).strip().lower()
    normalized = normalized.replace("&", " and ")
    normalized = re.sub(r"[^a-z0-9]+", " ", normalized)
    return " ".join(normalized.split())


def normalize_sku(value: object) -> str:
    """Normalize Excel and string SKU values for external lookups."""
    if value is None or pd.isna(value):
        return ""

    sku = str(value).strip()
    if re.fullmatch(r"\d+\.0+", sku):
        sku = sku.split(".", 1)[0]
    return sku


def select_woocommerce_image(images: List[Dict], sku: str) -> Optional[str]:
    """Select the preferred image whose filename starts with the SKU."""
    normalized_sku = normalize_sku(sku).lower()
    candidates = []

    for image in images or []:
        name = str(image.get("name") or "").strip()
        source = str(image.get("src") or "").strip()
        filename = name.rsplit("/", 1)[-1].lower()
        stem = filename.rsplit(".", 1)[0]
        if normalized_sku and re.match(
            rf"^{re.escape(normalized_sku)}(?:_|-|\.|$)", stem
        ) and source:
            image_number = 999999
            match = re.search(r"_image_(\d+)(?:_|$)", stem)
            if match:
                image_number = int(match.group(1))
            candidates.append((0 if image_number == 1 else 1, image_number, filename, source))

    if not candidates:
        return None

    candidates.sort()
    return candidates[0][3]


def fetch_woocommerce_image_links(skus: List[object]) -> Dict[str, str]:
    """Fetch one preferred product image URL per unique SKU."""
    if not (
        USE_WOOCOMMERCE
        and WOOCOMMERCE_URL
        and WOOCOMMERCE_CONSUMER_KEY
        and WOOCOMMERCE_CONSUMER_SECRET
    ):
        logger.info("WooCommerce enrichment is disabled or not configured")
        return {}

    import httpx

    image_links = {}
    unique_skus = list(dict.fromkeys(normalize_sku(value) for value in skus))
    unique_skus = [sku for sku in unique_skus if sku]
    endpoint = f"{WOOCOMMERCE_URL}/wp-json/wc/v3/products"

    try:
        with httpx.Client(
            auth=(WOOCOMMERCE_CONSUMER_KEY, WOOCOMMERCE_CONSUMER_SECRET),
            timeout=WOOCOMMERCE_TIMEOUT,
        ) as client:
            for sku in unique_skus:
                try:
                    response = client.get(endpoint, params={"sku": sku, "per_page": 100})
                    response.raise_for_status()
                    products = response.json()
                except httpx.HTTPError as exc:
                    logger.error("WooCommerce lookup failed for SKU %s: %s", sku, exc)
                    continue
                except (TypeError, ValueError) as exc:
                    logger.error("Invalid WooCommerce response for SKU %s: %s", sku, exc)
                    continue

                if not isinstance(products, list):
                    logger.warning("WooCommerce returned invalid product data for SKU %s", sku)
                    continue

                images = []
                for product in products:
                    if isinstance(product, dict):
                        images.extend(product.get("images") or [])

                selected_image = select_woocommerce_image(images, sku)
                if selected_image:
                    image_links[sku] = selected_image
    except httpx.HTTPError as exc:
        logger.error("WooCommerce client setup failed: %s", exc)

    return image_links


class ImageDirectoryParser(HTMLParser):
    """Collect image links from an Apache directory listing."""

    def __init__(self) -> None:
        super().__init__()
        self.links: List[str] = []

    def handle_starttag(self, tag: str, attrs: List[tuple]) -> None:
        if tag.lower() != "a":
            return
        href = dict(attrs).get("href")
        if href:
            self.links.append(href)


def fetch_image_directory_links(skus: List[object]) -> Dict[str, str]:
    """Fetch public image links whose filename stem exactly equals a SKU."""
    if not USE_IMAGE_DIRECTORY or not IMAGE_DIRECTORY_URL:
        return {}

    import httpx

    requested_skus = {
        normalize_sku(value).lower(): normalize_sku(value)
        for value in skus
        if normalize_sku(value)
    }
    if not requested_skus:
        return {}

    try:
        with httpx.Client(timeout=IMAGE_DIRECTORY_TIMEOUT, follow_redirects=True) as client:
            response = client.get(IMAGE_DIRECTORY_URL)
            response.raise_for_status()
    except httpx.HTTPError as exc:
        logger.error("Image directory lookup failed: %s", exc)
        return {}

    parser = ImageDirectoryParser()
    parser.feed(response.text)
    matches: Dict[str, List[tuple]] = {}
    image_extensions = {".jpg", ".jpeg", ".png", ".webp", ".gif"}

    for href in parser.links:
        parsed_path = urlparse(href).path
        filename = unquote(parsed_path.rsplit("/", 1)[-1])
        extension = os.path.splitext(filename)[1].lower()
        if not filename or extension not in image_extensions:
            continue

        stem = os.path.splitext(filename)[0]
        normalized_stem = stem.lower()
        if normalized_stem in requested_skus:
            matches.setdefault(normalized_stem, []).append((filename, href))

    image_links = {}
    for normalized_sku, files in matches.items():
        files.sort(key=lambda item: (item[0].lower() != item[0], item[0].lower()))
        image_links[requested_skus[normalized_sku]] = urljoin(IMAGE_DIRECTORY_URL, files[0][1])

    logger.info("Matched %d of %d requested SKU images", len(image_links), len(requested_skus))
    return image_links


def enrich_image_links(result_df: pd.DataFrame) -> pd.DataFrame:
    """Populate link artikel using the public SKU image directory."""
    if "nummer product (SKU)" not in result_df.columns:
        return result_df

    if not USE_IMAGE_DIRECTORY or not IMAGE_DIRECTORY_URL:
        return result_df

    image_links = fetch_image_directory_links(
        result_df["nummer product (SKU)"].tolist()
    )
    result_df["link artikel"] = [
        image_links.get(normalize_sku(sku)) for sku in result_df["nummer product (SKU)"]
    ]
    return result_df


def heuristic_mapping(input_columns: List[str]) -> Dict[str, Optional[str]]:
    """Apply heuristic rules to map columns."""
    mapping = {col: None for col in TARGET_COLUMNS}

    synonyms = {
        "nummer product (SKU)": [
            "sku", "product sku", "artikelcode", "artikel code", "artikelnummer", "artikel nummer",
            "artikelnr", "article code", "article number", "product code", "product number",
            "item code", "code", "art code", "article id"
        ],
        "naam product": [
            "naam product", "productnaam", "product name", "naam", "name", "artikelnaam",
            "product title", "title", "titel"
        ],
        "omschrijving product": [
            "omschrijving product", "productomschrijving", "description", "product description",
            "omschrijving", "beschrijving", "art description", "artikelomschrijving", "details"
        ],
        "verkoopprijs": [
            "verkoopprijs", "selling price", "retail price", "price", "prijs", "retail price incl vat",
            "sale price", "unit price", "inkoopprijs", "purchase price"
        ],
        "link artikel": [
            "link artikel", "article link", "url artikel", "product url", "link", "product link",
            "artikel link", "url", "webshop link"
        ],
        "link afbeelding": [
            "link afbeelding", "image link", "url afbeelding", "image url", "foto", "image",
            "product image", "afbeelding link", "artikel afbeelding"
        ],
        "btw klasse": [
            "btw", "vat", "tax class", "btw klasse", "tax", "vat class", "btw code"
        ],
        "categorie naam": [
            "categorie", "category", "categorie naam", "category name", "cat", "cat name",
            "category title", "product category"
        ],
        "sub_cat": [
            "sub category", "subcategory", "sub cat", "sub_cat", "subcategorie", "sub category name"
        ],
        "sub_sub_cat": [
            "sub sub category", "subsubcategory", "sub sub_cat", "sub_sub_cat", "sub_subcategory",
            "sub sub categorie"
        ],
        "Categories": [
            "categories", "category list", "cats", "categorieen", "category groups", "all categories"
        ],
    }

    input_cols_lower = {normalize_column_name(col): col for col in input_columns}

    for target, syns in synonyms.items():
        if mapping[target] is not None:
            continue

        best_match = None
        best_score = 0

        for syn in syns:
            syn_norm = normalize_column_name(syn)

            # Exact normalized match, covering: "artikelcode" vs "ARTIKELCODE"
            if syn_norm in input_cols_lower:
                mapping[target] = input_cols_lower[syn_norm]
                best_match = None
                break

            for input_col in input_columns:
                input_norm = normalize_column_name(input_col)
                if not input_norm:
                    continue

                score = max(
                    fuzz.ratio(syn_norm, input_norm),
                    fuzz.token_sort_ratio(syn_norm, input_norm),
                )

                if score > best_score and score >= 75:
                    best_score = score
                    best_match = input_col

        if best_match and not mapping[target]:
            mapping[target] = best_match

    # Special cleanup for common Dutch supplier columns.
    if not mapping["nummer product (SKU)"]:
        for candidate in input_columns:
            normalized = normalize_column_name(candidate)
            if normalized in {"artikelcode", "art code", "product code", "code", "artikelnummer", "artikel nr"}:
                mapping["nummer product (SKU)"] = candidate
                break

    if not mapping["naam product"] and not mapping["omschrijving product"]:
        for candidate in input_columns:
            normalized = normalize_column_name(candidate)
            if normalized in {"omschrijving", "beschrijving", "productomschrijving", "article description", "description"}:
                mapping["naam product"] = candidate
                break

    logger.info(f"Heuristic mapping: {mapping}")
    return mapping


def apply_mapping(
    df: pd.DataFrame, mapping: Dict[str, Optional[str]]
) -> pd.DataFrame:
    """Apply column mapping to DataFrame."""
    result_data = {}
    
    for target_col, source_col in mapping.items():
        if source_col and source_col in df.columns:
            result_data[target_col] = df[source_col].values
        else:
            # Create empty column if no source found
            result_data[target_col] = [None] * len(df)
    
    result_df = pd.DataFrame(result_data)
    # Ensure column order matches TARGET_COLUMNS
    result_df = result_df[TARGET_COLUMNS]
    
    return result_df


def dataframe_to_excel_bytes(df: pd.DataFrame) -> bytes:
    """Convert DataFrame to Excel bytes."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Products", index=False)

        worksheet = writer.sheets["Products"]
        hyperlink_columns = {"link artikel", "link afbeelding"}
        for column_index, column_name in enumerate(df.columns, start=1):
            if column_name not in hyperlink_columns:
                continue
            for row_index in range(2, len(df) + 2):
                cell = worksheet.cell(row=row_index, column=column_index)
                if cell.value:
                    cell.hyperlink = str(cell.value)
                    cell.style = "Hyperlink"
    
    output.seek(0)
    return output.getvalue()


@app.post("/upload")
async def upload_product_spreadsheet(
    file: UploadFile = File(...),
    sheet: Optional[str] = Query(None, description="Sheet name or index for Excel files"),
):
    """
    Upload a product spreadsheet and return normalized Excel with mapped columns.
    
    - **file**: Excel (.xlsx) or CSV (.csv) file
    - **sheet**: Optional sheet name/index for Excel files (default: first sheet)
    """
    try:
        # Validate file
        if not file.filename:
            raise HTTPException(status_code=400, detail="No filename provided")
        
        extension = get_file_extension(file.filename)
        if extension not in ("xlsx", "csv"):
            raise HTTPException(
                status_code=400,
                detail=f"Unsupported file type: {extension}. Use .xlsx or .csv"
            )
        
        # Read file content
        file_content = await file.read()
        if not file_content:
            raise HTTPException(status_code=400, detail="File is empty")
        
        # Read file into DataFrame
        try:
            df = read_file_to_dataframe(file_content, file.filename, sheet)
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Error reading file: {str(e)}")
        
        # Get input column names and sample rows
        input_columns = df.columns.tolist()
        sample_rows = get_sample_rows(df, num_samples=3)
        
        logger.info(f"Input columns: {input_columns}")
        logger.info(f"Number of rows: {len(df)}")
        
        # Prefer the OpenAI mapping when the API is configured.
        mapping = None
        if USE_OPENAI_MAPPING and openai_client:
            mapping = call_openai_for_mapping(input_columns, sample_rows)
            logger.info("Using OpenAI mapping path")

        if not mapping:
            mapping = heuristic_mapping(input_columns)
        else:
            # Fill in any missing mappings with heuristics as a safety net
            heuristic_backup = heuristic_mapping(input_columns)
            for target_col, source_col in heuristic_backup.items():
                if target_col not in mapping or mapping[target_col] is None:
                    mapping[target_col] = source_col
        
        # Apply mapping to DataFrame
        try:
            result_df = apply_mapping(df, mapping)
            result_df = enrich_image_links(result_df)
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Error applying mapping: {str(e)}")
        
        # Convert DataFrame to Excel bytes
        try:
            excel_bytes = dataframe_to_excel_bytes(result_df)
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Error generating Excel: {str(e)}")
        
        # Return as streaming response
        return StreamingResponse(
            iter([excel_bytes]),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": 'attachment; filename="products_mapped.xlsx"'},
        )
    
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Unexpected error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Internal server error: {str(e)}")


@app.get("/")
def root():
    """Root endpoint with API info."""
    return {
        "name": "Product Spreadsheet Mapper",
        "description": "Upload a product spreadsheet and get normalized Excel with mapped columns",
        "endpoints": {
            "POST /upload": "Upload and map product spreadsheet"
        },
        "target_columns": TARGET_COLUMNS,
    }


@app.get("/health")
def health():
    """Health check endpoint."""
    return {"status": "ok", "openai_available": bool(openai_client)}


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
