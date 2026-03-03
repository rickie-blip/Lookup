"""Application configuration constants."""

from pathlib import Path

WIKIMEDIA_API_URL = "https://commons.wikimedia.org/w/api.php"
OPENVERSE_API_URL = "https://api.openverse.org/v1/images/"
HTTP_USER_AGENT = "LookupImageEnricher/1.0 (contact: local-script)"
IMAGE_COLUMNS = ["Image 1", "Image 2", "Image 3", "Image 4"]
NO_IMAGE_FOUND = "No Image Found"
REQUEST_TIMEOUT_SECONDS = 15
RATE_LIMIT_SECONDS = 0.25
LOOKUP_COLUMN_CANDIDATES = [
    "Item Name",
    "Title",
    "item name",
    "Product Name",
    "Name",
    "Handle",
    "SKU",
    "ARTICLE NO",
    "UNIVERSE",
]
DEFAULT_OUTPUT_SUFFIX = "_with_images"
OUTPUT_SHEET_SUFFIX = "_with_images"
SAVE_EVERY_N_ROWS = 1

# Optional fallback when output is not derived from selected input file.
FALLBACK_OUTPUT_FILE = Path("products_with_images.xlsx")
