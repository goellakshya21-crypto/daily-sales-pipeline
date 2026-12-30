"""Paths and settings, all in one place."""
import os
import tempfile
from pathlib import Path

from dotenv import load_dotenv

HOME = Path(os.getenv("PIPELINE_HOME") or Path(__file__).resolve().parent)  # The tests use a temporary folder
load_dotenv(HOME / ".env")

RECEIVED_DIR = HOME / "daily_received"
MASTER_FILE = HOME / "consolidated" / "Sales_Master.xlsx"
DASHBOARD_FILE = HOME / "dashboard" / "data" / "Sales_Data.xlsx"  # Copy of the master, so cleaning works while the master is open
CLEAN_FILE = HOME / "dashboard" / "data" / "Sales_Clean.xlsx"  # Read by Power BI
VIEW_FILE = HOME / "analysis" / "Sales_Clean.xlsx"  # The same file, for people to open
BACKUP_DIR = HOME / "backups"
DATABASE_FILE = HOME / "processing_history.db"
LOG_FILE = HOME / "logs" / "automation.log"
LOCK_FILE = Path(tempfile.gettempdir()) / "daily_sales_pipeline.lock"

MASTER_SHEET = "Consolidated Data"
SOURCE_COLUMN = "Source File Name"
DATE_COLUMN = "Report_Date"
MAX_ROWS = 1_048_576  # The most rows one Excel sheet can hold
KEEP_BACKUPS = 10

# The mailbox. The sign-in details come from .env and are never written in code.
TARGET_SUBJECT = os.getenv("TARGET_SUBJECT", "Daily sales report")
LOOKBACK_DAYS = 14  # A missed run is recovered by the next one
SIGN_IN = {name: os.getenv(name) for name in ("TENANT_ID", "CLIENT_ID", "CERT_THUMBPRINT", "CERT_PATH", "CERT_PASSWORD", "MAILBOX_EMAIL")}

MAX_TRIES, RETRY_WAIT = 5, 60  # Seconds

# The report stores figures as text, which SUM and pivot tables in Excel skip.
# Named one by one, because codes that look like numbers have to stay text.
NUMBER_COLUMNS = {
    "Presales_Reps", "Presales_Reps_In", "Vans", "Vans_In", "Total_Outlets", "Planned_Outlets", "Unplanned_Outlets",
    "Plan_Done_%", "Mapped_Outlets", "Mapped_%", "Visits", "Planned_Visits", "Unplanned_Visits", "Sales_Calls",
    "Cases_Per_Sale", "Minutes", "Order_Cases", "Invoice_Cases", "Counter_Cases", "Retailer_Cases", "Wholesale_Cases",
}
