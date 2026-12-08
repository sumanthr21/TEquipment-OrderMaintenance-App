"""Settings you may need to edit. Everything else lives in om_updater.py."""

# People who send an EOD. Names must match the Agent names used in the master (and the Daily sheet headers).
AGENTS = ["Kaycelyn Ruidera", "Ponvignesh"]

# Words in an EOD file name (lower-case) that identify the person, e.g. KC.xlsx -> Kaycelyn Ruidera.
# If a file name matches nothing, the app asks you to pick the person.
AGENT_ALIASES = {
    "kc": "Kaycelyn Ruidera",
    "kaycelyn": "Kaycelyn Ruidera",
    "kaycelyn ruidera": "Kaycelyn Ruidera",
    "ponvignesh": "Ponvignesh",
}

# The EOD has no Task column; every row is booked under this task
DEFAULT_TASK = "TEQ Past Due"

# Name of the raw-data sheet inside the master workbook
DATA_SHEET = "Data"

# Column layout of the raw-data sheet (A..K)
MASTER_COLUMNS = [
    "Year", "Month", "Date", "Week", "Location", "Agent", "Task", "TEQ PO#", "TE SO#", "STATUS", "Comments",
]

# Cell on each month sheet (e.g. Dec'26) that holds the report date the daily table counts for
MONTH_SHEET_DATE_CELL = "B4"

# Header (cell A) above the status labels in the month sheet's daily table; labels run down to "Total"
DASHBOARD_HEADER = "Stage"

# Status wording agents may type that differs from the dashboard label (lower-case alias -> dashboard label).
# Matching also ignores upper/lower case and extra spaces, and accepts a close spelling (e.g. "Shiped").
STATUS_ALIASES = {
    "skipped": "Skipped - CSD",
    "skipped csd": "Skipped - CSD",
    "skipped-csd": "Skipped - CSD",
    "skip csd": "Skipped - CSD",
    "cancelled": "Cancelled - Order Portal",
    "canceled": "Cancelled - Order Portal",
    "cancelled order portal": "Cancelled - Order Portal",
    "cancelled-order portal": "Cancelled - Order Portal",
    "buyer reply": "Buyer Replies",
    "buyer replied": "Buyer Replies",
    "buyer response": "Buyer Replies",
    "buyer responses": "Buyer Replies",
    "dnr": "DNR - Do Not Reorder",
    "do not reorder": "DNR - Do Not Reorder",
    "return": "Return Merchandise",
    "returned": "Return Merchandise",
}
