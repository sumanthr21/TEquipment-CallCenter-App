"""Call centre settings. Edit when the team or the dropdown lists change."""

MASTER_PATH = "master/Call_Centre_Report_Master.xlsx"
DATA_SHEET = "Call centre"

# Name written to the master  ->  spellings accepted in EOD files (case-insensitive). Team of 4.
AGENTS = {
    "Santha": ["santha"],
    "Guru":   ["guru"],
    "Ashok":  ["ashok"],
    "Indhu":  ["indhu"],
}

EMAIL_TYPES = ["Load Balancing", "Reply"]
QUERY_TYPES = ["Postsale", "Presale", "Advertisement", "Spam", "Support Ticket", "Vendor Form", "Survey"]
TYPES = ["Emailed CX", "Internal Transfer", "NRN", "Emailed Both", "Emailed Vendor", "Internal Comments",
         "Called CX", "Called Vendor", "Export Policy"]
STATUSES = [
    "Order Status", "Product Details", "NRN - Advertisement", "Payment Inquiries", "New Purchase Order",
    "Quote Request", "Shipping Inquiries", "Invoice Request", "Order Cancelation", "Spam", "RMA", "Tax",
    "Certificates", "NRN - Thank You", "Order Changes", "Lead Time (Presale)", "Vendor Form", "Payment Terms",
    "NRN - Internal Communication", "NRN - Waiting For Vendor Response", "NRN - Auto Reply",
    "NRN - Undeliverable, Multiple Email", "NRN - Already Handled", "NRN - Support Ticket",
    "NRN - Tracking Information", "Refund", "NRN - Waiting For Customer Response", "NRN - Survey",
    "NRN - Duplicate", "NRN - Out Of Office", "Email/phone # update", "Customer Account Deletion",
    "Password Reset", "Export Policy", "Banking Information",
]
# EOD status typed incompletely -> what the master uses. Plain "NRN" was set to "NRN - Advertisement"
# in the master on 8-Dec (12 of 12 rows). Delete the line if you do NOT want that default.
STATUS_ALIASES = {"nrn": "NRN - Advertisement"}

# How many of the master's most recent rows are scanned for duplicates (~30 days)
LOOKBACK_ROWS = 8000

INCOMING_DIR = "eod/incoming"      # GitHub Actions flow
PROCESSED_DIR = "eod/processed"
