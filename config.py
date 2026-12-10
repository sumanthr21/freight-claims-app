"""Freight Claims settings. Edit when the team or the status list changes."""

MASTER_PATH = "master/Hisco_Freight_Claims_Master.xlsx"
DATA_SHEET = "Freight Claims"
TASK_NAME = "Freight Claims"          # written to the Task column of every row

# Name written to the master  ->  spellings accepted in EOD files (case-insensitive). Team of 2.
AGENTS = {
    "Arun J":          ["arun j", "arun"],
    "Michael Tristan": ["michael tristan", "michael"],
}

STATUSES = ["Sent email to Requester", "FollowUp", "Filed", "Dispute Submitted", "Called FedEx", "Called UPS"]

# Spellings seen in EOD files -> the label the master uses (matching is case-insensitive)
STATUS_ALIASES = {
    "sent email to requestor": "Sent email to Requester",
    "sent email to requester": "Sent email to Requester",
    "follow up": "FollowUp", "follow-up": "FollowUp",
}

# Month labels like the master: Jan'26 Feb'26 Mar'26 April'26 May'26 June'26 July'26 Aug'26 Sep'26 ...
FULL_MONTH_NAMES = {4: "April", 6: "June", 7: "July"}

# Header names accepted in the agents' EOD files (case-insensitive)
HEADERS = {
    "date": ["date"],
    "name": ["name", "agent"],
    "tracking": ["tracking number", "tracking no", "tracking #", "tracking"],
    "po": ["po # or wt #", "po # or wt#", "po/wt", "po #", "po number", "po"],
    "status": ["status"],
}

INCOMING_DIR = "eod/incoming"      # GitHub Actions flow
PROCESSED_DIR = "eod/processed"
