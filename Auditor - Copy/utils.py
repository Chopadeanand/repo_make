"""
utils.py
========
Design system constants, shared helpers, and lookup dictionaries.
"""

from reportlab.lib import colors

# ─────────────────────────────────────────────────────────────────────────────
# DESIGN SYSTEM – COLOUR PALETTE
# ─────────────────────────────────────────────────────────────────────────────
PRIMARY     = "#0F172A"   # dark navy
ACCENT      = "#2563EB"   # blue
SUCCESS     = "#16A34A"   # green
WARNING     = "#F59E0B"   # amber
DANGER      = "#DC2626"   # red
BACKGROUND  = "#F8FAFC"   # near-white
SURFACE     = "#FFFFFF"
MUTED       = "#64748B"
BORDER      = "#E2E8F0"
TEXT_DARK   = "#1E293B"
TEXT_LIGHT  = "#F8FAFC"

# ReportLab colour objects
RL_PRIMARY    = colors.HexColor(PRIMARY)
RL_ACCENT     = colors.HexColor(ACCENT)
RL_SUCCESS    = colors.HexColor(SUCCESS)
RL_WARNING    = colors.HexColor(WARNING)
RL_DANGER     = colors.HexColor(DANGER)
RL_BG         = colors.HexColor(BACKGROUND)
RL_MUTED      = colors.HexColor(MUTED)
RL_BORDER     = colors.HexColor(BORDER)
RL_TEXT_DARK  = colors.HexColor(TEXT_DARK)
RL_WHITE      = colors.white
RL_SURFACE    = colors.white

# Plotly colours list for multi-series charts
PLOTLY_COLORS = [ACCENT, SUCCESS, WARNING, DANGER, "#8B5CF6", "#EC4899", "#14B8A6"]

# ─────────────────────────────────────────────────────────────────────────────
# LOOKUP DICTIONARIES
# ─────────────────────────────────────────────────────────────────────────────
DIV_NAMES = {
    "ATMS": "ATMS",
    "LND":  "Landscaping",
    "PRF":  "Project Facilities",
    "RDW":  "Roadway",
    "RSF":  "Road Signage & Furniture",
    "STR":  "Structures",
}

DIV_ICONS = {
    "ATMS": "📡",
    "LND":  "🌿",
    "PRF":  "🏢",
    "RDW":  "🛣️",
    "RSF":  "🚧",
    "STR":  "🏗️",
}

ASSET_NAMES = {
    "APS": "Approach Settlements", "BBY": "Bus Bay",
    "CCV": "Clearance of Vent",    "DEL": "Delineators",
    "DRN": "Drainage",             "DRS": "Drainage Spouts",
    "EMB": "Embankment",           "HMS": "Hectometer Stones",
    "HWL": "Lightings",            "KMS": "Kilometer Stones",
    "KRB": "Kerb",                 "MDN": "Median",
    "OHM": "Object Hazard Marker", "PTZ": "PTZ",
    "PVM": "Pavement Markings",    "PVT": "Pavement",
    "QDP": "Quadrant Pitching",    "RCB": "Rigid Crash Barriers",
    "ROW": "Row",                  "SGB": "Signages",
    "SHD": "Shoulder",             "SRW": "Stagnation Rain Water",
    "STN": "Structure Numbering",  "TBL": "Traffic Blinkers",
    "WCD": "Wearing Coat on Deck",
}

PARAM_NAMES = {
    "CAC": "Cracks (Alligator)",    "CCA": "Chipped Concrete",
    "CLD": "Cleanliness of Drain",  "CLN": "Cleanliness",
    "CMG": "Median Grass Cleanl.",  "COV": "Clearance of Vent",
    "CRK": "Cracks",                "CRW": "Cleanliness of ROW",
    "CBB": "Bus Bay Cleanl.",       "CBBA": "Bus Bay Area Cond.",
    "EDR": "Edge Drop",             "ELM": "Edge Line Marking",
    "EMP": "Embankment Protection", "FCD": "Functional Drain Cond.",
    "FCR": "Functional Reflectivity","FHC": "Functional Condition",
    "FNC": "Functional Condition",  "FCP": "Functional Pvmt Marking",
    "LLM": "Lane Line Marking",     "MGN": "Missing Grating",
    "NEL": "Edge Line Night",       "NLL": "Lane Line Night",
    "NSL": "Shyness Line Night",    "OHB": "Object Hazard Marking",
    "PBS": "Painting Bus Shelter",  "PCD": "Physical Drain Cond.",
    "PCQ": "Physical Quadrant Cond.","PCP": "Median Plant Cond.",
    "PCPF": "Platform Cond.",       "PCPM": "Pvmt Marking Cond.",
    "PCS": "Seating Cond.",         "PCSH": "Bus Shelter Cond.",
    "PHC": "Physical Condition",    "PNT": "Painting",
    "POT": "Pothole",               "PRC": "RC Barrier Painting",
    "PSB": "Bushes/Shrubs",         "RNC": "Raincuts",
    "RUT": "Rutting",               "SET": "Settlement",
    "SLC": "Slope Condition",       "SLM": "Shyness Line Marking",
    "SRD": "Stagnation Rain Water", "STN": "Structure Numbering",
    "UNE": "Unevenness",            "VEG": "Vegetation Growth",
}

DIV_ORDER = ["RDW", "STR", "RSF", "PRF", "LND", "ATMS"]


def rating_color(val: float) -> str:
    """Return hex color based on rating value (0-10 scale)."""
    if val >= 9.0:
        return SUCCESS
    elif val >= 7.0:
        return WARNING
    else:
        return DANGER


def rating_label(val: float) -> str:
    """Return a status label for a rating value."""
    if val >= 9.0:
        return "Excellent"
    elif val >= 7.0:
        return "Good"
    elif val >= 5.0:
        return "Fair"
    else:
        return "Needs Attention"


def rating_rl_color(val: float):
    """Return ReportLab color for a rating."""
    return colors.HexColor(rating_color(val))
