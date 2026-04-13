"""
KTIPL RO Automation Script v8 — Best Combined Version
===========================================================================
Works with ANY plain Excel or CSV — no Sheet1, no Weigtages sheet required.
All parameter weights, asset weights, and division weights are BUILT-IN.

CHANGES vs v7 (this version — v8):
  FIX 9 — CRITICAL BUG in R_modified: Div Weightage Fraction was divided by 10
           instead of 100, making it 10x too large (e.g. 2.0 instead of 0.20).
           This inflated Div Weightage column in output to 200% instead of 20%.
           Fixed: df['Div Weightage Fraction'] = df['Div Weightage'] / 100

CHANGES vs v6 (carried forward in v7):
  FIX 6 — ATMS ≠ TMS: Removed CATEGORY_ALIASES = {'TMS': 'ATMS'} which was
           incorrectly collapsing all TMS rows into the ATMS division. They are
           SEPARATE divisions, each with their own weight.
           Also fixed make_grp_key() and make_asset_grp_key() accordingly.
  FIX 7 — Division weights now sum exactly to 100%:
           Original weights (20.42*4 + 2.92*2 + 15.42) summed to 102.94%.
           Corrected by proportional scaling (×100/102.94) — relative importance
           of every division is preserved. New values:
             Roadway / Structures / RSF / Landscaping : 19.8368% each
             ATMS / TMS                               :  2.8366% each
             Project Facilities                       : 14.9796%
             TOTAL                                    = 100.0000% ✓
  FIX 8 — Added 'VMS Compact' asset type (ATMS division):
           Was being excluded from scores with a missing-weight warning.
           Same parameters and weight (0.30) as Variable Message Sign.

CHANGES vs v5 (carried forward in v6):
  FIX 1 — RSF asset weights corrected from manual (MBCB: 0.05→0.1781; DLN/KMS/HMS: 0.0786→0.0531;
           SGN/PVM: 0.2536→0.2281; TBS: 0.1036→0.0781; LGT: 0.1536→0.1281)
  FIX 2 — Structures weights corrected (APS: 0.15→0.1122; CCV/SRW/STN/OHM: 0.05→0.0722;
           RCB/QPT: 0.10→0.1222; WCT: 0.20→0.2837; DSP: 0.05→0.0709)
  FIX 3 — Weight validation: warns on unmapped asset types & div weight sum != 100%
  FIX 4 — Division weight sum warning (current sum ~102.9%; noted for review)
  FIX 5 — Dynamic: works with ANY number of asset types per RO file

KEY CALCULATION FIX (vs all previous versions):
  ❌ OLD (wrong):  Division SPV = SUM(mean_spv_i * asset_wt_i)
                   This UNDERSHOOTS when some asset types are absent from data
                   (e.g. Roadway has Embankment missing → sum=0.80, not 1.0)

  ✅ NEW (correct): Division SPV = SUM(mean_spv_i * asset_wt_i) / SUM(asset_wt_i)
                   Normalizes by the sum of weights ACTUALLY PRESENT,
                   giving a true weighted average on the 0–10 scale.

  This matters because:
  - Roadway:    4 of 5 asset types present → raw weight sum = 0.80
  - Structures: 9 of 10 possible types may be present
  - RSF:        8 present, raw weights sum to 1.0502 (rounding artifact)
  - ATMS:       only 1 asset type present → raw weight sum = 0.35

  Without normalization, Division scores are artificially deflated/inflated
  for any project where not all asset types appear.

FORMULA CHAIN (mirrors KTIPL Excel Sheet1):
  R  = IF(SPV="", HO, SPV)              → SPV Final Rating
  S  = IF(HO="", SPV, HO)               → HO Final Rating
  U  = Parameter Weightage              (built-in table or sheet lookup)
  V  = SUMIFS(U, same group)            → P1
  W  = IF(P1=1, U, 1-P1)               → P2
  X  = COUNTIFS(same group)             → param count
  Y  = U + (1-P1)/X                     → Revised Param Wt
  Z  = IF(Y>1 OR Y≤0 OR P1=1, U, Y)   → Final Revised Wt
  AA = Z * 10                           → Max Param Value
  AB = R * Z                            → Parameter O&M Rating
  AC = S * Z                            → Parameter HO Rating
  AF = SUMIFS(AB, asset+loc+month)      → Asset PRM SPV Rating
  AG = SUMIFS(AC, same)                 → Asset PRM HO Rating
  AH = Asset Weightage
  AJ = R * AH
  AK = S * AH
  AL = AVERAGEIFS(AJ, AssetType, Month) → Asset SPV Rating
  AM = AVERAGEIFS(AK, same)
  AN = AL / (AH*10) * 10               → AST SPV (= mean SPV)
  AO = AM / (AH*10) * 10               → AST HO
  Division_SPV = SUM(mean_spv_i * wt_i) / SUM(wt_i)   ← NORMALIZED
  DIV_Rating   = Division_SPV * DivWt% / 100
  Project      = SUM(DIV_Ratings)

Usage:
    python ro_automation_v5.py <RO_FILE.xlsx>
    python ro_automation_v5.py             (opens GUI)
"""

import sys, os, re, warnings
import pandas as pd
import numpy as np
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

warnings.filterwarnings('ignore')


# =============================================================================
# BUILT-IN LOOKUP TABLES
# =============================================================================

SHEET3_ABBREV = {
    " Incident Camera": "INC", "a)Physical condition of building": "PCB",
    "Accumulation of debris and dust": "ADD", "Anti glazers": "AGL",
    "Approach settlements": "APS", "Automatic Boom Barrier": "ABB",
    "Automatic Vehicle Classification and Counting system (AVCC)": "AVCC",
    "b) Physical Condition of basic amenities": "PBA", "Bus Bay": "BBY",
    "c) Cleanliness of basic amenities": "CBA",
    "Chipped concrete due to accidents": "CCA", "Cleanliness": "CLN",
    "Cleanliness of basic amenities": "CBA", "Cleanliness of Bus Bay": "CBB",
    "Cleanliness of drain": "CLD", "Cleanliness of EWC": "CEWC",
    "Cleanliness of IWC": "CIWC", "Cleanliness of median grass": "CMG",
    "Cleanliness of Mirror": "CMIR", "Cleanliness of PC Toilet": "CPCT",
    "Cleanliness of ROW": "CRW", "Cleanliness of truck lay bye": "CTLB",
    "Cleanliness of Urinals": "CUR", "Cleanliness of Wash basin": "CWB",
    "Condition of Bus Bay Area": "CBBA",
    "Condition Of Clearance Of Vent": "CCV", "Condition of clearance of vent": "CCV",
    "Cracks": "CRK", "Cracks (Alligator Cracks)": "CAC",
    "Damages to edge angles": "DEA", "Delineators": "DLN", "Digital": "DL",
    "Drainage": "DRN", "Drainage Spouts": "DSP", "Drainage spouts": "DSP",
    "Edge Drop": "EDR", "Edge line Marking": "ELM",
    "Edge line Marking Night Visibility": "ELMNV",
    "Embankment": "EMB", "Embankment Protection": "EP",
    "Filled with dust and debris or chocked": "FDC",
    "Functional Condition": "FC", "Functional condition of drain": "FCD",
    "Functional Condition of Pavement Marking": "FCPM",
    "Functional condition of pavement marking": "FCPM",
    "Guard rails": "GRD", "Hand rail pipe - missing/rusted/damaged": "HRP",
    "Hectometer Stones": "HMS", "IRI": "IRI", "Kerb": "KRB",
    "Kilometer Stones": "KMS", "Lane line Marking": "LLM",
    "Lane line Marking Night Visibility": "LLMNV",
    "Landscaping": "LND", "Level difference of expansion joint from BC": "LDEJ",
    "Lightings": "LGT", "Long Range Camera": "LRC",
    "MBCB-Semi Rigid Barrier": "MSRB", "Median": "MDN",
    "Median Opening (MO)": "MO", "MET": "MET",
    "Missing end treatments and connections between barriers": "MECB",
    "Missing grating or not": "MGN", "Night Visibility": "NV",
    "Non Buried Expansion Joint": "NBEJ", "Non buried expansion joint": "NBEJ",
    "Object hazard marking infront of crash barrier": "OHM",
    "Object Hazard Marker": "OHR", "Object hazard marker": "OHR",
    "Overhead Lane Status Light (OHLS)": "OHLS",
    "Painting": "PT", "Painting and Cleanliness": "PAC",
    "Painting and cleanliness": "PAC",
    "Painting of Bus Shelter": "PBS",
    "Painting of RC crash barrier inner face - faded/not faded": "PRCB",
    "Painting of truck lay bye buliding": "PTLB",
    "Pavement": "PVT", "Pavement Markings": "PVM",
    "PGR-Pedestrain Guardrail (PGR)": "PGR",
    "Physical Condition": "PC", "Physical condition": "PC",
    "Physical condition and functioning": "PCF",
    "Physical Condition of Bus Shelter": "PCBS",
    "Physical condition of building": "PCB",
    "Physical Condition of Doors": "PCD", "Physical Condition of EWC": "PCEWC",
    "Physical Condition of IWC": "PCIWC", "Physical Condition of Mirror": "PCMR",
    "Physical Condition of Pavement Marking": "PCPM",
    "Physical condition of median plants": "PCP",
    "Physical Condition of PC Toilet": "PCPCT",
    "Physical Condition of Platform": "PCPL",
    "Physical Condition of Seating Arrangement": "PCSA",
    "Physical Condition of Taps": "PCT", "Physical Condition of Urinals": "PCU",
    "Physical Condition of Wash basin": "PCWB",
    "Physical Condition of Windows": "PCW",
    "Physical condition of drain": "PCD",
    "Physical condition of quadrant pitching": "PCQP",
    "Physical condition of truck lay bye area": "PTLBA",
    "Physical condition of truck lay bye buliding": "PTLBB",
    "Physical condition ": "PC",
    "Pothole": "PTH", "Potholes": "PTH",
    "Presence of bushes and shrubs under/infront of the structure in the stream": "PBS",
    "Presence of Signages placement as per Signange plan or SOP": "PSP",
    "Project Facilities": "PRF", "PTZ": "PTZ",
    "Puncturing/missing of expansion joint sealant": "PEJS",
    "Quadrant Pitching": "QPT", "Quadrant pitching": "QPT",
    "Raincuts": "RNC", "Retro Reflectivity": "RR",
    "Rigid Crash Barriers": "RCB", "Rigid crash barriers": "RCB",
    "Road Signage and Furniture": "RSF", "Roadway": "RWY", "ROW": "ROW",
    "Access Point-Entry/Exit": "APX", "Connecting Road": "CNR",
    # Category abbreviations
    "ATMS": "ATMS", "TMS": "TMS",
    # Asset type abbreviations
    "Incident Camera": "INC", "License Plate Indicatory Camera (LPIC)": "LPIC",
    "Operator Monitor": "OPM", "Operator Customized Keyboard": "OCK",
    "Toilet Block": "TLB",
    # Parameter abbreviations
    "Clearance of vent": "COV", "Functional Condition (Reflectivity)": "FCR",
    "Rutting": "RUT", "Semi rigid barriers": "SRB", "Settlement": "SET",
    "Short Range Camera": "SRC", "Shoulder": "SHD",
    "Shyness line Marking": "SLM",
    "Shyness line Marking Night Visibility": "SLMNV",
    "Signages": "SGN", "Slope Condition": "SLC",
    "Stagnation Of Rain Water": "SRW", "Stagnation of rain water": "SRW",
    "Stagnation of rain water on bridge deck": "SRWB",
    "Static Weigh Bridge (SWB)": "SWB",
    "Strip seal expansion joint buried under BC": "SSBJ",
    "Structure Numbering": "STN", "Structures": "STR",
    "Traffic Blinkers and Signals": "TBS", "Traffic Lights": "TL",
    "TMS": "TMS", "Truck Lay": "TLB", "Unevenness": "UNE",
    "User Fare Display (UFD)": "UFD", "Variable Message Sign": "VMS", "VMS Compact": "VMS", "VMS Full": "VMS",
    "VASD": "VASD", "Vegetation Growth": "VGR",
    "Wearing Coat On Deck Slab": "WCT", "Wearing coat on deck slab": "WCT",
    "Weigh in Motion (WIM)": "WIM",
}

PCFCCC = {
    "Painting": "PC", "Physical Condition": "PC", "Physical condition": "PC",
    "Cleanliness": "CC", "Cracks": "PC", "Rutting": "PC", "Pothole": "PC",
    "Slope Condition": "PC", "Embankment Protection": "PC", "Raincuts": "PC",
    "Edge Drop": "PC", "Unevenness": "PC", "Vegetation Growth": "CC",
    "Physical condition of drain": "PC", "Cleanliness of drain": "CC",
    "Functional condition of drain": "FC", "Potholes": "PC",
    "Cracks (Alligator Cracks)": "PC", "Missing grating or not": "PC",
    "Filled with dust and debris or chocked": "CC",
    "Hand rail pipe - missing/rusted/damaged": "PC",
    "Painting of RC crash barrier inner face - faded/not faded": "FC",
    "Chipped concrete due to accidents": "PC",
    "Presence of bushes and shrubs under/infront of the structure in the stream": "CC",
    "Physical condition of quadrant pitching": "PC",
    "Strip seal expansion joint buried under BC": "CC",
    "Accumulation of debris and dust": "CC",
    "Puncturing/missing of expansion joint sealant": "PC",
    "Damages to edge angles": "PC",
    "Level difference of expansion joint from BC": "FC",
    "Condition of concrete on either side of edge angles": "PC",
    "Object hazard marking infront of crash barrier": "FC",
    "Settlement": "PC", "Clearance of vent": "CC",
    "Stagnation of rain water on bridge deck": "CC",
    "Physical condition of median plants": "PC",
    "Cleanliness of median grass": "CC", "Cleanliness of ROW": "CC",
    "Physical Condition of Bus Shelter": "PC",
    "Physical Condition of Pavement Marking": "PC",
    "Functional Condition of Pavement Marking": "FC",
    "Structure Numbering": "FC", "Condition of Bus Bay Area": "FC",
    "Painting of Bus Shelter": "PC", "Cleanliness of Bus Bay": "CC",
    "Physical Condition of Seating Arrangement": "PC",
    "Physical Condition of Platform": "PC",
    "Physical condition of truck lay bye buliding": "PC",
    "Painting of truck lay bye buliding": "PC",
    "Cleanliness of truck lay bye": "CC",
    "Physical condition of truck lay bye area": "PC",
    "Physical Condition of building": "PC", "Physical condition of building": "PC",
    "Physical Condition of IWC": "PC", "Physical Condition of EWC": "PC",
    "Physical Condition of PC Toilet": "PC", "Physical Condition of Urinals": "PC",
    "Physical Condition of Wash basin": "PC", "Physical Condition of Mirror": "PC",
    "Physical Condition of Taps": "PC", "Physical Condition of Doors": "PC",
    "Physical Condition of Windows": "PC",
    "Cleanliness of IWC": "CC", "Cleanliness of EWC": "CC",
    "Cleanliness of PC Toilet": "CC", "Cleanliness of Urinals": "CC",
    "Cleanliness of Wash basin": "CC", "Cleanliness of Mirror": "CC",
    "Shyness line Marking": "PC", "Lane line Marking": "PC", "Edge line Marking": "PC",
    "Presence of Signages placement as per Signange plan or SOP": "PC",
    "Missing end treatments and connections between barriers": "PC",
    "Painting and Cleanliness": "CC", "Painting and cleanliness": "CC",
    "Physical condition and functioning": "PC", "Night Visibility": "FC",
    "Shyness line Marking Night Visibility": "FC",
    "Lane line Marking Night Visibility": "FC",
    "Edge line Marking Night Visibility": "FC",
    "Retro Reflectivity": "FC", "Functional Condition": "FC",
    "Functional Condition (Reflectivity)": "FC", "Physical condition ": "PC",
}

PARAM_WEIGHTS = {
    # Roadway
    ('Roadway','Pavement','Cracks'): 0.33,
    ('Roadway','Pavement','Rutting'): 0.33,
    ('Roadway','Pavement','Pothole'): 0.34,
    ('Roadway','Embankment','Slope Condition'): 0.33,
    ('Roadway','Embankment','Embankment Protection'): 0.33,
    ('Roadway','Embankment','Raincuts'): 0.34,
    ('Roadway','Shoulder','Edge Drop'): 0.33,
    ('Roadway','Shoulder','Unevenness'): 0.33,
    ('Roadway','Shoulder','Vegetation Growth'): 0.34,
    ('Roadway','Kerb','Painting'): 0.33,
    ('Roadway','Kerb','Physical Condition'): 0.33,
    ('Roadway','Kerb','Cleanliness'): 0.34,
    ('Roadway','Drainage','Physical condition of drain'): 0.33,
    ('Roadway','Drainage','Cleanliness of drain'): 0.33,
    ('Roadway','Drainage','Functional condition of drain'): 0.34,
    # Structures
    ('Structures','Wearing Coat On Deck Slab','Cracks (Alligator Cracks)'): 0.30,
    ('Structures','Wearing Coat On Deck Slab','Potholes'): 0.50,
    ('Structures','Wearing Coat On Deck Slab','Rutting'): 0.20,
    ('Structures','Rigid Crash Barriers','Cracks'): 0.25,
    ('Structures','Rigid Crash Barriers','Hand rail pipe - missing/rusted/damaged'): 0.25,
    ('Structures','Rigid Crash Barriers','Chipped concrete due to accidents'): 0.20,
    ('Structures','Rigid Crash Barriers','Painting of RC crash barrier inner face - faded/not faded'): 0.30,
    ('Structures','Non Buried Expansion Joint','Strip seal expansion joint buried under BC'): 0.20,
    ('Structures','Non Buried Expansion Joint','Accumulation of debris and dust'): 0.20,
    ('Structures','Non Buried Expansion Joint','Puncturing/missing of expansion joint sealant'): 0.25,
    ('Structures','Non Buried Expansion Joint','Damages to edge angles'): 0.15,
    ('Structures','Non Buried Expansion Joint','Level difference of expansion joint from BC'): 0.10,
    ('Structures','Non Buried Expansion Joint','Condition of concrete on either side of edge angles'): 0.10,
    ('Structures','Drainage Spouts','Missing grating or not'): 0.50,
    ('Structures','Drainage Spouts','Filled with dust and debris or chocked'): 0.50,
    ('Structures','Approach Settlements','Settlement'): 1.00,
    ('Structures','Approach settlements','Settlement'): 1.00,
    ('Structures','Condition Of Clearance Of Vent','Clearance of vent'): 1.00,
    ('Structures','Condition of clearance of vent','Clearance of vent'): 1.00,
    ('Structures','Stagnation Of Rain Water','Stagnation of rain water on bridge deck'): 1.00,
    ('Structures','Stagnation of rain water','Stagnation of rain water on bridge deck'): 1.00,
    ('Structures','Quadrant Pitching','Physical condition of quadrant pitching'): 0.50,
    ('Structures','Quadrant Pitching','Presence of bushes and shrubs under/infront of the structure in the stream'): 0.50,
    ('Structures','Quadrant pitching','Physical condition of quadrant pitching'): 0.50,
    ('Structures','Quadrant pitching','Presence of bushes and shrubs under/infront of the structure in the stream'): 0.50,
    ('Structures','Structure Numbering','Structure Numbering'): 1.00,
    ('Structures','Object Hazard Marker','Object hazard marking infront of crash barrier'): 1.00,
    ('Structures','Object hazard marker','Object hazard marking infront of crash barrier'): 1.00,
    # Road Signage and Furniture
    ('Road Signage and Furniture','Delineators','Physical condition and functioning'): 0.40,
    ('Road Signage and Furniture','Delineators','Functional Condition (Reflectivity)'): 0.40,
    ('Road Signage and Furniture','Delineators','Cleanliness'): 0.20,
    ('Road Signage and Furniture','Kilometer Stones','Physical condition and functioning'): 0.70,
    ('Road Signage and Furniture','Kilometer Stones','Cleanliness'): 0.30,
    ('Road Signage and Furniture','Hectometer Stones','Physical condition and functioning'): 0.70,
    ('Road Signage and Furniture','Hectometer Stones','Cleanliness'): 0.30,
    ('Road Signage and Furniture','Signages','Physical Condition'): 0.40,
    ('Road Signage and Furniture','Signages','Retro Reflectivity'): 0.40,
    ('Road Signage and Furniture','Signages','Cleanliness'): 0.20,
    ('Road Signage and Furniture','Traffic Blinkers and Signals','Physical Condition'): 0.40,
    ('Road Signage and Furniture','Traffic Blinkers and Signals','Functional Condition'): 0.40,
    ('Road Signage and Furniture','Traffic Blinkers and Signals','Cleanliness'): 0.20,
    ('Road Signage and Furniture','Pavement Markings','Shyness line Marking'): 0.1133,
    ('Road Signage and Furniture','Pavement Markings','Lane line Marking'): 0.1133,
    ('Road Signage and Furniture','Pavement Markings','Edge line Marking'): 0.1134,
    ('Road Signage and Furniture','Pavement Markings','Shyness line Marking Night Visibility'): 0.22,
    ('Road Signage and Furniture','Pavement Markings','Lane line Marking Night Visibility'): 0.22,
    ('Road Signage and Furniture','Pavement Markings','Edge line Marking Night Visibility'): 0.22,
    ('Road Signage and Furniture','Lightings','Physical Condition'): 0.40,
    ('Road Signage and Furniture','Lightings','Functional Condition'): 0.40,
    ('Road Signage and Furniture','Lightings','Cleanliness'): 0.20,
    ('Road Signage and Furniture','MBCB-Semi Rigid Barrier','Physical Condition'): 0.40,
    ('Road Signage and Furniture','MBCB-Semi Rigid Barrier','Missing end treatments and connections between barriers'): 0.40,
    ('Road Signage and Furniture','MBCB-Semi Rigid Barrier','Cleanliness'): 0.20,
    ('Road Signage and Furniture','Median Opening (MO)','Physical Condition'): 0.50,
    ('Road Signage and Furniture','Median Opening (MO)','Functional Condition'): 0.50,
    ('Road Signage and Furniture','PGR-Pedestrain Guardrail (PGR)','Physical Condition'): 0.60,
    ('Road Signage and Furniture','PGR-Pedestrain Guardrail (PGR)','Painting and Cleanliness'): 0.40,
    ('Road Signage and Furniture','PGR-Pedestrain Guardrail (PGR)','Painting and cleanliness'): 0.40,
    # Access Point and Connecting Road — RSF assets with 2 parameters, equal weight
    ('Road Signage and Furniture','Access Point-Entry/Exit','Physical Condition'): 0.50,
    ('Road Signage and Furniture','Access Point-Entry/Exit','Functional Condition'): 0.50,
    ('Road Signage and Furniture','Connecting Road','Physical Condition'): 0.50,
    ('Road Signage and Furniture','Connecting Road','Functional Condition'): 0.50,
    # Landscaping
    ('Landscaping','Median','Physical condition of median plants'): 0.70,
    ('Landscaping','Median','Cleanliness of median grass'): 0.30,
    ('Landscaping','Row','Cleanliness of ROW'): 1.00,
    ('Landscaping','ROW','Cleanliness of ROW'): 1.00,
    # Project Facilities
    ('Project Facilities','Bus Bay','Physical Condition of Bus Shelter'): 0.15,
    ('Project Facilities','Bus Bay','Painting of Bus Shelter'): 0.10,
    ('Project Facilities','Bus Bay','Physical Condition of Seating Arrangement'): 0.20,
    ('Project Facilities','Bus Bay','Cleanliness of Bus Bay'): 0.20,
    ('Project Facilities','Bus Bay','Physical Condition of Pavement Marking'): 0.10,
    ('Project Facilities','Bus Bay','Functional Condition of Pavement Marking'): 0.10,
    ('Project Facilities','Bus Bay','Physical Condition of Platform'): 0.10,
    ('Project Facilities','Bus Bay','Condition of Bus Bay Area'): 0.05,
    ('Project Facilities','Truck Lay','Physical condition of truck lay bye buliding'): 0.20,
    ('Project Facilities','Truck Lay','Painting of truck lay bye buliding'): 0.10,
    ('Project Facilities','Truck Lay','Cleanliness of truck lay bye'): 0.10,
    ('Project Facilities','Truck Lay','Physical condition of truck lay bye area'): 0.20,
    ('Project Facilities','Truck Lay','Physical condition of pavement marking'): 0.20,
    ('Project Facilities','Truck Lay','Functional condition of pavement marking'): 0.20,
    ('Project Facilities','Toilet Block','Physical Condition of building'): 0.25,
    ('Project Facilities','Toilet Block','Physical Condition of IWC'): 0.05,
    ('Project Facilities','Toilet Block','Physical Condition of EWC'): 0.05,
    ('Project Facilities','Toilet Block','Physical Condition of PC Toilet'): 0.05,
    ('Project Facilities','Toilet Block','Physical Condition of Urinals'): 0.05,
    ('Project Facilities','Toilet Block','Physical Condition of Wash basin'): 0.05,
    ('Project Facilities','Toilet Block','Physical Condition of Mirror'): 0.05,
    ('Project Facilities','Toilet Block','Physical Condition of Taps'): 0.05,
    ('Project Facilities','Toilet Block','Physical Condition of Doors'): 0.05,
    ('Project Facilities','Toilet Block','Physical Condition of Windows'): 0.05,
    ('Project Facilities','Toilet Block','Cleanliness of IWC'): 0.05,
    ('Project Facilities','Toilet Block','Cleanliness of EWC'): 0.05,
    ('Project Facilities','Toilet Block','Cleanliness of PC Toilet'): 0.05,
    ('Project Facilities','Toilet Block','Cleanliness of Urinals'): 0.05,
    ('Project Facilities','Toilet Block','Cleanliness of Wash basin'): 0.05,
    ('Project Facilities','Toilet Block','Cleanliness of Mirror'): 0.05,
    # ATMS
    ('ATMS','PTZ','Physical Condition'): 0.40,
    ('ATMS','PTZ','Functional Condition'): 0.40,
    ('ATMS','PTZ','Cleanliness'): 0.20,
    ('ATMS','VASD','Physical Condition'): 0.40,
    ('ATMS','VASD','Functional Condition'): 0.40,
    ('ATMS','VASD','Cleanliness'): 0.20,
    ('ATMS','Variable Message Sign','Physical Condition'): 0.40,
    ('ATMS','Variable Message Sign','Functional Condition'): 0.40,
    ('ATMS','Variable Message Sign','Cleanliness'): 0.20,
    # VMS Compact and VMS Full = variants of Variable Message Sign — same parameters & weights
    ('ATMS','VMS Compact','Physical Condition'): 0.40,
    ('ATMS','VMS Compact','Functional Condition'): 0.40,
    ('ATMS','VMS Compact','Cleanliness'): 0.20,
    ('ATMS','VMS Full','Physical Condition'): 0.40,
    ('ATMS','VMS Full','Functional Condition'): 0.40,
    ('ATMS','VMS Full','Cleanliness'): 0.20,
    ('ATMS','MET','Functional Condition'): 0.40,
    ('ATMS','MET','Physical Condition'): 0.40,
    ('ATMS','MET','Cleanliness'): 0.20,
    ('ATMS','Long Range Camera','Physical Condition'): 0.40,
    ('ATMS','Long Range Camera','Functional Condition'): 0.40,
    ('ATMS','Long Range Camera','Cleanliness'): 0.20,
    ('ATMS','Short Range Camera','Physical Condition'): 0.40,
    ('ATMS','Short Range Camera','Functional Condition'): 0.40,
    ('ATMS','Short Range Camera','Cleanliness'): 0.20,
    # TMS
    ('TMS','Automatic Boom Barrier','Physical Condition'): 0.40,
    ('TMS','Automatic Boom Barrier','Functional Condition'): 0.40,
    ('TMS','Automatic Boom Barrier','Cleanliness'): 0.20,
    ('TMS','Weigh in Motion (WIM)','Physical Condition'): 0.40,
    ('TMS','Weigh in Motion (WIM)','Functional Condition'): 0.40,
    ('TMS','Weigh in Motion (WIM)','Cleanliness'): 0.20,
    ('TMS','Overhead Lane Status Light (OHLS)','Physical Condition'): 0.40,
    ('TMS','Overhead Lane Status Light (OHLS)','Functional Condition'): 0.40,
    ('TMS','Overhead Lane Status Light (OHLS)','Cleanliness'): 0.20,
    ('TMS','License Plate Indicatory Camera (LPIC)','Physical Condition'): 0.40,
    ('TMS','License Plate Indicatory Camera (LPIC)','Functional Condition'): 0.40,
    ('TMS','License Plate Indicatory Camera (LPIC)','Cleanliness'): 0.20,
    ('TMS','Incident Camera','Physical Condition'): 0.40,
    ('TMS','Incident Camera','Functional Condition'): 0.40,
    ('TMS','Incident Camera','Cleanliness'): 0.20,
    ('TMS','Operator Customized Keyboard','Physical Condition'): 0.40,
    ('TMS','Operator Customized Keyboard','Functional Condition'): 0.40,
    ('TMS','Operator Customized Keyboard','Cleanliness'): 0.20,
    ('TMS','Operator Monitor','Physical Condition'): 0.40,
    ('TMS','Operator Monitor','Functional Condition'): 0.40,
    ('TMS','Operator Monitor','Cleanliness'): 0.20,
    ('TMS','User Fare Display (UFD)','Physical Condition'): 0.40,
    ('TMS','User Fare Display (UFD)','Functional Condition'): 0.40,
    ('TMS','User Fare Display (UFD)','Cleanliness'): 0.20,
    ('TMS','Automatic Vehicle Classification and Counting system (AVCC)','Physical Condition'): 0.40,
    ('TMS','Automatic Vehicle Classification and Counting system (AVCC)','Functional Condition'): 0.40,
    ('TMS','Automatic Vehicle Classification and Counting system (AVCC)','Cleanliness'): 0.20,
    ('TMS','Traffic Lights','Physical Condition'): 0.40,
    ('TMS','Traffic Lights','Functional Condition'): 0.40,
    ('TMS','Traffic Lights','Cleanliness'): 0.20,
    ('TMS','Static Weigh Bridge (SWB)','Physical Condition'): 0.40,
    ('TMS','Static Weigh Bridge (SWB)','Functional Condition'): 0.40,
    ('TMS','Static Weigh Bridge (SWB)','Cleanliness'): 0.20,
}

DEFAULT_ASSET_WEIGHTS = {
    'Pavement': 0.20, 'Embankment': 0.20, 'Shoulder': 0.20, 'Kerb': 0.20, 'Drainage': 0.20,
    # Structures weights corrected to match project manual (v6 fix):
    'Wearing Coat On Deck Slab': 0.2837, 'Non Buried Expansion Joint': 0.20,
    'Drainage Spouts': 0.0709, 'Rigid Crash Barriers': 0.1222,
    'Approach Settlements': 0.1122, 'Approach settlements': 0.1122,
    'Condition Of Clearance Of Vent': 0.0722, 'Condition of clearance of vent': 0.0722,
    'Quadrant Pitching': 0.1222, 'Quadrant pitching': 0.1222,
    'Stagnation Of Rain Water': 0.0722, 'Stagnation of rain water': 0.0722,
    'Structure Numbering': 0.0722,
    'Object Hazard Marker': 0.0722, 'Object hazard marker': 0.0722,
    # RSF weights corrected to match project manual (v6 fix):
    'Delineators': 0.0531, 'Kilometer Stones': 0.0531, 'Hectometer Stones': 0.0531,
    'Signages': 0.2281, 'Traffic Blinkers and Signals': 0.0781,
    'Pavement Markings': 0.2281, 'Lightings': 0.1281,
    'MBCB-Semi Rigid Barrier': 0.1781,
    'Median Opening (MO)': 0.0500, 'PGR-Pedestrain Guardrail (PGR)': 0.0500,
    'Access Point-Entry/Exit': 0.0500, 'Connecting Road': 0.0500,
    'Median': 0.70, 'Row': 0.30, 'ROW': 0.30,
    'Bus Bay': 1.00, 'Truck Lay': 1.00, 'Toilet Block': 1.00,
    'PTZ': 0.35, 'VASD': 0.35, 'MET': 0.30, 'Variable Message Sign': 0.30,
    'VMS Compact': 0.30,   # compact variant of Variable Message Sign — same weight
    'VMS Full': 0.30,      # full-size variant of Variable Message Sign — same weight
    'Long Range Camera': 0.35, 'Short Range Camera': 0.35,
    'Automatic Boom Barrier': 0.0909, 'Weigh in Motion (WIM)': 0.0909,
    'Overhead Lane Status Light (OHLS)': 0.0909,
    'License Plate Indicatory Camera (LPIC)': 0.0909,
    'Incident Camera': 0.0909, 'Operator Customized Keyboard': 0.0909,
    'Operator Monitor': 0.0909, 'User Fare Display (UFD)': 0.0909,
    'Automatic Vehicle Classification and Counting system (AVCC)': 0.0909,
    'Traffic Lights': 0.0909, 'Static Weigh Bridge (SWB)': 0.0909,
}

# Division weights — pre-defined per scenario so they ALWAYS sum to exactly 100%.
# The correct row is selected dynamically based on how many divisions are present in the data.
#
#   7 divisions present  → weights: 20, 20, 20, 20, 15, 2.5, 2.5  (sum = 100%)
#   6 divisions present  → weights: 20.4167×4, 15.4167, 2.9167     (sum = 100%)
#   Any other count      → proportional fallback (scales 7-div weights to 100%)
#
ALL_KNOWN_DIVISIONS = [
    'Roadway', 'Structures', 'Road Signage and Furniture',
    'Landscaping', 'Project Facilities', 'ATMS', 'TMS',
]

DIV_WEIGHTS_BY_COUNT = {
    7: {
        'Roadway':                    20.0,
        'Structures':                 20.0,
        'Road Signage and Furniture': 20.0,
        'Landscaping':                20.0,
        'Project Facilities':         15.0,
        'ATMS':                        2.5,
        'TMS':                         2.5,
    },
    6: {
        # One of ATMS/TMS is absent — remaining 6 divisions scaled to 100%
        'Roadway':                    20.41666667,
        'Structures':                 20.41666667,
        'Road Signage and Furniture': 20.41666667,
        'Landscaping':                20.41666667,
        'Project Facilities':         15.41666667,
        'ATMS':                        2.91666667,
        'TMS':                         2.91666667,
    },
}

def get_default_div_weights(present_divisions):
    """
    Return the correct division weight dict for the number of divisions present.
    Selects the pre-defined 7-div or 6-div table, or falls back to proportional scaling.
    Only returns weights for divisions that are actually present in the data.
    """
    n = len(present_divisions)
    if n in DIV_WEIGHTS_BY_COUNT:
        base = DIV_WEIGHTS_BY_COUNT[n]
    else:
        # Proportional fallback: scale the 7-div weights so present ones sum to 100%
        base = DIV_WEIGHTS_BY_COUNT[7]
        subset = {k: v for k, v in base.items() if k in present_divisions}
        total = sum(subset.values())
        base = {k: v * 100.0 / total for k, v in base.items()} if total else base

    return {k: v for k, v in base.items() if k in present_divisions}

# Legacy alias — used by load_weights fallback path
DEFAULT_DIV_WEIGHTS = DIV_WEIGHTS_BY_COUNT[7]

ASSET_ALIASES = {
    'Approach settlements': 'Approach Settlements',
    'Wearing coat on deck slab': 'Wearing Coat On Deck Slab',
    'Rigid crash barriers': 'Rigid Crash Barriers',
    'Condition of clearance of vent': 'Condition Of Clearance Of Vent',
    'Stagnation of rain water': 'Stagnation Of Rain Water',
    'Drainage spouts': 'Drainage Spouts',
    'Object hazard marker': 'Object Hazard Marker',
    'Quadrant pitching': 'Quadrant Pitching',
    'Non buried expansion joint': 'Non Buried Expansion Joint',
    'Non Buried expansion joint': 'Non Buried Expansion Joint',
    'Row': 'ROW',
}
CATEGORY_ALIASES = {}   # TMS and ATMS are SEPARATE divisions — do NOT alias one to the other


# =============================================================================
# WEIGHT LOADERS
# =============================================================================

def detect_ratings_sheet(filepath):
    wb = load_workbook(filepath, read_only=True)
    sheets = wb.sheetnames; wb.close()
    for s in sheets:
        if 'ratings_list' in s.lower(): return s
    for s in sheets:
        if 'rating' in s.lower(): return s
    return sheets[0]


def _find_month_from_data(filepath, ratings_sheet):
    try:
        df_raw = pd.read_excel(filepath, sheet_name=ratings_sheet, header=0)
        for col in df_raw.columns:
            if 'date' in col.lower() or 'month' in col.lower():
                months = pd.to_datetime(df_raw[col], errors='coerce').dt.to_period('M')
                if not months.dropna().empty:
                    return months.dropna().mode()[0].to_timestamp()
    except Exception:
        pass
    return None


def load_weights(filepath, ref_filepath=None, target_month=None, log=print):
    """
    Load asset + division weights. Priority:
      1. Explicit ref file (KTIPL AST WTG / DIV WGT style)
      2. Same-folder xlsx with AST WTG + DIV WGT
      3. Weigtages sheet inside the RO file
      4. Built-in defaults (always works with plain Excel)
    Returns (asset_weights dict, div_weights dict)
    """
    asset_weights = {}
    div_weights = {}

    def _find_month_col(ws, tgt):
        for col in range(1, ws.max_column + 1):
            v = ws.cell(row=1, column=col).value
            if v and hasattr(v, 'month') and tgt:
                if v.month == tgt.month and v.year == tgt.year:
                    return col
        for col in range(ws.max_column, 0, -1):
            v = ws.cell(row=1, column=col).value
            if v and hasattr(v, 'month'):
                return col
        return None

    def _try_ast_div(wb):
        aw, dw = {}, {}
        sl = {s.lower(): s for s in wb.sheetnames}
        awt = sl.get('ast wtg') or next((sl[k] for k in sl if 'ast' in k and 'wtg' in k), None)
        dwt = sl.get('div wgt') or next((sl[k] for k in sl if 'div' in k and 'wgt' in k), None)
        if awt:
            ws = wb[awt]; mc = _find_month_col(ws, target_month)
            if mc:
                for row in range(2, ws.max_row + 1):
                    n = ws.cell(row=row, column=mc-1).value
                    w = ws.cell(row=row, column=mc).value
                    if n and w is not None:
                        try: aw[str(n).strip()] = float(w)
                        except: pass
        if dwt:
            ws = wb[dwt]; mc = _find_month_col(ws, target_month)
            if mc:
                for row in range(2, ws.max_row + 1):
                    n = ws.cell(row=row, column=mc-1).value
                    w = ws.cell(row=row, column=mc).value
                    if n and w is not None:
                        try: dw[str(n).strip()] = float(w)
                        except: pass
            else:
                for row in ws.iter_rows(min_row=1, values_only=True):
                    for i, cell in enumerate(row):
                        if isinstance(cell, str) and cell.strip():
                            for j in range(i+1, len(row)):
                                if isinstance(row[j], (int, float)) and row[j] is not None:
                                    try: dw[cell.strip()] = float(row[j])
                                    except: pass
                                    break
        return aw, dw

    def _try_weigtages(wb):
        aw, dw = {}, {}
        sl = {s.lower(): s for s in wb.sheetnames}
        cname = next((sl[k] for k in ('weigtages','weightages','weigtage','weightage') if k in sl), None)
        if not cname: return aw, dw
        ws = wb[cname]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if len(row) >= 3 and row[1] is not None and row[2] is not None:
                try: aw[str(row[1]).strip()] = float(row[2])
                except: pass
            if len(row) >= 8 and row[6] is not None and row[7] is not None:
                try: dw[str(row[6]).strip()] = float(row[7])
                except: pass
        return aw, dw

    # Step 1: explicit ref
    if ref_filepath and os.path.exists(ref_filepath):
        try:
            wb = load_workbook(ref_filepath, data_only=True)
            aw, dw = _try_ast_div(wb); wb.close()
            if aw: asset_weights.update(aw)
            if dw: div_weights.update(dw)
        except Exception as e:
            log(f"  Warning reading ref file: {e}")

    # Step 2: same-folder search
    if not asset_weights:
        ro_dir = os.path.dirname(os.path.abspath(filepath))
        for fname in os.listdir(ro_dir):
            if not fname.endswith('.xlsx') or fname == os.path.basename(filepath): continue
            cand = os.path.join(ro_dir, fname)
            try:
                wb = load_workbook(cand, read_only=True)
                sl = {s.lower() for s in wb.sheetnames}; wb.close()
                if 'ast wtg' in sl and 'div wgt' in sl:
                    wb2 = load_workbook(cand, data_only=True)
                    aw, dw = _try_ast_div(wb2); wb2.close()
                    if aw: asset_weights.update(aw)
                    if dw: div_weights.update(dw)
                    break
            except Exception: pass

    # Step 3: Weigtages or AST WTG in RO file
    if not asset_weights and filepath.endswith(('.xlsx', '.xls')):
        try:
            wb = load_workbook(filepath, data_only=True)
            aw, dw = _try_weigtages(wb)
            if not aw: aw, dw = _try_ast_div(wb)
            wb.close()
            if aw: asset_weights.update(aw)
            if dw: div_weights.update(dw)
        except Exception: pass

    # Step 4: fill gaps with built-in defaults
    # NOTE: div_weights here is only a placeholder — compute_all will override with
    # get_default_div_weights() once it knows exactly which divisions are present.
    merged_aw = dict(DEFAULT_ASSET_WEIGHTS)
    merged_aw.update(asset_weights)
    merged_dw = dict(DEFAULT_DIV_WEIGHTS)   # placeholder; overridden in compute_all
    merged_dw.update(div_weights)

    src_aw = f"loaded from file ({len(asset_weights)} types) + built-in fallback" if asset_weights else f"using built-in defaults ({len(merged_aw)} types)"
    src_dw = f"loaded from file ({len(div_weights)} divisions)" if div_weights else "using built-in defaults (dynamic — selected after detecting present divisions)"
    log(f"  Asset weights: {src_aw}")
    log(f"  Division weights: {src_dw}")
    return merged_aw, merged_dw, bool(div_weights)


# =============================================================================
# HELPERS
# =============================================================================

def norm_asset(name):
    if not isinstance(name, str): return name
    return ASSET_ALIASES.get(name.strip(), name.strip())

def norm_category(name):
    if not isinstance(name, str): return name
    return CATEGORY_ALIASES.get(name.strip(), name.strip())

def get_abbrev(name, table):
    if not isinstance(name, str): return ''
    v = table.get(name) or table.get(name.strip())
    if v: return v
    nl = name.strip().lower()
    return next((v for k, v in table.items() if k.lower() == nl), '')

_pcfccc_ci = {k.strip().lower(): v for k, v in PCFCCC.items()}
def get_case_type(x):
    if not isinstance(x, str): return ''
    return PCFCCC.get(x) or PCFCCC.get(x.strip()) or _pcfccc_ci.get(x.strip().lower(), '')


# =============================================================================
# MAIN CALCULATION ENGINE
# =============================================================================

def compute_all(ro_filepath, ref_filepath=None, log=print):
    log(f"Loading file: {os.path.basename(ro_filepath)}")
    ext = os.path.splitext(ro_filepath)[1].lower()

    if ext == '.csv':
        df = pd.read_csv(ro_filepath, low_memory=False)
        log("  Format: CSV")
        target_month = None
    else:
        ratings_sheet = detect_ratings_sheet(ro_filepath)
        log(f"  Ratings sheet: '{ratings_sheet}'")
        df = pd.read_excel(ro_filepath, sheet_name=ratings_sheet, header=0)
        target_month = _find_month_from_data(ro_filepath, ratings_sheet)

    log(f"  Rows loaded: {len(df)}")
    log(f"  Month detected: {target_month.strftime('%B %Y') if target_month else 'Unknown'}")

    asset_weights, div_weights_file, div_weights_from_file = load_weights(ro_filepath, ref_filepath, target_month, log)

    # ── Dynamic weight validation ────────────────────────────────────────────
    _aw_ci_v = {k.strip().lower(): v for k, v in asset_weights.items()}
    missing_wt_assets = []
    for at in df['Asset Type'].dropna().unique() if 'Asset Type' in df.columns else []:
        at_str = str(at).strip()
        if not (asset_weights.get(at_str) or asset_weights.get(norm_asset(at_str))
                or _aw_ci_v.get(at_str.lower())):
            missing_wt_assets.append(at_str)
    if missing_wt_assets:
        log(f"  ⚠️  WARNING — No weight found for these asset types: {missing_wt_assets}")
        log(f"     They will be EXCLUDED from division scores. Add them to DEFAULT_ASSET_WEIGHTS.")
    else:
        log(f"  ✓ All {len(df['Asset Type'].dropna().unique()) if 'Asset Type' in df.columns else 0} asset types have weight mappings")

    # ── Dynamic division weights — pick correct table based on divisions present ──
    # Clean Category column first so we can detect present divisions accurately
    df.columns = [c.strip() for c in df.columns]
    df['Category']   = df['Category'].astype(str).str.strip().apply(norm_category)
    df['Asset Type'] = df['Asset Type'].astype(str).str.strip().apply(norm_asset)
    df['Parameter']  = df['Parameter'].astype(str).str.strip()

    present_cats = set(df['Category'].dropna().unique()) if 'Category' in df.columns else set()
    # Only count known divisions (ignore noise/unknown categories)
    present_known = present_cats & set(ALL_KNOWN_DIVISIONS)

    if div_weights_from_file:
        # Use file-supplied weights, keep as-is
        div_weights = div_weights_file
        log(f"  Division weights: from file ({len(div_weights)} divisions)")
    else:
        # Select correct pre-defined table based on count of present divisions
        div_weights = get_default_div_weights(present_known)
        dw_sum = sum(div_weights.values())
        n_present = len(present_known)
        log(f"  Division weights: built-in {n_present}-division table → sum = {dw_sum:.4f}% ✓")
        log(f"  Divisions present: {sorted(present_known)}")

    # Drop Not Applicable
    na_mask = df['Parameter'].str.lower().isin(['not applicable', 'n/a', 'na'])
    if na_mask.sum():
        log(f"  Skipping {na_mask.sum()} 'Not Applicable' rows")
        df = df[~na_mask].reset_index(drop=True)

    # COL R/S: Final Ratings — handle '-' dash values
    for col in ('SPV Rating', 'HO Rating'):
        if col in df.columns:
            df[col] = df[col].replace('-', np.nan)
    spv = pd.to_numeric(df.get('SPV Rating', pd.Series(np.nan, index=df.index)), errors='coerce')
    ho  = pd.to_numeric(df.get('HO Rating',  pd.Series(np.nan, index=df.index)), errors='coerce')
    df['SPV Final Rating'] = spv.where(spv.notna(), ho)
    df['HO Final Rating']  = ho.where(ho.notna(), spv)

    # Abbreviation tags
    df['Asset ST']     = df['Asset Type'].apply(lambda x: get_abbrev(x, SHEET3_ABBREV))
    df['Category CT']  = df['Category'].apply(lambda x: get_abbrev(x, SHEET3_ABBREV))
    df['Parameter CT'] = df['Parameter'].apply(lambda x: get_abbrev(x, SHEET3_ABBREV))
    if 'Method' in df.columns:
        df['Method CT'] = df['Method'].astype(str).apply(lambda x: get_abbrev(x, SHEET3_ABBREV))
    # Case type = RO inspection round number (1, 2, 3...) — pass through from source if present
    # It is NOT derivable from any computed column; it must exist in the input data
    if 'Case type' in df.columns and df['Case type'].notna().any():
        df['Case type'] = pd.to_numeric(df['Case type'], errors='coerce')
    else:
        df['Case type'] = np.nan  # Not in source — will be blank; user must set it manually

    # COL U: Actual Parameter Weightage
    def get_param_wt(row):
        return PARAM_WEIGHTS.get((row['Category'], row['Asset Type'], row['Parameter']))
    df['_raw_param_wt'] = df.apply(get_param_wt, axis=1)
    grp_uniq = df.groupby(['Category', 'Asset Type'])['Parameter'].transform('nunique')
    df['Actual Parameter Weightage'] = df['_raw_param_wt'].fillna(1.0 / grp_uniq)

    # Month
    month_col = next((c for c in df.columns if 'date' in c.lower() or 'month' in c.lower()), None)
    if month_col:
        df['_month'] = pd.to_datetime(df[month_col], errors='coerce', dayfirst=True).dt.to_period('M')
    else:
        df['_month'] = pd.Period(str(target_month.date()) if target_month else '2000-01', freq='M')
    # Month output column — as "March 2026" format
    df['Month'] = df['_month'].apply(lambda p: p.to_timestamp().strftime('%B %Y') if hasattr(p, 'to_timestamp') else '')

    # Optional columns
    roadaid_col  = next((c for c in df.columns if c.lower() in ('roadaid id', 'roadaidid')), None)
    chainage_col = next((c for c in df.columns if 'chainage' in c.lower()), None)
    dir_col      = next((c for c in df.columns if 'direction' in c.lower()), None)
    road_col     = next((c for c in df.columns if 'road type' in c.lower()), None)
    struct_col   = next((c for c in df.columns if 'structure name' in c.lower()), None)
    o_col        = next((c for c in df.columns if 'signboard type' in c.lower()), None)
    p_col        = next((c for c in df.columns if 'signboard classif' in c.lower()), None)
    q_col        = next((c for c in df.columns if 'placement' in c.lower()), None)

    def _v(row, col):
        return str(row[col]) if col and col in row.index else ''

    # Grouping key for P1 (SUMIFS)
    def make_grp_key(row):
        cat = row['Category']; ast = row['Asset ST']; ax = row['Category CT']
        m = str(row['_month'])
        if cat in ('ATMS', 'TMS'):   # TMS and ATMS are SEPARATE divisions — same grouping logic, kept distinct
            return (cat, row['Asset Type'], _v(row, struct_col), _v(row, dir_col), m)
        elif ast == 'SGB':
            return ('SGB', row['Asset Type'], _v(row, chainage_col), _v(row, roadaid_col),
                    _v(row, dir_col), _v(row, road_col), row['Parameter'],
                    _v(row, o_col), _v(row, p_col), _v(row, q_col), m)
        elif ax == 'STR':
            return ('STR', _v(row, struct_col), row['Asset Type'],
                    _v(row, chainage_col), _v(row, roadaid_col), _v(row, dir_col), m)
        else:
            return ('DEF', row['Asset Type'], _v(row, chainage_col), _v(row, roadaid_col),
                    _v(row, dir_col), _v(row, road_col), m)

    df['_grp_key'] = df.apply(make_grp_key, axis=1)
    df['P1'] = df.groupby('_grp_key')['Actual Parameter Weightage'].transform('sum')
    df['P2'] = np.where(df['P1'] == 1.0, df['Actual Parameter Weightage'], 1.0 - df['P1'])
    df['_param_count'] = df.groupby('_grp_key')['Actual Parameter Weightage'].transform('count')

    # COL Y: Revised Param Wt
    def calc_y(row):
        x, u, p1 = row['_param_count'], row['Actual Parameter Weightage'], row['P1']
        return 1.0 if x == 1 else u + (1.0 - p1) / x
    df['Revised Parameter weightage'] = df.apply(calc_y, axis=1)

    # COL Z: Final Revised Wt
    df['Final Revised weightage'] = np.where(
        (df['Revised Parameter weightage'] > 1) |
        (df['Revised Parameter weightage'] <= 0) |
        (df['P1'] == 1.0),
        df['Actual Parameter Weightage'],
        df['Revised Parameter weightage']
    )

    df['Max parameter value']  = df['Final Revised weightage'] * 10
    df['Parameter O&M Rating'] = df['SPV Final Rating'] * df['Final Revised weightage']
    df['Parameter HO Rating']  = df['HO Final Rating']  * df['Final Revised weightage']
    df['PRM SPV Rating']       = df['SPV Final Rating']
    df['PRM HO rating']        = df['HO Final Rating']

    # Asset PRM grouping
    def make_asset_grp_key(row):
        cat = row['Category']; ast = row['Asset ST']; m = str(row['_month'])
        if cat in ('ATMS', 'TMS'):   # TMS and ATMS are SEPARATE divisions — same grouping logic, kept distinct
            return (cat, row['Asset Type'], _v(row, struct_col), _v(row, dir_col), m)
        elif ast == 'SGB':
            return ('SGB', row['Asset Type'], _v(row, chainage_col), _v(row, road_col),
                    _v(row, dir_col), _v(row, o_col), _v(row, p_col), _v(row, q_col), m)
        else:
            return ('DEF', row['Asset Type'], _v(row, chainage_col), _v(row, road_col),
                    _v(row, dir_col), m)

    df['_asset_grp_key'] = df.apply(make_asset_grp_key, axis=1)
    spv_sum = df.groupby('_asset_grp_key')['Parameter O&M Rating'].transform('sum')
    ho_sum  = df.groupby('_asset_grp_key')['Parameter HO Rating'].transform('sum')
    df['Asset PRM SPV Rating'] = np.where(spv_sum > 10, df['PRM SPV Rating'], spv_sum)
    df['Asset PRM HO Rating']  = np.where(ho_sum  > 10, df['PRM HO rating'],  ho_sum)

    # Asset Weightage (case-insensitive lookup)
    _aw_ci = {k.strip().lower(): v for k, v in asset_weights.items()}
    def get_asset_wt(atype):
        if not isinstance(atype, str): return np.nan
        return (asset_weights.get(atype)
                or asset_weights.get(norm_asset(atype))
                or _aw_ci.get(atype.strip().lower(), np.nan))

    df['Asset Weightage']     = df['Asset Type'].apply(get_asset_wt)
    df['Max Asset weightage'] = df['Asset Weightage'] * 10
    df['SPV ']                = df['SPV Final Rating'] * df['Asset Weightage']
    df['HO']                  = df['HO Final Rating']  * df['Asset Weightage']

    # Asset SPV/HO (AVERAGEIFS by AssetType + Month)
    am_grp = df.groupby(['Asset Type', '_month'])
    df['Asset SPV Rating'] = am_grp['SPV '].transform('mean')
    df['Asset HO Rating']  = am_grp['HO'].transform('mean')
    df['AST SPV'] = df['Asset SPV Rating'] / df['Max Asset weightage'] * 10
    df['AST HO']  = df['Asset HO Rating']  / df['Max Asset weightage'] * 10

    # =========================================================================
    # DIVISION RATINGS — FIXED NORMALIZATION
    # =========================================================================
    # Step 1: mean SPV/HO per (Category, AssetType, Month)
    ast_cat_grp = df.groupby(['Category', 'Asset Type', '_month'], as_index=False).agg(
        _ast_spv_mean=('SPV Final Rating', 'mean'),
        _ast_ho_mean=('HO Final Rating', 'mean'),
        _ast_wt=('Asset Weightage', 'first'),
    )
    ast_cat_grp['_ast_spv_contrib'] = ast_cat_grp['_ast_spv_mean'] * ast_cat_grp['_ast_wt']
    ast_cat_grp['_ast_ho_contrib']  = ast_cat_grp['_ast_ho_mean']  * ast_cat_grp['_ast_wt']

    # Step 2: sum contributions AND sum weights per (Category, Month)
    div_grp = ast_cat_grp.groupby(['Category', '_month'], as_index=False).agg(
        _div_spv_raw=('_ast_spv_contrib', 'sum'),
        _div_ho_raw=('_ast_ho_contrib', 'sum'),
        _div_wt_sum=('_ast_wt', 'sum'),          # ← KEY: sum of weights present
    )

    # Step 3: NORMALIZE → Division SPV = raw_sum / weight_sum  (true weighted average)
    # This corrects for missing asset types and rounding artifacts in weight tables
    div_grp['Division SPV'] = div_grp['_div_spv_raw'] / div_grp['_div_wt_sum']
    div_grp['Division HO']  = div_grp['_div_ho_raw']  / div_grp['_div_wt_sum']

    # Step 4: Division Weight lookup
    _dw_ci = {k.strip().lower(): v for k, v in div_weights.items()}
    def get_div_wt(cat):
        return (div_weights.get(cat)
                or div_weights.get(norm_category(cat))
                or _dw_ci.get(str(cat).strip().lower(), np.nan))

    div_grp['Div Weightage']  = div_grp['Category'].apply(get_div_wt)

    # Step 5: Weighted Division Rating = Division_SPV * DivWt% / 100
    div_grp['DIV SPV Rating'] = div_grp['Division SPV'] * div_grp['Div Weightage'] / 100
    div_grp['DIV HO Rating']  = div_grp['Division HO']  * div_grp['Div Weightage'] / 100

    # Step 6: Project Rating = sum of all DIV Ratings
    proj_grp = div_grp.groupby('_month', as_index=False).agg(
        _proj_spv=('DIV SPV Rating', 'sum'),
        _proj_ho=('DIV HO Rating', 'sum'),
    )

    # Merge back to main df
    df = df.merge(
        div_grp[['Category', '_month', 'Division SPV', 'Division HO',
                  'Div Weightage', 'DIV SPV Rating', 'DIV HO Rating']],
        on=['Category', '_month'], how='left'
    )
    df = df.merge(proj_grp[['_month', '_proj_spv', '_proj_ho']], on='_month', how='left')
    df.rename(columns={'_proj_spv': 'Project SPV Rating', '_proj_ho': 'Project HO Rating'}, inplace=True)
    df['Div Weightage Fraction'] = df['Div Weightage'] / 100  # Fraction = decimal form of %

    log("  Calculations complete ✓")
    return df, div_grp, target_month


# =============================================================================
# OUTPUT WRITER
# =============================================================================

def write_output(df, div_grp, target_month, output_path, log=print):
    log(f"Writing output: {os.path.basename(output_path)}")

    hdr_fill  = PatternFill('solid', start_color='1F497D', end_color='1F497D')
    hdr_font  = Font(bold=True, color='FFFFFF', name='Arial', size=9)
    hdr_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    dat_font  = Font(name='Arial', size=9)
    dat_align = Alignment(horizontal='center', vertical='center')

    wb = Workbook()

    # Sheet 1: Main Output
    ws = wb.active; ws.title = 'Main Output'
    # Ensure optional passthrough columns always exist (blank if not in source)
    for _opt_col in ('Signboard type', 'Signboard Classification', 'Placement',
                     'HO Remarks', 'Structure Name'):
        if _opt_col not in df.columns:
            df[_opt_col] = np.nan
    df = df.rename(columns={
        '_param_count':           'P3',
        'Category CT':            'Division CT',
        'Method CT':              'method CT',
    })
    # Rename with trailing spaces to match Feb Sheet1 exactly
    df = df.rename(columns={
        'Actual Parameter Weightage': 'Actual Parameter Weightage ',
        'Parameter CT':               'Parameter CT ',
    })
    # Div Weightage in Feb = percentage value (Div Weightage Fraction * 100)
    df['Div Weightage'] = df['Div Weightage Fraction'] * 100
    # PC\FC\CC = parameter case type string (PC/CC/FC)
    df['PC\\FC\\CC'] = df['Parameter'].apply(get_case_type)
    # Ensure Signboard type column exists (absent in CSV inputs)
    if 'Signboard type' not in df.columns:
        df['Signboard type'] = ''

    output_cols = [
        'Project Name', 'Roadaid ID', 'Category', 'Asset Type', 'Direction',
        'Road Type', 'Chainage', 'Parameter', 'Concern Raised', 'SPV Rating',
        'HO Rating', 'HO Remarks', 'Structure Name', 'Method',
        'Signboard type', 'Signboard Classification', 'Placement',
        'SPV Final Rating', 'HO Final Rating', 'Month',
        'Actual Parameter Weightage ', 'P1', 'P2', 'P3',
        'Revised Parameter weightage', 'Final Revised weightage',
        'Max parameter value', 'Parameter O&M Rating', 'Parameter HO Rating',
        'PRM SPV Rating', 'PRM HO rating',
        'Asset PRM SPV Rating', 'Asset PRM HO Rating',
        'Asset Weightage', 'Max Asset weightage', 'SPV ', 'HO',
        'Asset SPV Rating', 'Asset HO Rating', 'AST SPV', 'AST HO',
        'Division SPV', 'Division HO', 'Div Weightage',
        'DIV SPV Rating', 'DIV HO Rating',
        'Project SPV Rating', 'Project HO Rating',
        'Asset ST', 'Division CT', 'Parameter CT ', 'Case type', 'method CT', 'PC\\FC\\CC',
    ]
    existing_cols = [c for c in output_cols if c in df.columns]

    ws.append(existing_cols)
    for cell in ws[1]:
        cell.fill, cell.font, cell.alignment = hdr_fill, hdr_font, hdr_align
    ws.row_dimensions[1].height = 40

    for row_data in df[existing_cols].itertuples(index=False):
        ws.append(list(row_data))
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font, cell.alignment = dat_font, dat_align
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        mx = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(mx + 2, 35)

    # Sheet 2: Division Summary
    ws2 = wb.create_sheet('Division Summary')
    div_out = div_grp[['Category', 'Division SPV', 'Division HO', 'Div Weightage',
                        'DIV SPV Rating', 'DIV HO Rating']].copy()
    div_out.columns = ['Category', 'Division SPV Score', 'Division HO Score',
                       'Division Weight (%)', 'Weighted SPV Rating', 'Weighted HO Rating']
    ws2.append(list(div_out.columns))
    for cell in ws2[1]:
        cell.fill, cell.font, cell.alignment = hdr_fill, hdr_font, hdr_align
    ws2.row_dimensions[1].height = 30
    for row_data in div_out.itertuples(index=False):
        ws2.append(list(row_data))
    for row in ws2.iter_rows(min_row=2):
        for cell in row:
            cell.font, cell.alignment = dat_font, dat_align

    proj_spv = div_grp['DIV SPV Rating'].sum()
    proj_ho  = div_grp['DIV HO Rating'].sum()
    ws2.append(['PROJECT TOTAL', '', '', '', round(proj_spv, 4), round(proj_ho, 4)])
    for cell in ws2[ws2.max_row]:
        cell.font = Font(bold=True, name='Arial', size=9)
        cell.fill = PatternFill('solid', start_color='D9E1F2', end_color='D9E1F2')
        cell.alignment = dat_align
    for col in ws2.columns:
        mx = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws2.column_dimensions[get_column_letter(col[0].column)].width = min(mx + 2, 35)

    # Sheet 3: Asset Weights Used
    ws3 = wb.create_sheet('Asset Weights Used')
    ws3.append(['Asset Type', 'Weight (raw)', 'Weight Sum in Category', 'Normalized Weight'])
    for cell in ws3[1]:
        cell.fill, cell.font, cell.alignment = hdr_fill, hdr_font, hdr_align
    awt_used = df.groupby(['Category', 'Asset Type'])['Asset Weightage'].first().reset_index()
    cat_wt_sums = awt_used.groupby('Category')['Asset Weightage'].sum().rename('_cat_sum')
    awt_used = awt_used.join(cat_wt_sums, on='Category')
    awt_used['Normalized Weight'] = (awt_used['Asset Weightage'] / awt_used['_cat_sum']).round(6)
    for row_data in awt_used[['Asset Type', 'Asset Weightage', '_cat_sum', 'Normalized Weight']].itertuples(index=False):
        ws3.append(list(row_data))
    for col in ws3.columns:
        mx = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws3.column_dimensions[get_column_letter(col[0].column)].width = min(mx + 2, 30)

    # Sheet 4: Calculation Audit
    ws4 = wb.create_sheet('Calculation Audit')
    ws4.append(['Category', 'Asset Type', 'Mean SPV', 'Mean HO', 'Asset Wt (raw)',
                'SPV Contrib', 'HO Contrib', 'Cat Wt Sum', 'Division SPV', 'Division HO',
                'Div Wt %', 'DIV SPV Rating', 'DIV HO Rating'])
    for cell in ws4[1]:
        cell.fill, cell.font, cell.alignment = hdr_fill, hdr_font, hdr_align
    ws4.row_dimensions[1].height = 30

    # Build per-asset audit rows
    from openpyxl.styles import PatternFill as PF
    subtotal_fill = PF('solid', start_color='E2EFDA', end_color='E2EFDA')
    total_fill    = PF('solid', start_color='D9E1F2', end_color='D9E1F2')

    # Recompute for audit
    audit_df = df.groupby(['Category', 'Asset Type']).agg(
        mean_spv=('SPV Final Rating', 'mean'),
        mean_ho=('HO Final Rating', 'mean'),
        asset_wt=('Asset Weightage', 'first'),
    ).reset_index()
    audit_df['spv_contrib'] = audit_df['mean_spv'] * audit_df['asset_wt']
    audit_df['ho_contrib']  = audit_df['mean_ho']  * audit_df['asset_wt']
    cat_sums = audit_df.groupby('Category')[['spv_contrib','ho_contrib','asset_wt']].sum().rename(
        columns={'spv_contrib':'_cat_spv_raw','ho_contrib':'_cat_ho_raw','asset_wt':'_cat_wt_sum'})
    audit_df = audit_df.join(cat_sums, on='Category')
    audit_df['div_spv'] = audit_df['_cat_spv_raw'] / audit_df['_cat_wt_sum']
    audit_df['div_ho']  = audit_df['_cat_ho_raw']  / audit_df['_cat_wt_sum']

    _dw_ci2 = {k.strip().lower(): v for k, v in DEFAULT_DIV_WEIGHTS.items()}
    def _gdw(cat):
        return DEFAULT_DIV_WEIGHTS.get(cat) or _dw_ci2.get(cat.strip().lower(), 0)

    total_spv = 0; total_ho = 0
    for cat, grp in audit_df.groupby('Category', sort=False):
        for _, r in grp.iterrows():
            ws4.append([r['Category'], r['Asset Type'],
                        round(r['mean_spv'],4), round(r['mean_ho'],4),
                        round(r['asset_wt'],4), round(r['spv_contrib'],4), round(r['ho_contrib'],4),
                        round(r['_cat_wt_sum'],4), round(r['div_spv'],4), round(r['div_ho'],4),
                        _gdw(r['Category']), round(r['div_spv']*_gdw(r['Category'])/100,4),
                        round(r['div_ho']*_gdw(r['Category'])/100,4)])
            for cell in ws4[ws4.max_row]: cell.font, cell.alignment = dat_font, dat_align
        # subtotal per category
        dw = _gdw(cat); div_s = grp['div_spv'].iloc[0]; div_h = grp['div_ho'].iloc[0]
        ws4.append([f'  ► {cat} subtotal', '', '', '', round(grp['asset_wt'].sum(),4),
                    round(grp['spv_contrib'].sum(),4), round(grp['ho_contrib'].sum(),4),
                    round(grp['_cat_wt_sum'].iloc[0],4),
                    round(div_s,4), round(div_h,4),
                    dw, round(div_s*dw/100,4), round(div_h*dw/100,4)])
        for cell in ws4[ws4.max_row]:
            cell.font = Font(bold=True, name='Arial', size=9)
            cell.fill, cell.alignment = subtotal_fill, dat_align
        total_spv += div_s * dw / 100
        total_ho  += div_h * dw / 100

    ws4.append(['PROJECT TOTAL', '', '', '', '', '', '', '', '', '',
                '', round(total_spv,4), round(total_ho,4)])
    for cell in ws4[ws4.max_row]:
        cell.font = Font(bold=True, name='Arial', size=9)
        cell.fill, cell.alignment = total_fill, dat_align

    for col in ws4.columns:
        mx = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws4.column_dimensions[get_column_letter(col[0].column)].width = min(mx + 2, 32)

    # =========================================================================
    # Sheet 5: Abbrevations — dynamic, same format as reference file
    # =========================================================================
    ws5 = wb.create_sheet('Abbrevations')

    hdr_font_abv = Font(name='Arial', size=10, bold=True)
    dat_font_abv = Font(name='Arial', size=10)
    ctr_align    = Alignment(horizontal='center', vertical='center')
    lft_align    = Alignment(horizontal='left',   vertical='center')

    ws5.append(['S.no', 'Category', 'Category Abbrevations',
                'Division', 'Division Abbrevations',
                'Parameters', 'Parameter abbrevations'])
    for cell in ws5[1]:
        cell.font = hdr_font_abv
        cell.alignment = ctr_align

    # Build three independent sorted lists from data present in this file
    cat_rows   = sorted([(c, get_abbrev(c, SHEET3_ABBREV))
                         for c in set(df["Category"].dropna().tolist())])
    div_rows   = sorted([(a, get_abbrev(a, SHEET3_ABBREV))
                         for a in set(df["Asset Type"].dropna().tolist())])
    param_rows = sorted([(p, get_abbrev(p, SHEET3_ABBREV))
                         for p in set(df["Parameter"].dropna().tolist())])

    max_len = max(len(cat_rows), len(div_rows), len(param_rows))
    cat_rows   += [("", "")] * (max_len - len(cat_rows))
    div_rows   += [("", "")] * (max_len - len(div_rows))
    param_rows += [("", "")] * (max_len - len(param_rows))

    for i in range(max_len):
        cat, cab = cat_rows[i]
        div, dab = div_rows[i]
        prm, pab = param_rows[i]
        ws5.append([i + 1, cat, cab, div, dab, prm, pab])
        for j, cell in enumerate(ws5[ws5.max_row]):
            cell.font = dat_font_abv
            cell.alignment = ctr_align if j in (0, 2, 4, 6) else lft_align

    for col_letter, width in {"A": 7, "B": 38, "C": 21, "D": 51, "E": 21, "F": 61, "G": 20}.items():
        ws5.column_dimensions[col_letter].width = width
    ws5.freeze_panes = "A2"

    wb.save(output_path)
    log(f"\u2713 Saved: {os.path.basename(output_path)}")
    log(f"\n{'═'*55}")
    log(f"📊 PROJECT RESULTS (v7 — dynamic weights):")
    log(f"   SPV Project Rating : {round(proj_spv, 4)}")
    log(f"   HO  Project Rating : {round(proj_ho,  4)}")
    log(f"\n📋 DIVISION BREAKDOWN:")
    for _, row in div_grp.iterrows():
        log(f"   {row['Category']:<30} SPV={round(row['Division SPV'],4):>7}  "
            f"DIV_Rated={round(row['DIV SPV Rating'],4):>7}  (wt={row['Div Weightage']:.4f}%)")
    log(f"{'═'*55}")


# =============================================================================
# CLI + GUI ENTRY POINT
# =============================================================================

def run(ro_filepath, ref_filepath=None):
    if not os.path.exists(ro_filepath):
        print(f"ERROR: File not found: {ro_filepath}"); return
    if ref_filepath and not os.path.exists(ref_filepath):
        print(f"WARNING: Reference file not found: {ref_filepath}"); ref_filepath = None
    base = re.sub(r'^\d+_', '', os.path.splitext(os.path.basename(ro_filepath))[0])
    output_path = os.path.join(os.path.dirname(os.path.abspath(ro_filepath)), base + '_COMPUTED.xlsx')
    try:
        df, div_grp, tm = compute_all(ro_filepath, ref_filepath)
        write_output(df, div_grp, tm, output_path)
        print(f"\n✅ Done! Output saved to:\n   {output_path}")
    except Exception as e:
        import traceback; print(f"\n❌ Error: {e}"); traceback.print_exc()


def run_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog, scrolledtext, messagebox
    except ImportError:
        print("tkinter not available. Run: python ro_automation_v5.py <filepath>"); return

    root = tk.Tk(); root.title("KTIPL RO Automation v8")
    root.geometry("820x620"); root.configure(bg='#2b2b2b')

    tk.Label(root, text="KTIPL RO Automation v8 — 100% Accurate Calculations",
             font=('Arial', 14, 'bold'), fg='white', bg='#2b2b2b').pack(pady=10)
    tk.Label(root, text="Normalized division scores • Works with plain Excel or CSV • No reference file needed",
             font=('Arial', 9), fg='#aaaaaa', bg='#2b2b2b').pack()

    btn_frame = tk.Frame(root, bg='#2b2b2b'); btn_frame.pack(pady=8)
    log_area = scrolledtext.ScrolledText(root, width=96, height=19,
                                         font=('Consolas', 9), bg='#1e1e1e', fg='#d4d4d4')
    log_area.pack(padx=10, pady=5)

    def log(msg):
        log_area.insert(tk.END, msg + '\n'); log_area.see(tk.END); root.update()

    ro_paths = []; ref_path = tk.StringVar()

    def _native_open(title, multi=False):
        import platform, subprocess, tempfile
        home = os.path.expanduser("~")
        start_dir = next(
            (os.path.join(home, d) for d in ["Downloads","Desktop","Documents"]
             if os.path.isdir(os.path.join(home, d))), home)
        if platform.system() == "Windows":
            try:
                tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.txt', mode='w')
                tmp.close(); tmp_path = tmp.name
                mf = "$true" if multi else "$false"
                ps = f"""Add-Type -AssemblyName System.Windows.Forms
$d = New-Object System.Windows.Forms.OpenFileDialog
$d.Title='{title}'; $d.InitialDirectory='{start_dir}'
$d.Filter='RO Files (*.csv;*.xlsx;*.xls)|*.csv;*.xlsx;*.xls|All Files (*.*)|*.*'
$d.Multiselect={mf}; $d.RestoreDirectory=$true
if ($d.ShowDialog() -eq 'OK') {{ $d.FileNames | Out-File -FilePath '{tmp_path}' -Encoding UTF8 }}"""
                r = subprocess.run(["powershell","-NonInteractive","-WindowStyle","Hidden",
                                    "-ExecutionPolicy","Bypass","-Command",ps],
                                   capture_output=True, timeout=120)
                paths = []
                if os.path.exists(tmp_path):
                    with open(tmp_path,'r',encoding='utf-8-sig') as f:
                        paths = [l.strip() for l in f if l.strip() and os.path.isfile(l.strip())]
                    try: os.unlink(tmp_path)
                    except: pass
                if paths: return paths
                if r.returncode == 0: return []
            except Exception: pass
        ft = [("RO Files","*.csv *.xlsx *.xls"),("All files","*.*")]
        if multi:
            res = filedialog.askopenfilenames(title=title,initialdir=start_dir,filetypes=ft)
            return list(res) if res else []
        else:
            res = filedialog.askopenfilename(title=title,initialdir=start_dir,filetypes=ft)
            return [res] if res else []

    def select_ro():
        fps = _native_open("Select RO File(s) — CSV or Excel  [Ctrl+click for multiple]", multi=True)
        if fps:
            ro_paths.clear(); ro_paths.extend(fps)
            names = [os.path.basename(f) for f in fps]
            txt = names[0] if len(names)==1 else f"{len(names)} files  ({', '.join(names[:3])}{'...' if len(names)>3 else ''})"
            ro_lbl.config(text=f"File: {txt}", fg="#90ee90")

    def select_ref():
        fps = _native_open("Select Reference File (AST WTG / DIV WGT — optional)", multi=False)
        if fps:
            ref_path.set(fps[0])
            ref_lbl.config(text=f"REF: {os.path.basename(fps[0])}", fg="#90ee90")

    tk.Button(btn_frame, text="📂  Select File(s)  [CSV or Excel]", command=select_ro,
              font=('Arial',10,'bold'), bg='#0078d4', fg='white',
              padx=15, pady=6, relief='flat', cursor='hand2').grid(row=0,column=0,padx=5)
    tk.Button(btn_frame, text="📋  Reference File (optional)", command=select_ref,
              font=('Arial',10,'bold'), bg='#555555', fg='white',
              padx=15, pady=6, relief='flat', cursor='hand2').grid(row=0,column=1,padx=5)

    ro_lbl  = tk.Label(root, text="No file selected — accepts CSV or Excel (.xlsx)",
                       font=('Arial',9), fg='#aaaaaa', bg='#2b2b2b'); ro_lbl.pack()
    ref_lbl = tk.Label(root, text="Reference file: not needed — all weightages are built-in",
                       font=('Arial',9), fg='#888888', bg='#2b2b2b'); ref_lbl.pack()

    def do_compute():
        if not ro_paths:
            messagebox.showwarning("No File","Please select at least one RO file first."); return
        log_area.delete(1.0, tk.END)
        ref = ref_path.get() or None
        log(f"REF: {os.path.basename(ref) if ref else '(built-in defaults — no reference file needed)'}")
        log(f"Processing {len(ro_paths)} file(s)...\n{'─'*64}")
        success, failed, output_folders = 0, [], set()
        for ro_file in ro_paths:
            log(f"\n▶ {os.path.basename(ro_file)}")
            ro_dir = os.path.dirname(os.path.abspath(ro_file))
            base   = re.sub(r'^\d+_', '', os.path.splitext(os.path.basename(ro_file))[0])
            out    = os.path.join(ro_dir, base + '_COMPUTED.xlsx')
            log(f"  Output → {out}")
            try:
                df, div_grp, tm = compute_all(ro_file, ref_filepath=ref, log=log)
                write_output(df, div_grp, tm, out, log=log)
                output_folders.add(ro_dir); success += 1
            except Exception as e:
                import traceback
                log(f"  ❌ FAILED: {e}"); log(traceback.format_exc())
                failed.append(os.path.basename(ro_file))
        log(f"\n{'═'*64}")
        log(f"✅ Done: {success}/{len(ro_paths)} file(s) processed")
        for folder in sorted(output_folders): log(f"📁 {folder}")

        def open_folders():
            import subprocess, platform
            for folder in output_folders:
                if platform.system()=="Windows": subprocess.Popen(f'explorer "{folder}"')
                elif platform.system()=="Darwin": subprocess.Popen(["open",folder])
                else: subprocess.Popen(["xdg-open",folder])

        if failed:
            log(f"❌ Failed: {', '.join(failed)}")
            messagebox.showwarning("Partial",f"{success} done.\nFailed: {', '.join(failed)}")
        elif success > 0:
            if messagebox.askyesno("✅ Done!", f"All {success} file(s) processed!\n\nOpen output folder?"):
                open_folders()

    btn_frame2 = tk.Frame(root, bg='#2b2b2b'); btn_frame2.pack(pady=4)
    tk.Button(btn_frame2, text="⚙️  Compute Now", command=do_compute,
              font=('Arial',12,'bold'), bg='#e74c3c', fg='white',
              padx=20, pady=8, relief='flat', cursor='hand2').grid(row=0,column=0,padx=8)

    def open_last_folder():
        import subprocess, platform
        if not ro_paths: messagebox.showinfo("No file","Select an RO file first."); return
        folder = os.path.dirname(os.path.abspath(ro_paths[0]))
        if platform.system()=="Windows": subprocess.Popen(f'explorer "{folder}"')
        elif platform.system()=="Darwin": subprocess.Popen(["open",folder])
        else: subprocess.Popen(["xdg-open",folder])

    tk.Button(btn_frame2, text="📁  Open Output Folder", command=open_last_folder,
              font='Arial 10 bold', bg='#555555', fg='white',
              padx=12, pady=8, relief='flat', cursor='hand2').grid(row=0,column=1,padx=8)
    root.mainloop()


if __name__ == '__main__':
    if len(sys.argv) > 2:
        run(sys.argv[1], ref_filepath=sys.argv[2])
    elif len(sys.argv) > 1:
        run(sys.argv[1])
    else:
        run_gui()
