"""
cleaner.py — Clean, Config-Driven MGP Master Database Builder
Rebuilt from scratch to prevent merge suffix collisions (e.g., Model_id_x / Model_id_y),
keep 100% of parts & fasteners, and produce Option A Head-Noun-First Standard Part Names.

Pipeline stages:
  1. Load & normalize raw input schema (strictly isolates raw cols from derived cols)
  2. Load rule set (built-in defaults + optional rules.xlsx overrides; zero global mutation)
  3. Build Vehicle_Keys lookup (Model_id priority chain, polished keys, collision guard)
  4. Normalize Standard Part Name (Option A: Head-Noun-First) & classify Part_Role
  5. Compute Variant_Coverage (pooled per Car Model + Model Years) & DQ_Audit
  6. Validate output schema before atomic Excel write (temp file -> backup -> replace)
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
import os
import re
import shutil
import tempfile
import pandas as pd


# ==============================================================================
# 1. CONFIGURATION
# ==============================================================================
@dataclass(frozen=True)
class PipelineConfig:
    input_file: str = "all_parts_raw.xlsx"
    output_file: str = "mgp_master_database.xlsx"
    rules_file: str = "rules.xlsx"          # Optional external config workbook
    raw_sheet_name: str = "All Parts"
    model_id_sheet_name: str = "Model_id"
    create_backup: bool = True
    min_expected_rows: int = 100            # Safety gate against truncated exports
    merge_safe_collisions: bool = False     # Keep 'VXI (ABS)' and 'VXI ABS' separate

    core_dashboard_sheets: tuple[str, ...] = (
        "Air Conditioning",
        "Body",
        "Electrical",
        "Engine",
        "Suspension & Braking",
        "Transmission",
    )

    required_input_columns: tuple[str, ...] = (
        "Part Number",
        "Part Name",
        "MRP (₹)",
        "Car Model",
        "Model Years",
        "Applicable Variant",
        "Category",
    )

    output_columns: tuple[str, ...] = (
        "Vehicle_Key",
        "Model_Filter_Label",
        "Part Number",
        "Part Name",
        "Standard Part Name",
        "Part_Role",
        "MRP (₹)",
        "Car Model",
        "Model_id",
        "Model Years",
        "Applicable Variant",
        "Category",
        "Part Page",
    )


DEFAULT_WRAPPER_WORDS = {
    "ASSY", "ASSEMBLY", "COMP", "COMPONENT", "COMPLETE", "SUB", "UNIT", "SET",
    "KIT", "PART", "NOS", "PER", "PACK", "TYPE", "STD", "OS", "MODIFIED",
    "MINOR", "MAJOR",
}

DEFAULT_NOISE_AND_OPT_A_WORDS = {
    "NO", "BLACK", "BLAC", "BLA", "WHITE", "SILVER", "GREY", "GRAY", "BLUE",
    "RED", "BEIGE", "BROWN", "IVORY", "CREAM", "BORDEAUX", "GOLD", "GREEN",
    "ORANGE", "YELLOW", "CHROME", "CROME", "DARK", "LIGHT", "WARM", "MATT",
    "MATTE", "PAINT", "REQ", "PAINTREQ", "COLOR", "COLOUR", "COPPER", "BRONZE",
    "TITANIUM", "SLATE", "PEARL", "MIST", "GRAPHITE",
    "LXI", "VXI", "ZXI", "LDI", "VDI", "ZDI", "SIGMA", "DELTA", "ZETA", "ALPHA",
    "DSL", "PTRL", "PETROL", "DIESEL", "GASOLINE", "CNG", "LPG", "AMT", "AGS",
    "CVT", "AT", "MT", "YN4", "SX4", "SWIFT", "DZIRE", "BALENO", "BREZZA",
    "ERTIGA", "ERTIG", "WAGON", "WAGONR", "ALTO", "CELERIO", "CIAZ", "IGNIS",
    "FRONX", "JIMNY", "GYPSY", "OMNI", "EECO", "RITZ", "TOUR", "INVICTO",
    "VICTORIS", "STINGRAY", "NEW", "OLD", "HAND", "WITH", "WITHOUT", "FOR",
    "TO", "IN", "OF", "A", "S", "B", "F", "C", "W", "O", "CAR", "MI", "RE",
    "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT",
    "NOV", "DEC", "CLR", "PIERBURG", "KNIT", "LOOP", "LEATHER", "FABRIC",
    "VINYL", "GEAROSS", "SPEC", "OPT", "OPTIONAL", "NON", "RH", "LH", "R", "L",
    # Option A sub-positions merged into parent family (raw 'Part Name' preserves them)
    "UPPER", "UPR", "UPPE", "LOWER", "LWR", "TOP", "BOTTOM", "BTM",
    "INNER", "INR", "INN", "INNR", "OUTER", "OTR", "OUT", "INSIDE", "OUTSIDE",
    "CENTER", "CENTRE", "CTR", "MIDDLE", "MID",
}

DEFAULT_ABBREV_MAP = {
    "FR": "FRONT", "FRT": "FRONT", "RR": "REAR", "BK": "BACK",
    "DR": "DOOR", "BPR": "BUMPER", "BMPR": "BUMPER", "FNDR": "FENDER",
    "PNL": "PANEL", "BRKT": "BRACKET", "REINF": "REINFORCEMENT",
    "STRG": "STEERING", "SUSP": "SUSPENSION", "SPNSN": "SUSPENSION",
    "BRK": "BRAKE", "WTR": "WATER", "ENG": "ENGINE", "TRANS": "TRANSMISSION",
    "COND": "CONDENSER", "CONDR": "CONDENSER", "HTR": "HEATER",
    "ELEC": "ELECTRICAL", "CUSH": "CUSHION", "REV": "REVERSE",
    "DIFF": "DIFFERENTIAL", "SYNC": "SYNCHRONIZER", "TEMP": "TEMPERATURE",
    "PRESS": "PRESSURE", "POSN": "POSITION", "INTK": "INTAKE",
    "EXH": "EXHAUST", "ACCEL": "ACCELERATOR", "OPNG": "OPENING",
    "FLR": "FLOOR", "MBR": "MEMBER", "QTR": "QUARTER", "INST": "INSTRUMENT",
    "INSTR": "INSTRUMENT", "GRIL": "GRILLE", "GRILL": "GRILLE",
    "MLDG": "MOLDING", "MOULDING": "MOLDING", "SUPP": "SUPPORT",
    "BALAN": "BALANCER", "RCLNG": "RECLINING", "DMPR": "DAMPER",
    "RADITOR": "RADIATOR", "SUSPESNION": "SUSPENSION", "CONDENSOR": "CONDENSER",
    "EXT": "EXTENSION", "GARN": "GARNISH", "STRENGTH": "REINFORCEMENT",
    "W/S": "WEATHERSTRIP", "WS": "WEATHERSTRIP", "I/P": "INSTRUMENT PANEL",
    "A/C": "AC", "A/B": "AIRBAG", "MIR": "MIRROR", "LMP": "LAMP",
    "HD": "HEAD", "SHLD": "SHIELD", "PRTR": "PROTECTOR", "GLS": "GLASS",
    "WHL": "WHEEL", "CYL": "CYLINDER", "PMP": "PUMP", "SLV": "SLEEVE",
    "VLV": "VALVE", "HSG": "HOUSING", "SW": "SWITCH", "SNSR": "SENSOR",
    "MTR": "MOTOR", "DRV": "DRIVE", "SHFT": "SHAFT", "SPRG": "SPRING",
    "HEADRESTRAINT": "HEADREST", "FRR": "FRONT", "FRL": "FRONT",
    "RRR": "REAR", "RRL": "REAR", "MGU": "MGU", "CNG": "CNG", "AC": "AC",
}

DEFAULT_HEAD_NOUNS = {
    "REINFORCEMENT", "WEATHERSTRIP", "CROSSMEMBER", "EXTINGUISHER",
    "ACCELERATOR", "WINDSHIELD", "HEADLINER", "SPEEDOMETER", "INSTRUMENT",
    "COMPRESSOR", "EVAPORATOR", "ALTERNATOR", "TRANSMISSION", "DIFFERENTIAL",
    "SYNCHRONIZER", "CALIBRATOR", "ESCUTCHEON", "PROTECTOR", "INSULATOR",
    "SILENCER", "REGULATOR", "DEFLECTOR", "ORNAMENT", "STOPPER", "ABSORBER",
    "ACTUATOR", "CYLINDER", "RADIATOR", "CONDENSER", "HEADREST", "ARMREST",
    "SUNVISOR", "BALANCER", "RETAINER", "EXTENSION", "BRACKET", "GARNISH",
    "MOLDING", "SPOILER", "CONSOLE", "CARRIER", "BATTERY", "SHROUD", "SHIELD",
    "SPACER", "COLLAR", "GROMMET", "BUSHING", "MOUNTING", "BEARING", "PULLEY",
    "STRIKER", "DAMPER", "CUSHION", "PACKING", "HARNESS", "AIRBAG", "MODULE",
    "SENSOR", "SWITCH", "NOZZLE", "LOUVER", "ANTENNA", "SPEAKER", "ASHTRAY",
    "LIGHTER", "SUPPORT", "CHANNEL", "POCKET", "LINING", "WINDOW", "BUMPER",
    "FENDER", "GRILLE", "HANDLE", "MIRROR", "EMBLEM", "PILLAR", "MEMBER",
    "APRON", "FRAME", "PANEL", "COVER", "BEZEL", "HINGE", "LATCH", "GUARD",
    "VISOR", "WIPER", "BLADE", "MOTOR", "VALVE", "FILTER", "CLUTCH", "FLYWHEEL",
    "PISTON", "GASKET", "SPRING", "STRUT", "WHEEL", "PEDAL", "LEVER", "SHAFT",
    "GEAR", "CABLE", "PLATE", "STRIP", "STRAP", "CLAMP", "RIVET", "WASHER",
    "SCREW", "BOLT", "CLIP", "TRIM", "SASH", "TAPE", "LOCK", "WIRE", "PUMP",
    "HOSE", "PIPE", "TUBE", "TANK", "TRAY", "BASE", "STAY", "SEAL", "DUCT",
    "VENT", "LINK", "KNOB", "CORE", "FLAP", "STEP", "HOOD", "DOOR", "ROOF",
    "SILL", "RAIL", "MUDFLAP", "GLASS", "REINF", "LAMP", "PLUG", "STUD",
    "BUSH", "RING", "BAND", "MASK", "BOOT", "MAT", "PAD", "CAP", "NET",
    "ARM", "BOX", "KEY", "NUT", "PIN", "ROD", "BAR", "RIM", "HUB", "RUN",
    "FILM", "BRACE", "HOLDER", "GUIDE", "HOOK", "STOP", "STRING", "CARPET",
    "BELT", "CASE", "SHIM", "LABEL", "STICKER", "FASTENER", "JACK", "TOOL",
    "HORN", "RELAY", "FUSE", "COIL", "MUFFLER", "MANIFOLD", "CONTROLLER",
    "ECM", "ECU", "BCM", "CALIPER", "ROTOR", "DISC", "DRUM", "BOOSTER",
    "AXLE", "KNUCKLE", "BONNET", "SEAT", "BLOWER", "HEATER", "INTERCOOLER",
    "TURBOCHARGER", "INJECTOR", "THROTTLE", "STATOR", "STARTER", "CRANKSHAFT",
    "CAMSHAFT", "THERMOSTAT", "RESERVOIR", "SPONGE", "FELT", "SHEET",
    "SCRAPE", "SCOOP", "LENS", "BULB", "SOCKET", "FLANGE", "CIRCLIP",
    "COTTER", "ORING", "LINER", "TREAD", "BADGE", "DECAL", "MARK", "NAMEPLATE",
    "FLOOR", "DASH", "COWL", "BOARD", "GRIP", "DRIP", "BRKT", "PNL", "CUSH",
    "BOW", "CANISTER", "DAM", "HEADLAMP", "TAILLAMP", "FOGLAMP", "SLEEVE",
    "HOUSING", "SOLENOID", "RECTIFIER", "IGNITION", "SPARK", "SHOE", "CHAIN",
    "FORK", "JOINT", "RACE", "TENSIONER", "SLIDER", "HEAD", "BLOCK",
    "OILSEAL", "FAN", "RESISTOR", "ELEMENT", "SCREEN", "CARTRIDGE",
    "WIRINGHARNESS", "BRAKEPAD", "BRAKEDISC", "BRAKEDRUM", "BRAKESHOE",
    "SPARKPLUG", "BALLSTUD",
}

DEFAULT_FASTENER_HEADS = {
    "BOLT", "SCREW", "NUT", "WASHER", "RIVET", "CLIP", "CLAMP", "GROMMET",
    "ORING", "CIRCLIP", "COTTER", "STUD", "BALLSTUD", "PIN", "SPACER", "SHIM",
    "TAPE", "STICKER", "LABEL", "PACKING", "COLLAR", "RETAINER", "FASTENER",
    "PLUG", "RING", "KEY", "HOOK", "DAM", "SPONGE", "FELT", "STRING",
}

DEFAULT_CORE_HEADS = {
    "BUMPER", "DOOR", "FENDER", "HOOD", "BONNET", "ROOF", "WINDSHIELD",
    "GLASS", "MIRROR", "HEADLAMP", "TAILLAMP", "FOGLAMP", "LAMP", "AIRBAG",
    "REGULATOR", "RADIATOR", "COMPRESSOR", "CONDENSER", "EVAPORATOR",
    "ALTERNATOR", "STARTER", "ECM", "ECU", "BCM", "CONTROLLER", "MODULE",
    "SENSOR", "HARNESS", "WIRINGHARNESS", "CLUTCH", "FLYWHEEL", "STRUT",
    "ABSORBER", "CALIPER", "BOOSTER", "BRAKE", "BRAKEPAD", "BRAKEDISC",
    "BRAKEDRUM", "BRAKESHOE", "STEERING", "CRANKSHAFT", "CAMSHAFT", "PISTON",
    "MUFFLER", "MANIFOLD", "SPEEDOMETER", "HORN", "TURBOCHARGER", "INJECTOR",
    "INTERCOOLER", "THERMOSTAT", "PUMP", "FILTER", "BATTERY", "WHEEL", "AXLE",
    "SHAFT", "ROTOR", "DISC", "DRUM", "GEAR", "FAN", "SHOE", "SPRING",
    "CHAIN", "KNUCKLE", "BLOWER", "HEATER", "COIL", "RESISTOR", "TENSIONER",
    "SPARKPLUG", "ARM",
}

# Parent/assembly words that often modify a trailing sub-part in natural-order space strings
# e.g., "CLUTCH COVER ASSY" -> head is COVER, qualifier is CLUTCH ("Clutch Cover")
MODIFIER_SYSTEM_WORDS = {
    "CLUTCH", "BRAKE", "DOOR", "WINDOW", "FENDER", "BUMPER", "HOOD", "ROOF",
    "RADIATOR", "WATER", "OIL", "FUEL", "ENGINE", "WHEEL", "BATTERY", "SEAT",
    "FLOOR", "DASH", "COWL", "PILLAR", "STEERING", "TRANSMISSION", "QUARTER",
    "HEADLAMP", "TAILLAMP", "FOGLAMP", "AIR", "AC", "TIMING", "EXHAUST",
    "INTAKE", "CYLINDER", "GEAR", "CRANKSHAFT", "CAMSHAFT", "SUSPENSION",
}

PROTECTED_WORDS = {
    "COVERED", "COVERAGE", "PANELING", "HOUSING", "SUPPORTING", "BRACKETS",
    "HANDLES", "MIRRORS", "PANELS", "COVERS", "GRILLES", "BUMPERS", "FENDERS",
    "HINGES", "LATCHES", "GUARDS", "PLATES", "CLAMPS", "RIVETS", "WASHERS",
    "SCREWS", "BOLTS", "CLIPS", "CABLES", "TUBES", "PIPES", "HOSES", "SEALS",
    "TANKS", "TRAYS", "LOCKS", "WIRES", "TAPES", "PADS", "CAPS", "MATS",
    "BOXES", "ARMS", "NETS", "BASES", "STAYS", "DUCTS", "VENTS", "LINKS",
    "KNOBS", "FILMS", "BRACES", "HOLDERS", "GUIDES", "STRAPS", "STRIPS",
    "HOOKS", "FRAMES", "GLASSES", "BOARDS", "WEATHERSTRIP", "GARNISHES",
    "PACKING", "STOPPER", "BALANCER", "RETAINER", "EXTENSION", "MOUNTING",
    "BUSHING", "BEARING", "STRIKER", "CUSHION", "DEFLECTOR", "INSULATOR",
    "PROTECTOR", "REGULATOR", "SILENCER", "COMPRESSOR", "COMPONENT", "COMPLETE",
    "CONTROLLER", "CONDENSER", "CONNECTION", "CONNECTOR", "CONTACT",
    "PASSENGER", "DOORSTEP", "ARMATURE", "PINION", "PISTON", "POCKET",
    "PLATFORM", "STRENGTH", "HANDLEBAR", "MATING", "NETWORK", "CAPACITOR",
    "CAPSULE", "BOARDING", "SWITCHBOARD", "HOLDING", "GUARDING", "LOCKING",
    "SEALING", "FRAMING", "TRIMMER", "BOLTING", "MODULE",
}

UNGLUE_SAFE = sorted({
    "REINFORCEMENT", "WEATHERSTRIP", "CROSSMEMBER", "EXTINGUISHER",
    "ESCUTCHEON", "PROTECTOR", "INSULATOR", "SILENCER", "REGULATOR",
    "DEFLECTOR", "ORNAMENT", "STOPPER", "ABSORBER", "ACTUATOR",
    "HEADREST", "ARMREST", "SUNVISOR", "BALANCER", "RETAINER",
    "EXTENSION", "BRACKET", "GARNISH", "MOLDING", "MOULDING",
    "SPOILER", "CONSOLE", "CARRIER", "SHROUD", "SHIELD", "SPACER",
    "COLLAR", "GROMMET", "BUSHING", "MOUNTING", "BEARING", "PULLEY",
    "STRIKER", "DAMPER", "CUSHION", "PACKING", "HARNESS", "AIRBAG",
    "MODULE", "SENSOR", "SWITCH", "NOZZLE", "LOUVER", "SUPPORT",
    "LINING", "BUMPER", "FENDER", "GRILLE", "HANDLE", "MIRROR",
    "EMBLEM", "PILLAR", "MEMBER", "PANEL", "COVER", "BEZEL",
    "HINGE", "LATCH", "GUARD", "VISOR", "WIPER", "CABLE", "PLATE",
    "CLAMP", "RIVET", "WASHER", "SCREW", "BOLT", "CLIP", "TRIM",
    "SASH", "TAPE", "LOCK", "HOSE", "PIPE", "TUBE", "TANK", "TRAY",
    "BASE", "STAY", "SEAL", "DUCT", "VENT", "LINK", "KNOB", "FILM",
    "BRACE", "HOLDER", "GUIDE", "STRAP", "STRIP", "CASE", "HOOK",
    "FRAME", "FLOOR", "BOARD", "GLASS", "GRIP", "PAD", "CAP", "NET",
    "BOX", "MAT", "ARM", "BULB", "BLADE", "SPRING", "CLUTCH",
    "PUMP", "VALVE", "FILTER", "LAMP", "WIRE", "HOOD", "DOOR",
    "GASKET", "CHAIN", "BELT", "SHOE", "FAN",
}, key=len, reverse=True)
UNGLUE_RX = re.compile(r"^(" + "|".join(UNGLUE_SAFE) + r")(?=[A-Z]{2,}|I/P)", re.IGNORECASE)

COMP_GLUED_RX = re.compile(
    r"(?<![A-Za-z])COMP(?=(?:FRONT|REAR|FR|RR|SIDE|BACK|DOOR|FLOOR|ROOF|HOOD|STEERING|"
    r"RADIATOR|BUMPER|FENDER|GRILLE|ENGINE|OIL|FUEL|WATER|BRAKE|CLUTCH|"
    r"DASH|COWL|PILLAR|CROSS|BATTERY|PANEL|SEAT|LOCK|LATCH|HINGE|TRIM|"
    r"FILTER|HOSE|PIPE|BRACKET|COVER|GUARD|MOUNT|STRUT))",
    re.IGNORECASE,
)

# Letter boundaries (?<![A-Za-z]) / (?![A-Za-z]) treat underscores (_) as separators
GLUED_FIXES = (
    (re.compile(r"(?<![A-Za-z])(ASSEMBLY|ASSY)(?=[A-Z]{3,})", re.IGNORECASE), r"\1 "),
    (COMP_GLUED_RX, " "),
    (re.compile(r"(?<![A-Za-z])BALL\s*STUD(?![A-Za-z])", re.IGNORECASE), "BALLSTUD"),
    (re.compile(r"^(BALLSTUD)(?=[A-Z]{2,})", re.IGNORECASE), r"BALL STUD "),
    (re.compile(r"(?<![A-Za-z])CASEHEATER(?![A-Za-z])", re.IGNORECASE), "CASE HEATER"),
    (re.compile(r"(?<![A-Za-z])CASEBLOWER(?![A-Za-z])", re.IGNORECASE), "CASE BLOWER"),
    (re.compile(r"(?<![A-Za-z])GRILLERADIATOR(?![A-Za-z])", re.IGNORECASE), "GRILLE RADIATOR"),
    (re.compile(r"(?<![A-Za-z])PULLEYWATER(?![A-Za-z])", re.IGNORECASE), "PULLEY WATER PUMP"),
    (re.compile(r"(?<![A-Za-z])BELTWATER(?![A-Za-z])", re.IGNORECASE), "BELT WATER PUMP"),
    (re.compile(r"(?<![A-Za-z])HOUSINGOIL(?![A-Za-z])", re.IGNORECASE), "HOUSING OIL SEAL"),
    (re.compile(r"(?<![A-Za-z])SETCONTACT(?![A-Za-z])", re.IGNORECASE), "CONTACT"),
    (re.compile(r"(?<![A-Za-z])SETMAIN(?![A-Za-z])", re.IGNORECASE), "MAIN"),
    (re.compile(r"(?<![A-Za-z])COMPOIL(?![A-Za-z])", re.IGNORECASE), "OIL"),
    (re.compile(r"(?<![A-Za-z])SLEEVEHIGH(?![A-Za-z])", re.IGNORECASE), "SLEEVE HIGH SPEED SYNCHRONIZER"),
    (re.compile(r"(?<![A-Za-z])HEAD\s*LAMP(?![A-Za-z])|(?<![A-Za-z])HEADLIGHT(?![A-Za-z])", re.IGNORECASE), "HEADLAMP"),
    (re.compile(r"(?<![A-Za-z])TAIL\s*LAMP(?![A-Za-z])", re.IGNORECASE), "TAILLAMP"),
    (re.compile(r"(?<![A-Za-z])FOG\s*LAMP(?![A-Za-z])", re.IGNORECASE), "FOGLAMP"),
    (re.compile(r"(?<![A-Za-z])OIL\s+SEAL(?![A-Za-z])", re.IGNORECASE), "OILSEAL"),
    (re.compile(r"(?<![A-Za-z])WIRING\s+HARNESS(?![A-Za-z])|(?<![A-Za-z])HARNESS[_\s]+WIRING(?![A-Za-z])", re.IGNORECASE), "WIRINGHARNESS"),
    (re.compile(r"(?<![A-Za-z])SPARK\s+PLUG(?![A-Za-z])", re.IGNORECASE), "SPARKPLUG"),
    (re.compile(r"(?<![A-Za-z])FRR(?![A-Za-z])", re.IGNORECASE), "FR R"),
    (re.compile(r"(?<![A-Za-z])FRL(?![A-Za-z])", re.IGNORECASE), "FR L"),
    (re.compile(r"(?<![A-Za-z])RRR(?![A-Za-z])", re.IGNORECASE), "RR R"),
    (re.compile(r"(?<![A-Za-z])RRL(?![A-Za-z])", re.IGNORECASE), "RR L"),
    (re.compile(r"(?<![A-Za-z])PAINTREQ(?![A-Za-z])|(?<![A-Za-z])NO\s*PAINT\s*REQ(?![A-Za-z])", re.IGNORECASE), ""),
)

SPECIAL_FORMAT = {
    "HEADLAMP": "Headlamp",
    "TAILLAMP": "Tail Lamp",
    "FOGLAMP": "Fog Lamp",
    "BALLSTUD": "Ball Stud",
    "OILSEAL": "Oil Seal",
    "WIRINGHARNESS": "Wiring Harness",
    "BRAKEPAD": "Brake Pad",
    "BRAKEDISC": "Brake Disc",
    "BRAKEDRUM": "Brake Drum",
    "BRAKESHOE": "Brake Shoe",
    "SPARKPLUG": "Spark Plug",
}

ACRONYMS = {
    "AC", "ABS", "CNG", "LPG", "ECM", "ECU", "BCM", "EPS", "HVAC",
    "AGS", "LED", "USB", "MGU", "AWD", "EGR", "DPF",
}

SKIP_DIR_TOKENS = {"LEFT", "RIGHT", "FRONT", "REAR", "FR", "FRT", "RR", "LH", "RH", "L", "R"}
UNMAPPED_VEHICLE_KEY = "UN|UNKNOWN|NOT LISTED"


# ==============================================================================
# 2. RULE SET (NO MUTATED MODULE GLOBALS)
# ==============================================================================
@dataclass
class RuleSet:
    exact_overrides: dict[str, str] = field(default_factory=dict)
    wrapper_words: set[str] = field(default_factory=lambda: set(DEFAULT_WRAPPER_WORDS))
    noise_words: set[str] = field(default_factory=lambda: set(DEFAULT_NOISE_AND_OPT_A_WORDS))
    abbrev_map: dict[str, str] = field(default_factory=lambda: dict(DEFAULT_ABBREV_MAP))
    head_nouns: set[str] = field(default_factory=lambda: set(DEFAULT_HEAD_NOUNS))
    fastener_heads: set[str] = field(default_factory=lambda: set(DEFAULT_FASTENER_HEADS))
    core_heads: set[str] = field(default_factory=lambda: set(DEFAULT_CORE_HEADS))


def load_rules(rules_path: str) -> RuleSet:
    rs = RuleSet()
    p = Path(rules_path)
    if not p.exists():
        return rs

    try:
        xls = pd.ExcelFile(p)
        if "Exact_Overrides" in xls.sheet_names:
            ov = _clean_headers(pd.read_excel(xls, sheet_name="Exact_Overrides"))
            if {"Part Name", "Standard Part Name"}.issubset(ov.columns):
                ov = ov.dropna(subset=["Part Name", "Standard Part Name"])
                for pn, std in zip(ov["Part Name"], ov["Standard Part Name"]):
                    k = _clean_str(pn).upper()
                    v = _clean_str(std)
                    if k and v and v != "0":
                        rs.exact_overrides[k] = v

        def _extend_set(sheet_name: str, col_name: str, target: set[str]) -> None:
            if sheet_name in xls.sheet_names:
                df_tab = _clean_headers(pd.read_excel(xls, sheet_name=sheet_name))
                if col_name in df_tab.columns:
                    for val in df_tab[col_name].dropna():
                        cleaned = _clean_str(val).upper()
                        if cleaned:
                            target.add(cleaned)

        _extend_set("Head_Nouns", "Head_Noun", rs.head_nouns)
        _extend_set("Fastener_Head_Nouns", "Head_Noun", rs.fastener_heads)
        _extend_set("Core_Head_Nouns", "Head_Noun", rs.core_heads)
        print(f"  [Rules] Loaded '{rules_path}' ({len(rs.exact_overrides)} exact overrides).")
    except Exception as exc:
        print(f"  [!] Could not read optional '{rules_path}': {exc}. Using built-in defaults.")
    return rs


# ==============================================================================
# 3. GENERAL HELPERS & STRICT SCHEMA GUARDRAILS
# ==============================================================================
def _clean_str(val) -> str:
    if val is None or pd.isna(val):
        return ""
    return re.sub(r"\s+", " ", str(val).replace("\u00a0", " ")).strip()


def _clean_headers(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [
        re.sub(r"\s+", " ", str(c).replace("\ufeff", "").replace("\u00a0", " ")).strip()
        for c in df.columns
    ]
    return df


def _parse_mrp_series(series: pd.Series) -> pd.Series:
    cleaned = (
        series.fillna("")
        .astype(str)
        .str.replace("₹", "", regex=False)
        .str.replace("Rs.", "", regex=False, case=False)
        .str.replace(",", "", regex=False)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


def _safe_sheet_name(name: str, used: set[str]) -> str:
    sanitized = re.sub(r"[:\\/?*\[\]]", " ", str(name)).strip() or "Sheet"
    base = sanitized[:31].rstrip()
    candidate = base
    counter = 2
    while candidate.lower() in used:
        suffix = f"_{counter}"
        candidate = f"{base[: 31 - len(suffix)].rstrip()}{suffix}"
        counter += 1
    used.add(candidate.lower())
    return candidate


def _assert_no_merge_collisions(df: pd.DataFrame, context: str) -> None:
    suffix_cols = [c for c in df.columns if c.endswith(("_x", "_y"))]
    if suffix_cols:
        raise RuntimeError(f"Merge collision detected during {context}: unexpected columns {suffix_cols}")


# ==============================================================================
# 4. INGESTION & RAW/DERIVED SEPARATION
# ==============================================================================
def load_raw_parts(cfg: PipelineConfig) -> tuple[pd.DataFrame, pd.Series | None]:
    """Load raw sheet, enforce required schema, and isolate any pre-existing Model_id column."""
    p = Path(cfg.input_file)
    if not p.exists():
        raise FileNotFoundError(f"Input file '{cfg.input_file}' not found.")

    xls = pd.ExcelFile(p)
    if cfg.raw_sheet_name not in xls.sheet_names:
        raise ValueError(f"Sheet '{cfg.raw_sheet_name}' not found in '{cfg.input_file}'. Found: {xls.sheet_names}")

    df = _clean_headers(pd.read_excel(xls, sheet_name=cfg.raw_sheet_name))
    missing = [c for c in cfg.required_input_columns if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required column(s) in '{cfg.raw_sheet_name}': {missing}")
    if len(df) < cfg.min_expected_rows:
        raise ValueError(
            f"Safety gate triggered: only {len(df)} rows in '{cfg.raw_sheet_name}' (< {cfg.min_expected_rows})."
        )

    # Preserve any pre-existing Model_id strictly as a fallback lookup
    raw_model_id_backup = df["Model_id"].copy() if "Model_id" in df.columns else None

    # Keep ONLY clean raw columns so pre-existing derived columns (Model_id, Vehicle_Key,
    # Standard Part Name, Part_Role, etc.) can never trigger _x/_y merge collisions
    keep_raw = list(cfg.required_input_columns)
    if "Part Page" in df.columns:
        keep_raw.append("Part Page")
    raw_clean = df[keep_raw].copy()
    if "Part Page" not in raw_clean.columns:
        raw_clean["Part Page"] = ""

    raw_clean["Part Number"] = raw_clean["Part Number"].map(_clean_str)
    raw_clean["Part Name"] = raw_clean["Part Name"].map(_clean_str)
    raw_clean["Category"] = raw_clean["Category"].map(_clean_str).replace("", "Uncategorized")
    raw_clean["Part Page"] = raw_clean["Part Page"].map(_clean_str)
    raw_clean["MRP (₹)"] = _parse_mrp_series(raw_clean["MRP (₹)"])

    for vcol in ("Car Model", "Model Years", "Applicable Variant"):
        cleaned = raw_clean[vcol].map(_clean_str)
        raw_clean[vcol] = cleaned.mask(cleaned == "", pd.NA)

    return raw_clean, raw_model_id_backup


def load_model_id_table(
    cfg: PipelineConfig,
    raw_df: pd.DataFrame,
    raw_model_id_backup: pd.Series | None,
) -> tuple[pd.DataFrame, list[str]]:
    """
    Authoritative Car Model -> Model_id mapping:
      Priority 1: Model_id sheet in input workbook
      Priority 2: Non-blank Model_id column from raw All Parts (if it existed)
      Priority 3: Deterministic unique generated code (flagged in DQ_Audit)
    """
    notes: list[str] = []
    lookup: dict[str, tuple[str, str]] = {}

    xls = pd.ExcelFile(cfg.input_file)
    if cfg.model_id_sheet_name in xls.sheet_names:
        mid = _clean_headers(pd.read_excel(xls, sheet_name=cfg.model_id_sheet_name))
        if mid.shape[1] >= 2:
            mid = mid.iloc[:, :2].copy()
            mid.columns = ["Car Model", "Model_id"]
            for cm, code in zip(mid["Car Model"], mid["Model_id"]):
                cm_s, code_s = _clean_str(cm), _clean_str(code).upper()
                if cm_s and code_s:
                    lookup.setdefault(cm_s.upper(), (cm_s, code_s))
    else:
        notes.append(f"Sheet '{cfg.model_id_sheet_name}' missing; using fallback codes.")

    if raw_model_id_backup is not None:
        for cm, code in zip(raw_df["Car Model"], raw_model_id_backup):
            cm_s, code_s = _clean_str(cm), _clean_str(code).upper()
            if cm_s and code_s and cm_s.upper() not in lookup:
                lookup[cm_s.upper()] = (cm_s, code_s)

    used_codes = {v[1] for v in lookup.values()}
    generated_models: list[str] = []
    raw_models = sorted({m for m in raw_df["Car Model"].dropna().astype(str) if m.strip()})
    for cm_s in raw_models:
        mk = cm_s.upper()
        if mk in lookup:
            continue
        letters = re.sub(r"[^A-Z0-9]", "", mk)
        base_code = (letters[:2] if len(letters) >= 2 else (letters + "X")[:2]) or "MD"
        code = base_code
        seq = 1
        while code in used_codes:
            code = f"{base_code[0]}{seq}" if seq < 10 else f"{base_code}{seq}"
            seq += 1
        used_codes.add(code)
        lookup[mk] = (cm_s, code)
        generated_models.append(f"{cm_s}->{code}")

    if generated_models:
        notes.append(f"Auto-generated Model_id for missing models: {', '.join(generated_models)}")

    rows = [{"Car Model": v[0], "Model_id": v[1], "_model_key": k} for k, v in sorted(lookup.items())]
    mid_df = pd.DataFrame(rows, columns=["Car Model", "Model_id", "_model_key"])

    dup_codes = mid_df[mid_df.duplicated("Model_id", keep=False)]
    if not dup_codes.empty:
        notes.append(
            "Duplicate Model_id code(s) found: "
            + ", ".join(f"{r['Car Model']}={r['Model_id']}" for _, r in dup_codes.iterrows())
        )

    return mid_df, notes


# ==============================================================================
# 5. STANDARD PART NAME NORMALIZATION (OPTION A: HEAD-NOUN-FIRST)
# ==============================================================================
def _unglue_leading_head(text: str, rs: RuleSet) -> str:
    s = text.strip()
    for rx, rep in GLUED_FIXES:
        s = rx.sub(rep, s)
    s = re.sub(r"\s+", " ", s).strip()
    first_word = re.split(r"[\s_\-,]", s, maxsplit=1)[0].upper()
    if first_word in PROTECTED_WORDS:
        return s
    m = UNGLUE_RX.match(s)
    if m and first_word not in rs.head_nouns and not first_word.endswith(("ING", "ERS", "TION")):
        prefix = m.group(1)
        s = prefix + " " + s[len(prefix):]
    return s


def _pre_extract_side_pos(text: str) -> tuple[str, str, str]:
    safe = re.sub(r"\bWAGON[\s\-]?R\b", "WAGONR", text, flags=re.IGNORECASE)
    has_left = bool(re.search(r"(?:^|[\s_\-/\(\,])(LEFT\s+HAND\s+SIDE|LEFT\s+HAND|LEFT|LH|L)(?:$|[\s_\-/\(\)\,])", safe, re.IGNORECASE))
    has_right = bool(re.search(r"(?:^|[\s_\-/\(\,])(RIGHT\s+HAND\s+SIDE|RIGHT\s+HAND|RIGHT|RH|R)(?:$|[\s_\-/\(\)\,])", safe, re.IGNORECASE))
    has_front = bool(re.search(r"(?:^|[\s_\-/\(\,])(FRONT|FR|FRT)(?:$|[\s_\-/\(\)\,])", safe, re.IGNORECASE))
    has_rear = bool(re.search(r"(?:^|[\s_\-/\(\,])(REAR|RR)(?:$|[\s_\-/\(\)\,])", safe, re.IGNORECASE))

    if re.search(r"(?:REAR|RR)\s*VIEW", safe, re.IGNORECASE):
        has_rear = False
    if not has_left and re.search(r"_\s*(?:L|LH)\s*\(", safe, re.IGNORECASE):
        has_left = True
    if not has_right and re.search(r"_\s*(?:R|RH)\s*\(", safe, re.IGNORECASE):
        has_right = True

    side = "Left" if (has_left and not has_right) else ("Right" if (has_right and not has_left) else "")
    pos = "Front" if (has_front and not has_rear) else ("Rear" if (has_rear and not has_front) else "")
    return safe, side, pos


def _expand_and_clean_tokens(s: str, rs: RuleSet) -> list[str]:
    s = re.sub(r"(?<![A-Za-z])W\s*/\s*S(?![A-Za-z])", "WEATHERSTRIP", s, flags=re.IGNORECASE)
    s = re.sub(r"(?<![A-Za-z])I\s*/\s*P(?![A-Za-z])", "INSTRUMENT PANEL", s, flags=re.IGNORECASE)
    s = re.sub(r"(?<![A-Za-z])A\s*/\s*C(?![A-Za-z])", "AC", s, flags=re.IGNORECASE)
    s = re.sub(r"(?<![A-Za-z])A\s*/\s*B(?![A-Za-z])", "AIRBAG", s, flags=re.IGNORECASE)
    s = re.sub(r"(?<![A-Za-z])W\s*/\s*O(?![A-Za-z])", "", s, flags=re.IGNORECASE)
    s = re.sub(r"(?<![A-Za-z])O\s*S\s*R\s*V(?![A-Za-z])", "SIDE VIEW MIRROR", s, flags=re.IGNORECASE)
    s = re.sub(r"(?<![A-Za-z])I\s*S\s*R\s*V(?![A-Za-z])", "INSIDE VIEW MIRROR", s, flags=re.IGNORECASE)
    s = re.sub(r"[^A-Za-z\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()

    out: list[str] = []
    for tok in s.split():
        tu = tok.upper()
        if tu in rs.abbrev_map:
            for part in rs.abbrev_map[tu].split():
                if part not in rs.wrapper_words and part not in rs.noise_words and part not in SKIP_DIR_TOKENS:
                    out.append(part)
        elif tu in rs.wrapper_words or tu in rs.noise_words or tu in SKIP_DIR_TOKENS or len(tu) <= 1:
            continue
        else:
            out.append(tu)
    return out


def _format_token(t: str) -> str:
    if t in SPECIAL_FORMAT:
        return SPECIAL_FORMAT[t]
    return t if t in ACRONYMS else t.title()


def _classify_part_role(head: str, qual_tokens: list[str], category_str: str, rs: RuleSet) -> str:
    if head in rs.fastener_heads:
        return "Hardware & Fasteners"
    if head == "PAD" and "BRAKE" in qual_tokens:
        return "Core Part"
    if head == "PANEL" and any(k in qual_tokens for k in ("DOOR", "FENDER", "HOOD", "BONNET", "QUARTER", "ROOF", "BACK")):
        return "Core Part"
    if head in rs.core_heads:
        return "Core Part"
    cat_low = str(category_str or "").lower()
    if head not in {"MOLDING", "GARNISH", "COVER", "BRACKET", "GRILLE", "TRIM", "WEATHERSTRIP"} and any(
        k in cat_low for k in ("bolts & screws", "hardware", "fasteners", "clips & clamps", "battery bolt", "sticker", "emblem")
    ):
        return "Hardware & Fasteners"
    return "Sub-Assembly / Trim"


def normalize_option_a(raw_name: str, category_str: str, rs: RuleSet) -> tuple[str, str]:
    orig = re.sub(r"^[\.\-\s]+", "", _clean_str(raw_name))

    # Tier 1: Exact override from rules.xlsx
    if orig.upper() in rs.exact_overrides:
        override_name = rs.exact_overrides[orig.upper()]
        words = [w.upper() for w in re.sub(r"[^A-Za-z\s]", " ", override_name).split()]
        if words:
            return override_name, _classify_part_role(words[-1], words[:-1], category_str, rs)
        return "General Part", "Sub-Assembly / Trim"

    # Un-glue leading head nouns & compound terms BEFORE extracting directional tokens
    unglued = _unglue_leading_head(orig, rs)
    safe, side, pos = _pre_extract_side_pos(unglued)

    no_paren = re.sub(r"\([^)]*\)", " ", safe)
    no_paren = re.sub(r"\(.*$", " ", no_paren).strip(" _-,")
    no_paren = re.sub(r"\b(ASSEMBLY|VISOR|BACK|DOOR|PANEL|TRIM)(L|R)\b", r"\1", no_paren, flags=re.IGNORECASE)

    # Dedicated mirror check (only when mirror/glass itself leads, never overwrites COVER_/BRACKET_)
    space_copy = re.sub(r"\s+", " ", re.sub(r"[_,]", " ", no_paren)).strip()
    if re.search(r"\bREAR\s*VIEW\b|\bRR\s*VIEW\b|\bVIEW\s*MIRROR\b|\bO\s*S\s*R\s*V\b|\bI\s*S\s*R\s*V\b", space_copy, re.IGNORECASE):
        first_tok = space_copy.split()[0].upper() if space_copy.split() else ""
        if first_tok in {"MIRROR", "O", "I", "OSRV", "ISRV"}:
            if re.search(r"\bINSIDE\b|\bI\s*S\s*R\s*V\b", space_copy, re.IGNORECASE):
                return "Inside View Mirror", "Core Part"
            return f"{side} Side View Mirror".strip(), "Core Part"
        if first_tok == "GLASS":
            return f"{side} Side View Mirror Glass".strip(), "Core Part"

    # Tier 2: Head-Noun-First split on '_' or ',' (inverted EPC grammar)
    head_tokens: list[str] = []
    qual_tokens: list[str] = []
    sep_match = re.search(r"[_,]", no_paren)
    if sep_match:
        left_toks = _expand_and_clean_tokens(no_paren[:sep_match.start()].strip(), rs)
        right_toks = _expand_and_clean_tokens(no_paren[sep_match.end():].strip(), rs)
        if not left_toks and right_toks:
            if right_toks[0] in rs.head_nouns:
                head_tokens, qual_tokens = [right_toks[0]], right_toks[1:]
            else:
                head_tokens, qual_tokens = [right_toks[-1]], right_toks[:-1]
        elif left_toks:
            head_tokens = [left_toks[0]]
            qual_tokens = right_toks + left_toks[1:]
    else:
        all_toks = _expand_and_clean_tokens(no_paren, rs)
        if all_toks:
            # Prefer head-last when first token is a system modifier and last token is a head noun
            # e.g., "CLUTCH COVER ASSY" -> "Clutch Cover", "BATTERY TRAY" -> "Battery Tray"
            if len(all_toks) >= 2 and all_toks[0] in MODIFIER_SYSTEM_WORDS and all_toks[-1] in rs.head_nouns:
                head_tokens, qual_tokens = [all_toks[-1]], all_toks[:-1]
            elif all_toks[0] in rs.head_nouns:
                head_tokens, qual_tokens = [all_toks[0]], all_toks[1:]
            elif all_toks[-1] in rs.head_nouns:
                head_tokens, qual_tokens = [all_toks[-1]], all_toks[:-1]
            else:
                found_idx = next((i for i in range(len(all_toks) - 1, -1, -1) if all_toks[i] in rs.head_nouns), None)
                if found_idx is not None:
                    head_tokens = [all_toks[found_idx]]
                    qual_tokens = all_toks[:found_idx] + all_toks[found_idx + 1:]
                else:
                    head_tokens, qual_tokens = [all_toks[-1]], all_toks[:-1]

    # Tier 3: Category leaf fallback
    if not head_tokens:
        cat_last = _clean_str(category_str).split(">")[-1]
        cat_toks = _expand_and_clean_tokens(cat_last, rs)
        if cat_toks:
            head_tokens, qual_tokens = [cat_toks[-1]], cat_toks[:-1]
        else:
            return "General Part", "Sub-Assembly / Trim"

    head = head_tokens[0].upper()
    clean_qual: list[str] = []
    seen_q = {head}
    if side:
        seen_q.add(side.upper())
    if pos:
        seen_q.add(pos.upper())
    for qt in qual_tokens:
        qtu = qt.upper()
        if qtu not in seen_q:
            seen_q.add(qtu)
            clean_qual.append(qtu)
    clean_qual = clean_qual[:3]

    parts: list[str] = []
    if side:
        parts.append(side)
    if pos:
        parts.append(pos)
    parts.extend(_format_token(t) for t in clean_qual)
    parts.append(_format_token(head))
    std_name = re.sub(r"\s+", " ", " ".join(parts)).strip()
    role = _classify_part_role(head, clean_qual, category_str, rs)
    return std_name, role


# ==============================================================================
# 6. VEHICLE KEYS & COVERAGE
# ==============================================================================
def _polish_model_name(val) -> str:
    s = _clean_str(val).upper()
    if not s:
        return "UNMAPPED"
    return "WAGON R" if s == "WAGONR" else s


def _polish_model_years(val) -> str:
    s = _clean_str(val)
    if not s:
        return "UNKNOWN"
    return re.sub(r"\s+", " ", re.sub(r"\s*-\s*", "-", s))


def _polish_variant(val, model_name) -> str:
    s = _clean_str(val).upper()
    if not s or "NOT LISTED" in s:
        return "NOT LISTED"
    s = s.replace(":", " ")
    s = re.sub(r"\(\s*OPTIONAL\s*\)", "(O)", s)
    s = re.sub(r"\s+\(O\)", "(O)", s)
    s = re.sub(r"\s+\+", "+", s)
    s = re.sub(r"\+(?=[A-Z0-9])", "+ ", s)
    s = re.sub(r"\bAIR\s+BAG\b", "AIRBAG", s)
    s = re.sub(r"\bDUAL\s+A\s+B\b", "DUAL A/B", s)
    s = re.sub(r"\(\s*WITH\s+ABS\s*\)", "ABS", s)
    s = re.sub(r"\(\s*W/O\s+ABS\s*\)", "NO ABS", s)
    s = re.sub(r"\(\s*ABS\s*\)", "ABS", s)
    m_up = _clean_str(model_name).upper()
    if m_up == "SUPER CARRY":
        s = re.sub(r"^SUPER\s+CARRY\s+", "", s)
    if m_up == "WAGONR":
        s = re.sub(r"^WAGON-?R\s+", "", s)
    return re.sub(r"\s+", " ", s).strip()


def build_vehicle_keys(raw_df: pd.DataFrame, mid_df: pd.DataFrame, cfg: PipelineConfig) -> pd.DataFrame:
    dv = raw_df[["Car Model", "Model Years", "Applicable Variant"]].drop_duplicates().reset_index(drop=True)
    dv["_model_key"] = dv["Car Model"].fillna("").astype(str).str.strip().str.upper()

    mid_map = dict(zip(mid_df["_model_key"], mid_df["Model_id"]))
    dv["Model_id"] = dv["_model_key"].map(mid_map).fillna("UN")
    dv.drop(columns=["_model_key"], inplace=True)

    dv["Car_Model_Clean"] = dv["Car Model"].map(_polish_model_name)
    dv["Model_Years_Clean"] = dv["Model Years"].map(_polish_model_years)
    dv["Variant_Clean"] = [
        _polish_variant(v, m) for v, m in zip(dv["Applicable Variant"], dv["Car Model"])
    ]
    dv["Vehicle_Key"] = dv["Model_id"] + "|" + dv["Model_Years_Clean"] + "|" + dv["Variant_Clean"]
    dv["DQ_Flag"] = ""

    unmapped_mask = dv["Car Model"].isna()
    dv.loc[unmapped_mask, "Variant_Clean"] = "NOT LISTED"
    dv.loc[unmapped_mask, "Vehicle_Key"] = UNMAPPED_VEHICLE_KEY
    dv.loc[unmapped_mask, "DQ_Flag"] = "Unmapped: Car Model blank on source site"

    if not cfg.merge_safe_collisions:
        dup_mask = dv.duplicated("Vehicle_Key", keep=False)
        for idx in dv[dup_mask].index:
            orig_v = _clean_str(dv.loc[idx, "Applicable Variant"]).upper()
            if "(ABS)" in orig_v:
                dv.loc[idx, "Variant_Clean"] = re.sub(r"\bABS\b", "(ABS)", dv.loc[idx, "Variant_Clean"], count=1)
                dv.loc[idx, "Vehicle_Key"] = (
                    f"{dv.loc[idx, 'Model_id']}|{dv.loc[idx, 'Model_Years_Clean']}|{dv.loc[idx, 'Variant_Clean']}"
                )
                dv.loc[idx, "DQ_Flag"] = "Collision preserved: verify against sibling variant"

        still_dup = dv.duplicated("Vehicle_Key", keep=False)
        for seq, idx in enumerate(dv[still_dup].index, start=1):
            dv.loc[idx, "Variant_Clean"] = f"{dv.loc[idx, 'Variant_Clean']} [{seq}]"
            dv.loc[idx, "Vehicle_Key"] = (
                f"{dv.loc[idx, 'Model_id']}|{dv.loc[idx, 'Model_Years_Clean']}|{dv.loc[idx, 'Variant_Clean']}"
            )
            dv.loc[idx, "DQ_Flag"] = "Generic collision suffix added"

    dv["Model_Filter_Label"] = [
        "UNMAPPED | Not Listed on Site" if is_un else f"{m} | {y} | {v}"
        for is_un, m, y, v in zip(unmapped_mask, dv["Car_Model_Clean"], dv["Model_Years_Clean"], dv["Variant_Clean"])
    ]

    if dv["Vehicle_Key"].duplicated().any():
        raise RuntimeError("Primary key invariant violated: duplicate Vehicle_Key entries remain.")
    if dv["Model_Filter_Label"].duplicated().any():
        lbl_dups = dv.duplicated("Model_Filter_Label", keep=False)
        for idx in dv[lbl_dups].index:
            dv.loc[idx, "Model_Filter_Label"] = f"{dv.loc[idx, 'Model_Filter_Label']} ({dv.loc[idx, 'Model_id']})"

    return dv


def attach_vehicle_keys(master_df: pd.DataFrame, vk_df: pd.DataFrame) -> pd.DataFrame:
    merge_cols = ["Car Model", "Model Years", "Applicable Variant"]
    derived_on_right = ["Vehicle_Key", "Model_Filter_Label", "Model_id", "Car_Model_Clean", "Model_Years_Clean"]

    left = master_df.drop(columns=[c for c in derived_on_right if c in master_df.columns]).copy()
    right = vk_df[merge_cols + derived_on_right].copy()

    key_cols = []
    for c in merge_cols:
        kc = f"_join_{c}"
        key_cols.append(kc)
        left[kc] = left[c].fillna("__NULL__").astype(str)
        right[kc] = right[c].fillna("__NULL__").astype(str)

    merged = left.merge(
        right[key_cols + derived_on_right],
        on=key_cols,
        how="left",
        validate="many_to_one",
    ).drop(columns=key_cols)

    _assert_no_merge_collisions(merged, "attach_vehicle_keys")
    return merged


def build_variant_coverage(master_df: pd.DataFrame, vk_df: pd.DataFrame) -> pd.DataFrame:
    real_df = master_df[master_df["Vehicle_Key"] != UNMAPPED_VEHICLE_KEY].copy()
    if real_df.empty:
        return pd.DataFrame()

    gen_bench = (
        real_df.groupby(["Car_Model_Clean", "Model_Years_Clean"])["Standard Part Name"]
        .nunique()
        .rename("Benchmark_Parts")
    )
    gen_core_bench = (
        real_df[real_df["Part_Role"] == "Core Part"]
        .groupby(["Car_Model_Clean", "Model_Years_Clean"])["Standard Part Name"]
        .nunique()
        .rename("Core_Benchmark_Parts")
    )

    var_parts = real_df.groupby("Vehicle_Key")["Standard Part Name"].nunique().rename("Variant_Parts")
    var_skus = real_df.groupby("Vehicle_Key")["Part Number"].nunique().rename("Variant_SKUs")
    var_core = (
        real_df[real_df["Part_Role"] == "Core Part"]
        .groupby("Vehicle_Key")["Standard Part Name"]
        .nunique()
        .rename("Core_Variant_Parts")
    )

    cov = vk_df[vk_df["Car_Model_Clean"] != "UNMAPPED"][
        ["Vehicle_Key", "Model_Filter_Label", "Car_Model_Clean", "Model_id", "Model_Years_Clean", "Variant_Clean"]
    ].copy()
    cov = cov.merge(gen_bench, on=["Car_Model_Clean", "Model_Years_Clean"], how="left")
    cov = cov.merge(gen_core_bench, on=["Car_Model_Clean", "Model_Years_Clean"], how="left")
    cov = cov.merge(var_parts, on="Vehicle_Key", how="left")
    cov = cov.merge(var_skus, on="Vehicle_Key", how="left")
    cov = cov.merge(var_core, on="Vehicle_Key", how="left")

    for col in ("Benchmark_Parts", "Core_Benchmark_Parts", "Variant_Parts", "Variant_SKUs", "Core_Variant_Parts"):
        cov[col] = pd.to_numeric(cov[col], errors="coerce").fillna(0).astype(int)

    cov["Missing_Parts"] = (cov["Benchmark_Parts"] - cov["Variant_Parts"]).clip(lower=0)
    bench_safe = cov["Benchmark_Parts"].replace(0, pd.NA)
    core_safe = cov["Core_Benchmark_Parts"].replace(0, pd.NA)

    cov["Coverage_Pct"] = pd.to_numeric((cov["Variant_Parts"] / bench_safe) * 100.0, errors="coerce").fillna(0.0).round(1)
    cov["Missing_Pct"] = (100.0 - cov["Coverage_Pct"]).round(1)
    cov["Core_Coverage_Pct"] = pd.to_numeric((cov["Core_Variant_Parts"] / core_safe) * 100.0, errors="coerce").fillna(0.0).round(1)

    cov = cov.sort_values(
        ["Car_Model_Clean", "Model_Years_Clean", "Coverage_Pct"],
        ascending=[True, True, False],
    ).reset_index(drop=True)
    return cov


# ==============================================================================
# 7. ATOMIC EXCEL WRITER
# ==============================================================================
def write_workbook_atomically(output_path: str, sheet_map: dict[str, pd.DataFrame], create_backup: bool) -> str:
    try:
        import xlsxwriter  # noqa: F401
        engine = "xlsxwriter"
        engine_kwargs = {"options": {"strings_to_urls": False}}
    except ImportError:
        engine = "openpyxl"
        engine_kwargs = {}

    target = Path(output_path).resolve()
    tmp_fd, tmp_name = tempfile.mkstemp(prefix=f".{target.stem}_", suffix=".xlsx", dir=str(target.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)

    try:
        with pd.ExcelWriter(tmp_path, engine=engine, engine_kwargs=engine_kwargs) as writer:
            used_names: set[str] = set()
            written_pairs: list[tuple[str, pd.DataFrame]] = []
            for raw_sname, df_sheet in sheet_map.items():
                safe_name = _safe_sheet_name(raw_sname, used_names)
                df_sheet.to_excel(writer, sheet_name=safe_name, index=False)
                written_pairs.append((safe_name, df_sheet))

            if engine == "xlsxwriter":
                wb = writer.book
                hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "border": 1})
                for safe_name, df_sheet in written_pairs:
                    ws = writer.sheets[safe_name]
                    for ci, col_name in enumerate(df_sheet.columns):
                        ws.write(0, ci, col_name, hdr_fmt)
                    ws.freeze_panes(1, 0)
                    if len(df_sheet) > 0:
                        ws.autofilter(0, 0, len(df_sheet), len(df_sheet.columns) - 1)
                    if safe_name in ("Vehicle_Keys", "Variant_Coverage", "DQ_Audit", "Model_id"):
                        for ci, col_name in enumerate(df_sheet.columns):
                            col_max = int(df_sheet[col_name].astype(str).str.len().max()) if len(df_sheet) > 0 else 10
                            ws.set_column(ci, ci, min(max(len(str(col_name)), col_max) + 2, 48))

        if create_backup and target.exists():
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = target.with_name(f"{target.stem}_backup_{ts}{target.suffix}")
            shutil.copy2(target, backup_path)
            print(f"  [Backup] Saved previous master copy to '{backup_path.name}'")

        try:
            os.replace(tmp_path, target)
            return str(target)
        except PermissionError:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            fallback = target.with_name(f"{target.stem}_open_fallback_{ts}{target.suffix}")
            os.replace(tmp_path, fallback)
            print(f"  [!] '{target.name}' is open in Excel. Saved cleanly to: '{fallback.name}'")
            return str(fallback)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


# ==============================================================================
# 8. PIPELINE ORCHESTRATION
# ==============================================================================
def run_pipeline(cfg: PipelineConfig) -> dict:
    print(f"Step 1/5: Loading '{cfg.input_file}' and validating schema...")
    raw_df, raw_model_id_backup = load_raw_parts(cfg)
    rs = load_rules(cfg.rules_file)
    mid_df, model_notes = load_model_id_table(cfg, raw_df, raw_model_id_backup)
    for note in model_notes:
        print(f"  [Model_id] {note}")

    print("Step 2/5: Normalizing unique (Part Name, Category) pairs (Option A, 100% parts kept)...")
    uniq_pairs = raw_df[["Part Name", "Category"]].drop_duplicates().reset_index(drop=True)
    norm_results = [
        normalize_option_a(pn, cat, rs)
        for pn, cat in zip(uniq_pairs["Part Name"], uniq_pairs["Category"])
    ]
    uniq_pairs["Standard Part Name"] = [r[0] for r in norm_results]
    uniq_pairs["Part_Role"] = [r[1] for r in norm_results]

    master_df = raw_df.merge(uniq_pairs, on=["Part Name", "Category"], how="left", validate="many_to_one")
    _assert_no_merge_collisions(master_df, "normalize_merge")
    master_df["Dashboard_Sheet"] = master_df["Category"].str.split(">").str[0].str.strip()
    master_df.loc[master_df["Dashboard_Sheet"] == "", "Dashboard_Sheet"] = "Uncategorized"

    print("Step 3/5: Building Vehicle_Keys sheet and attaching keys to all rows...")
    vk_full = build_vehicle_keys(master_df, mid_df, cfg)
    master_df = attach_vehicle_keys(master_df, vk_full)

    missing_out = [c for c in cfg.output_columns if c not in master_df.columns]
    if missing_out:
        raise RuntimeError(f"Output schema check failed before writing: missing {missing_out}")

    raw_row_count = len(master_df)
    master_df = (
        master_df.drop_duplicates(subset=["Dashboard_Sheet", "Vehicle_Key", "Part Number"], keep="first")
        .sort_values(by=["Dashboard_Sheet", "Vehicle_Key", "Part_Role", "Standard Part Name", "Part Number"])
        .reset_index(drop=True)
    )
    dropped_dups = raw_row_count - len(master_df)

    sku_counts = master_df.groupby("Vehicle_Key")["Part Number"].nunique().rename("Unique_SKUs")
    std_counts = master_df.groupby("Vehicle_Key")["Standard Part Name"].nunique().rename("Unique_Std_Names")
    vehicle_keys_sheet = (
        vk_full.merge(sku_counts, on="Vehicle_Key", how="left")
        .merge(std_counts, on="Vehicle_Key", how="left")
        .rename(columns={
            "Car Model": "Car_Model_Raw",
            "Model Years": "Model_Years_Raw",
            "Applicable Variant": "Variant_Raw",
        })[
            [
                "Vehicle_Key",
                "Model_Filter_Label",
                "Car_Model_Clean",
                "Model_id",
                "Model_Years_Clean",
                "Variant_Clean",
                "Unique_SKUs",
                "Unique_Std_Names",
                "Car_Model_Raw",
                "Model_Years_Raw",
                "Variant_Raw",
                "DQ_Flag",
            ]
        ]
        .sort_values(["Car_Model_Clean", "Model_Years_Clean", "Variant_Clean"])
        .reset_index(drop=True)
    )

    print("Step 4/5: Calculating Variant_Coverage & DQ_Audit...")
    coverage_sheet = build_variant_coverage(master_df, vk_full)

    zero_cnt = int((master_df["Standard Part Name"].astype(str).str.strip() == "0").sum())
    blank_cnt = int(master_df["Standard Part Name"].isna().sum() + (master_df["Standard Part Name"].astype(str).str.strip() == "").sum())
    bad_char_cnt = int(master_df["Standard Part Name"].str.contains(r"[^a-zA-Z\s]", regex=True, na=False).sum())
    null_vk_cnt = int(master_df["Vehicle_Key"].isna().sum())
    invalid_mrp_cnt = int((master_df["MRP (₹)"].isna() | (master_df["MRP (₹)"] <= 0)).sum())
    unmapped_rows = int((master_df["Vehicle_Key"] == UNMAPPED_VEHICLE_KEY).sum())
    collision_cnt = int(vehicle_keys_sheet["DQ_Flag"].str.contains("Collision|Generic collision", na=False).sum())

    lost_head_total = 0
    for prefix in ("CAP_", "COVER_", "BRACKET_", "HOLDER_", "CLIP_", "GRILLE_"):
        sub = uniq_pairs[uniq_pairs["Part Name"].str.upper().str.startswith(prefix)]
        lost_head_total += int((~sub["Standard Part Name"].str.upper().str.contains(prefix.rstrip("_"), na=False)).sum())

    role_counts = master_df["Part_Role"].value_counts().to_dict()
    cov_range = (
        f"{coverage_sheet['Coverage_Pct'].min()}% - {coverage_sheet['Coverage_Pct'].max()}%"
        if not coverage_sheet.empty
        else "N/A"
    )

    dq_rows = [
        {"Check": "Raw rows in input", "Value": int(len(raw_df)), "Status": "INFO", "Note": cfg.input_file},
        {"Check": "Duplicate (Sheet, Vehicle_Key, Part Number) removed", "Value": int(dropped_dups), "Status": "INFO", "Note": "Kept first occurrence"},
        {"Check": "Total master rows kept (all parts & screws)", "Value": int(len(master_df)), "Status": "PASS", "Note": "Zero price/hardware filters applied"},
        {"Check": "Unique Part Numbers", "Value": int(master_df["Part Number"].nunique()), "Status": "PASS", "Note": "Across all categories"},
        {"Check": "Unique Standard Part Names (Option A)", "Value": int(master_df["Standard Part Name"].nunique()), "Status": "INFO", "Note": "Head-Noun-First normalized"},
        {"Check": "Core Part rows", "Value": int(role_counts.get("Core Part", 0)), "Status": "INFO", "Note": "Primary assemblies & body panels"},
        {"Check": "Sub-Assembly / Trim rows", "Value": int(role_counts.get("Sub-Assembly / Trim", 0)), "Status": "INFO", "Note": "Grilles, brackets, covers, trims"},
        {"Check": "Hardware & Fasteners rows", "Value": int(role_counts.get("Hardware & Fasteners", 0)), "Status": "INFO", "Note": "Bolts, screws, clips, nuts, tapes"},
        {"Check": "Standard Part Name == '0'", "Value": zero_cnt, "Status": "PASS" if zero_cnt == 0 else "FAIL", "Note": "Must be 0"},
        {"Check": "Blank / Null Standard Part Names", "Value": blank_cnt, "Status": "PASS" if blank_cnt == 0 else "FAIL", "Note": "Must be 0"},
        {"Check": "Special chars / digits in Standard Part Name", "Value": bad_char_cnt, "Status": "PASS" if bad_char_cnt == 0 else "WARN", "Note": "Letters & spaces only"},
        {"Check": "Head-noun mismatch (CAP/COVER/BRACKET/HOLDER/CLIP/GRILLE)", "Value": lost_head_total, "Status": "PASS" if lost_head_total == 0 else "WARN", "Note": "Checks sub-parts kept true head noun"},
        {"Check": "Unique Vehicle_Keys (incl. UNMAPPED)", "Value": int(len(vehicle_keys_sheet)), "Status": "PASS" if vehicle_keys_sheet["Vehicle_Key"].duplicated().sum() == 0 else "FAIL", "Note": "Primary key for dashboard dropdown"},
        {"Check": "Null Vehicle_Key rows", "Value": null_vk_cnt, "Status": "PASS" if null_vk_cnt == 0 else "FAIL", "Note": "Must be 0"},
        {"Check": "Unmapped source rows (blank Car Model)", "Value": unmapped_rows, "Status": "FLAG" if unmapped_rows > 0 else "PASS", "Note": f"Mapped to {UNMAPPED_VEHICLE_KEY}"},
        {"Check": "Collision-preserved variants", "Value": collision_cnt, "Status": "FLAG" if collision_cnt > 0 else "PASS", "Note": "Check DQ_Flag in Vehicle_Keys"},
        {"Check": "Invalid / Blank / <=0 MRP rows", "Value": invalid_mrp_cnt, "Status": "PASS" if invalid_mrp_cnt == 0 else "FLAG", "Note": "Kept for review; never dropped"},
        {"Check": "Variant_Coverage range (min% to max%)", "Value": cov_range, "Status": "PASS", "Note": "Pooled per Car Model + Model Years"},
    ]
    for note in model_notes:
        dq_rows.append({"Check": "Model_id Lookup Note", "Value": "SEE NOTE", "Status": "FLAG", "Note": note})
    dq_audit = pd.DataFrame(dq_rows)

    out_cols = list(cfg.output_columns)
    found_cats = sorted(master_df["Dashboard_Sheet"].unique().tolist())
    ordered_cats = [c for c in cfg.core_dashboard_sheets if c in found_cats] + [
        c for c in found_cats if c not in cfg.core_dashboard_sheets
    ]

    sheets_to_write: dict[str, pd.DataFrame] = {"Vehicle_Keys": vehicle_keys_sheet}
    if not coverage_sheet.empty:
        sheets_to_write["Variant_Coverage"] = coverage_sheet
    for cat in ordered_cats:
        sub = master_df.loc[master_df["Dashboard_Sheet"] == cat, out_cols]
        if not sub.empty:
            sheets_to_write[cat] = sub
    sheets_to_write["Model_id"] = mid_df[["Car Model", "Model_id"]]
    sheets_to_write["DQ_Audit"] = dq_audit

    print(f"Step 5/5: Writing '{cfg.output_file}' atomically...")
    saved_path = write_workbook_atomically(cfg.output_file, sheets_to_write, cfg.create_backup)

    print("\n" + "=" * 64)
    print("MASTER DATABASE REBUILD COMPLETE")
    print("=" * 64)
    print(f"Output File                : {saved_path}")
    print(f"Total Rows Kept            : {len(master_df):,}")
    print(f"Unique Part Numbers        : {master_df['Part Number'].nunique():,}")
    print(f"Unique Standard Part Names : {master_df['Standard Part Name'].nunique():,}")
    print(f"Vehicle_Keys               : {len(vehicle_keys_sheet):,} (unmapped rows: {unmapped_rows:,})")
    print(f"Zeros / Blanks / Bad Chars : {zero_cnt} / {blank_cnt} / {bad_char_cnt}")
    print(f"Head-Noun Mismatches       : {lost_head_total}")
    print(f"Sheets Written             : {list(sheets_to_write.keys())}")
    print("=" * 64)

    return {
        "saved_path": saved_path,
        "rows": len(master_df),
        "unique_skus": int(master_df["Part Number"].nunique()),
        "unique_std": int(master_df["Standard Part Name"].nunique()),
        "dq_audit": dq_audit,
        "sheets": list(sheets_to_write.keys()),
    }


def main() -> None:
    run_pipeline(PipelineConfig())


if __name__ == "__main__":
    main()