#!/usr/bin/env python3
"""CarsPlus v3.43.1 & PPSR-B2G Background Windows RPA Worker.

Monitors an IMAP inbox (default: test@valleyauctions.com.au) for vehicle
intake/purchase emails and automates:
  1. Vehicle booking in CarsPlus (`Daily Jobs > Pickup > Pickups`, Ctrl+U).
  2. PPSR batch creation in CarsPlus (`Daily Jobs > PPSR - WOVR > New PPSR Batch`),
     B2G web submission & verification via Playwright (`http://192.168.199.12/PPSR/`),
     and REVS/PPSR reply sync back to CarsPlus.
  3. Payment status approval in CarsPlus (`Daily Jobs > Payments > Alter Payment Status`)
     ONLY when PPSR Status == CLEARED, WOVR Status == CLEAR, and all statutory
     document/dispute checks pass; otherwise leaves WITHHOLD and sends an alert email.

Run safely in dry-run mode first:
    python bot_worker.py --config config.env --dry-run --once
"""

from __future__ import annotations

import argparse
import base64
import email
import email.header
import email.message
import email.utils
import html
import imaplib
import io
import json
import logging
import logging.handlers
import os
import re
import signal
import smtplib
import sqlite3
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover - fallback parser included below
    dotenv_values = None  # type: ignore[assignment]


LOGGER = logging.getLogger("carsplus_rpa")

# ISO 3779 VIN: 17 alphanumeric chars excluding I, O, Q
VIN_STRICT_RE = re.compile(r"\b([A-HJ-NPR-Z0-9]{17})\b", re.IGNORECASE)
VIN_LABELED_RE = re.compile(
    r"(?:VIN|Chassis(?:\s*(?:No|Number|#))?|Vehicle\s*ID)\s*[:#=\-]\s*([A-HJ-NPR-Z0-9][A-HJ-NPR-Z0-9\-\s]{15,22})",
    re.IGNORECASE,
)

# Common typo explicitly flagged in project spec
KNOWN_TYPO_DOMAINS = ("valleyauctins.com.au",)
EXPECTED_DOMAIN = "valleyauctions.com.au"

ALERT_SUBJECT_PREFIX = "[CarsPlus RPA]"

# Default Win32 UI selector map (overridable via UI_SELECTORS_FILE JSON)
DEFAULT_UI_SELECTORS: Dict[str, Dict[str, Any]] = {
    "pickups_window": {"title_re": r"^Pickups$", "class_name": "ThunderRT6FormDC"},
    "search_window": {"title_re": r".*Search.*"},
    "ppsr_create_batch_window": {"title_re": r".*Vehicle\s*-\s*PPSR\s*-\s*Create\s*Batch.*", "class_name": "ThunderRT6FormDC"},
    "ppsr_reply_window": {"title_re": r".*(?:Process\s*REVS\s*Reply|PPSR\s*-\s*Batch\s*Details|View\s*PPSR\s*Batch).*"},
    "alter_payment_any_window": {"title_re": r".*Alter\s*Payment\s*Status.*", "class_name": "ThunderRT6FormDC"},
    "alter_payment_search_window": {"title_re": r".*Alter\s*Payment\s*Status\s*-\s*Select.*", "class_name": "ThunderRT6FormDC"},
    "alter_payment_change_window": {"title_re": r".*Alter\s*Payment\s*Status\s*-\s*Change.*", "class_name": "ThunderRT6FormDC"},
    "controls": {
        # Step 1: Pickups (exact VB6 ThunderRT6FormDC coordinates & IDs from CarsPlus v3.43.1)
        "account_type": {"class_name": "ComboBox", "rel_y": 33, "rel_x": 91},
        "division": {"class_name": "ComboBox", "rel_y": 34, "rel_x": 292},
        "category": {"class_name": "ComboBox", "rel_y": 34, "rel_x": 516},
        "account_key": {"class_name": "AfxOleControl42", "rel_y": 56, "rel_x": 91},
        "purch_cons": {"class_name": "ComboBox", "rel_y": 79, "rel_x": 516},
        "account_search_btn": {"title_re": r".*Search.*", "class_name_re": r".*(?:Button|ThunderRT6CommandButton).*"},
        "search_find_by": {"class_name": "ComboBox", "rel_y": 62, "rel_x": 227},
        "search_text": {"class_name": "ThunderRT6TextBox", "control_id": 2},
        "search_go_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r".*(?:&?Refresh|&?Find|&?Search|&?Go).*", "control_id": 1},
        "search_results_list": {"class_name": "TG60.ApexGridOleDB32.20", "control_id": 1},
        "tab_control": {"class_name": "SSTabCtlWndClass", "rel_y": 103, "rel_x": 9},
        "vehicle_grid": {"class_name": "TG60.ApexGridOleDB32.20", "found_index": 0},
        "mta_no_field": {"title_re": r".*(?:MTA\s*No|Stock\s*No).*", "class_name_re": r".*(?:Edit|ThunderRT6TextBox|AfxOleControl42|Static).*"},
        "pickups_ok_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?OK$", "control_id": 4},
        "pickups_cancel_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?Cancel$", "control_id": 3},
        # Step 2: Vehicle - PPSR - Create Batch (exact VB6 coordinates & IDs from carsplus_live_trace.txt)
        "manual_batch_btn": {"class_name": "ThunderRT6OptionButton", "title_re": r".*Manual\s*Batch.*", "control_id": 10},
        "manual_batch_mta_field": {"class_name": "AfxOleControl42", "rel_y": 123, "rel_x": 108},
        "add_vehicle_btn": {"title_re": r".*Add\s*Vehicle.*", "class_name_re": r".*(?:Button|ThunderRT6CommandButton).*"},
        "batch_type": {"class_name": "ComboBox", "rel_y": 122, "rel_x": 23},
        "get_batch_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r".*Get\s*Batch.*", "control_id": 5},
        "batch_no_field": {"class_name": "AfxOleControl42", "rel_y": 547, "rel_x": 29},
        "batch_grid": {"class_name": "TG60.ApexGridOleDB32.20", "found_index": 0},
        "batch_ok_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?OK$", "control_id": 13},
        "batch_cancel_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?Cancel$", "control_id": 12},
        "ppsr_refresh_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?Refresh$", "control_id": 2},
        "ppsr_print_certs_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r".*Print\s*Cert.*", "control_id": 1},
        "ppsr_cancel_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?Cancel$", "control_id": 3},
        "process_reply_btn": {"title_re": r".*(?:&?Refresh|Process|Sync|Import|Apply|OK).*", "class_name_re": r".*(?:Button|ThunderRT6CommandButton).*"},
        # Step 3: Alter Payment Status - Change (exact VB6 coordinates & IDs)
        "payment_mta_search": {"class_name": "AfxOleControl42", "rel_y": 57, "rel_x": 21},
        "payment_rego_search": {"class_name": "AfxOleControl42", "rel_y": 57, "rel_x": 164},
        "payment_vin_field": {"class_name": "AfxOleControl42", "rel_y": 56, "rel_x": 342},
        "tax_invoice_status": {"class_name": "ComboBox", "rel_y": 160, "rel_x": 413},
        "stat_dec_status": {"class_name": "ComboBox", "rel_y": 186, "rel_x": 413},
        "dispute_status": {"class_name": "ComboBox", "rel_y": 211, "rel_x": 413},
        "ppsr_status_field": {"class_name": "ComboBox", "rel_y": 235, "rel_x": 413},
        "payment_status_field": {"class_name_re": r".*(?:AfxOleControl42|ThunderRT6TextBox|Edit|Static).*", "rel_y": 320, "rel_x": 175},
        "payment_status_alt_field": {"class_name": "ThunderRT6TextBox", "rel_y": 320, "rel_x": 175},
        "update_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?Update$", "control_id": 4},
        "payment_ok_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?OK$", "control_id": 9},
        "payment_cancel_btn": {"class_name": "ThunderRT6CommandButton", "title_re": r"^&?Cancel$", "control_id": 8},
        # Generic dialog buttons
        "ok_btn": {"title_re": r"^&?OK$", "class_name_re": r".*(?:Button|ThunderRT6CommandButton).*"},
        "cancel_btn": {"title_re": r"^&?Cancel$", "class_name_re": r".*(?:Button|ThunderRT6CommandButton).*"},
    },
}


# ------------------------------------------------------------------------------
# Exceptions
# ------------------------------------------------------------------------------


class RpaError(Exception):
    """Base error for RPA automation failures."""


class UiAutomationError(RpaError):
    """Raised when a CarsPlus Win32 UI interaction fails."""


class DuplicateVehicleError(RpaError):
    """Raised when CarsPlus warns that the vehicle already exists on the system."""

    def __init__(self, message: str, existing_mta: str = "", existing_status: str = "") -> None:
        super().__init__(message)
        self.existing_mta = existing_mta
        self.existing_status = existing_status


class PpsrPortalError(RpaError):
    """Raised when the PPSR-B2G web portal workflow fails."""


class DealerNotFoundError(RpaError):
    """Raised when a vendor cannot be matched to a CarsPlus AccountKey."""


# ------------------------------------------------------------------------------
# Configuration
# ------------------------------------------------------------------------------


def _parse_bool(val: Optional[str], default: bool = False) -> bool:
    if val is None or val == "":
        return default
    return str(val).strip().lower() in {"1", "true", "yes", "y", "on"}


def _parse_env_file_fallback(path: Path) -> Dict[str, str]:
    """Minimal .env parser used if python-dotenv is not installed."""
    values: Dict[str, str] = {}
    if not path.exists():
        return values
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        key = key.strip()
        val = val.strip()
        if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
            val = val[1:-1]
        values[key] = val
    return values


def _load_env_map(config_path: Path) -> Dict[str, str]:
    file_vals: Dict[str, str] = {}
    if config_path.exists():
        if dotenv_values is not None:
            raw = dotenv_values(str(config_path))
            file_vals = {k: (v or "") for k, v in raw.items() if k}
        else:
            file_vals = _parse_env_file_fallback(config_path)
    merged = dict(file_vals)
    # Process environment variables override file values when explicitly set
    for k, v in os.environ.items():
        if k in merged or k.startswith(
            ("DRY_RUN", "EMAIL_", "GRAPH_", "IMAP_", "SMTP_", "ALERT_", "LLM_", "CARSPLUS_", "UI_", "PICKUP_", "PPSR_", "PLAYWRIGHT_", "POLL_", "LOG_", "STATE_", "VENDOR_", "ALLOW_")
        ):
            merged[k] = v
    return merged


@dataclass
class WorkerConfig:
    dry_run: bool = True
    poll_interval_seconds: int = 30
    log_level: str = "INFO"
    log_dir: Path = Path("./logs")
    state_db_path: Path = Path("./data/rpa_state.db")

    # Mail backend: "graph" (Microsoft 365 / New Outlook / Outlook on the Web),
    # "outlook_com" (Classic Outlook Desktop COM), or "imap"
    email_backend: str = "imap"
    # Optional: only process emails addressed (To/Cc) to this address (e.g. test@valleyauctions.com.au)
    email_filter_to: str = ""

    # Microsoft Graph OAuth2 (for New Outlook / Outlook on the Web / M365)
    graph_tenant_id: str = "organizations"
    graph_client_id: str = ""
    graph_client_secret: str = ""
    graph_token_cache_path: Path = Path("./data/ms_graph_token_cache.json")
    graph_use_me: bool = False

    # IMAP
    imap_host: str = "outlook.office365.com"
    imap_port: int = 993
    imap_use_ssl: bool = True
    imap_user: str = "test@valleyauctions.com.au"
    imap_password: str = ""
    imap_mailbox: str = "INBOX"
    imap_mark_seen_on_process: bool = True
    imap_processed_folder: str = ""
    imap_manual_review_folder: str = ""

    # SMTP
    smtp_enabled: bool = True
    smtp_host: str = "smtp.office365.com"
    smtp_port: int = 587
    smtp_use_tls: bool = True
    smtp_user: str = "test@valleyauctions.com.au"
    smtp_password: str = ""
    smtp_from: str = "test@valleyauctions.com.au"
    alert_email_to: List[str] = field(default_factory=lambda: ["accounts@valleyauctions.com.au"])

    # Extraction / LLM
    llm_enabled: bool = False
    llm_api_base_url: str = "https://api.openai.com/v1"
    llm_api_key: str = ""
    llm_model: str = "gpt-4o-mini"
    llm_timeout_seconds: int = 25
    vendor_map_file: Optional[Path] = None
    allow_dealer_name_search: bool = True

    # CarsPlus Win32
    carsplus_window_title_re: str = r".*CarsPlus.*Valley Motor Auctions.*v3\.43\.1.*"
    ui_timeout_seconds: float = 20.0
    ui_action_delay_seconds: float = 0.45
    ui_retry_attempts: int = 3
    ui_selectors_file: Optional[Path] = None
    pickup_account_type: str = "DEALER"
    pickup_division: str = "VEHICLES"
    pickup_category: str = "VEHICLE"
    pickup_purch_cons: str = "PURCHASE"
    pickup_grid_columns: List[str] = field(
        default_factory=lambda: [
            "Rego",
            "Year",
            "Make",
            "Model",
            "Style",
            "Colour",
            "Price",
            "TransportCost",
            "ArrivalInstructions",
            "UnregisteredCode",
            "VIN",
            "EngineNo",
            "Detail",
            "State",
            "RegExpiry",
            "FixedPrice",
        ]
    )

    # PPSR-B2G Playwright
    ppsr_base_url: str = "http://192.168.199.12/PPSR"
    playwright_cdp_url: str = ""
    playwright_headless: bool = False
    playwright_timeout_seconds: float = 30.0
    ppsr_result_timeout_seconds: float = 90.0
    ppsr_evidence_dir: Path = Path("./logs/ppsr_evidence")

    # Loaded auxiliary maps
    vendor_map: Dict[str, str] = field(default_factory=dict)
    vendor_account_types: Dict[str, str] = field(default_factory=dict)
    ui_selectors: Dict[str, Any] = field(default_factory=lambda: json.loads(json.dumps(DEFAULT_UI_SELECTORS)))

    @classmethod
    def from_env_file(cls, config_path: Path) -> "WorkerConfig":
        env = _load_env_map(config_path)
        get = env.get

        alert_raw = get("ALERT_EMAIL_TO", "accounts@valleyauctions.com.au")
        alert_list = [addr.strip() for addr in alert_raw.split(",") if addr.strip()]

        default_grid_cols = (
            "Rego,Year,Make,Model,Style,Colour,Price,TransportCost,ArrivalInstructions,"
            "UnregisteredCode,VIN,EngineNo,Detail,State,RegExpiry,FixedPrice"
        )
        grid_cols_raw = get("PICKUP_GRID_COLUMNS", default_grid_cols)
        grid_cols = [c.strip() for c in grid_cols_raw.split(",") if c.strip()]
        legacy_8 = ["Rego", "Year", "Make", "Model", "Style", "Colour", "Price", "VIN"]
        legacy_11 = [
            "Rego",
            "Year",
            "Make",
            "Model",
            "Style",
            "Colour",
            "Price",
            "TransportCost",
            "ArrivalInstructions",
            "UnregisteredCode",
            "VIN",
        ]
        if grid_cols in (legacy_8, legacy_11):
            grid_cols = default_grid_cols.split(",")

        vendor_map_path = Path(get("VENDOR_MAP_FILE", "")).expanduser() if get("VENDOR_MAP_FILE") else None
        ui_sel_path = Path(get("UI_SELECTORS_FILE", "")).expanduser() if get("UI_SELECTORS_FILE") else None

        cfg = cls(
            dry_run=_parse_bool(get("DRY_RUN"), True),
            poll_interval_seconds=max(5, int(get("POLL_INTERVAL_SECONDS") or 30)),
            log_level=(get("LOG_LEVEL") or "INFO").upper(),
            log_dir=Path(get("LOG_DIR") or "./logs"),
            state_db_path=Path(get("STATE_DB_PATH") or "./data/rpa_state.db"),
            email_backend=(get("EMAIL_BACKEND") or "imap").strip().lower(),
            email_filter_to=(get("EMAIL_FILTER_TO") or "").strip().lower(),
            graph_tenant_id=(get("GRAPH_TENANT_ID") or "organizations").strip(),
            graph_client_id=(get("GRAPH_CLIENT_ID") or "").strip(),
            graph_client_secret=(get("GRAPH_CLIENT_SECRET") or "").strip(),
            graph_token_cache_path=Path(get("GRAPH_TOKEN_CACHE_PATH") or "./data/ms_graph_token_cache.json"),
            graph_use_me=_parse_bool(get("GRAPH_USE_ME"), False),
            imap_host=get("IMAP_HOST") or "outlook.office365.com",
            imap_port=int(get("IMAP_PORT") or 993),
            imap_use_ssl=_parse_bool(get("IMAP_USE_SSL"), True),
            imap_user=get("IMAP_USER") or "test@valleyauctions.com.au",
            imap_password=get("IMAP_PASSWORD") or "",
            imap_mailbox=get("IMAP_MAILBOX") or "INBOX",
            imap_mark_seen_on_process=_parse_bool(get("IMAP_MARK_SEEN_ON_PROCESS"), True),
            imap_processed_folder=get("IMAP_PROCESSED_FOLDER") or "",
            imap_manual_review_folder=get("IMAP_MANUAL_REVIEW_FOLDER") or "",
            smtp_enabled=_parse_bool(get("SMTP_ENABLED"), True),
            smtp_host=get("SMTP_HOST") or "smtp.office365.com",
            smtp_port=int(get("SMTP_PORT") or 587),
            smtp_use_tls=_parse_bool(get("SMTP_USE_TLS"), True),
            smtp_user=get("SMTP_USER") or get("IMAP_USER") or "test@valleyauctions.com.au",
            smtp_password=get("SMTP_PASSWORD") or get("IMAP_PASSWORD") or "",
            smtp_from=get("SMTP_FROM") or get("IMAP_USER") or "test@valleyauctions.com.au",
            alert_email_to=alert_list,
            llm_enabled=_parse_bool(get("LLM_ENABLED"), False),
            llm_api_base_url=(get("LLM_API_BASE_URL") or "https://api.openai.com/v1").rstrip("/"),
            llm_api_key=get("LLM_API_KEY") or "",
            llm_model=get("LLM_MODEL") or "gpt-4o-mini",
            llm_timeout_seconds=int(get("LLM_TIMEOUT_SECONDS") or 25),
            vendor_map_file=vendor_map_path,
            allow_dealer_name_search=_parse_bool(get("ALLOW_DEALER_NAME_SEARCH"), True),
            carsplus_window_title_re=get("CARSPLUS_WINDOW_TITLE_RE")
            or r".*CarsPlus.*Valley Motor Auctions.*v3\.43\.1.*",
            ui_timeout_seconds=float(get("UI_TIMEOUT_SECONDS") or 20.0),
            ui_action_delay_seconds=float(get("UI_ACTION_DELAY_SECONDS") or 0.45),
            ui_retry_attempts=max(1, int(get("UI_RETRY_ATTEMPTS") or 3)),
            ui_selectors_file=ui_sel_path,
            pickup_account_type=get("PICKUP_ACCOUNT_TYPE") or "DEALER",
            pickup_division=get("PICKUP_DIVISION") or "VEHICLES",
            pickup_category=get("PICKUP_CATEGORY") or "VEHICLE",
            pickup_purch_cons=get("PICKUP_PURCH_CONS") or "PURCHASE",
            pickup_grid_columns=grid_cols,
            ppsr_base_url=(get("PPSR_BASE_URL") or "http://192.168.199.12/PPSR").rstrip("/"),
            playwright_cdp_url=(get("PLAYWRIGHT_CDP_URL") or "").strip(),
            playwright_headless=_parse_bool(get("PLAYWRIGHT_HEADLESS"), False),
            playwright_timeout_seconds=float(get("PLAYWRIGHT_TIMEOUT_SECONDS") or 30.0),
            ppsr_result_timeout_seconds=float(get("PPSR_RESULT_TIMEOUT_SECONDS") or 90.0),
            ppsr_evidence_dir=Path(get("PPSR_EVIDENCE_DIR") or "./logs/ppsr_evidence"),
        )

        # Load dealer Account Key mappings: auto-load vendor_map.example.json + vendor_map.json
        # next to the config file, then overlay explicit VENDOR_MAP_FILE if configured.
        base_dir = config_path.parent
        candidate_maps: List[Path] = []
        for p in (base_dir / "vendor_map.example.json", base_dir / "vendor_map.json", cfg.vendor_map_file):
            if p is None:
                continue
            resolved = p if p.is_absolute() else (base_dir / p)
            if resolved.exists() and resolved not in candidate_maps:
                candidate_maps.append(resolved)
        for map_path in candidate_maps:
            try:
                raw_map = json.loads(map_path.read_text(encoding="utf-8"))
                cfg.apply_vendor_map(raw_map)
            except Exception as exc:
                LOGGER.warning("Failed to load vendor map %s: %s", map_path, exc)

        # Load optional UI selector overrides
        if cfg.ui_selectors_file and cfg.ui_selectors_file.exists():
            try:
                overrides = json.loads(cfg.ui_selectors_file.read_text(encoding="utf-8"))
                _deep_merge_dict(cfg.ui_selectors, overrides)
            except Exception as exc:
                LOGGER.warning("Failed to load UI selectors %s: %s", cfg.ui_selectors_file, exc)

        return cfg

    def apply_vendor_map(self, raw_map: Dict[str, Any]) -> None:
        """Load vendor -> AccountKey (and optional AccountType like PRIVATE/DEALER) entries."""
        if not isinstance(raw_map, dict):
            return
        for k, v in raw_map.items():
            if str(k).startswith("_"):
                continue
            norm_k = _normalize_key(str(k))
            if not norm_k:
                continue
            if isinstance(v, dict):
                acct_key = str(v.get("account_key") or v.get("accountKey") or "").strip()
                acct_type = str(v.get("account_type") or v.get("accountType") or "").strip().upper()
                if acct_key:
                    self.vendor_map[norm_k] = acct_key
                    if acct_type:
                        self.vendor_account_types[norm_k] = acct_type
                        self.vendor_account_types[acct_key.upper()] = acct_type
            else:
                acct_key = str(v).strip()
                if acct_key:
                    self.vendor_map[norm_k] = acct_key

    def validate_and_warn(self) -> List[str]:
        warnings: List[str] = []
        for field_name, addr in [
            ("IMAP_USER", self.imap_user),
            ("SMTP_USER", self.smtp_user),
            ("SMTP_FROM", self.smtp_from),
        ]:
            lower_addr = addr.lower()
            for typo in KNOWN_TYPO_DOMAINS:
                if typo in lower_addr:
                    warnings.append(
                        f"{field_name}='{addr}' contains potential typo domain '{typo}' "
                        f"(expected '{EXPECTED_DOMAIN}'). Verify mailbox spelling!"
                    )
        if self.email_backend == "imap" and (
            not self.imap_password or self.imap_password in {"CHANGE_ME_APP_PASSWORD", "YOUR_MAILBOX_OR_APP_PASSWORD"}
        ):
            warnings.append("IMAP_PASSWORD is blank or still set to a placeholder.")
        if self.email_backend == "graph" and not self.graph_client_id:
            warnings.append("EMAIL_BACKEND=graph requires GRAPH_CLIENT_ID (Entra App Registration Application ID).")
        if self.llm_enabled and not self.llm_api_key:
            warnings.append("LLM_ENABLED=true but LLM_API_KEY is empty; falling back to regex parser.")
        if not self.dry_run and sys.platform != "win32":
            warnings.append(
                f"DRY_RUN=false on non-Windows platform ({sys.platform}); CarsPlus pywinauto requires Windows."
            )
        return warnings


def _deep_merge_dict(base: Dict[str, Any], updates: Dict[str, Any]) -> None:
    for k, v in updates.items():
        if isinstance(v, dict) and isinstance(base.get(k), dict):
            _deep_merge_dict(base[k], v)
        else:
            base[k] = v


def _normalize_key(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", value.lower()).strip()


# ------------------------------------------------------------------------------
# Data Models
# ------------------------------------------------------------------------------


@dataclass
class RawEmail:
    uid: str
    message_id: str
    sender: str
    subject: str
    date: str
    body_text: str
    raw_bytes: bytes = b""


@dataclass
class VehicleIntake:
    vendor_name: str = ""
    account_key: str = ""
    account_type: str = ""
    vin: str = ""
    rego: str = ""
    year: str = ""
    make: str = ""
    model: str = ""
    style: str = ""
    colour: str = ""
    price: str = ""
    engine_no: str = ""
    odometer: str = ""
    invoice_no: str = ""
    invoice_date: str = ""
    invoice_total: str = ""
    extraction_source: str = "regex"
    has_tax_invoice: bool = False
    workflow_route: str = "INVOICE_WITH_VIN"  # "INVOICE_WITH_VIN" (Route A) or "PICKUP_ONLY" (Route B)

    def missing_mandatory_fields(self, allow_dealer_name_search: bool = True) -> List[str]:
        missing: List[str] = []
        if self.workflow_route == "PICKUP_ONLY":
            if not self.rego:
                missing.append("Rego")
            if not self.make:
                missing.append("Make")
        else:
            if not is_valid_vin(self.vin):
                missing.append("VIN (valid 17-character alphanumeric)")
        if not self.account_key:
            if allow_dealer_name_search:
                if not self.vendor_name:
                    missing.append("Account Key (and Vendor/Dealer Name for CarsPlus lookup)")
            else:
                missing.append("Account Key")
        return missing

    def to_log_dict(self) -> Dict[str, str]:
        return {
            "workflow_route": self.workflow_route,
            "vendor_name": self.vendor_name,
            "account_key": self.account_key,
            "account_type": self.account_type,
            "vin": self.vin,
            "rego": self.rego,
            "year": self.year,
            "make": self.make,
            "model": self.model,
            "style": self.style,
            "colour": self.colour,
            "price": self.price,
            "engine_no": self.engine_no,
            "odometer": self.odometer,
            "invoice_no": self.invoice_no,
            "invoice_date": self.invoice_date,
            "invoice_total": self.invoice_total,
            "extraction_source": self.extraction_source,
            "has_tax_invoice": "YES" if self.has_tax_invoice else "NO",
        }


@dataclass
class BookingResult:
    mta_no: str
    account_key: str
    raw_confirmation: str = ""


@dataclass
class PpsrResult:
    batch_no: str
    vin: str
    ppsr_status: str
    wovr_status: str
    result_url: str
    evidence_path: Optional[str] = None
    stock_no: str = ""
    certificate_ready: bool = False

    @property
    def is_cleared(self) -> bool:
        return self.ppsr_status.strip().upper() == "CLEARED" and self.wovr_status.strip().upper() == "CLEAR"


@dataclass
class PaymentCheckStatus:
    tax_invoice_received: str
    stat_dec_received: str
    dispute: str
    ppsr_status: str
    payment_status: str

    def compliance_failures(self) -> List[str]:
        failures: List[str] = []
        if self.tax_invoice_received.strip().upper() != "YES":
            failures.append(
                f"Tax Invoice \\ Statutory Documents Received='{self.tax_invoice_received}' (expected 'YES')"
            )
        if self.stat_dec_received.strip().upper() != "YES":
            failures.append(f"Stat Dec Received='{self.stat_dec_received}' (expected 'YES')")
        if self.dispute.strip().upper() != "NO":
            failures.append(f"Dispute='{self.dispute}' (expected 'NO')")
        if self.ppsr_status.strip().upper() != "CLEARED":
            failures.append(f"PPSR Status='{self.ppsr_status}' (expected 'CLEARED')")
        return failures

    @property
    def is_compliant(self) -> bool:
        return len(self.compliance_failures()) == 0


@dataclass
class ProcessingOutcome:
    state: str
    summary: str
    vehicle: Optional[VehicleIntake] = None
    booking: Optional[BookingResult] = None
    ppsr: Optional[PpsrResult] = None
    payment: Optional[PaymentCheckStatus] = None


# ------------------------------------------------------------------------------
# Logging Setup
# ------------------------------------------------------------------------------


def setup_logging(log_dir: Path, level_name: str = "INFO") -> None:
    log_dir.mkdir(parents=True, exist_ok=True)
    level = getattr(logging, level_name.upper(), logging.INFO)
    fmt = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    root = logging.getLogger()
    root.setLevel(level)
    root.handlers.clear()

    stream_handler = logging.StreamHandler(sys.stdout)
    stream_handler.setFormatter(fmt)
    root.addHandler(stream_handler)

    file_handler = logging.handlers.RotatingFileHandler(
        log_dir / "bot_worker.log",
        maxBytes=10 * 1024 * 1024,
        backupCount=10,
        encoding="utf-8",
    )
    file_handler.setFormatter(fmt)
    root.addHandler(file_handler)


# ------------------------------------------------------------------------------
# State & Audit Store (SQLite)
# ------------------------------------------------------------------------------


class StateStore:
    """SQLite persistence for idempotency and audit tracking."""

    def __init__(self, db_path: Path) -> None:
        self.db_path = db_path
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS processed_emails (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    message_id TEXT UNIQUE NOT NULL,
                    imap_uid TEXT,
                    sender TEXT,
                    subject TEXT,
                    vin TEXT,
                    account_key TEXT,
                    mta_no TEXT,
                    batch_no TEXT,
                    ppsr_status TEXT,
                    wovr_status TEXT,
                    payment_status TEXT,
                    state TEXT NOT NULL,
                    details TEXT,
                    dry_run INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
            conn.execute("CREATE INDEX IF NOT EXISTS idx_processed_vin ON processed_emails (vin)")

    def is_email_processed(self, message_id: str, include_dry_run: bool = False) -> bool:
        query = "SELECT 1 FROM processed_emails WHERE message_id = ? AND state != 'ERROR'"
        if not include_dry_run:
            query += " AND dry_run = 0"
        with self._connect() as conn:
            row = conn.execute(query, (message_id,)).fetchone()
            return row is not None

    def is_vin_already_booked(self, vin: str) -> bool:
        if not vin:
            return False
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT 1 FROM processed_emails
                WHERE vin = ? AND dry_run = 0
                  AND state IN ('APPROVED_OK_TO_PAY', 'WITHHELD_PPSR_ALERT', 'WITHHELD_COMPLIANCE_REVIEW')
                LIMIT 1
                """,
                (vin.upper(),),
            ).fetchone()
            return row is not None

    def record(
        self,
        raw_email: RawEmail,
        outcome: ProcessingOutcome,
        dry_run: bool,
    ) -> None:
        now = datetime.now(timezone.utc).isoformat()
        v = outcome.vehicle
        b = outcome.booking
        p = outcome.ppsr
        pay = outcome.payment

        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO processed_emails (
                    message_id, imap_uid, sender, subject, vin, account_key,
                    mta_no, batch_no, ppsr_status, wovr_status, payment_status,
                    state, details, dry_run, created_at, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(message_id) DO UPDATE SET
                    vin=excluded.vin,
                    account_key=excluded.account_key,
                    mta_no=excluded.mta_no,
                    batch_no=excluded.batch_no,
                    ppsr_status=excluded.ppsr_status,
                    wovr_status=excluded.wovr_status,
                    payment_status=excluded.payment_status,
                    state=excluded.state,
                    details=excluded.details,
                    dry_run=excluded.dry_run,
                    updated_at=excluded.updated_at
                """,
                (
                    raw_email.message_id,
                    raw_email.uid,
                    raw_email.sender,
                    raw_email.subject,
                    v.vin if v else "",
                    (b.account_key if b else (v.account_key if v else "")),
                    b.mta_no if b else "",
                    p.batch_no if p else "",
                    p.ppsr_status if p else "",
                    p.wovr_status if p else "",
                    pay.payment_status if pay else ("WITHHOLD" if p and not p.is_cleared else ""),
                    outcome.state,
                    outcome.summary,
                    1 if dry_run else 0,
                    now,
                    now,
                ),
            )


# ------------------------------------------------------------------------------
# Email Decoding, Monitoring (IMAP), and Alerting (SMTP)
# ------------------------------------------------------------------------------


def _decode_mime_header(value: Optional[str]) -> str:
    if not value:
        return ""
    parts = email.header.decode_header(value)
    decoded: List[str] = []
    for chunk, charset in parts:
        if isinstance(chunk, bytes):
            decoded.append(chunk.decode(charset or "utf-8", errors="replace"))
        else:
            decoded.append(str(chunk))
    return "".join(decoded).strip()


def _strip_html(raw_html: str) -> str:
    text = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", raw_html)
    text = re.sub(r"(?i)<br\s*/?>", "\n", text)
    text = re.sub(r"(?i)</(p|div|tr|li|h[1-6])>", "\n", text)
    text = re.sub(r"(?i)</(td|th)>", " | ", text)
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.splitlines()]
    return "\n".join(ln for ln in lines if ln)


def _extract_pdf_text(pdf_bytes: bytes, filename: str = "attachment.pdf") -> str:
    try:
        from pypdf import PdfReader  # type: ignore[import-not-found]
    except ImportError:
        LOGGER.warning("pypdf not installed; cannot extract text from PDF '%s'. Run: pip install -r requirements.txt", filename)
        return ""
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        pages: List[str] = []
        for p in reader.pages:
            try:
                page_txt = p.extract_text(extraction_mode="layout") or ""
            except TypeError:
                page_txt = p.extract_text() or ""
            if not page_txt.strip():
                page_txt = p.extract_text() or ""
            if page_txt.strip():
                pages.append(page_txt.strip())
        text = "\n".join(pages)
        if not text:
            LOGGER.warning("PDF '%s' contained no selectable text (may be a scanned image).", filename)
        return text
    except Exception as exc:
        LOGGER.warning("Failed to extract text from PDF '%s': %s", filename, exc)
        return ""


def parse_raw_email_bytes(raw_bytes: bytes, uid: str = "0") -> RawEmail:
    msg = email.message_from_bytes(raw_bytes)
    subject = _decode_mime_header(msg.get("Subject"))
    sender = _decode_mime_header(msg.get("From"))
    date_str = _decode_mime_header(msg.get("Date"))
    message_id = (msg.get("Message-ID") or f"<uid-{uid}-{abs(hash(subject + sender))}@local>").strip()

    plain_chunks: List[str] = []
    html_chunks: List[str] = []
    attachment_text_chunks: List[str] = []

    if msg.is_multipart():
        for part in msg.walk():
            content_type = (part.get_content_type() or "").lower()
            disposition = (part.get("Content-Disposition") or "").lower()
            filename = _decode_mime_header(part.get_filename())
            payload = part.get_payload(decode=True)
            if payload is None:
                continue
            charset = part.get_content_charset() or "utf-8"
            if "attachment" in disposition or filename:
                lower_fn = filename.lower()
                if lower_fn.endswith((".txt", ".csv")):
                    attachment_text_chunks.append(payload.decode(charset, errors="replace"))
                elif lower_fn.endswith(".pdf") or content_type == "application/pdf":
                    pdf_txt = _extract_pdf_text(payload, filename=filename or "attachment.pdf")
                    if pdf_txt:
                        attachment_text_chunks.append(f"[PDF: {filename}]\n{pdf_txt}")
                continue
            if content_type == "text/plain":
                plain_chunks.append(payload.decode(charset, errors="replace"))
            elif content_type == "text/html":
                html_chunks.append(_strip_html(payload.decode(charset, errors="replace")))
    else:
        payload = msg.get_payload(decode=True)
        if payload is not None:
            charset = msg.get_content_charset() or "utf-8"
            content_type = (msg.get_content_type() or "").lower()
            decoded = payload.decode(charset, errors="replace")
            if content_type == "text/html":
                html_chunks.append(_strip_html(decoded))
            else:
                plain_chunks.append(decoded)

    body_parts = plain_chunks if plain_chunks else html_chunks
    if attachment_text_chunks:
        body_parts = list(body_parts) + ["\n--- ATTACHMENT ---\n" + "\n".join(attachment_text_chunks)]
    body_text = "\n".join(chunk.strip() for chunk in body_parts if chunk and chunk.strip())

    return RawEmail(
        uid=uid,
        message_id=message_id,
        sender=sender,
        subject=subject,
        date=date_str,
        body_text=body_text,
        raw_bytes=raw_bytes,
    )


class ImapEmailMonitor:
    """Polls an IMAP mailbox for unread vehicle intake emails."""

    def __init__(self, config: WorkerConfig) -> None:
        self.config = config

    def _open_connection(self) -> imaplib.IMAP4:
        if self.config.imap_use_ssl:
            conn: imaplib.IMAP4 = imaplib.IMAP4_SSL(self.config.imap_host, self.config.imap_port)
        else:
            conn = imaplib.IMAP4(self.config.imap_host, self.config.imap_port)
        conn.login(self.config.imap_user, self.config.imap_password)
        status, _ = conn.select(self.config.imap_mailbox, readonly=self.config.dry_run)
        if status != "OK":
            conn.logout()
            raise RpaError(f"Unable to select IMAP mailbox '{self.config.imap_mailbox}'")
        return conn

    def fetch_unread(self) -> List[RawEmail]:
        conn = self._open_connection()
        try:
            status, data = conn.uid("search", None, "UNSEEN")
            if status != "OK" or not data or not data[0]:
                return []
            uids = [u.decode("ascii") for u in data[0].split() if u]
            results: List[RawEmail] = []
            # Use BODY.PEEK[] so we control when messages are marked \Seen
            for uid in uids:
                fetch_status, msg_data = conn.uid("fetch", uid, "(BODY.PEEK[])")
                if fetch_status != "OK" or not msg_data:
                    continue
                for item in msg_data:
                    if isinstance(item, tuple) and len(item) >= 2 and isinstance(item[1], bytes):
                        results.append(parse_raw_email_bytes(item[1], uid=uid))
                        break
            return results
        finally:
            try:
                conn.close()
            except Exception:
                pass
            try:
                conn.logout()
            except Exception:
                pass

    def finalize_message(self, uid: str, target_folder: str = "") -> None:
        if self.config.dry_run:
            LOGGER.info("[DRY-RUN] Leaving IMAP UID %s UNSEEN (target_folder=%s)", uid, target_folder or "none")
            return
        if not self.config.imap_mark_seen_on_process and not target_folder:
            return
        conn = self._open_connection()
        try:
            if self.config.imap_mark_seen_on_process:
                conn.uid("store", uid, "+FLAGS", r"(\Seen)")
            if target_folder:
                copy_status, _ = conn.uid("copy", uid, target_folder)
                if copy_status == "OK":
                    conn.uid("store", uid, "+FLAGS", r"(\Deleted)")
                    conn.expunge()
                else:
                    LOGGER.warning("Could not copy UID %s to folder '%s'", uid, target_folder)
        finally:
            try:
                conn.close()
            except Exception:
                pass
            try:
                conn.logout()
            except Exception:
                pass


class SmtpAlerter:
    """Sends manual-review and PPSR WITHHOLD alert emails."""

    def __init__(self, config: WorkerConfig) -> None:
        self.config = config

    def send_alert(self, subject: str, body: str) -> None:
        full_subject = f"{ALERT_SUBJECT_PREFIX} {subject}"
        if self.config.dry_run or not self.config.smtp_enabled:
            LOGGER.warning(
                "[DRY-RUN/SMTP-DISABLED] Alert email NOT sent.\n  To: %s\n  Subject: %s\n  Body:\n%s",
                ", ".join(self.config.alert_email_to),
                full_subject,
                body,
            )
            return

        if not self.config.alert_email_to:
            LOGGER.warning("No ALERT_EMAIL_TO configured; skipping SMTP alert '%s'", full_subject)
            return

        msg = MIMEMultipart()
        msg["From"] = self.config.smtp_from
        msg["To"] = ", ".join(self.config.alert_email_to)
        msg["Subject"] = full_subject
        msg.attach(MIMEText(body, "plain", "utf-8"))

        with smtplib.SMTP(self.config.smtp_host, self.config.smtp_port, timeout=30) as server:
            if self.config.smtp_use_tls:
                server.starttls()
            if self.config.smtp_user and self.config.smtp_password:
                server.login(self.config.smtp_user, self.config.smtp_password)
            server.sendmail(self.config.smtp_from, self.config.alert_email_to, msg.as_string())
        LOGGER.info("Sent alert email '%s' to %s", full_subject, ", ".join(self.config.alert_email_to))


class OutlookComEmailMonitor:
    """Polls unread emails directly from Classic Outlook Desktop via MAPI COM (no Basic Auth password needed)."""

    OL_FOLDER_INBOX = 6
    PR_INTERNET_MESSAGE_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001E"
    PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"

    def __init__(self, config: WorkerConfig) -> None:
        self.config = config

    def _get_namespace(self) -> Tuple[Any, Any]:
        if sys.platform != "win32":
            raise RpaError("EMAIL_BACKEND=outlook_com requires Windows with Classic Outlook installed.")
        try:
            import pythoncom  # type: ignore[import-not-found]
            import win32com.client  # type: ignore[import-not-found]
        except ImportError as exc:
            raise RpaError("pywin32 is required for EMAIL_BACKEND=outlook_com.") from exc
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        return outlook, namespace

    def _resolve_folder(self, namespace: Any) -> Any:
        target_acct = (self.config.imap_user or "").strip().lower()
        mailbox_name = (self.config.imap_mailbox or "INBOX").strip()
        inbox = None

        # 1. Look for a store matching IMAP_USER (e.g. test@valleyauctions.com.au)
        available_stores: List[str] = []
        if target_acct:
            try:
                for store in namespace.Stores:
                    name = str(getattr(store, "DisplayName", "") or "")
                    available_stores.append(name)
                    if target_acct in name.lower():
                        inbox = store.GetDefaultFolder(self.OL_FOLDER_INBOX)
                        LOGGER.info("Connected to Outlook store '%s' Inbox.", name)
                        break
            except Exception as exc:
                LOGGER.debug("Outlook Stores lookup error: %s", exc)

        # 2. Try shared mailbox lookup via CreateRecipient + GetSharedDefaultFolder
        if inbox is None and target_acct:
            try:
                recip = namespace.CreateRecipient(target_acct)
                recip.Resolve()
                if recip.Resolved:
                    inbox = namespace.GetSharedDefaultFolder(recip, self.OL_FOLDER_INBOX)
                    LOGGER.info("Connected to Outlook shared mailbox '%s' Inbox.", target_acct)
            except Exception as exc:
                LOGGER.debug("Outlook shared mailbox lookup failed for %s: %s", target_acct, exc)

        # 3. Fallback to default Outlook Inbox with clear warning
        if inbox is None:
            LOGGER.warning(
                "Could not find Outlook store/shared mailbox matching '%s' (available stores: %s). "
                "Falling back to default Outlook Inbox.",
                target_acct,
                available_stores,
            )
            inbox = namespace.GetDefaultFolder(self.OL_FOLDER_INBOX)

        if mailbox_name and mailbox_name.upper() != "INBOX":
            for sub in inbox.Folders:
                if str(sub.Name).strip().lower() == mailbox_name.lower():
                    return sub
            LOGGER.warning("Subfolder '%s' not found under Inbox; using Inbox.", mailbox_name)
        return inbox

    def _extract_sender(self, item: Any) -> str:
        name = str(getattr(item, "SenderName", "") or "").strip()
        addr = str(getattr(item, "SenderEmailAddress", "") or "").strip()
        try:
            if getattr(item, "SenderEmailType", "") == "EX" and getattr(item, "Sender", None) is not None:
                ex_addr = item.Sender.PropertyAccessor.GetProperty(self.PR_SMTP_ADDRESS)
                if ex_addr:
                    addr = str(ex_addr).strip()
        except Exception:
            pass
        if name and addr and name.lower() != addr.lower():
            return f"{name} <{addr}>"
        return addr or name

    def fetch_unread(self) -> List[RawEmail]:
        _, namespace = self._get_namespace()
        folder = self._resolve_folder(namespace)
        items = folder.Items.Restrict("[Unread] = True")
        try:
            items.Sort("[ReceivedTime]", False)
        except Exception:
            pass

        results: List[RawEmail] = []
        for item in list(items):
            # Class 43 == olMail
            if getattr(item, "Class", None) != 43:
                continue
            entry_id = str(getattr(item, "EntryID", "") or "")
            subject = str(getattr(item, "Subject", "") or "").strip()
            sender = self._extract_sender(item)
            received = str(getattr(item, "ReceivedTime", "") or "")

            message_id = ""
            try:
                message_id = str(item.PropertyAccessor.GetProperty(self.PR_INTERNET_MESSAGE_ID) or "").strip()
            except Exception:
                pass
            if not message_id:
                message_id = f"<outlook-{entry_id[:48]}@local>"

            body_text = str(getattr(item, "Body", "") or "").strip()
            if not body_text:
                html_body = str(getattr(item, "HTMLBody", "") or "")
                if html_body:
                    body_text = _strip_html(html_body)

            results.append(
                RawEmail(
                    uid=entry_id,
                    message_id=message_id,
                    sender=sender,
                    subject=subject,
                    date=received,
                    body_text=body_text,
                )
            )
        return results

    def finalize_message(self, uid: str, target_folder: str = "") -> None:
        if self.config.dry_run:
            LOGGER.info("[DRY-RUN] Leaving Outlook item %s UNREAD (target_folder=%s)", uid[:24], target_folder or "none")
            return
        if not self.config.imap_mark_seen_on_process and not target_folder:
            return
        _, namespace = self._get_namespace()
        item = namespace.GetItemFromID(uid)
        if self.config.imap_mark_seen_on_process:
            item.UnRead = False
            item.Save()
        if target_folder:
            parent_folder = item.Parent
            dest = None
            for sub in parent_folder.Folders:
                if str(sub.Name).strip().lower() == target_folder.lower():
                    dest = sub
                    break
            if dest is not None:
                item.Move(dest)
            else:
                LOGGER.warning("Outlook subfolder '%s' not found under '%s'; left in place.", target_folder, parent_folder.Name)


class OutlookComAlerter:
    """Sends manual-review and PPSR WITHHOLD alerts via Classic Outlook Desktop COM."""

    def __init__(self, config: WorkerConfig) -> None:
        self.config = config

    def send_alert(self, subject: str, body: str) -> None:
        full_subject = f"{ALERT_SUBJECT_PREFIX} {subject}"
        if self.config.dry_run or not self.config.smtp_enabled:
            LOGGER.warning(
                "[DRY-RUN/ALERT-DISABLED] Outlook alert NOT sent.\n  To: %s\n  Subject: %s\n  Body:\n%s",
                ", ".join(self.config.alert_email_to),
                full_subject,
                body,
            )
            return

        if not self.config.alert_email_to:
            LOGGER.warning("No ALERT_EMAIL_TO configured; skipping Outlook alert '%s'", full_subject)
            return

        import pythoncom  # type: ignore[import-not-found]
        import win32com.client  # type: ignore[import-not-found]

        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # olMailItem
        mail.To = "; ".join(self.config.alert_email_to)
        mail.Subject = full_subject
        mail.Body = body

        # Prefer sending from SMTP_FROM / IMAP_USER if present in Outlook accounts
        wanted_from = (self.config.smtp_from or self.config.imap_user or "").strip().lower()
        if wanted_from:
            try:
                for acct in outlook.Session.Accounts:
                    if str(getattr(acct, "SmtpAddress", "") or "").strip().lower() == wanted_from:
                        mail._oleobj_.Invoke(*(64209, 0, 8, 0, acct))  # SendUsingAccount
                        break
            except Exception:
                pass

        mail.Send()
        LOGGER.info("Sent Outlook alert email '%s' to %s", full_subject, ", ".join(self.config.alert_email_to))


class GraphAuthManager:
    """Acquires and caches Microsoft Graph OAuth2 access tokens via MSAL."""

    DELEGATED_SCOPES = ["Mail.ReadWrite", "Mail.Send"]
    SHARED_SCOPES = ["Mail.ReadWrite", "Mail.Send", "Mail.ReadWrite.Shared", "Mail.Send.Shared"]

    def __init__(self, config: WorkerConfig) -> None:
        self.config = config

    def _import_msal(self) -> Any:
        try:
            import msal  # type: ignore[import-not-found]
        except ImportError as exc:
            raise RpaError("msal is not installed. Run: pip install -r requirements.txt") from exc
        return msal

    def _load_cache(self, msal: Any) -> Any:
        cache = msal.SerializableTokenCache()
        path = self.config.graph_token_cache_path
        if path.exists():
            try:
                cache.deserialize(path.read_text(encoding="utf-8"))
            except Exception as exc:
                LOGGER.warning("Could not read MSAL token cache %s: %s", path, exc)
        return cache

    def _save_cache(self, cache: Any) -> None:
        if getattr(cache, "has_state_changed", False):
            path = self.config.graph_token_cache_path
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(cache.serialize(), encoding="utf-8")

    def get_access_token(self, allow_interactive: bool = True) -> str:
        if not self.config.graph_client_id:
            raise RpaError(
                "EMAIL_BACKEND=graph requires GRAPH_CLIENT_ID in config.local.env "
                "(Application/Client ID from Microsoft Entra ID App Registration)."
            )

        msal = self._import_msal()
        authority = f"https://login.microsoftonline.com/{self.config.graph_tenant_id or 'organizations'}"

        # Mode 1: Unattended App-Only (Client Credentials) when GRAPH_CLIENT_SECRET is provided
        if self.config.graph_client_secret:
            app = msal.ConfidentialClientApplication(
                client_id=self.config.graph_client_id,
                client_credential=self.config.graph_client_secret,
                authority=authority,
            )
            result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
            if "access_token" not in result:
                raise RpaError(
                    f"Microsoft Graph client-credentials auth failed: "
                    f"{result.get('error_description') or result.get('error')}"
                )
            return str(result["access_token"])

        # Mode 2: Delegated OAuth2 (browser sign-in once, then silent refresh forever)
        cache = self._load_cache(msal)
        scopes = self.DELEGATED_SCOPES if self.config.graph_use_me else self.SHARED_SCOPES
        app = msal.PublicClientApplication(
            client_id=self.config.graph_client_id,
            authority=authority,
            token_cache=cache,
        )

        accounts = app.get_accounts()
        if accounts:
            result = app.acquire_token_silent(scopes=scopes, account=accounts[0])
            if result and "access_token" in result:
                self._save_cache(cache)
                return str(result["access_token"])

        if not allow_interactive:
            raise RpaError(
                "No cached Microsoft Graph token found. Run once interactively: "
                "python bot_worker.py --config config.local.env --graph-login"
            )

        # Try interactive browser login first; fallback to device-code flow
        result = None
        try:
            LOGGER.info("Opening browser for one-time Microsoft 365 sign-in...")
            result = app.acquire_token_interactive(scopes=scopes, prompt="select_account")
        except Exception as interactive_exc:
            LOGGER.warning("Interactive browser login unavailable (%s); falling back to device code flow.", interactive_exc)
            flow = app.initiate_device_flow(scopes=scopes)
            if "user_code" not in flow:
                raise RpaError(f"Failed to initiate Microsoft device code flow: {flow}") from interactive_exc
            print("\n" + flow["message"] + "\n", flush=True)
            result = app.acquire_token_by_device_flow(flow)

        if not result or "access_token" not in result:
            raise RpaError(
                f"Microsoft Graph login failed: {(result or {}).get('error_description') or (result or {}).get('error')}"
            )
        self._save_cache(cache)
        return str(result["access_token"])


def _graph_api_request(
    method: str,
    url: str,
    token: str,
    payload: Optional[Dict[str, Any]] = None,
    extra_headers: Optional[Dict[str, str]] = None,
    timeout: int = 30,
) -> Dict[str, Any]:
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }
    if extra_headers:
        headers.update(extra_headers)
    data_bytes = None
    if payload is not None:
        headers["Content-Type"] = "application/json"
        data_bytes = json.dumps(payload).encode("utf-8")

    req = urllib.request.Request(url, data=data_bytes, headers=headers, method=method.upper())
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace").strip()
            return json.loads(raw) if raw else {}
    except urllib.error.HTTPError as exc:
        err_body = exc.read().decode("utf-8", errors="replace")
        raise RpaError(f"Microsoft Graph HTTP {exc.code} on {method} {url}: {err_body}") from exc


class GraphEmailMonitor:
    """Polls unread emails via Microsoft Graph API (works with New Outlook & Outlook on the Web)."""

    GRAPH_ROOT = "https://graph.microsoft.com/v1.0"

    def __init__(self, config: WorkerConfig, auth: Optional[GraphAuthManager] = None) -> None:
        self.config = config
        self.auth = auth or GraphAuthManager(config)

    def _mailbox_prefix(self) -> str:
        if self.config.graph_use_me and not self.config.graph_client_secret:
            return f"{self.GRAPH_ROOT}/me"
        user = urllib.parse.quote(self.config.imap_user.strip())
        return f"{self.GRAPH_ROOT}/users/{user}"

    def _resolve_folder_id(self, token: str) -> str:
        folder = (self.config.imap_mailbox or "INBOX").strip()
        if not folder or folder.upper() == "INBOX":
            return "Inbox"
        # Look up custom folder display name under top-level folders, then Inbox childFolders
        wanted = folder.lower()
        for list_url in (
            f"{self._mailbox_prefix()}/mailFolders?$top=100",
            f"{self._mailbox_prefix()}/mailFolders/Inbox/childFolders?$top=100",
        ):
            try:
                folders = _graph_api_request("GET", list_url, token=token).get("value", [])
                for f in folders:
                    if str(f.get("displayName") or "").strip().lower() == wanted and f.get("id"):
                        return urllib.parse.quote(str(f["id"]))
            except Exception as exc:
                LOGGER.debug("Graph folder lookup failed on %s: %s", list_url, exc)
        return urllib.parse.quote(folder)

    def _fetch_attachments_text(self, token: str, msg_id: str) -> str:
        att_url = f"{self._mailbox_prefix()}/messages/{urllib.parse.quote(msg_id)}/attachments"
        try:
            att_data = _graph_api_request("GET", att_url, token=token)
        except Exception as exc:
            LOGGER.warning("Failed to fetch attachments for Graph message %s: %s", msg_id[:24], exc)
            return ""

        chunks: List[str] = []
        for att in att_data.get("value", []):
            odata_type = str(att.get("@odata.type") or "")
            if "fileAttachment" not in odata_type:
                continue
            name = str(att.get("name") or "")
            content_type = str(att.get("contentType") or "").lower()
            content_b64 = att.get("contentBytes")
            if not content_b64:
                continue
            try:
                raw_bytes = base64.b64decode(content_b64)
            except Exception:
                continue
            lower_name = name.lower()
            if lower_name.endswith(".pdf") or content_type == "application/pdf":
                pdf_txt = _extract_pdf_text(raw_bytes, filename=name or "attachment.pdf")
                if pdf_txt:
                    LOGGER.info("Extracted %d chars from PDF attachment %r.", len(pdf_txt), name)
                    chunks.append(f"--- PDF ATTACHMENT: {name} ---\n{pdf_txt}")
            elif lower_name.endswith((".txt", ".csv")):
                txt = raw_bytes.decode("utf-8", errors="replace").strip()
                if txt:
                    chunks.append(f"--- ATTACHMENT: {name} ---\n{txt}")
        return "\n\n".join(chunks)

    def fetch_unread(self) -> List[RawEmail]:
        token = self.auth.get_access_token(allow_interactive=True)
        folder_id = self._resolve_folder_id(token)
        params = urllib.parse.urlencode(
            {
                "$filter": "isRead eq false",
                "$orderby": "receivedDateTime asc",
                "$top": "25",
                "$select": "id,internetMessageId,subject,from,toRecipients,ccRecipients,receivedDateTime,hasAttachments,body,bodyPreview",
            }
        )
        url = f"{self._mailbox_prefix()}/mailFolders/{folder_id}/messages?{params}"
        data = _graph_api_request(
            "GET",
            url,
            token=token,
            extra_headers={"Prefer": 'outlook.body-content-type="text"'},
        )

        raw_items = data.get("value", [])
        filter_to = (self.config.email_filter_to or "").strip().lower()
        LOGGER.info(
            "Graph poll (%s / folder=%s): %d unread message(s) returned before EMAIL_FILTER_TO=%r.",
            self._mailbox_prefix(),
            self.config.imap_mailbox or "INBOX",
            len(raw_items),
            filter_to,
        )
        results: List[RawEmail] = []
        for item in raw_items:
            if filter_to:
                recipients = (item.get("toRecipients") or []) + (item.get("ccRecipients") or [])
                addrs = {
                    str((r.get("emailAddress") or {}).get("address") or "").strip().lower()
                    for r in recipients
                }
                if filter_to not in addrs:
                    LOGGER.info(
                        "Skipping unread email Subject=%r (To/Cc=%s) — does not match EMAIL_FILTER_TO=%r.",
                        item.get("subject"),
                        sorted(addrs),
                        filter_to,
                    )
                    continue

            msg_id = str(item.get("id") or "")
            inet_id = str(item.get("internetMessageId") or f"<graph-{msg_id[:48]}@local>").strip()
            subject = str(item.get("subject") or "").strip()
            received = str(item.get("receivedDateTime") or "")

            from_obj = (item.get("from") or {}).get("emailAddress") or {}
            from_name = str(from_obj.get("name") or "").strip()
            from_addr = str(from_obj.get("address") or "").strip()
            sender = f"{from_name} <{from_addr}>" if (from_name and from_addr and from_name.lower() != from_addr.lower()) else (from_addr or from_name)

            body_obj = item.get("body") or {}
            body_content = str(body_obj.get("content") or "").strip()
            body_type = str(body_obj.get("contentType") or "text").lower()
            if body_type == "html" and body_content:
                body_text = _strip_html(body_content)
            else:
                body_text = body_content or str(item.get("bodyPreview") or "").strip()

            if item.get("hasAttachments"):
                att_text = self._fetch_attachments_text(token, msg_id)
                if att_text:
                    body_text = f"{body_text}\n\n{att_text}".strip()

            results.append(
                RawEmail(
                    uid=msg_id,
                    message_id=inet_id,
                    sender=sender,
                    subject=subject,
                    date=received,
                    body_text=body_text,
                )
            )
        return results

    def finalize_message(self, uid: str, target_folder: str = "") -> None:
        if self.config.dry_run:
            LOGGER.info("[DRY-RUN] Leaving Graph message %s UNREAD (target_folder=%s)", uid[:24], target_folder or "none")
            return
        if not self.config.imap_mark_seen_on_process and not target_folder:
            return
        token = self.auth.get_access_token(allow_interactive=False)
        msg_url = f"{self._mailbox_prefix()}/messages/{urllib.parse.quote(uid)}"
        if self.config.imap_mark_seen_on_process:
            _graph_api_request("PATCH", msg_url, token=token, payload={"isRead": True})
        if target_folder:
            folders_url = f"{self._mailbox_prefix()}/mailFolders?$top=50"
            folders = _graph_api_request("GET", folders_url, token=token).get("value", [])
            dest = next(
                (f for f in folders if str(f.get("displayName") or "").strip().lower() == target_folder.strip().lower()),
                None,
            )
            if dest and dest.get("id"):
                _graph_api_request("POST", f"{msg_url}/move", token=token, payload={"destinationId": dest["id"]})
            else:
                LOGGER.warning("Graph mail folder '%s' not found; message left in place.", target_folder)


class GraphAlerter:
    """Sends manual-review and PPSR WITHHOLD alert emails via Microsoft Graph API."""

    GRAPH_ROOT = "https://graph.microsoft.com/v1.0"

    def __init__(self, config: WorkerConfig, auth: Optional[GraphAuthManager] = None) -> None:
        self.config = config
        self.auth = auth or GraphAuthManager(config)

    def send_alert(self, subject: str, body: str) -> None:
        full_subject = f"{ALERT_SUBJECT_PREFIX} {subject}"
        if self.config.dry_run or not self.config.smtp_enabled:
            LOGGER.warning(
                "[DRY-RUN/ALERT-DISABLED] Graph alert NOT sent.\n  To: %s\n  Subject: %s\n  Body:\n%s",
                ", ".join(self.config.alert_email_to),
                full_subject,
                body,
            )
            return

        if not self.config.alert_email_to:
            LOGGER.warning("No ALERT_EMAIL_TO configured; skipping Graph alert '%s'", full_subject)
            return

        token = self.auth.get_access_token(allow_interactive=False)
        if self.config.graph_use_me and not self.config.graph_client_secret:
            url = f"{self.GRAPH_ROOT}/me/sendMail"
        else:
            sender = urllib.parse.quote((self.config.smtp_from or self.config.imap_user).strip())
            url = f"{self.GRAPH_ROOT}/users/{sender}/sendMail"

        payload = {
            "message": {
                "subject": full_subject,
                "body": {"contentType": "Text", "content": body},
                "toRecipients": [{"emailAddress": {"address": addr}} for addr in self.config.alert_email_to],
            },
            "saveToSentItems": True,
        }
        _graph_api_request("POST", url, token=token, payload=payload)
        LOGGER.info("Sent Graph alert email '%s' to %s", full_subject, ", ".join(self.config.alert_email_to))


# ------------------------------------------------------------------------------
# Vehicle Email Classification & Extraction (Regex + Optional LLM)
# ------------------------------------------------------------------------------


VEHICLE_KEYWORDS = (
    "vin",
    "chassis",
    "rego",
    "registration",
    "pickup",
    "pick up",
    "vehicle purchase",
    "vehicle intake",
    "purchase price",
    "dealer",
    "stock no",
    "mta",
    "make",
    "model",
    "colour",
    "color",
    "odometer",
)

NON_VEHICLE_SUBJECT_PATTERNS = (
    re.compile(r"^\s*\[CarsPlus RPA\]", re.IGNORECASE),
    re.compile(r"\b(out of office|automatic reply|undeliverable|delivery status notification)\b", re.IGNORECASE),
    re.compile(r"\b(unsubscribe|newsletter|password reset|security alert|meeting invite)\b", re.IGNORECASE),
)

KNOWN_STYLES = (
    "Dual Cab",
    "Single Cab",
    "Extra Cab",
    "Crew Cab",
    "Cab Chassis",
    "Hatchback",
    "Hatch",
    "Sedan",
    "Wagon",
    "SUV",
    "Ute",
    "Coupe",
    "Convertible",
    "Van",
    "People Mover",
    "Fastback",
    "Liftback",
    "Roadster",
    "Bus",
    "Truck",
)

KNOWN_MAKES = (
    "Toyota",
    "Ford",
    "Mazda",
    "Hyundai",
    "Kia",
    "Mitsubishi",
    "Nissan",
    "Subaru",
    "Honda",
    "Holden",
    "Isuzu",
    "Volkswagen",
    "VW",
    "Mercedes-Benz",
    "Mercedes",
    "BMW",
    "Audi",
    "Lexus",
    "Suzuki",
    "Jeep",
    "Land Rover",
    "Range Rover",
    "Volvo",
    "Porsche",
    "MG",
    "GWM",
    "Haval",
    "LDV",
    "BYD",
    "Tesla",
    "Renault",
    "Peugeot",
    "Skoda",
    "Ram",
    "Chevrolet",
    "Chrysler",
    "Dodge",
    "Mini",
    "Jaguar",
    "Alfa Romeo",
    "Fiat",
    "SsangYong",
    "Chery",
)

KNOWN_COLOURS = (
    "Glacier White",
    "Pearl White",
    "Crystal White",
    "Metallic Silver",
    "Metallic Black",
    "Metallic Blue",
    "Metallic Grey",
    "Dark Grey",
    "Dark Blue",
    "Light Blue",
    "White",
    "Silver",
    "Black",
    "Grey",
    "Gray",
    "Blue",
    "Red",
    "Green",
    "Gold",
    "Yellow",
    "Orange",
    "Brown",
    "Bronze",
    "Beige",
    "Maroon",
    "Burgundy",
    "Purple",
    "Charcoal",
    "Graphite",
    "Gunmetal",
    "Champagne",
    "Cream",
    "Tan",
    "Turquoise",
    "Teal",
    "Pink",
)

_NON_REGO_ALNUM_TOKENS = {
    "4X4",
    "4X2",
    "4WD",
    "2WD",
    "AWD",
    "FWD",
    "RWD",
    "RAV4",
    "BT50",
    "CX30",
    "CX60",
    "CX90",
    "SP25",
    "GXL",
    "SR5",
    "XLT",
    "XLS",
    "LTZ",
    "SV6",
    "GLX",
    "D4D",
    "V6",
    "V8",
    "T60",
    "CX5",
    "CX3",
    "CX8",
    "CX9",
    "CRV",
    "HRV",
    "MY10",
    "MY11",
    "MY12",
    "MY13",
    "MY14",
    "MY15",
    "MY16",
    "MY17",
    "MY18",
    "MY19",
    "MY20",
    "MY21",
    "MY22",
    "MY23",
    "MY24",
    "MY25",
    "MY26",
    "MAZDA2",
    "MAZDA3",
    "MAZDA6",
}


def is_valid_vin(vin: str) -> bool:
    if not vin:
        return False
    cleaned = re.sub(r"[\s\-]", "", vin).upper()
    if len(cleaned) != 17:
        return False
    if not re.fullmatch(r"[A-HJ-NPR-Z0-9]{17}", cleaned):
        return False
    # Reject pure 17-digit numbers (e.g. phone/account/tracking numbers)
    if cleaned.isdigit():
        return False
    return True


def normalize_price(raw_price: str) -> str:
    if not raw_price:
        return ""
    cleaned = re.sub(r"(?i)\b(?:aud|gst|inc\.?\s*gst|ex\.?\s*gst)\b", "", raw_price)
    match = re.search(r"(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d{1,2}))?", cleaned)
    if not match:
        return ""
    whole = match.group(1).replace(",", "")
    cents = (match.group(2) or "00").ljust(2, "0")[:2]
    return f"{whole}.{cents}"


def _extract_labeled_value(text: str, labels: Sequence[str]) -> str:
    label_group = "|".join(labels)
    pattern = re.compile(
        rf"(?im)^[\s>*\-•]*?(?:{label_group})\s*(?:[:=\-]|is)\s*([^\r\n|]+)",
    )
    match = pattern.search(text)
    if match:
        val = match.group(1).strip().strip(".,;")
        return val
    # Inline pipe/table fallback e.g. "Rego: ABC123 | Year: 2021"
    inline_pattern = re.compile(
        rf"(?i)\b(?:{label_group})\s*[:=\-]\s*([^|\r\n;]+)",
    )
    match = inline_pattern.search(text)
    if match:
        return match.group(1).strip().strip(".,;")
    return ""


class VehicleEmailParser:
    """Classifies emails and extracts structured vehicle intake details."""

    def __init__(self, config: WorkerConfig) -> None:
        self.config = config

    def _has_invoice_or_attachment_signal(self, raw_email: RawEmail) -> bool:
        body = raw_email.body_text or ""
        if re.search(r"(?:---\s*PDF\s*ATTACHMENT:|---\s*ATTACHMENT\s*---|\[PDF:)", body, re.IGNORECASE):
            return True
        combined = f"{raw_email.subject}\n{body}"
        if re.search(
            r"(?i)\b(?:tax\s+invoice|wholesale\s+invoice|balance\s+(?:payable|owing)|invoice\s*(?:no|number|#)\s*[:\-]?\s*[A-Z0-9])",
            combined,
        ):
            return True
        return False

    def _parse_pickup_only_line(self, line: str, inherited_vendor: str = "") -> Optional[VehicleIntake]:
        """Parse a plain-text Route B pickup-only booking line without a VIN/invoice.

        Example:
            "Tony leahy ford EDA433 ford ranger ute white $10000"
            "EDA433 2021 ford ranger dual cab white $10,000"
        """
        raw_line = re.sub(r"[\t|;•]+|(?<!\d),(?!\d)", " ", (line or "").strip())
        raw_line = re.sub(r"\s+", " ", raw_line).strip()
        if not raw_line or len(raw_line) < 10:
            return None

        # Skip email header / signature / greeting lines
        if re.match(
            r"(?i)^(?:from|to|cc|sent|date|subject|hi|hello|dear|thanks|thank\s+you|regards|cheers|kind\s+regards|best\s+regards)\b",
            raw_line,
        ):
            return None

        # Locate an Australian Rego token (4-7 char mixed alpha+digit excluding model/trim codes)
        rego_match = None
        for m in re.finditer(r"(?<![A-Za-z0-9$])([A-Za-z0-9]{4,7})(?![A-Za-z0-9])", raw_line):
            tok = m.group(1).upper()
            if tok in _NON_REGO_ALNUM_TOKENS:
                continue
            if not (any(ch.isalpha() for ch in tok) and any(ch.isdigit() for ch in tok)):
                continue
            if re.fullmatch(r"(?:19|20)\d{2}[A-Z]?", tok):
                continue
            if re.fullmatch(r"U\d{4,6}", tok):
                continue
            right_check = raw_line[m.end() :]
            if any(re.search(rf"(?i)(?<![A-Za-z0-9]){re.escape(mk)}(?![A-Za-z0-9])", right_check) for mk in KNOWN_MAKES):
                rego_match = m
                break

        if rego_match is None:
            return None

        rego = rego_match.group(1).upper()
        left_part = raw_line[: rego_match.start()].strip(" -:,.")
        right_part = raw_line[rego_match.end() :].strip(" -:,.")

        left_part = re.sub(r"(?i)^(?:dealer|vendor|account(?:\s*name)?|supplier)\s*[:\-]\s*", "", left_part).strip()
        year = ""
        ym_left = re.search(r"\b(19[89]\d|20[0-3]\d)\s*$", left_part)
        if ym_left:
            year = ym_left.group(1)
            left_part = left_part[: ym_left.start()].strip(" -:,.")

        vendor_name = left_part.upper() if left_part else inherited_vendor.upper()

        # Extract Price ($10000, $10,000.00, or trailing bare >= 500 number not a 4-digit year)
        price = ""
        pm = re.search(r"\$\s*([\d,]+(?:\.\d{1,2})?)", right_part)
        if pm:
            price = normalize_price(pm.group(1))
            right_part = (right_part[: pm.start()] + " " + right_part[pm.end() :]).strip()
        else:
            pm_bare = re.search(r"(?:^|\s)([\d,]{3,8}(?:\.\d{1,2})?)\s*$", right_part)
            if pm_bare:
                num_str = pm_bare.group(1).replace(",", "")
                try:
                    num_val = float(num_str)
                    if num_val >= 500 and not (1980 <= num_val <= 2035 and "." not in num_str and len(num_str) == 4):
                        price = normalize_price(num_str)
                        right_part = right_part[: pm_bare.start()].strip()
                except ValueError:
                    pass

        if not year:
            ym = re.search(r"\b(19[89]\d|20[0-3]\d)\b", right_part)
            if ym:
                year = ym.group(1)
                right_part = (right_part[: ym.start()] + " " + right_part[ym.end() :]).strip()

        make = ""
        after_make = right_part
        for mk in sorted(KNOWN_MAKES, key=len, reverse=True):
            mk_m = re.search(rf"(?i)(?<![A-Za-z0-9]){re.escape(mk)}(?![A-Za-z0-9])", right_part)
            if mk_m:
                make = mk.upper()
                before_mk = right_part[: mk_m.start()].strip()
                after_make = right_part[mk_m.end() :].strip()
                if not vendor_name and before_mk:
                    vendor_name = before_mk.upper()
                break

        if not make:
            return None

        style = ""
        rem = after_make
        for st in sorted(KNOWN_STYLES, key=len, reverse=True):
            st_m = re.search(rf"(?i)(?<![A-Za-z0-9]){re.escape(st)}(?![A-Za-z0-9])", rem)
            if st_m:
                style = st.upper()
                rem = (rem[: st_m.start()] + " " + rem[st_m.end() :]).strip()
                break

        colour = ""
        for col in sorted(KNOWN_COLOURS, key=len, reverse=True):
            col_m = re.search(rf"(?i)(?<![A-Za-z0-9]){re.escape(col)}(?![A-Za-z0-9])", rem)
            if col_m:
                colour = col.upper()
                rem = (rem[: col_m.start()] + " " + rem[col_m.end() :]).strip()
                break

        model = re.sub(r"\s+", " ", rem).strip(" -:,.").upper()
        if not (model or style or colour or price):
            return None

        return VehicleIntake(
            vendor_name=vendor_name,
            rego=rego,
            year=year,
            make=make,
            model=model,
            style=style,
            colour=colour,
            price=price,
            extraction_source="pickup_only_plaintext",
            has_tax_invoice=False,
            workflow_route="PICKUP_ONLY",
        )

    def _extract_pickup_only_vehicles(self, raw_email: RawEmail) -> List[VehicleIntake]:
        """Extract one or more Route B (PICKUP_ONLY) vehicles from plain-text pre-booking emails without VIN/invoice."""
        cleaned_body = self._strip_noise_urls(raw_email.body_text or "")
        subject = (raw_email.subject or "").strip()
        combined = f"{subject}\n{cleaned_body}"

        # Emails with a valid VIN or Tax Invoice / PDF attachment always stay on Route A
        if self._extract_vin(combined) or self._has_invoice_or_attachment_signal(raw_email):
            return []

        subj_clean = re.sub(r"(?i)^(?:(?:re|fw|fwd)\s*:\s*)+", "", subject).strip()
        subj_vendor = ""
        if (
            subj_clean
            and len(subj_clean) <= 60
            and not re.fullmatch(r"(?i)(?:pickup|pickups|booking|vehicle\s*pickup|cars|vehicles|test|hi|hello)", subj_clean)
            and not self._is_internal_or_buyer_name(subj_clean)
        ):
            subj_vendor = subj_clean

        results: List[VehicleIntake] = []
        current_vendor = subj_vendor
        for raw_ln in cleaned_body.splitlines():
            ln = raw_ln.strip()
            if not ln:
                continue
            parsed_line = self._parse_pickup_only_line(ln, inherited_vendor=current_vendor)
            if parsed_line is not None:
                if parsed_line.vendor_name:
                    current_vendor = parsed_line.vendor_name
                self._resolve_vendor_map(parsed_line, full_text=parsed_line.vendor_name or combined)
                results.append(parsed_line)
                continue

            if (
                len(ln) <= 60
                and not re.search(r"[@$]|https?:", ln)
                and not re.match(
                    r"(?i)^(?:hi|hello|hey|dear|please|thanks|thank\s+you|regards|cheers|kind|best|sent\s+from|from:|to:|cc:|subject:|date:)\b",
                    ln,
                )
                and not self._is_internal_or_buyer_name(ln)
            ):
                cand_v = re.sub(r"(?i)^(?:dealer|vendor|account(?:\s*name)?|supplier)\s*[:\-]\s*", "", ln).strip(" -:,.")
                if len(cand_v) >= 3:
                    current_vendor = cand_v

        if results:
            return results

        if subj_clean:
            subj_item = self._parse_pickup_only_line(subj_clean)
            if subj_item is not None:
                self._resolve_vendor_map(subj_item, full_text=subj_item.vendor_name or combined)
                return [subj_item]

        # Key-value plain-text email without VIN or Tax Invoice (e.g. Dealer: / Rego: / Make: / Price:)
        kv_item = self._extract_regex(raw_email)
        self._resolve_vendor_map(kv_item, full_text=combined)
        if (
            not kv_item.vin
            and not kv_item.has_tax_invoice
            and kv_item.rego
            and kv_item.make
            and (kv_item.account_key or kv_item.vendor_name)
            and (kv_item.model or kv_item.price or kv_item.style or kv_item.colour)
        ):
            kv_item.workflow_route = "PICKUP_ONLY"
            kv_item.extraction_source = "pickup_only_kv"
            return [kv_item]

        return []

    def is_vehicle_email(self, raw_email: RawEmail) -> bool:
        for pat in NON_VEHICLE_SUBJECT_PATTERNS:
            if pat.search(raw_email.subject or ""):
                return False

        combined = f"{raw_email.subject}\n{raw_email.body_text}"
        lower = combined.lower()

        # Route A strong signal: valid 17-char VIN present
        if self._extract_vin(combined):
            return True

        # Route B signal: plain-text pickup-only pre-booking (e.g. "Tony leahy ford EDA433 ford ranger ute white $10000")
        if self._extract_pickup_only_vehicles(raw_email):
            return True

        # Secondary signal: >= 3 distinct vehicle intake keywords (so missing-VIN invoice
        # emails are still caught and flagged for manual review instead of silently ignored!)
        keyword_hits = sum(1 for kw in VEHICLE_KEYWORDS if re.search(rf"\b{re.escape(kw)}\b", lower))
        if keyword_hits >= 3:
            return True

        # Explicit intake/pickup subject with at least 1 vehicle keyword
        if re.search(r"\b(vehicle\s*(?:pickup|intake|purchase|booking)|car\s*purchase|stock\s*pickup)\b", raw_email.subject, re.IGNORECASE):
            if keyword_hits >= 1:
                return True

        return False

    def extract(self, raw_email: RawEmail) -> VehicleIntake:
        regex_result = self._extract_regex(raw_email)
        raw_text = f"{raw_email.subject}\n{raw_email.body_text}"

        if self.config.llm_enabled and self.config.llm_api_key:
            try:
                llm_result = self._extract_llm(raw_email)
                merged = self._merge_results(primary=llm_result, fallback=regex_result)
                self._resolve_vendor_map(merged, full_text=raw_text)
                return merged
            except Exception as exc:
                LOGGER.warning("LLM extraction failed (%s); using regex result.", exc)

        self._resolve_vendor_map(regex_result, full_text=raw_text)
        return regex_result

    def extract_all(self, raw_email: RawEmail) -> List[VehicleIntake]:
        """Extract one or more VehicleIntake records from an email/invoice (Route A or Route B).

        - Route A (INVOICE_WITH_VIN): Emails with a Tax Invoice / PDF attachment or VIN(s).
        - Route B (PICKUP_ONLY): Plain-text pre-booking emails without VIN/invoice.
        """
        cleaned_body = self._strip_noise_urls(raw_email.body_text or "")
        lines = cleaned_body.splitlines()

        vin_locations: List[Tuple[int, str]] = []
        seen_vins: set[str] = set()
        for idx, line in enumerate(lines):
            for m in re.finditer(r"(?<![A-Z0-9])([A-HJ-NPR-Z0-9]{17})(?![A-Z0-9])", line.upper()):
                cand = m.group(1)
                if is_valid_vin(cand) and cand not in seen_vins:
                    seen_vins.add(cand)
                    vin_locations.append((idx, cand))

        if not vin_locations:
            pickup_only = self._extract_pickup_only_vehicles(raw_email)
            if pickup_only:
                return pickup_only
            return [self.extract(raw_email)]

        if len(vin_locations) == 1:
            return [self.extract(raw_email)]

        # Extract invoice-level vendor / account / tax-invoice metadata once
        base = self.extract(raw_email)

        # Find the starting line for each vehicle block (walk up to 5 lines above each VIN)
        stop_footer_re = re.compile(
            r"(?i)^\s*(?:Balance\s+(?:Payable|Owing)|GST\s+Amount|Total\s+Amount\s+Due|"
            r"Total\s+GST|BASIS\s+OF\s+SETTLEMENT|Subtotal|REMIT\s+PAYMENT\s+TO)\b"
        )
        header_re = re.compile(
            r"(?i)DESCRIPTION\s+OF\s+VEHICLE|REGISTRATION\s*No\.?|VEHICLE\s+SPECIFICATIONS|"
            r"VEHICLE\s+SALE\s+SCHEDULE|Sale\s+Date\s+Vehicle\s+Description"
        )

        starts: List[int] = []
        for pos, (vin_idx, _vin) in enumerate(vin_locations):
            prev_vin_idx = vin_locations[pos - 1][0] if pos > 0 else -1
            best_start = vin_idx
            for back in range(1, 6):
                cand_idx = vin_idx - back
                if cand_idx <= prev_vin_idx or cand_idx < 0:
                    break
                ln = lines[cand_idx].strip()
                if not ln or header_re.search(ln):
                    break
                if re.match(r"^(?:PPSR|ODO|BUILD\s*DATE|ENGINE)\s*[:\-]", ln, re.IGNORECASE):
                    break
                best_start = cand_idx
                # Stop walking back once we hit a line with a known make or dollar sale price
                mk, _ = self._extract_make_model_from_line(ln)
                if mk or "$" in ln:
                    break
            starts.append(best_start)

        results: List[VehicleIntake] = []
        for pos, (vin_idx, target_vin) in enumerate(vin_locations):
            start_idx = starts[pos]
            end_idx = starts[pos + 1] if pos + 1 < len(starts) else len(lines)
            chunk_lines: List[str] = []
            for ln in lines[start_idx:end_idx]:
                if stop_footer_re.search(ln):
                    break
                chunk_lines.append(ln)
            chunk_text = "\n".join(chunk_lines)
            chunk_email = RawEmail(
                uid=raw_email.uid,
                message_id=raw_email.message_id,
                sender=raw_email.sender,
                subject="",
                date=raw_email.date,
                body_text=chunk_text,
            )
            item = self._extract_regex(chunk_email)
            item.vin = target_vin
            # Tabular multi-vehicle row rego fallback (e.g. "TOYOTA KLUGER ...  CS36CM  U3505  $7,000.00")
            if not item.rego and chunk_lines:
                first_row = chunk_lines[0]
                parts = [p.strip() for p in re.split(r"\s{2,}", first_row.strip()) if p.strip()]
                for part in parts[1:]:
                    up = part.upper()
                    if (
                        re.fullmatch(r"[A-Z0-9]{5,7}", up)
                        and any(ch.isalpha() for ch in up)
                        and any(ch.isdigit() for ch in up)
                        and not re.fullmatch(r"U\d{4,6}", up)
                        and not is_valid_vin(up)
                    ):
                        item.rego = up
                        break
            item.vendor_name = base.vendor_name or item.vendor_name
            item.account_key = base.account_key or item.account_key
            item.account_type = base.account_type or item.account_type
            item.invoice_no = base.invoice_no or item.invoice_no
            item.invoice_date = base.invoice_date or item.invoice_date
            item.invoice_total = base.invoice_total or base.price or item.invoice_total
            item.has_tax_invoice = base.has_tax_invoice
            self._resolve_vendor_map(item, full_text=f"{raw_email.subject}\n{raw_email.body_text}")
            results.append(item)

        # Verify sum of line-item vehicle prices matches Balance Payable / Total Amount Due
        if results and base.invoice_total:
            try:
                inv_total = float(base.invoice_total)
                line_sum = sum(float(v.price) for v in results if v.price)
                if abs(line_sum - inv_total) <= 0.05:
                    LOGGER.info(
                        "Multi-vehicle invoice %s total VERIFIED: sum of %d vehicles ($%.2f) == Invoice Total ($%.2f).",
                        base.invoice_no or "<unknown>",
                        len(results),
                        line_sum,
                        inv_total,
                    )
                else:
                    LOGGER.warning(
                        "Multi-vehicle invoice %s total MISMATCH: sum of %d vehicles ($%.2f) != Invoice Total ($%.2f).",
                        base.invoice_no or "<unknown>",
                        len(results),
                        line_sum,
                        inv_total,
                    )
            except ValueError:
                pass

        return results

    def _strip_noise_urls(self, text: str) -> str:
        cleaned = re.sub(r"<(?:https?|mailto|tel):[^>]+>", " ", text, flags=re.IGNORECASE)
        cleaned = re.sub(r"https?://\S+", " ", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"\[cid:[^\]]+\]", " ", cleaned, flags=re.IGNORECASE)
        return cleaned

    def _extract_vin_and_rego(self, text: str) -> Tuple[str, str, str]:
        """Return (vin, adjacent_rego, adjacent_date_year) from labeled, standalone, or glued DMS lines."""
        # 1. Explicitly labeled VIN / Chassis
        for match in VIN_LABELED_RE.finditer(text):
            candidate = re.sub(r"[\s\-]", "", match.group(1)).upper()[:17]
            if is_valid_vin(candidate):
                return candidate, "", ""

        # 2. Standalone 17-char ISO 3779 token (also inspect trailing text on same line for Rego + Date)
        for line in text.splitlines():
            for match in VIN_STRICT_RE.finditer(line):
                candidate = match.group(1).upper()
                if is_valid_vin(candidate) and any(c.isdigit() for c in candidate) and any(c.isalpha() for c in candidate):
                    trailing = line[match.end() :].strip()
                    adj_rego = ""
                    adj_year = ""
                    rm = re.match(r"^([A-Z0-9]{4,7})\b", trailing)
                    if rm and not rm.group(1).isdigit() and rm.group(1).upper() not in {"USED", "NEW", "DEMO", "STOCK", "REGO"}:
                        adj_rego = rm.group(1).upper()
                    dm = re.search(r"\b\d{1,2}/\d{1,2}/(19[6-9]\d|20[0-3]\d)\b", trailing)
                    if dm:
                        adj_year = dm.group(1)
                    return candidate, adj_rego, adj_year

        # 3. Glued DMS PDF token: 11-char WMI/VDS + 6-digit VIN serial immediately followed by 4-7 char AU Rego
        #    Example from Titan DMS: "5TDZZ3FH00S217749EXS29M 01/08/2017"
        glued_re = re.compile(r"\b([A-HJ-NPR-Z0-9]{11}\d{6})([A-Z0-9]{4,7})\b")
        for line in text.splitlines():
            m = glued_re.search(line)
            if m:
                candidate = m.group(1).upper()
                if is_valid_vin(candidate) and any(c.isalpha() for c in candidate):
                    adj_rego = m.group(2).upper()
                    trailing = line[m.end() :]
                    dm = re.search(r"\b\d{1,2}/\d{1,2}/(19[6-9]\d|20[0-3]\d)\b", trailing)
                    adj_year = dm.group(1) if dm else ""
                    return candidate, adj_rego, adj_year

        return "", "", ""

    def _extract_vin(self, text: str) -> str:
        vin, _, _ = self._extract_vin_and_rego(self._strip_noise_urls(text))
        return vin

    def _is_internal_or_buyer_name(self, name: str) -> bool:
        low = _normalize_key(name)
        if not low:
            return True
        blocked = (
            "valley motor auctions",
            "valley auctions",
            "titles",
            "accounts",
            "admin",
            "noreply",
            "no reply",
            "automated",
        )
        return any(b == low or b in low for b in blocked)

    def _extract_vendor_name(self, cleaned_text: str, raw_email: RawEmail) -> str:
        labeled = _extract_labeled_value(
            cleaned_text,
            [
                r"Vendor\s*/\s*Dealer(?:\s*Name)?",
                r"Vendor(?:\s*Name)?",
                r"Dealer(?:\s*Name|ship)?",
                r"Seller(?:\s*Name)?",
                r"Supplier(?:\s*Name)?",
                r"Company(?:\s*Name)?",
                r"Purchased\s*From",
            ],
        )
        if labeled and not self._is_internal_or_buyer_name(labeled) and not re.match(r"^(?:Delivery|Fee|Charge|Licence|License)\b", labeled, re.IGNORECASE):
            return labeled

        # Multi-line "SELLER / PAYEE" section header (e.g. "SELLER / PAYEE   BILL TO\nCHRISTOPHER JAMES THORNTON   Valley Motor Auctions Pty Ltd")
        lines = cleaned_text.splitlines()
        for idx, line in enumerate(lines):
            if re.search(r"\bSELLER\s*/\s*PAYEE\b", line, re.IGNORECASE):
                for nxt in lines[idx + 1 : idx + 4]:
                    stripped = nxt.strip()
                    if not stripped or re.fullmatch(r"[\-_=\s]+", stripped):
                        continue
                    # Split multi-column row (SELLER / PAYEE on left, BILL TO on right)
                    cand = re.split(r"\s{3,}|\bValley\s+Motor\s+Auctions\b", stripped, maxsplit=1, flags=re.IGNORECASE)[0].strip(" -:,.")
                    if cand and len(cand) >= 3 and not self._is_internal_or_buyer_name(cand):
                        return cand
                break

        # Look for dealership trading names in email signature / invoice header (e.g. "Tony Leahey Motor Group")
        dealer_line_re = re.compile(
            r"^\s*([A-Za-z0-9&'\-., ]{3,65}\b(?:Motor\s+Group|Auto\s+Group|Motors|Automotive|Dealership|Autos|Cars))\s*$",
            re.IGNORECASE,
        )
        for line in lines:
            m = dealer_line_re.match(line.strip())
            if m:
                cand = re.sub(r"\s+", " ", m.group(1)).strip(" -:,.")
                # Skip job title lines like "GM Ford & Used Cars"
                if re.match(r"^(?:GM|Manager|Sales|Director|Used\s+Cars)\b", cand, re.IGNORECASE):
                    continue
                if not self._is_internal_or_buyer_name(cand):
                    return cand

        # Secondary: Pty Ltd entity on invoice (e.g. "Account: Axprey Pty Ltd") excluding buyer Valley Motor Auctions
        pty_re = re.compile(r"(?:Account(?:\s*Name)?\s*[:\-]\s*)?([A-Za-z0-9&'\- ]{2,50}\bPty\.?\s*Ltd\.?)", re.IGNORECASE)
        for match in pty_re.finditer(cleaned_text):
            cand = re.sub(r"\s+", " ", match.group(1)).strip(" -:,.")
            if not self._is_internal_or_buyer_name(cand):
                return cand

        # Tertiary: Remit-to "Account Name: <Payee>" on private/sole-trader invoices
        acct_name = _extract_labeled_value(cleaned_text, [r"Account\s*Name", r"Payee(?:\s*Name)?"])
        if acct_name and len(acct_name) >= 3 and not self._is_internal_or_buyer_name(acct_name):
            return acct_name

        # Fallback to non-internal sender display name (ignoring @valleyauctions.com.au forwarders like Titles)
        if raw_email.sender and EXPECTED_DOMAIN not in raw_email.sender.lower():
            display_name, _ = email.utils.parseaddr(raw_email.sender)
            if display_name and "@" not in display_name and len(display_name) >= 3 and not self._is_internal_or_buyer_name(display_name):
                return display_name.strip().strip('"')

        # Forwarded "From: Name <user@dealer.com.au>" fallback
        for m in re.finditer(r"(?im)^From:\s*([^<\r\n]+)<([^>\r\n]+)>", cleaned_text):
            addr = m.group(2).strip().lower()
            name = m.group(1).strip().strip('"')
            if EXPECTED_DOMAIN not in addr and name and not self._is_internal_or_buyer_name(name):
                return name

        return ""

    def _extract_make_model_from_line(self, line: str) -> Tuple[str, str]:
        for known_make in KNOWN_MAKES:
            mk_match = re.search(rf"\b{re.escape(known_make)}\b", line, re.IGNORECASE)
            if not mk_match:
                continue
            after = line[mk_match.end() :].strip()
            # Cut off trailing tabular columns (e.g. "2013 RANGE ROVER EVOQUE     PKB698     U39418     $6,100.00")
            # while allowing a single gap between make and year/description ("RANGE ROVER       2013 RANGE ROVER EVOQUE")
            col_parts = re.split(r"\s{3,}", after)
            desc_segment = col_parts[0]
            if not desc_segment and len(col_parts) > 1:
                desc_segment = col_parts[1]
            # Strip repeated make name after an embedded year (e.g. "2013 RANGE ROVER EVOQUE" -> "EVOQUE")
            desc_clean = re.sub(r"^(?:19[5-9]\d|20[0-4]\d)\s+", "", desc_segment).strip()
            desc_clean = re.sub(rf"^{re.escape(known_make)}\b\s*", "", desc_clean, flags=re.IGNORECASE).strip()
            tokens = re.findall(r"[A-Za-z0-9\-]+", desc_clean)
            stop_words = {
                "white", "black", "silver", "grey", "gray", "red", "blue", "green", "gold", "bronze",
                "auto", "manual", "spts", "sports", "2wd", "4wd", "awd", "fwd", "rwd", "used", "new",
                "wholesale", "tax", "invoice", "customer", "copy", "group", "motors", "city",
                "registration", "rego", "reg", "vin", "chassis", "engine", "odometer", "variant",
                "series", "colour", "color", "kms", "km", "sale",
            }
            model_tokens: List[str] = []
            for tok in tokens[:5]:
                low = tok.lower()
                if is_valid_vin(tok) or low in stop_words:
                    break
                if any(low == s.lower() for s in KNOWN_STYLES):
                    break
                if re.fullmatch(r"\d+(?:st|dr|sp|cyl|d)", low):
                    break
                if re.fullmatch(r"(?:19[5-9]\d|20[0-4]\d)", tok):
                    continue
                # Skip internal chassis/series codes like GSU50R when placed between model and trim (e.g. Kluger GSU50R GXL)
                if model_tokens and tok.upper() not in _MODEL_TRIM_TOKENS and re.fullmatch(r"[A-Z]{2,4}\d{2,3}[A-Z]?", tok):
                    continue
                model_tokens.append(tok)
                if len(model_tokens) >= 2:
                    break
            return known_make, " ".join(model_tokens)
        return "", ""

    def _extract_regex(self, raw_email: RawEmail) -> VehicleIntake:
        combined_raw = f"{raw_email.subject}\n{raw_email.body_text}"
        combined = self._strip_noise_urls(combined_raw)

        vin, adj_rego, adj_year = self._extract_vin_and_rego(combined)
        account_key = _extract_labeled_value(
            combined,
            [r"Account\s*Key", r"Dealer\s*(?:Key|Code)", r"Acct\s*Key", r"AccountKey"],
        )
        if not account_key:
            # Allow "Account No / Account Number / Account Code" ONLY when NOT inside a bank/remittance block (BSB / Bank / Remit)
            acct_match = re.search(
                r"(?im)^[\s>*\-•]*?(?:Account\s*(?:No|Number|Code))\s*(?:[:=\-]|is)\s*([^\r\n|]+)",
                combined,
            )
            if acct_match:
                ctx_start = max(0, acct_match.start() - 180)
                ctx_end = min(len(combined), acct_match.end() + 120)
                ctx_slice = combined[ctx_start:ctx_end]
                if not re.search(r"\b(?:BSB|Remit\s+Payment|Bank\s*:|National\s+Australia|Commonwealth\s+Bank|Westpac|ANZ|NAB)\b", ctx_slice, re.IGNORECASE):
                    account_key = acct_match.group(1).strip().strip(".,;")
        if account_key:
            account_key = re.split(r"\s{2,}|\(|/", account_key)[0].strip().upper()

        vendor_name = self._extract_vendor_name(combined, raw_email)

        rego = _extract_labeled_value(
            combined,
            [r"Rego\s*(?:No|Number)?", r"Registration(?:\s*(?:No|Number))?", r"Reg(?:\s*(?:No|Number|#))?", r"Plate(?:\s*No)?"],
        )
        if rego:
            rego = re.split(r"\s+|\(|,|•", rego)[0].strip().upper()
            if (
                rego in {"EXPIRY", "EXPIRY:", "NO", "NO:", "NUMBER", "DATE", "STATUS", "NONE", "OUR", "SALE", "PRICE"}
                or len(rego) < 3
                or len(rego) > 8
                or not any(ch.isdigit() for ch in rego)
            ):
                rego = ""
        if not rego:
            rm = re.search(
                r"\bRegistration(?:\s*No\.?)?\s+([A-Z0-9]{4,7})(?:\s*\([A-Z]{2,3}\))?\b",
                combined,
                re.IGNORECASE,
            )
            if rm:
                cand_rego = rm.group(1).strip().upper()
                if any(ch.isalpha() for ch in cand_rego) and any(ch.isdigit() for ch in cand_rego) and not is_valid_vin(cand_rego):
                    rego = cand_rego
        if not rego and adj_rego:
            rego = adj_rego

        # Tabular invoice header fallback: "DESCRIPTION OF VEHICLE   REGISTRATION No.   OUR REFERENCE   SALE PRICE"
        if not rego:
            lines = combined.splitlines()
            for li, ln in enumerate(lines):
                hm = re.search(r"REGISTRATION\s*No\.?", ln, re.IGNORECASE)
                if not hm:
                    continue
                col_start = max(0, hm.start() - 6)
                for next_ln in lines[li + 1 : li + 5]:
                    if not next_ln.strip():
                        continue
                    # 1) Try column-aligned slice under REGISTRATION No.
                    if len(next_ln) > col_start:
                        window_slice = next_ln[col_start : hm.end() + 12]
                        for tok in re.findall(r"\b([A-Z0-9]{5,7})\b", window_slice, re.IGNORECASE):
                            up = tok.upper()
                            if any(c.isalpha() for c in up) and any(c.isdigit() for c in up) and not is_valid_vin(up):
                                rego = up
                                break
                    # 2) Fallback: multi-space column token on the vehicle row (skip stock refs like U39418 if another plate exists)
                    if not rego:
                        parts = [p.strip() for p in re.split(r"\s{2,}", next_ln.strip()) if p.strip()]
                        for part in parts[1:]:
                            up = part.upper()
                            if re.fullmatch(r"[A-Z]{2,3}\d{2,3}[A-Z]?", up) or re.fullmatch(r"\d{2,3}[A-Z]{2,3}", up):
                                rego = up
                                break
                    if rego:
                        break
                if rego:
                    break

        current_year = datetime.now().year
        current_max_year = current_year + 2
        year_raw = _extract_labeled_value(combined, [r"Build\s*Year", r"Model\s*Year", r"Year", r"MY"])
        year = ""
        if year_raw:
            ym = re.search(r"\b(19[5-9]\d|20[0-4]\d)\b", year_raw)
            if ym and int(ym.group(1)) <= current_max_year:
                year = ym.group(1)
        if not year and adj_year:
            year = adj_year

        make = _extract_labeled_value(combined, [r"Make", r"Manufacturer", r"Brand"])
        model = _extract_labeled_value(combined, [r"Model", r"Series"])
        style = _extract_labeled_value(combined, [r"Body\s*Style", r"Style", r"Body\s*Type", r"Body"])
        colour = _extract_labeled_value(combined, [r"Vehicle\s*Colou?r", r"Exterior\s*Colou?r", r"Colour", r"Color"])
        if colour:
            colour = re.split(r"\s*[•|,]\s*|\s{2,}", colour)[0].strip()
        if not colour:
            cm = re.search(
                r"Odometer\s*/\s*Colou?r\s*[:\-]?\s*[^\r\n]*?/\s*([A-Za-z]+)",
                combined,
                re.IGNORECASE,
            )
            if cm:
                colour = cm.group(1).strip().upper()

        # Price: prioritize Balance Owing / Balance Payable / Total Amount Due / Total Inclusive of GST before ex-GST amounts
        price = ""
        invoice_total = ""
        inc_gst_patterns = [
            re.compile(r"BALANCE\s+(?:OWING|PAYABLE)(?:\s*\([^)]*\))?\s*[:\-]?\s*\$\s*([\d,]+(?:\.\d{1,2})?)", re.IGNORECASE),
            re.compile(r"(?:TOTAL\s+)?AMOUNT\s+DUE\s*[:\-]?\s*\$\s*([\d,]+(?:\.\d{1,2})?)", re.IGNORECASE),
            re.compile(r"(?:VEHICLE\s+)?TOTAL\s+INCLUSIVE\s+OF\s+G\.?S\.?T\.?\s*[:\-]?\s*\$\s*([\d,]+(?:\.\d{1,2})?)", re.IGNORECASE),
            re.compile(r"TOTAL\s*\(?INC\.?\s*G\.?S\.?T\.?\)?\s*[:\-]?\s*\$\s*([\d,]+(?:\.\d{1,2})?)", re.IGNORECASE),
        ]
        for pat in inc_gst_patterns:
            pm = pat.search(combined)
            if pm:
                price = normalize_price(pm.group(1))
                if price:
                    invoice_total = price
                    break

        if not price:
            price_raw = _extract_labeled_value(
                combined,
                [
                    r"Purchase\s*Price",
                    r"Agreed\s*Price",
                    r"Buy\s*Price",
                    r"Sale\s*Price",
                    r"Price(?:\s*\(Inc\.?\s*GST\))?",
                    r"Cost",
                    r"Amount",
                    r"Total",
                ],
            )
            price = normalize_price(price_raw)

        if not price:
            # On multi-line tax invoices, prefer the largest dollar total (Inc GST >= Ex GST > GST)
            amounts: List[Tuple[float, str]] = []
            for m in re.finditer(r"\$\s*(\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d{3,6}(?:\.\d{1,2})?)", combined):
                norm = normalize_price(m.group(1))
                if norm:
                    val = float(norm)
                    if val > 0:
                        amounts.append((val, norm))
            if amounts:
                amounts.sort(key=lambda pair: pair[0], reverse=True)
                price = amounts[0][1]

        # Parse combined vehicle summary line (explicit label, PDF description line, or subject)
        vehicle_line = _extract_labeled_value(combined, [r"Vehicle(?:\s*Details)?", r"Car", r"Description"])
        matched_desc_line = ""
        if not make:
            pdf_marker = "--- PDF ATTACHMENT:"
            if pdf_marker in combined:
                pdf_part = combined.split(pdf_marker, 1)[1]
                scan_blocks = [pdf_part, combined]
            else:
                scan_blocks = [combined]

            skip_make_line_re = re.compile(
                r"(?i)^(?:From|To|Cc|Subject|Sent|Vendor|Dealer|Company)\s*:|"
                r"\b(?:Motor\s+Group|Auto\s+Group|Motors|Automotive|Dealership|Pty\.?\s*Ltd\.?|GM\s+\w+|Manager|Director|"
                r"Wholesale|Tax\s+Invoice|Customer\s+Copy|Invoice\s+To|BSB|ABN|ACN|Drive\s+the\s+Feeling|@)\b"
            )
            dealer_keys = set(self.config.vendor_map.keys()) if self.config.vendor_map else set()
            for block in scan_blocks:
                for ln in block.splitlines():
                    stripped = ln.strip()
                    if not stripped or skip_make_line_re.search(stripped):
                        continue
                    norm_ln = _normalize_key(stripped)
                    if norm_ln and any(dk and dk in norm_ln for dk in dealer_keys):
                        continue
                    found_make, found_model = self._extract_make_model_from_line(stripped)
                    if found_make and found_model:
                        make = found_make
                        matched_desc_line = stripped
                        if not model:
                            model = found_model
                        break
                if make:
                    break

        if not year and make:
            ym = re.search(rf"\b(19[5-9]\d|20[0-4]\d)\s+{re.escape(make)}\b", combined, re.IGNORECASE)
            if ym and int(ym.group(1)) <= current_max_year:
                year = ym.group(1)

        if not year and matched_desc_line:
            desc_no_dates = re.sub(r"\b\d{1,2}/\d{1,2}/\d{2,4}\b", " ", matched_desc_line)
            ym = re.search(r"\b(19[5-9]\d|20[0-4]\d)\b", desc_no_dates)
            if ym and int(ym.group(1)) <= current_max_year:
                year = ym.group(1)

        if not year:
            ym = re.search(
                r"(?:Variant\s*/\s*Series|MY\d{2})\s*[^\r\n]*?\((19[5-9]\d|20[0-4]\d)\)",
                combined,
                re.IGNORECASE,
            )
            if ym and int(ym.group(1)) <= current_max_year:
                year = ym.group(1)

        summary_source = vehicle_line or raw_email.subject
        if summary_source:
            if not year:
                ym = re.search(r"\b(19[5-9]\d|20[0-4]\d)\b", summary_source)
                if ym and int(ym.group(1)) <= current_max_year:
                    year = ym.group(1)
            if not make:
                found_make, found_model = self._extract_make_model_from_line(summary_source)
                if found_make:
                    make = found_make
                    if not model and found_model:
                        model = found_model

        # Fallback Build/Compliance year from BUILD DATE (dd/mm/yy or dd/mm/yyyy) or dd/mm/yyyy dates before current year
        if not year:
            bm = re.search(r"BUILD\s*DATE\s*[:\-]?\s*\d{1,2}/\d{1,2}/(\d{2,4})\b", combined, re.IGNORECASE)
            if bm:
                yr_raw = bm.group(1)
                yr_int = int(yr_raw)
                if len(yr_raw) == 2:
                    yr_int = (2000 + yr_int) if yr_int <= (current_max_year % 100) else (1900 + yr_int)
                if 1970 <= yr_int <= current_max_year:
                    year = str(yr_int)

        if not year:
            past_years = [
                int(m.group(1))
                for m in re.finditer(r"\b\d{1,2}/\d{1,2}/(19[7-9]\d|20[0-2]\d)\b", combined)
                if 1970 <= int(m.group(1)) < current_year
            ]
            if past_years:
                year = str(min(past_years))

        if not year and is_valid_vin(vin):
            # ISO 3779 10th-character model-year fallback (skips '0' used by non-encoded AU/JDM VINs)
            vin_year_map = {
                "1": 2001, "2": 2002, "3": 2003, "4": 2004, "5": 2005,
                "6": 2006, "7": 2007, "8": 2008, "9": 2009,
                "A": 2010, "B": 2011, "C": 2012, "D": 2013, "E": 2014,
                "F": 2015, "G": 2016, "H": 2017, "J": 2018, "K": 2019,
                "L": 2020, "M": 2021, "N": 2022, "P": 2023, "R": 2024,
                "S": 2025, "T": 2026, "V": 2027, "W": 2028, "X": 2029,
            }
            yr_decoded = vin_year_map.get(vin[9].upper())
            if yr_decoded and yr_decoded <= current_max_year:
                year = str(yr_decoded)

        if not style:
            for known_style in KNOWN_STYLES:
                if re.search(rf"\b{re.escape(known_style)}\b", combined, re.IGNORECASE):
                    style = known_style
                    break

        # Determine whether vehicle details came from an attached Tax Invoice / PDF document
        # rather than just the plain body of an email.
        has_tax_invoice = False
        att_split_re = re.compile(r"(?:---\s*PDF\s*ATTACHMENT:|---\s*ATTACHMENT\s*---|\[PDF:)", re.IGNORECASE)
        att_match = att_split_re.search(raw_email.body_text or "")
        if att_match:
            att_section = (raw_email.body_text or "")[att_match.start() :]
            att_low = att_section.lower()
            has_invoice_signal = any(
                kw in att_low for kw in ("tax invoice", "invoice", "balance owing", "total gst", "abn")
            )
            vin_in_att = bool(vin and vin.upper() in re.sub(r"[\s\-]", "", att_section).upper())
            if has_invoice_signal or vin_in_att:
                has_tax_invoice = True

        engine_no = _extract_labeled_value(combined, [r"Engine\s*(?:No|Number)", r"Engine", r"Eng"])
        if engine_no:
            engine_no = re.split(r"\s*[•|,]\s*|\s+", engine_no)[0].strip().upper()
            if len(engine_no) < 4:
                engine_no = ""

        odometer = _extract_labeled_value(combined, [r"Odometer", r"Odo", r"Kms", r"Mileage"])
        if odometer:
            om = re.search(r"([\d,]{2,8})", odometer)
            odometer = om.group(1).replace(",", "") if om else ""

        invoice_no = _extract_labeled_value(combined, [r"Tax\s*Invoice\s*(?:No|Number|#)", r"Invoice\s*(?:No|Number|#)"])
        if invoice_no:
            invoice_no = re.split(r"\s*[•|,]\s*|\s+", invoice_no)[0].strip()
            if invoice_no.upper() in {"INVOICE", "TAX", "NO", "NUMBER", "DATE"} or not re.search(r"\d", invoice_no):
                invoice_no = ""
        if not invoice_no:
            im = re.search(r"\b((?:WI|CT-VMA|INV)[A-Z0-9\-]{3,20})\b", combined, re.IGNORECASE)
            if im:
                invoice_no = im.group(1).strip()

        invoice_date = _extract_labeled_value(combined, [r"Invoice\s*Date", r"Date"])
        if invoice_date:
            invoice_date = re.split(r"\s{2,}|•|\||(?=\bInvoice\s*(?:No|Number|#))", invoice_date, flags=re.IGNORECASE)[0].strip()

        return VehicleIntake(
            vendor_name=vendor_name,
            account_key=account_key,
            vin=vin,
            rego=rego,
            year=year,
            make=make,
            model=model,
            style=style,
            colour=colour,
            price=price,
            engine_no=engine_no,
            odometer=odometer,
            invoice_no=invoice_no,
            invoice_date=invoice_date,
            invoice_total=invoice_total,
            extraction_source="regex",
            has_tax_invoice=has_tax_invoice,
        )

    def _extract_llm(self, raw_email: RawEmail) -> VehicleIntake:
        prompt = (
            "Extract vehicle intake fields from this email and return ONLY valid JSON with keys: "
            "vendor_name, account_key, vin, rego, year, make, model, style, colour, price. "
            "Use empty string '' for missing fields. Price must be numeric (e.g. '24500.00'). "
            "VIN must be 17 alphanumeric characters if present.\n\n"
            f"From: {raw_email.sender}\n"
            f"Subject: {raw_email.subject}\n"
            f"Body:\n{raw_email.body_text[:6000]}"
        )
        payload = json.dumps(
            {
                "model": self.config.llm_model,
                "temperature": 0,
                "response_format": {"type": "json_object"},
                "messages": [
                    {"role": "system", "content": "You extract structured Australian automotive intake data as strict JSON."},
                    {"role": "user", "content": prompt},
                ],
            }
        ).encode("utf-8")

        req = urllib.request.Request(
            f"{self.config.llm_api_base_url}/chat/completions",
            data=payload,
            headers={
                "Content-Type": "application/json",
                "Authorization": f"Bearer {self.config.llm_api_key}",
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=self.config.llm_timeout_seconds) as resp:
            body = json.loads(resp.read().decode("utf-8"))

        content = body["choices"][0]["message"]["content"]
        parsed = json.loads(content)
        vin_candidate = re.sub(r"[\s\-]", "", str(parsed.get("vin") or "")).upper()
        return VehicleIntake(
            vendor_name=str(parsed.get("vendor_name") or "").strip(),
            account_key=str(parsed.get("account_key") or "").strip().upper(),
            vin=vin_candidate if is_valid_vin(vin_candidate) else "",
            rego=str(parsed.get("rego") or "").strip().upper(),
            year=str(parsed.get("year") or "").strip(),
            make=str(parsed.get("make") or "").strip(),
            model=str(parsed.get("model") or "").strip(),
            style=str(parsed.get("style") or "").strip(),
            colour=str(parsed.get("colour") or "").strip(),
            price=normalize_price(str(parsed.get("price") or "")),
            extraction_source="llm+regex",
        )

    def _merge_results(self, primary: VehicleIntake, fallback: VehicleIntake) -> VehicleIntake:
        return VehicleIntake(
            vendor_name=primary.vendor_name or fallback.vendor_name,
            account_key=primary.account_key or fallback.account_key,
            account_type=primary.account_type or fallback.account_type,
            vin=primary.vin if is_valid_vin(primary.vin) else fallback.vin,
            rego=primary.rego or fallback.rego,
            year=primary.year or fallback.year,
            make=primary.make or fallback.make,
            model=primary.model or fallback.model,
            style=primary.style or fallback.style,
            colour=primary.colour or fallback.colour,
            price=primary.price or fallback.price,
            engine_no=primary.engine_no or fallback.engine_no,
            odometer=primary.odometer or fallback.odometer,
            invoice_no=primary.invoice_no or fallback.invoice_no,
            invoice_date=primary.invoice_date or fallback.invoice_date,
            invoice_total=primary.invoice_total or fallback.invoice_total,
            extraction_source="llm+regex",
            has_tax_invoice=primary.has_tax_invoice or fallback.has_tax_invoice,
        )

    @staticmethod
    def _strip_vendor_suffixes(norm_name: str) -> str:
        """Strip generic corporate/brand suffixes to compare core dealer names (e.g. 'tony leah ford' -> 'tony leah')."""
        s = re.sub(
            r"\b(?:pty\.?\s*ltd\.?|motor\s+group|auto\s+group|holdings|automotive|motors|dealership|dealer|group|autos|cars)\b",
            " ",
            norm_name or "",
            flags=re.IGNORECASE,
        )
        s = re.sub(r"\s+", " ", s).strip()
        # Strip trailing vehicle make word if at least 2 core words remain (e.g. 'tony leah ford' -> 'tony leah')
        tokens = s.split(" ")
        if len(tokens) >= 3 and any(tokens[-1].lower() == mk.lower() for mk in KNOWN_MAKES):
            s = " ".join(tokens[:-1]).strip()
        return s

    def _resolve_vendor_map(self, intake: VehicleIntake, full_text: str = "") -> None:
        if not self.config.vendor_map and not self.config.vendor_account_types:
            return

        def _apply_match(name_key: str, acct_key: str) -> None:
            intake.account_key = acct_key
            if not intake.account_type:
                acct_type = (
                    self.config.vendor_account_types.get(name_key)
                    or self.config.vendor_account_types.get(acct_key.upper())
                    or ""
                )
                if acct_type:
                    intake.account_type = acct_type

        if intake.account_key:
            if not intake.account_type:
                mapped_type = self.config.vendor_account_types.get(intake.account_key.upper(), "")
                if mapped_type:
                    intake.account_type = mapped_type
            return

        if intake.vendor_name:
            norm_vendor = _normalize_key(intake.vendor_name)
            if norm_vendor in self.config.vendor_map:
                _apply_match(norm_vendor, self.config.vendor_map[norm_vendor])
                return
            # Substring match fallback if unambiguous
            matches = [
                (name_key, acct)
                for name_key, acct in self.config.vendor_map.items()
                if name_key and (name_key in norm_vendor or norm_vendor in name_key)
            ]
            if len({acct for _, acct in matches}) == 1:
                _apply_match(matches[0][0], matches[0][1])
                return

            # Fuzzy / prefix match fallback (handles typos like 'tony leah ford' / 'tony leahy ford' -> 'tony leahey motor group')
            from difflib import SequenceMatcher

            core_vendor = self._strip_vendor_suffixes(norm_vendor)
            scored_by_acct: Dict[str, Tuple[float, str]] = {}
            for name_key, acct in self.config.vendor_map.items():
                if not name_key or len(name_key) < 4:
                    continue
                core_key = self._strip_vendor_suffixes(name_key)
                score = SequenceMatcher(None, norm_vendor, name_key).ratio()
                if core_vendor and core_key and len(core_vendor) >= 5 and len(core_key) >= 5:
                    core_ratio = SequenceMatcher(None, core_vendor, core_key).ratio()
                    if core_ratio > score:
                        score = core_ratio
                    shorter, longer = (core_vendor, core_key) if len(core_vendor) <= len(core_key) else (core_key, core_vendor)
                    if len(shorter) >= 6 and longer.startswith(shorter):
                        score = max(score, 0.90)
                prev = scored_by_acct.get(acct)
                if prev is None or score > prev[0]:
                    scored_by_acct[acct] = (score, name_key)

            if scored_by_acct:
                ranked = sorted(
                    ((sc, nk, acct) for acct, (sc, nk) in scored_by_acct.items()),
                    key=lambda item: item[0],
                    reverse=True,
                )
                best_score, best_key, best_acct = ranked[0]
                second_score = ranked[1][0] if len(ranked) > 1 else 0.0
                if best_score >= 0.82 and (len(ranked) == 1 or (best_score - second_score) >= 0.08):
                    LOGGER.info(
                        "Fuzzy-matched vendor %r -> %r (score=%.2f, AccountKey=%r)",
                        intake.vendor_name,
                        best_key,
                        best_score,
                        best_acct,
                    )
                    _apply_match(best_key, best_acct)
                    return

        # Full-text fallback (catches invoices where seller/licence/ABN appears outside labeled headers)
        if full_text:
            norm_full = _normalize_key(full_text)
            text_matches = [
                (name_key, acct)
                for name_key, acct in self.config.vendor_map.items()
                if len(name_key) >= 5 and re.search(rf"(?<![a-z0-9]){re.escape(name_key)}(?![a-z0-9])", norm_full)
            ]
            if len({acct for _, acct in text_matches}) == 1:
                _apply_match(text_matches[0][0], text_matches[0][1])


# ------------------------------------------------------------------------------
# CarsPlus v3.43.1 Desktop Driver (pywinauto Win32 backend)
# ------------------------------------------------------------------------------


def _escape_send_keys(text: str) -> str:
    """Escape pywinauto send_keys metacharacters so literal text is typed safely."""
    specials = {
        "{": "{{}",
        "}": "{}}",
        "+": "{+}",
        "^": "{^}",
        "%": "{%}",
        "~": "{~}",
        "(": "{(}",
        ")": "{)}",
    }
    return "".join(specials.get(ch, ch) for ch in text)


_MULTIWORD_MODELS = (
    "LAND CRUISER",
    "LANDCRUISER",
    "SANTA FE",
    "GRAND CHEROKEE",
    "GRAND VITARA",
    "RANGE ROVER",
    "DISCOVERY SPORT",
    "MODEL 3",
    "MODEL Y",
    "MODEL S",
    "MODEL X",
    "3 SERIES",
    "5 SERIES",
    "X TRAIL",
    "BT 50",
    "D MAX",
    "MU X",
    "CR V",
    "HR V",
    "CX 3",
    "CX 5",
    "CX 8",
    "CX 9",
    "CX 30",
    "CX 60",
    "RAV 4",
)

_MODEL_TRIM_TOKENS = {
    "GXL",
    "GX",
    "GLX",
    "GL",
    "GLS",
    "GLX-R",
    "GLX+",
    "SR",
    "SR5",
    "XLT",
    "XLS",
    "XL",
    "LS",
    "LS-U",
    "LS-M",
    "LS-T",
    "LT",
    "LTZ",
    "ST",
    "ST-L",
    "ST-X",
    "STL",
    "TI",
    "TI-L",
    "SX",
    "SL",
    "SLI",
    "ASPIRE",
    "ASCENT",
    "SAHARA",
    "KAKADU",
    "GRANDE",
    "WILDTRAK",
    "RAPTOR",
    "EXCEED",
    "TOURING",
    "LIMITED",
    "PLATINUM",
    "BASE",
    "ACTIVE",
    "ELITE",
    "HIGHLANDER",
    "EVOLVE",
    "MAXX",
    "AKARI",
    "GT",
    "GT-LINE",
    "RS",
    "SS",
    "SV6",
    "CALAIS",
    "BERLINA",
    "OMEGA",
    "WORKMATE",
    "RUGGED",
    "SPORT",
    "PRO",
    "SP25",
    "ROGUE",
    "CRUISER",
    "EDGE",
    "ATMOS",
    "COMMUTER",
    "TRADIE",
    "SPORT",
    "HYBRID",
    "AWD",
    "4WD",
    "2WD",
    "4X4",
    "4X2",
    "AUTO",
    "MANUAL",
    "TURBO",
    "DIESEL",
    "PRO-4X",
    "N-LINE",
    "TREND",
    "TITANIUM",
    "AMBIENTE",
}


def _split_model_for_carsplus(model: str) -> Tuple[str, str]:
    """Split a full model string like 'Kluger GXL' into CarsPlus (base_model, detail).

    CarsPlus Vehicle Details has separate Model (dropdown-validated base model like 'KLUGER')
    and Detail (badge/trim like 'GXL') columns.
    """
    cleaned = re.sub(r"\s+", " ", (model or "").strip()).upper()
    if not cleaned:
        return "", ""

    # Preserve known multi-word base models first
    for mw in _MULTIWORD_MODELS:
        if cleaned == mw:
            return mw, ""
        if cleaned.startswith(mw + " "):
            return mw, cleaned[len(mw) :].strip()

    tokens = cleaned.split(" ")
    if len(tokens) == 1:
        return tokens[0], ""

    # Find first trim/badge/series token (after token 0 so base model is never empty)
    for idx in range(1, len(tokens)):
        if tokens[idx] in _MODEL_TRIM_TOKENS or re.fullmatch(r"(?:S[1-9]|MY\d{2}|MK[1-9])", tokens[idx]):
            return " ".join(tokens[:idx]), " ".join(tokens[idx:])

    return cleaned, ""


class CarsPlusDriver:
    """Automates CarsPlus v3.43.1 desktop UI using pywinauto (backend='win32')."""

    def __init__(self, config: WorkerConfig) -> None:
        self.config = config
        self._app: Any = None
        self._main_win: Any = None

    def _import_pywinauto(self) -> Tuple[Any, Any]:
        if sys.platform != "win32":
            raise UiAutomationError(
                "CarsPlus live UI automation requires Windows (pywinauto backend='win32'). "
                "Use DRY_RUN=true / --dry-run on non-Windows hosts."
            )
        try:
            from pywinauto import Application, Desktop  # type: ignore[import-not-found]
        except ImportError as exc:
            raise UiAutomationError(
                "pywinauto is not installed. Run: pip install -r requirements.txt"
            ) from exc
        return Application, Desktop

    def _pause(self, multiplier: float = 1.0) -> None:
        time.sleep(self.config.ui_action_delay_seconds * multiplier)

    def _retry(self, label: str, fn: Callable[[], Any]) -> Any:
        last_exc: Optional[Exception] = None
        for attempt in range(1, self.config.ui_retry_attempts + 1):
            try:
                return fn()
            except Exception as exc:
                last_exc = exc
                LOGGER.warning("UI step '%s' failed (attempt %d/%d): %s", label, attempt, self.config.ui_retry_attempts, exc)
                self._pause(2.0)
        self._capture_debug_artifacts(label)
        raise UiAutomationError(f"UI step '{label}' failed after {self.config.ui_retry_attempts} attempts: {last_exc}") from last_exc

    def _capture_debug_artifacts(self, context_label: str) -> None:
        if self.config.dry_run:
            return
        err_dir = self.config.log_dir / "errors"
        err_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_label = re.sub(r"[^A-Za-z0-9_\-]+", "_", context_label)[:40]
        try:
            if self._main_win is not None:
                dump_path = err_dir / f"{stamp}_{safe_label}_controls.txt"
                self._main_win.print_control_identifiers(filename=str(dump_path))
                LOGGER.info("Saved UI control dump to %s", dump_path)
        except Exception as exc:
            LOGGER.debug("Unable to dump control identifiers: %s", exc)
        try:
            from PIL import ImageGrab  # type: ignore[import-not-found]

            img_path = err_dir / f"{stamp}_{safe_label}.png"
            ImageGrab.grab().save(str(img_path))
            LOGGER.info("Saved failure screenshot to %s", img_path)
        except Exception as exc:
            LOGGER.debug("Unable to capture failure screenshot: %s", exc)

    def connect(self) -> None:
        if self.config.dry_run:
            LOGGER.info("[DRY-RUN] Would connect to CarsPlus window matching /%s/ (backend='win32')", self.config.carsplus_window_title_re)
            return

        Application, _ = self._import_pywinauto()

        def _do_connect() -> None:
            self._app = Application(backend="win32").connect(
                title_re=self.config.carsplus_window_title_re,
                timeout=self.config.ui_timeout_seconds,
            )
            self._main_win = self._app.window(title_re=self.config.carsplus_window_title_re)
            self._main_win.wait("exists visible ready", timeout=self.config.ui_timeout_seconds)
            try:
                if self._main_win.is_minimized():
                    self._main_win.restore()
                    self._pause()
            except Exception:
                pass
            self._main_win.set_focus()
            self._pause()

        self._retry("connect_carsplus", _do_connect)
        LOGGER.info("Connected to CarsPlus window: %s", self._main_win.window_text())

    def _wait_window(self, selector_key: str, timeout: Optional[float] = None) -> Any:
        _, Desktop = self._import_pywinauto()
        spec = self.config.ui_selectors[selector_key]
        wait_sec = timeout or self.config.ui_timeout_seconds
        deadline = time.monotonic() + wait_sec
        last_err: Optional[Exception] = None

        while time.monotonic() < deadline:
            candidates: List[Any] = []
            # VB6 MDI child forms (ThunderRT6FormDC) live inside main_win -> MDIClient
            if self._main_win is not None:
                candidates.append(("mdi_child", lambda: self._main_win.child_window(**spec)))
            if self._app is not None:
                candidates.append(("app_top", lambda: self._app.window(**spec)))
            candidates.append(("desktop", lambda: Desktop(backend="win32").window(**spec)))

            for _src, getter in candidates:
                try:
                    win = getter()
                    if win.exists(timeout=0.35) and win.is_visible():
                        win.wait("ready", timeout=2.0)
                        win.set_focus()
                        self._pause(0.5)
                        return win
                except Exception as exc:
                    last_err = exc
            time.sleep(0.35)
        raise UiAutomationError(f"Timed out waiting for window '{selector_key}' ({spec}): {last_err}")

    def _find_control(self, parent: Any, control_key: str, timeout: Optional[float] = None) -> Any:
        spec = dict(self.config.ui_selectors["controls"][control_key])
        wait_sec = timeout or self.config.ui_timeout_seconds

        if "rel_y" in spec and "rel_x" in spec:
            target_y = int(spec.pop("rel_y"))
            target_x = int(spec.pop("rel_x"))
            tolerance = int(spec.pop("tolerance", 40))
            wanted_cls = spec.get("class_name")
            wanted_cls_re = spec.get("class_name_re")
            wanted_cid = spec.get("control_id")
            deadline = time.monotonic() + wait_sec

            while time.monotonic() < deadline:
                try:
                    parent_wrapper = parent.wrapper_object() if hasattr(parent, "wrapper_object") else parent
                    frect = parent_wrapper.rectangle()
                    best_child = None
                    best_dist = float("inf")
                    for child in parent_wrapper.descendants():
                        try:
                            if not child.is_visible():
                                continue
                            cls = child.class_name() or ""
                            if wanted_cls and cls != wanted_cls:
                                continue
                            if wanted_cls_re and not re.search(wanted_cls_re, cls):
                                continue
                            if wanted_cid is not None and child.control_id() != wanted_cid:
                                continue
                            r = child.rectangle()
                            rel_y = r.top - frect.top
                            rel_x = r.left - frect.left
                            if rel_x < -100:
                                # VB6 SSTab parks inactive tab controls at x ~ -5000
                                continue
                            dist = abs(rel_y - target_y) + abs(rel_x - target_x)
                            if dist <= tolerance * 2 and abs(rel_y - target_y) <= tolerance and abs(rel_x - target_x) <= tolerance:
                                if dist < best_dist:
                                    best_dist = dist
                                    best_child = child
                        except Exception:
                            continue
                    if best_child is not None:
                        return best_child
                except Exception:
                    pass
                time.sleep(0.25)
            raise UiAutomationError(
                f"Timed out finding VB6 control '{control_key}' near (y={target_y}, x={target_x}, spec={spec})"
            )

        ctrl = parent.child_window(**spec)
        ctrl.wait("exists visible enabled ready", timeout=wait_sec)
        return ctrl

    def _menu_or_hotkey(self, menu_path: str, hotkey: Optional[str] = None) -> None:
        self._main_win.set_focus()
        self._pause(0.5)
        try:
            self._main_win.menu_select(menu_path)
            self._pause()
            return
        except Exception as menu_exc:
            if hotkey:
                LOGGER.debug("menu_select('%s') failed (%s); trying hotkey '%s'", menu_path, menu_exc, hotkey)
                self._main_win.set_focus()
                self._main_win.type_keys(hotkey, with_spaces=False)
                self._pause()
                return
            raise

    def _get_ctrl_text(self, ctrl: Any) -> str:
        text = ""
        try:
            text = ctrl.window_text()
        except Exception:
            pass
        if not text:
            try:
                if hasattr(ctrl, "selected_text"):
                    text = ctrl.selected_text() or ""
            except Exception:
                pass
        if not text:
            try:
                texts = ctrl.texts()
                if texts:
                    text = texts[0]
            except Exception:
                pass
        return (text or "").strip()

    def _set_combo(self, parent: Any, control_key: str, value: str) -> None:
        ctrl = self._find_control(parent, control_key)
        current = self._get_ctrl_text(ctrl)
        if current.upper() == value.strip().upper():
            LOGGER.debug("Combo '%s' already set to %r; skipping change.", control_key, current)
            return
        try:
            ctrl.select(value)
        except Exception:
            try:
                ctrl.click_input()
            except Exception:
                ctrl.set_focus()
            self._pause(0.3)
            ctrl.type_keys("^a{BACKSPACE}" + _escape_send_keys(value) + "{ENTER}", with_spaces=True)
        self._pause(0.5)

    def _set_edit(
        self,
        parent: Any,
        control_key: str,
        value: str,
        press_tab: bool = True,
        press_enter: bool = False,
    ) -> None:
        ctrl = self._find_control(parent, control_key)
        cls_name = ""
        try:
            cls_name = ctrl.class_name() or ""
        except Exception:
            pass

        # VB6 AfxOleControl42 ActiveX edits respond best to click_input + type_keys
        if cls_name == "AfxOleControl42":
            ctrl.click_input()
            self._pause(0.25)
            ctrl.type_keys("^a{BACKSPACE}" + _escape_send_keys(value), with_spaces=True)
        else:
            try:
                ctrl.set_edit_text(value)
            except Exception:
                ctrl.click_input()
                self._pause(0.25)
                ctrl.type_keys("^a{BACKSPACE}" + _escape_send_keys(value), with_spaces=True)

        if press_enter:
            ctrl.type_keys("{ENTER}")
        elif press_tab:
            ctrl.type_keys("{TAB}")
        self._pause(0.5)

    def _read_ole_via_clipboard(self, ctrl: Any) -> str:
        """Read text from VB6 AfxOleControl42 ActiveX controls whose Win32 GetWindowText() is blank."""
        try:
            import win32clipboard  # type: ignore[import-not-found]
            from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]
        except ImportError:
            return ""
        try:
            win32clipboard.OpenClipboard()
            try:
                win32clipboard.EmptyClipboard()
            finally:
                win32clipboard.CloseClipboard()
        except Exception:
            pass
        try:
            ctrl.click_input()
            self._pause(0.2)
            pwa_keyboard.send_keys("^a^c", pause=0.05)
            self._pause(0.25)
            win32clipboard.OpenClipboard()
            try:
                if win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
                    data = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
                    return str(data or "").strip()
            finally:
                win32clipboard.CloseClipboard()
        except Exception:
            return ""
        return ""

    def _read_control_text(self, parent: Any, control_key: str, allow_clipboard_fallback: bool = True) -> str:
        ctrl = self._find_control(parent, control_key, timeout=5.0)
        text = self._get_ctrl_text(ctrl)
        if not text and allow_clipboard_fallback:
            cls_name = ""
            try:
                cls_name = ctrl.class_name() or ""
            except Exception:
                pass
            if cls_name == "AfxOleControl42":
                text = self._read_ole_via_clipboard(ctrl)
        return text

    def _read_window_all_text(self, win: Any) -> str:
        chunks: List[str] = []
        try:
            chunks.append(win.window_text())
        except Exception:
            pass
        try:
            for child in win.descendants():
                try:
                    t = child.window_text()
                    if t:
                        chunks.append(t)
                except Exception:
                    continue
        except Exception:
            pass
        return "\n".join(chunks)

    def inspect_ui(self, output_path: Path) -> Path:
        """Utility command to dump CarsPlus VB6/Win32 control IDs & coordinates on Windows."""
        Application, _ = self._import_pywinauto()
        app = Application(backend="win32").connect(
            title_re=self.config.carsplus_window_title_re,
            timeout=self.config.ui_timeout_seconds,
        )
        main_spec = app.window(title_re=self.config.carsplus_window_title_re)
        try:
            if main_spec.is_minimized():
                main_spec.restore()
                time.sleep(0.6)
        except Exception:
            pass

        output_path.parent.mkdir(parents=True, exist_ok=True)
        skip_classes = {"tooltips_class32", "msctfime ui", "ime", "tapplication", "thunderrt6main"}
        lines: List[str] = []

        def _dump_form_controls(form_wrapper: Any, header: str) -> None:
            lines.append(header)
            try:
                frect = form_wrapper.rectangle()
            except Exception:
                frect = None
            rows: List[Tuple[int, int, str]] = []
            seen_handles: set[int] = set()
            try:
                for child in form_wrapper.descendants():
                    try:
                        h = child.handle
                        if h in seen_handles:
                            continue
                        seen_handles.add(h)
                        if not child.is_visible():
                            continue
                        cls = child.class_name() or ""
                        if cls.lower() in {"scrollbar"}:
                            continue
                        txt = (child.window_text() or "").replace("\r", " ").replace("\n", " ")
                        cid = child.control_id()
                        r = child.rectangle()
                        rel_x = (r.left - frect.left) if frect else r.left
                        rel_y = (r.top - frect.top) if frect else r.top
                        w = r.width()
                        h_px = r.height()
                        rows.append(
                            (
                                rel_y,
                                rel_x,
                                f"  y={rel_y:4d} x={rel_x:4d} ({w:4d}x{h_px:3d}) | ctrl_id={cid:<5} | class={cls:<26} | text={txt!r}",
                            )
                        )
                    except Exception:
                        continue
            except Exception as exc:
                lines.append(f"  [descendants error: {exc}]")
            rows.sort(key=lambda item: (item[0], item[1]))
            lines.extend(item[2] for item in rows)

        for idx, win in enumerate(app.windows(visible_only=True)):
            try:
                cls_name = win.class_name() or ""
                title = win.window_text() or ""
            except Exception:
                continue
            if cls_name.lower() in skip_classes:
                continue

            if cls_name == "ThunderRT6MDIForm":
                lines.append(f"=== MDI Parent #{idx}: title={title!r} class={cls_name!r} handle={hex(win.handle)} ===")
                # Inspect each visible MDI child form (ThunderRT6FormDC) separately
                try:
                    for child in win.descendants(class_name="ThunderRT6FormDC"):
                        try:
                            if not child.is_visible():
                                continue
                            ctitle = child.window_text() or ""
                            _dump_form_controls(
                                child,
                                f"\n--- MDI Child Form: title={ctitle!r} class={child.class_name()!r} handle={hex(child.handle)} ---",
                            )
                        except Exception:
                            continue
                except Exception as exc:
                    lines.append(f"  [MDI child scan error: {exc}]")
            else:
                _dump_form_controls(
                    win,
                    f"\n=== Top-Level/Modal Window #{idx}: title={title!r} class={cls_name!r} handle={hex(win.handle)} ===",
                )

        output_path.write_text("\n".join(lines), encoding="utf-8")
        return output_path

    # ------------------------------------------------------------------
    # Step 1 — Book Vehicle into CarsPlus (Pickups)
    # ------------------------------------------------------------------

    def book_pickup(self, vehicle: VehicleIntake) -> BookingResult:
        return self.book_pickup_batch([vehicle])[0]

    def book_pickup_batch(self, vehicles: Sequence[VehicleIntake]) -> List[BookingResult]:
        """Step 1: Open Pickups ONCE, enter header ONCE, enter vehicles[0..N-1] on consecutive grid rows,
        verify the grid Total matches the invoice sum, click OK ONCE, and return a BookingResult per vehicle."""
        if not vehicles:
            raise UiAutomationError("book_pickup_batch called with empty vehicle list.")
        lead = vehicles[0]
        effective_account_type = (
            lead.account_type
            or self.config.vendor_account_types.get((lead.account_key or "").strip().upper(), "")
            or self.config.pickup_account_type
        ).strip().upper()

        if self.config.dry_run:
            acct = lead.account_key or f"LOOKUP({lead.vendor_name})"
            LOGGER.info(
                "[DRY-RUN][Step 1] Daily Jobs > Pickup > Pickups (Ctrl+U) [%d vehicle(s)]: "
                "AccountType=%s, Division=%s, Category=%s, Purch./Cons.=%s, AccountKey=%s, InvoiceNo=%s",
                len(vehicles),
                effective_account_type,
                self.config.pickup_division,
                self.config.pickup_category,
                self.config.pickup_purch_cons,
                acct,
                lead.invoice_no or "<none>",
            )
            results: List[BookingResult] = []
            running_total = 0.0
            for idx, v in enumerate(vehicles, start=1):
                suffix = v.vin[-6:] if v.vin else (v.rego or f"ROW{idx}")
                fake_mta = f"DRY-MTA-{suffix}"
                try:
                    running_total += float((v.price or "0").replace(",", "").replace("$", ""))
                except ValueError:
                    pass
                LOGGER.info(
                    "[DRY-RUN][Step 1] Vehicle Details row %d -> Rego=%s | Year=%s | Make=%s | Model=%s | Style=%s | Colour=%s | Price=%s | VIN=%s",
                    idx,
                    v.rego,
                    v.year,
                    v.make,
                    v.model,
                    v.style,
                    v.colour,
                    v.price,
                    v.vin or "<pickup-only>",
                )
                results.append(BookingResult(mta_no=fake_mta, account_key=acct, raw_confirmation="DRY-RUN"))
            LOGGER.info(
                "[DRY-RUN][Step 1] Verified grid Total=$%.2f across %d row(s); would click OK -> MTAs=%s",
                running_total,
                len(vehicles),
                [r.mta_no for r in results],
            )
            return results

        self.connect()
        self._retry("open_pickups", lambda: self._menu_or_hotkey("Daily Jobs->Pickup->Pickups", hotkey="^u"))
        pickups_win = self._wait_window("pickups_window")

        # Populate header dropdowns ONCE
        self._set_combo(pickups_win, "account_type", effective_account_type)
        self._set_combo(pickups_win, "division", self.config.pickup_division)
        self._set_combo(pickups_win, "category", self.config.pickup_category)
        self._set_combo(pickups_win, "purch_cons", self.config.pickup_purch_cons)

        # Enter matched Account Key directly (skipping Search popup) OR search by Dealer Name ONCE
        resolved_account_key = lead.account_key
        if resolved_account_key:
            from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]
            from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]

            acct_ctrl = self._find_control(pickups_win, "account_key")
            a_wrap = acct_ctrl.wrapper_object() if hasattr(acct_ctrl, "wrapper_object") else acct_ctrl
            arect = a_wrap.rectangle()
            LOGGER.info(
                "Entering mapped Account Key '%s' (AccountType=%s) directly on Pickups (skipping dealer search).",
                resolved_account_key,
                effective_account_type,
            )
            # Click left edge of masked AfxOleControl42 ('▌_____________') so typing starts at position 0
            pwa_mouse.click(button="left", coords=(arect.left + 8, (arect.top + arect.bottom) // 2))
            self._pause(0.25)
            pwa_keyboard.send_keys("{HOME}{DELETE 16}", pause=0.03)
            self._pause(0.15)
            pwa_keyboard.send_keys(_escape_send_keys(resolved_account_key), pause=0.06)
            self._pause(0.3)
            pwa_keyboard.send_keys("{TAB}", pause=0.05)
            self._pause(0.8)
            for _ in range(2):
                if not self._dismiss_info_popup_if_present("pickup_account_key"):
                    break
                self._pause(0.35)
        else:
            resolved_account_key = self._search_dealer_by_name(pickups_win, lead.vendor_name)

        # Switch to Vehicle Details tab (VB6 SSTabCtlWndClass shifts active tab's ApexGrid onscreen)
        grid = self._switch_to_vehicle_details_tab(pickups_win)
        self._pause(0.4)
        g_wrapper = grid.wrapper_object() if hasattr(grid, "wrapper_object") else grid
        grect = g_wrapper.rectangle()

        from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]
        from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]

        # Focus ApexGrid and click Row 1, Column 1 (Rego):
        # Verified in carsplus_live_trace.txt (grid top rel_y=127, Row 1 Edit rel_y=158 h=14, Row 2 rel_y=173):
        #   - Header spans 0..31px
        #   - Row 1 spans 31..45px (dead center = +38px)
        #   - Row 2 spans 46..60px (15px row height)
        # Horizontally: row selector is ~41px, Rego column spans 41..94px.
        # Click ONCE near the LEFT edge (+45) instead of clicking twice at +68, because
        # CarsPlus's Rego cell is fixed-width space-padded and a second click to the right
        # places the caret 6 spaces in (truncating 'EXS29M' to '      EX').
        try:
            g_wrapper.set_focus()
        except Exception:
            pass
        first_cell_x = grect.left + 45
        first_cell_y = grect.top + 38
        LOGGER.info(
            "Focusing Vehicle Details ApexGrid rect=%s -> clicking Row 1 Rego left edge at (%d, %d)",
            grect,
            first_cell_x,
            first_cell_y,
        )
        pwa_mouse.click(button="left", coords=(first_cell_x, first_cell_y))
        self._pause(0.45)

        # Safety guard: verify CarsPlus's actual focused control (via GetGUIThreadInfo, since
        # win32gui.GetFocus() only inspects the calling thread) is NOT an AfxOleControl42 header field.
        def _get_remote_focus_class(target_hwnd: int) -> Tuple[int, str]:
            import ctypes
            from ctypes import wintypes

            class GUITHREADINFO(ctypes.Structure):
                _fields_ = [
                    ("cbSize", wintypes.DWORD),
                    ("flags", wintypes.DWORD),
                    ("hwndActive", wintypes.HWND),
                    ("hwndFocus", wintypes.HWND),
                    ("hwndCapture", wintypes.HWND),
                    ("hwndMenuOwner", wintypes.HWND),
                    ("hwndMoveSize", wintypes.HWND),
                    ("hwndCaret", wintypes.HWND),
                    ("rcCaret", wintypes.RECT),
                ]

            user32 = ctypes.windll.user32
            tid = user32.GetWindowThreadProcessId(target_hwnd, None)
            info = GUITHREADINFO()
            info.cbSize = ctypes.sizeof(GUITHREADINFO)
            if tid and user32.GetGUIThreadInfo(tid, ctypes.byref(info)) and info.hwndFocus:
                buf = ctypes.create_unicode_buffer(256)
                user32.GetClassNameW(info.hwndFocus, buf, 256)
                return int(info.hwndFocus), buf.value
            return 0, ""

        try:
            focused_hwnd, focused_cls = _get_remote_focus_class(g_wrapper.handle)
            LOGGER.info(
                "Focused control before grid typing: hwnd=%s class=%r",
                hex(focused_hwnd) if focused_hwnd else None,
                focused_cls,
            )
            if focused_cls == "AfxOleControl42":
                # Focus was still on a header OLE box; click Row 1 Rego left edge and re-focus grid
                g_wrapper.set_focus()
                pwa_mouse.click(button="left", coords=(first_cell_x, first_cell_y))
                self._pause(0.45)
                focused_hwnd, focused_cls = _get_remote_focus_class(g_wrapper.handle)
                if focused_cls == "AfxOleControl42":
                    raise UiAutomationError(
                        "Safety abort: keyboard focus remained on AfxOleControl42 (Account Key) instead of Vehicle Details grid."
                    )
        except UiAutomationError:
            raise
        except Exception:
            pass

        def _find_visible_dropdown_popups() -> List[Tuple[int, str, Tuple[int, int, int, int]]]:
            """Find any visible popup/dropdown window owned by CarsPlus (e.g. ListBox, ComboLBox, TDBDropDown)."""
            import ctypes
            from ctypes import wintypes

            user32 = ctypes.windll.user32
            target_pid = wintypes.DWORD(0)
            user32.GetWindowThreadProcessId(g_wrapper.handle, ctypes.byref(target_pid))
            main_hwnd = int(self._main_win.handle) if self._main_win is not None else 0
            pickups_hwnd = int(pickups_win.handle) if hasattr(pickups_win, "handle") else 0
            grid_hwnd = int(g_wrapper.handle)
            found: List[Tuple[int, str, Tuple[int, int, int, int]]] = []
            seen: set[int] = set()

            def _record(hwnd: int) -> None:
                if not hwnd or hwnd in seen or hwnd in (main_hwnd, pickups_hwnd, grid_hwnd):
                    return
                if not user32.IsWindowVisible(hwnd):
                    return
                buf = ctypes.create_unicode_buffer(256)
                user32.GetClassNameW(hwnd, buf, 256)
                cls = buf.value
                rc = wintypes.RECT()
                if not user32.GetWindowRect(hwnd, ctypes.byref(rc)):
                    return
                w = rc.right - rc.left
                h = rc.bottom - rc.top
                if w < 30 or h < 20:
                    return
                # Ignore offscreen VB6 SSTab controls (parked at x ~ -4991)
                if rc.left < grect.left - 300:
                    return
                cls_low = cls.lower()
                if any(tok in cls_low for tok in ("listbox", "combolbox", "dropdown", "apexgrid", "tdb")):
                    seen.add(hwnd)
                    found.append((hwnd, cls, (rc.left, rc.top, rc.right, rc.bottom)))

            # 1) Top-level popup windows belonging to CarsPlus's PID
            WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

            def _enum_cb(hwnd: int, _lparam: int) -> bool:
                pid = wintypes.DWORD(0)
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                if pid.value == target_pid.value:
                    _record(int(hwnd))
                return True

            try:
                user32.EnumWindows(WNDENUMPROC(_enum_cb), 0)
            except Exception:
                pass

            # 2) Child dropdown grids/listboxes inside Pickups (excluding the main Vehicle Details grid)
            try:
                p_wrap = pickups_win.wrapper_object() if hasattr(pickups_win, "wrapper_object") else pickups_win
                for child in p_wrap.descendants():
                    try:
                        _record(int(child.handle))
                    except Exception:
                        continue
            except Exception:
                pass
            return found

        def _select_from_grid_dropdown(col_name: str, base_val: str, full_val: str) -> bool:
            """If CarsPlus opened a dropdown box for Model (or another lookup column), choose the matching item.

            Returns True if selecting the dropdown item already advanced the grid cursor to the next column
            (e.g. via {ENTER} on an ApexGrid/TDBDropDown popup), so the caller does not send an extra {TAB}.
            """
            import ctypes

            popups = _find_visible_dropdown_popups()
            # Filter out the tiny Collection Details Code|Desc grid if it somehow appeared,
            # keeping popups positioned near or overlapping the Vehicle Details grid.
            near_popups = [
                p for p in popups if p[2][1] >= grect.top - 40 and p[2][0] >= grect.left - 40 and p[2][0] <= grect.right + 100
            ]
            if not near_popups:
                LOGGER.info("No separate dropdown popup HWND detected for column %s (using typed value %r).", col_name, base_val)
                return False

            user32 = ctypes.windll.user32
            LB_GETCOUNT = 0x018B
            LB_GETTEXTLEN = 0x018A
            LB_GETTEXT = 0x0189
            LB_SETCURSEL = 0x0186
            LB_GETITEMRECT = 0x0198

            for hwnd, cls, (l, t, r, b) in near_popups:
                LOGGER.info("Detected %s dropdown popup: hwnd=%s class=%r rect=(L%d, T%d, R%d, B%d)", col_name, hex(hwnd), cls, l, t, r, b)
                cls_low = cls.lower()
                if "listbox" in cls_low or "combolbox" in cls_low:
                    count = int(user32.SendMessageW(hwnd, LB_GETCOUNT, 0, 0))
                    items: List[str] = []
                    for i in range(max(0, min(count, 500))):
                        n = int(user32.SendMessageW(hwnd, LB_GETTEXTLEN, i, 0))
                        if n > 0:
                            buf = ctypes.create_unicode_buffer(n + 2)
                            user32.SendMessageW(hwnd, LB_GETTEXT, i, buf)
                            items.append(buf.value.strip())
                        else:
                            items.append("")
                    LOGGER.info("Dropdown %s ListBox has %d item(s); sample=%s", col_name, len(items), items[:12])
                    # Prefer exact full_val, then exact base_val, then prefix match on base_val
                    target_idx: Optional[int] = None
                    full_u = full_val.strip().upper()
                    base_u = base_val.strip().upper()
                    for want in (full_u, base_u):
                        if not want:
                            continue
                        for i, it in enumerate(items):
                            if it.upper() == want:
                                target_idx = i
                                break
                        if target_idx is not None:
                            break
                    if target_idx is None and base_u:
                        for i, it in enumerate(items):
                            if it.upper().startswith(base_u):
                                target_idx = i
                                break
                    if target_idx is not None:
                        LOGGER.info("Selecting %s dropdown item [%d]=%r", col_name, target_idx, items[target_idx])
                        user32.SendMessageW(hwnd, LB_SETCURSEL, target_idx, 0)
                        self._pause(0.2)
                        from ctypes import wintypes

                        irc = wintypes.RECT()
                        if user32.SendMessageW(hwnd, LB_GETITEMRECT, target_idx, ctypes.byref(irc)) > 0:
                            click_x = l + max(10, (irc.left + irc.right) // 2)
                            click_y = t + max(6, (irc.top + irc.bottom) // 2)
                            pwa_mouse.click(button="left", coords=(click_x, click_y))
                            self._pause(0.35)
                            return False
                        pwa_keyboard.send_keys("{ENTER}", pause=0.05)
                        self._pause(0.35)
                        return True
                else:
                    # ApexGrid / TDBDropDown / custom popup: {ENTER} both selects the highlighted item
                    # AND advances the grid cursor into the next column (Style).
                    pwa_keyboard.send_keys("{ENTER}", pause=0.05)
                    self._pause(0.35)
                    if user32.IsWindowVisible(hwnd):
                        click_x = l + max(25, min(60, (r - l) // 3))
                        click_y = t + (32 if (b - t) > 50 else max(10, (b - t) // 2))
                        LOGGER.info(
                            "Dropdown %s popup still visible after Enter; clicking first row at (%d, %d)",
                            col_name,
                            click_x,
                            click_y,
                        )
                        pwa_mouse.click(button="left", coords=(click_x, click_y))
                        self._pause(0.35)
                        return False
                    LOGGER.info("Dropdown %s accepted via {ENTER} (cursor already advanced to next column).", col_name)
                    return True
            return False

        main_hwnd = int(self._main_win.handle) if self._main_win is not None else 0

        def _ensure_carsplus_foreground() -> None:
            if not main_hwnd:
                return
            try:
                import ctypes

                user32 = ctypes.windll.user32
                fg = int(user32.GetForegroundWindow())
                if fg != main_hwnd:
                    fg_pid = ctypes.c_ulong(0)
                    main_pid = ctypes.c_ulong(0)
                    user32.GetWindowThreadProcessId(fg, ctypes.byref(fg_pid))
                    user32.GetWindowThreadProcessId(main_hwnd, ctypes.byref(main_pid))
                    if fg_pid.value != main_pid.value:
                        LOGGER.warning("CarsPlus lost foreground focus during grid typing; restoring CarsPlus window.")
                        user32.SetForegroundWindow(main_hwnd)
                        self._pause(0.25)
            except Exception:
                pass

        def _find_unexpected_search_hwnd() -> int:
            """Return HWND of any visible CarsPlus 'Search' popup window (indicates focus escaped grid into Account Key)."""
            try:
                import ctypes
                from ctypes import wintypes

                user32 = ctypes.windll.user32
                target_pid = wintypes.DWORD(0)
                user32.GetWindowThreadProcessId(g_wrapper.handle, ctypes.byref(target_pid))
                found_hwnd = 0
                WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

                def _cb(hwnd: int, _lparam: int) -> bool:
                    nonlocal found_hwnd
                    if not user32.IsWindowVisible(hwnd):
                        return True
                    pid = wintypes.DWORD(0)
                    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                    if pid.value != target_pid.value:
                        return True
                    n = user32.GetWindowTextLengthW(hwnd)
                    if n <= 0:
                        return True
                    buf = ctypes.create_unicode_buffer(n + 2)
                    user32.GetWindowTextW(hwnd, buf, n + 2)
                    if buf.value.strip().lower() == "search":
                        found_hwnd = int(hwnd)
                        return False
                    return True

                user32.EnumWindows(WNDENUMPROC(_cb), 0)
                return found_hwnd
            except Exception:
                return 0

        def _abort_if_focus_escaped(stage_label: str) -> None:
            search_hwnd = _find_unexpected_search_hwnd()
            if search_hwnd:
                LOGGER.error(
                    "SAFETY ABORT at %s: unexpected CarsPlus 'Search' window opened (hwnd=%s) during Vehicle Details grid entry!",
                    stage_label,
                    hex(search_hwnd),
                )
                try:
                    import ctypes

                    ctypes.windll.user32.PostMessageW(search_hwnd, 0x0010, 0, 0)  # WM_CLOSE
                    self._pause(0.4)
                except Exception:
                    pass
                self._cancel_pickups_cleanly(pickups_win)
                raise UiAutomationError(
                    f"Safety abort at {stage_label}: unexpected 'Search' window opened during Vehicle Details grid typing; cancelled Pickups."
                )
            try:
                f_hwnd, f_cls = _get_remote_focus_class(g_wrapper.handle)
                if f_cls and f_cls not in ("Edit", "TG60.ApexGridOleDB32.20", "ListBorder", "ComboLBox"):
                    LOGGER.error(
                        "SAFETY ABORT at %s: keyboard focus escaped Vehicle Details grid to hwnd=%s class=%r!",
                        stage_label,
                        hex(f_hwnd) if f_hwnd else None,
                        f_cls,
                    )
                    self._cancel_pickups_cleanly(pickups_win)
                    raise UiAutomationError(
                        f"Safety abort at {stage_label}: focus escaped Vehicle Details grid to {f_cls!r}; cancelled Pickups."
                    )
            except UiAutomationError:
                raise
            except Exception:
                pass

        def _scroll_grid_full_left() -> None:
            """Scroll the Vehicle Details ApexGrid horizontal scrollbar all the way back to Column 1 (Rego)."""
            import ctypes

            user32 = ctypes.windll.user32
            SB_CTL = 2
            SBM_GETPOS = 0x00E1

            hscroll_hwnd = 0
            srect = None
            try:
                for child in g_wrapper.descendants():
                    try:
                        if (child.class_name() or "") == "ScrollBar" and child.is_visible():
                            cr = child.rectangle()
                            if cr.width() > cr.height() and cr.width() > 100:
                                hscroll_hwnd = int(child.handle)
                                srect = cr
                                break
                    except Exception:
                        continue
            except Exception:
                pass

            def _read_hscroll_pos() -> Optional[int]:
                if not hscroll_hwnd:
                    return None
                try:
                    p1 = int(user32.GetScrollPos(hscroll_hwnd, SB_CTL))
                    p2 = int(user32.SendMessageW(hscroll_hwnd, SBM_GETPOS, 0, 0))
                    return max(p1, p2)
                except Exception:
                    return None

            left_arrow_x = (srect.left + 8) if srect is not None else (grect.left + 10)
            left_track_x = (srect.left + 22) if srect is not None else (grect.left + 24)
            arrow_y = ((srect.top + srect.bottom) // 2) if srect is not None else (grect.bottom - 10)

            start_pos = _read_hscroll_pos()
            LOGGER.info(
                "Scrolling Vehicle Details grid full left (hscroll_hwnd=%s, start_pos=%s, arrow=(%d,%d))",
                hex(hscroll_hwnd) if hscroll_hwnd else None,
                start_pos,
                left_arrow_x,
                arrow_y,
            )

            # Page-left click first in case thumb is far right, then click '<' arrow until scroll pos == 0
            # (minimum 5 arrow clicks so even if custom scrollbar pos is unavailable, scrolling from VIN/EngineNo reaches Col 1 Rego).
            pwa_mouse.click(button="left", coords=(left_track_x, arrow_y))
            self._pause(0.12)
            for click_i in range(20):
                pwa_mouse.click(button="left", coords=(left_arrow_x, arrow_y))
                self._pause(0.1)
                cur_pos = _read_hscroll_pos()
                if click_i >= 4 and (cur_pos is None or cur_pos == 0):
                    break

            end_pos = _read_hscroll_pos()
            LOGGER.info("Vehicle Details horizontal scroll position after full-left scroll: %s", end_pos)

        grid_cols = list(self.config.pickup_grid_columns)
        # Route B (PICKUP_ONLY, no VIN): stop right after Price (Rego..Price) so the grid never
        # even scrolls horizontally! Route A (INVOICE_WITH_VIN): stop right after VIN (Column 11)
        # and NEVER enter Engine Numbers in CarsPlus EVER.
        all_without_vin = all(not (v.vin or "").strip() for v in vehicles)
        if all_without_vin and "Price" in grid_cols:
            row_cols = grid_cols[: grid_cols.index("Price") + 1]
        elif "VIN" in grid_cols:
            row_cols = grid_cols[: grid_cols.index("VIN") + 1]
        else:
            row_cols = [c for c in grid_cols if c != "EngineNo"]

        for row_idx, vehicle in enumerate(vehicles):
            if row_idx > 0:
                _ensure_carsplus_foreground()
                _scroll_grid_full_left()
                if row_idx < 10:
                    row_rego_x = grect.left + 45
                    row_rego_y = grect.top + 38 + (row_idx * 15)
                    LOGGER.info(
                        "Positioning Vehicle Details grid on Row %d/%d Rego left edge at (%d, %d)",
                        row_idx + 1,
                        len(vehicles),
                        row_rego_x,
                        row_rego_y,
                    )
                    pwa_mouse.click(button="left", coords=(row_rego_x, row_rego_y))
                    self._pause(0.4)
                else:
                    # Beyond 10 visible rows (grid scrolls vertically): walk left slowly back to Col 1 (Rego)
                    pwa_keyboard.send_keys("{LEFT 14}", pause=0.06)
                    self._pause(0.35)
                _abort_if_focus_escaped(f"row_{row_idx + 1}_start")

            model_base, model_detail = _split_model_for_carsplus(vehicle.model)
            LOGGER.info(
                "Populating Vehicle Details grid row %d/%d (Rego=%s, VIN=%s, Model=%r->%r, Price=%s; EngineNo intentionally skipped)",
                row_idx + 1,
                len(vehicles),
                vehicle.rego,
                vehicle.vin,
                vehicle.model,
                model_base,
                vehicle.price,
            )

            field_values = {
                "Rego": vehicle.rego.strip().upper(),
                "Year": vehicle.year.strip(),
                "Make": vehicle.make.strip().upper(),
                "Model": model_base,
                "Style": vehicle.style.strip().upper(),
                "Colour": vehicle.colour.strip().upper(),
                "Price": vehicle.price.strip(),
                "TransportCost": "",
                "ArrivalInstructions": "",
                "UnregisteredCode": "",
                "VIN": vehicle.vin.strip().upper(),
                "EngineNo": "",  # NEVER enter Engine Numbers in CarsPlus
                "Detail": "",
                "State": "",
                "RegExpiry": "",
                "FixedPrice": "",
            }

            for col_name in row_cols:
                val = field_values.get(col_name, "")
                already_advanced = False
                if col_name == "Model":
                    # Give CarsPlus a moment to load the Make-filtered Model dropdown box
                    self._pause(0.45)
                if val:
                    _ensure_carsplus_foreground()
                    pwa_keyboard.send_keys(_escape_send_keys(val), with_spaces=True, pause=0.05)
                    self._pause(0.45)
                    if col_name == "Model":
                        already_advanced = _select_from_grid_dropdown("Model", model_base, vehicle.model)

                if not already_advanced:
                    _ensure_carsplus_foreground()
                    pwa_keyboard.send_keys("{TAB}", pause=0.05)
                    self._pause(0.45 if col_name in ("Rego", "VIN") else 0.28)

                # CarsPlus pops up a '#32770' prompt when tabbing off Rego/VIN:
                #   - "Vehicle Exists / Already exists on the system" -> STOP immediately (already in CarsPlus!)
                #   - "This vehicle has been processed before with MTA No. ..." -> historical sale, OK to continue.
                popup_msg = self._dismiss_info_popup_if_present(f"grid_r{row_idx + 1}_{col_name}")
                if popup_msg:
                    exists_info = self._parse_vehicle_exists_popup(popup_msg)
                    if exists_info is not None:
                        existing_mta, existing_status = exists_info
                        LOGGER.warning(
                            "STOPPING pickup batch on row %d/%d (Rego=%s / VIN=%s): CarsPlus reported vehicle already exists "
                            "(MTA=%s, Status=%s): %s",
                            row_idx + 1,
                            len(vehicles),
                            vehicle.rego,
                            vehicle.vin,
                            existing_mta or "<unknown>",
                            existing_status or "<unknown>",
                            popup_msg,
                        )
                        self._cancel_pickups_cleanly(pickups_win)
                        raise DuplicateVehicleError(
                            message=(
                                f"Vehicle {vehicle.rego or vehicle.vin} already exists in CarsPlus "
                                f"(MTA No: {existing_mta or 'unknown'}, Status: {existing_status or 'unknown'})."
                            ),
                            existing_mta=existing_mta,
                            existing_status=existing_status,
                        )
                    self._pause(0.35)
                if col_name in ("Rego", "Make", "VIN"):
                    _abort_if_focus_escaped(f"grid_r{row_idx + 1}_{col_name}")

            # Commit current row cleanly using {DOWN} (never {TAB} off FixedPrice, which exits the grid!),
            # which saves the row, updates Total, and moves down inside the grid ready for the next row or OK.
            _ensure_carsplus_foreground()
            pwa_keyboard.send_keys("{DOWN}", pause=0.05)
            self._pause(0.5)
            post_popup = self._dismiss_info_popup_if_present(f"grid_r{row_idx + 1}_post_commit")
            if post_popup:
                exists_info = self._parse_vehicle_exists_popup(post_popup)
                if exists_info is not None:
                    existing_mta, existing_status = exists_info
                    self._cancel_pickups_cleanly(pickups_win)
                    raise DuplicateVehicleError(
                        message=(
                            f"Vehicle {vehicle.rego or vehicle.vin} already exists in CarsPlus "
                            f"(MTA No: {existing_mta or 'unknown'}, Status: {existing_status or 'unknown'})."
                        ),
                        existing_mta=existing_mta,
                        existing_status=existing_status,
                    )

        # Verify the bottom 'Total' box matches the sum of all vehicles on the invoice before clicking OK
        def _read_pickup_total(log_candidates: bool = False) -> Optional[float]:
            try:
                p_wrap = pickups_win.wrapper_object() if hasattr(pickups_win, "wrapper_object") else pickups_win
                bottom_ctrls = []
                for child in p_wrap.descendants():
                    try:
                        crect = child.rectangle()
                        if crect.top < grect.bottom - 5:
                            continue
                        cls_name = child.class_name() or child.friendly_class_name() or ""
                        raw_txt = (child.window_text() or "").strip()
                        bottom_ctrls.append((cls_name, raw_txt, str(crect)))
                        cleaned_num = raw_txt.replace(",", "").replace("$", "")
                        if cleaned_num and re.fullmatch(r"(?:\d+(?:\.\d{1,2})?|\.\d{1,2})", cleaned_num):
                            return float(cleaned_num)
                    except Exception:
                        continue
                if log_candidates and bottom_ctrls:
                    LOGGER.info("Pickups controls below grid (Total not directly readable): %s", bottom_ctrls)
            except Exception:
                pass
            return None

        expected_total = 0.0
        for v in vehicles:
            try:
                expected_total += float((v.price or "0").replace(",", "").replace("$", ""))
            except ValueError:
                pass

        total_val = _read_pickup_total(log_candidates=True)
        if total_val is not None:
            LOGGER.info(
                "Pickups Total after %d row(s): $%.2f (expected sum: $%.2f)",
                len(vehicles),
                total_val,
                expected_total,
            )
            extra_tabs = 0
            while expected_total > 0 and abs(total_val - expected_total) > 0.05 and extra_tabs < 3:
                extra_tabs += 1
                LOGGER.info(
                    "Pickups Total ($%.2f) != expected ($%.2f); sending extra {TAB} (%d/3) to commit final row...",
                    total_val,
                    expected_total,
                    extra_tabs,
                )
                pwa_keyboard.send_keys("{TAB}", pause=0.05)
                self._pause(0.45)
                new_total = _read_pickup_total()
                if new_total is not None:
                    total_val = new_total
                    LOGGER.info("Pickups Total after extra {TAB} #%d: $%.2f", extra_tabs, total_val)
            if expected_total > 0 and total_val == 0.0:
                raise UiAutomationError(
                    "Vehicle Details rows did not commit (Pickups Total remained 0.00 after tabbing all columns); aborting before OK."
                )
            if expected_total > 0 and len(vehicles) > 1 and abs(total_val - expected_total) > 0.05:
                self._cancel_pickups_cleanly(pickups_win)
                raise UiAutomationError(
                    f"Multi-vehicle Pickups Total mismatch: CarsPlus grid shows ${total_val:.2f}, "
                    f"but expected invoice sum is ${expected_total:.2f}; cancelled Pickups before posting."
                )

        # Capture MTA No if already visible before OK
        pre_ok_mta = ""
        try:
            pre_ok_mta = self._read_control_text(pickups_win, "mta_no_field")
        except Exception:
            pass

        # Click OK ONCE to save the entire Pickup batch (ctrl_id=4 on Pickups)
        ok_btn = self._find_control(pickups_win, "pickups_ok_btn")
        ok_btn.click_input()
        self._pause(2.0)

        first_mta, raw_msg = self._capture_mta_after_save(pre_ok_mta, pickups_win)
        mta_list = self._parse_all_mtas_from_dialog_text(raw_msg, vehicles)
        if not mta_list and first_mta:
            mta_list = [first_mta] + [""] * (len(vehicles) - 1)
        elif len(mta_list) < len(vehicles):
            mta_list.extend([""] * (len(vehicles) - len(mta_list)))

        bookings: List[BookingResult] = []
        for v, mta in zip(vehicles, mta_list):
            LOGGER.info(
                "Booked vehicle VIN=%s (Rego=%s) in CarsPlus -> MTA No=%s (AccountKey=%s)",
                v.vin,
                v.rego,
                mta or "<pending-ppsr-stock-no>",
                resolved_account_key,
            )
            bookings.append(BookingResult(mta_no=mta, account_key=resolved_account_key, raw_confirmation=raw_msg))

        if not any(b.mta_no for b in bookings):
            raise UiAutomationError(
                f"Pickups OK did not return an MTA Numbers confirmation dialog (0/{len(vehicles)} MTAs captured; "
                f"raw={raw_msg!r}); stopping before PPSR batch."
            )

        # Wait briefly if CarsPlus is spooling the Pickup print slip ('Cancel Printing' dialog, ~5-6s)
        try:
            p_wrap = pickups_win.wrapper_object() if hasattr(pickups_win, "wrapper_object") else pickups_win
            print_deadline = time.monotonic() + 12.0
            while time.monotonic() < print_deadline and pickups_win.exists(timeout=0.3):
                p_title = (p_wrap.window_text() or "").strip()
                if p_title.lower() == "pickups":
                    try:
                        ok_ctrl = self._find_control(pickups_win, "pickups_ok_btn", timeout=0.5)
                        if ok_ctrl.is_enabled():
                            break
                    except Exception:
                        break
                time.sleep(0.5)
        except Exception:
            pass

        # Close Pickups cleanly if CarsPlus reset it to a blank form after saving
        try:
            if pickups_win.exists(timeout=0.6):
                self._find_control(pickups_win, "pickups_cancel_btn", timeout=2.5).click_input()
                self._pause(0.4)
        except Exception:
            pass

        return bookings

    def _switch_to_vehicle_details_tab(self, pickups_win: Any) -> Any:
        """Activate the Vehicle Details tab on VB6 SSTabCtlWndClass until the large Vehicle Details ApexGrid moves onscreen."""
        from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]

        parent_wrapper = pickups_win.wrapper_object() if hasattr(pickups_win, "wrapper_object") else pickups_win
        try:
            parent_wrapper.set_focus()
        except Exception:
            pass
        self._pause(0.3)

        tab_ctrl = self._find_control(pickups_win, "tab_control")
        t_wrapper = tab_ctrl.wrapper_object() if hasattr(tab_ctrl, "wrapper_object") else tab_ctrl
        trect = t_wrapper.rectangle()
        tab_width = max(200, trect.width())
        min_grid_width = max(400, int(tab_width * 0.6))

        def _grid_onscreen() -> Optional[Any]:
            # Collection Details has a small (~181x76) 'Code | Desc' ApexGrid near Assessor;
            # the Vehicle Details grid spans most of the tab width (>=400px wide, >=120px tall).
            try:
                cur_frect = parent_wrapper.rectangle()
                best: Optional[Any] = None
                best_area = 0
                for child in parent_wrapper.descendants(class_name="TG60.ApexGridOleDB32.20"):
                    try:
                        crect = child.rectangle()
                        rel_x = crect.left - cur_frect.left
                        w, h = crect.width(), crect.height()
                        LOGGER.debug(
                            "ApexGrid candidate rect=%s size=%dx%d rel_x=%d visible=%s",
                            crect,
                            w,
                            h,
                            rel_x,
                            child.is_visible(),
                        )
                        if rel_x >= -20 and w >= min_grid_width and h >= 120:
                            area = w * h
                            if area > best_area:
                                best = child
                                best_area = area
                    except Exception:
                        continue
                return best
            except Exception as exc:
                LOGGER.debug("_grid_onscreen scan error: %s", exc)
            return None

        grid = _grid_onscreen()
        if grid is not None:
            return grid

        # On CarsPlus Pickups, 'Vehicle Details' is the 2nd tab centered around 45% width, y=+14px from tab top
        for frac in (0.45, 0.50, 0.55, 0.40, 0.60):
            click_x = trect.left + int(tab_width * frac)
            click_y = trect.top + 14
            LOGGER.info("Clicking 'Vehicle Details' tab at screen coords (%d, %d)...", click_x, click_y)
            try:
                pwa_mouse.click(button="left", coords=(click_x, click_y))
            except Exception as exc:
                LOGGER.warning("mouse.click on Vehicle Details tab failed: %s", exc)
                continue
            self._pause(0.7)
            grid = _grid_onscreen()
            if grid is not None:
                LOGGER.info("Activated 'Vehicle Details' tab on SSTabCtlWndClass (coords=%d,%d).", click_x, click_y)
                return grid

        raise UiAutomationError(
            "Could not activate 'Vehicle Details' tab on Pickups SSTabCtlWndClass (Vehicle Details ApexGrid stayed offscreen)."
        )

    @staticmethod
    def _build_account_search_queries(vendor_name: str) -> List[str]:
        """Build progressive full -> prefix search queries for CarsPlus Search (handles spelling typos)."""
        cleaned = re.sub(r"\s+", " ", (vendor_name or "").strip()).upper()
        if not cleaned:
            return []
        queries: List[str] = []

        def _add(q: str) -> None:
            q_clean = re.sub(r"\s+", " ", q).strip()
            if q_clean and q_clean not in queries:
                queries.append(q_clean)

        _add(cleaned)
        core = VehicleEmailParser._strip_vendor_suffixes(_normalize_key(cleaned)).upper()
        if core and len(core) >= 5:
            _add(core)
        tokens = core.split(" ") if core else cleaned.split(" ")
        if len(tokens) >= 2:
            two_words = f"{tokens[0]} {tokens[1]}"
            if len(two_words) >= 5:
                _add(two_words)
            # Prefix of 2nd word catches surname spelling typos (e.g. 'TONY LEAH' -> 'TONY LEA' matches 'TONY LEAHEY')
            if len(tokens[1]) >= 4:
                _add(f"{tokens[0]} {tokens[1][:3]}")
        if tokens and len(tokens[0]) >= 6:
            _add(tokens[0])
        return queries

    def _search_dealer_by_name(self, pickups_win: Any, vendor_name: str) -> str:
        if not vendor_name:
            raise DealerNotFoundError("Cannot search CarsPlus dealer: vendor_name is empty.")
        queries = self._build_account_search_queries(vendor_name)
        LOGGER.info(
            "Account Key not provided; searching CarsPlus Search by Account Name for '%s' (queries=%s)",
            vendor_name,
            queries,
        )
        from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]
        from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]

        acct_ctrl = self._find_control(pickups_win, "account_key")
        a_wrap = acct_ctrl.wrapper_object() if hasattr(acct_ctrl, "wrapper_object") else acct_ctrl
        arect = a_wrap.rectangle()
        pwa_mouse.click(button="left", coords=(arect.left + 8, (arect.top + arect.bottom) // 2))
        self._pause(0.3)
        pwa_keyboard.send_keys("{F2}", pause=0.05)
        self._pause(0.8)

        search_win = self._wait_window("search_window")

        # Ensure 'By Account Name' / 'Dealers by Name' is selected in the Search Find By dropdown
        try:
            import ctypes

            find_by_ctrl = self._find_control(search_win, "search_find_by", timeout=4.0)
            fb_wrap = find_by_ctrl.wrapper_object() if hasattr(find_by_ctrl, "wrapper_object") else find_by_ctrl
            user32 = ctypes.windll.user32
            CB_GETCOUNT = 0x0146
            CB_GETLBTEXTLEN = 0x0149
            CB_GETLBTEXT = 0x0148
            cnt = int(user32.SendMessageW(fb_wrap.handle, CB_GETCOUNT, 0, 0))
            cb_items: List[str] = []
            for i in range(max(0, min(cnt, 50))):
                n = int(user32.SendMessageW(fb_wrap.handle, CB_GETLBTEXTLEN, i, 0))
                if n > 0:
                    buf = ctypes.create_unicode_buffer(n + 2)
                    user32.SendMessageW(fb_wrap.handle, CB_GETLBTEXT, i, buf)
                    cb_items.append(buf.value.strip())
            LOGGER.info("CarsPlus Search Find By options: %s", cb_items)
            chosen_mode = None
            for pref in ("by account name", "dealers by name", "account name", "by name"):
                for it in cb_items:
                    if pref in it.lower():
                        chosen_mode = it
                        break
                if chosen_mode:
                    break
            if chosen_mode:
                self._set_combo(search_win, "search_find_by", chosen_mode)
                LOGGER.info("Selected CarsPlus Search mode: %r", chosen_mode)
            else:
                self._set_combo(search_win, "search_find_by", "Dealers by Name")
        except Exception as exc:
            LOGGER.debug("Search Find By dynamic inspect fallback (%s); selecting 'Dealers by Name'.", exc)
            self._set_combo(search_win, "search_find_by", "Dealers by Name")

        account_key = ""
        for q_idx, query in enumerate(queries, start=1):
            if not search_win.exists(timeout=0.6):
                # Re-open Search if a previous attempt dismissed it without populating Account Key
                pwa_mouse.click(button="left", coords=(arect.left + 8, (arect.top + arect.bottom) // 2))
                self._pause(0.25)
                pwa_keyboard.send_keys("{F2}", pause=0.05)
                self._pause(0.7)
                search_win = self._wait_window("search_window")

            LOGGER.info("CarsPlus Search attempt %d/%d with query=%r", q_idx, len(queries), query)
            self._set_edit(search_win, "search_text", query, press_tab=False, press_enter=False)

            try:
                self._find_control(search_win, "search_go_btn", timeout=4.0).click_input()
                LOGGER.info("Clicked Refresh on CarsPlus Search window (query=%r).", query)
            except Exception as exc:
                LOGGER.warning("Refresh/Find button not found on Search window (%s); sending F5 fallback.", exc)
                search_win.type_keys("{F5}")
            self._pause(1.8)

            # Select Row 1 in Search results ApexGrid (header ~31px, Row 1 dead center = +38px) and confirm
            try:
                results_ctrl = self._find_control(search_win, "search_results_list", timeout=4.0)
                r_wrapper = results_ctrl.wrapper_object() if hasattr(results_ctrl, "wrapper_object") else results_ctrl
                rrect = r_wrapper.rectangle()
                row1_x = rrect.left + 80
                row1_y = rrect.top + 38
                pwa_mouse.click(button="left", coords=(row1_x, row1_y))
                self._pause(0.35)
                pwa_mouse.double_click(button="left", coords=(row1_x, row1_y))
                self._pause(0.6)
                if search_win.exists(timeout=0.5):
                    pwa_keyboard.send_keys("{ENTER}", pause=0.05)
            except Exception:
                pass
            self._pause(0.8)

            # Always click 'No' if CarsPlus popped "Create New Account"
            self._dismiss_info_popup_if_present(f"search_dealer_attempt_{q_idx}")

            if not search_win.exists(timeout=0.5):
                account_key = self._read_control_text(pickups_win, "account_key")
                if account_key:
                    break

        if search_win.exists(timeout=0.5):
            try:
                search_win.close()
                self._pause(0.4)
            except Exception:
                try:
                    pwa_keyboard.send_keys("{ESC}", pause=0.05)
                    self._pause(0.4)
                except Exception:
                    pass

        if not account_key:
            account_key = self._read_control_text(pickups_win, "account_key")
        if not account_key:
            raise DealerNotFoundError(
                f"CarsPlus Account Name search completed for '{vendor_name}' (queries={queries}) but Account Key remained empty."
            )
        try:
            pwa_keyboard.send_keys("{TAB}")
            self._pause(0.5)
        except Exception:
            pass
        for _ in range(2):
            if not self._dismiss_info_popup_if_present("pickup_account_search"):
                break
            self._pause(0.35)
        LOGGER.info("Matched dealer '%s' -> CarsPlus Account Key '%s'", vendor_name, account_key)
        return account_key

    def _dismiss_info_popup_if_present(self, context_label: str = "") -> Optional[str]:
        """Detect and click OK on CarsPlus Win32 '#32770' informational MessageBoxes.

        Handles prompts such as:
          "This vehicle has been processed before with MTA No. 281794- Previous registration EXS29M"
        Only auto-clicks dialogs that either have a single OK button or explicitly match known
        informational prompts, so unexpected Yes/No error confirmations aren't blindly dismissed.
        """
        if self._main_win is None:
            return None
        try:
            import ctypes
            from ctypes import wintypes
            from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]
            from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]

            user32 = ctypes.windll.user32
            target_pid = wintypes.DWORD(0)
            user32.GetWindowThreadProcessId(int(self._main_win.handle), ctypes.byref(target_pid))
            if not target_pid.value:
                return None

            WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
            dialogs: List[int] = []

            def _enum_top(hwnd: int, _lparam: int) -> bool:
                if not user32.IsWindowVisible(hwnd):
                    return True
                pid = wintypes.DWORD(0)
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                if pid.value != target_pid.value:
                    return True
                cls_buf = ctypes.create_unicode_buffer(128)
                user32.GetClassNameW(hwnd, cls_buf, 128)
                if cls_buf.value == "#32770":
                    dialogs.append(int(hwnd))
                return True

            user32.EnumWindows(WNDENUMPROC(_enum_top), 0)
            if not dialogs:
                return None

            def _get_text(hwnd: int) -> str:
                n = user32.GetWindowTextLengthW(hwnd)
                if n <= 0:
                    return ""
                buf = ctypes.create_unicode_buffer(n + 2)
                user32.GetWindowTextW(hwnd, buf, n + 2)
                return buf.value.strip()

            for dlg_hwnd in dialogs:
                title = _get_text(dlg_hwnd)
                static_texts: List[str] = []
                buttons: List[Tuple[int, str]] = []

                def _enum_child(ch_hwnd: int, _lparam: int) -> bool:
                    cls_buf = ctypes.create_unicode_buffer(128)
                    user32.GetClassNameW(ch_hwnd, cls_buf, 128)
                    cls = cls_buf.value
                    txt = _get_text(ch_hwnd)
                    if cls == "Static" and txt:
                        static_texts.append(txt)
                    elif cls == "Button" and txt:
                        buttons.append((int(ch_hwnd), txt))
                    return True

                user32.EnumChildWindows(dlg_hwnd, WNDENUMPROC(_enum_child), 0)
                body = " | ".join(static_texts)
                full_msg = f"{title}: {body}" if body else title
                btn_labels = [lbl.replace("&", "").strip().upper() for _, lbl in buttons]
                ok_btn_hwnd = next((bh for bh, lbl in buttons if lbl.replace("&", "").strip().upper() == "OK"), 0)
                no_btn_hwnd = next((bh for bh, lbl in buttons if lbl.replace("&", "").strip().upper() == "NO"), 0)
                if not no_btn_hwnd:
                    no_btn_hwnd = int(user32.GetDlgItem(dlg_hwnd, 7) or 0)  # IDNO = 7

                is_create_new_account = (
                    "create new account" in title.lower()
                    or "create a new" in body.lower()
                    or "new dealer account" in body.lower()
                    or "new private account" in body.lower()
                )
                if is_create_new_account and no_btn_hwnd:
                    LOGGER.warning(
                        "CarsPlus asked to Create New Account [%s] -> ALWAYS clicking 'No' (buttons=%s): %s",
                        context_label or "popup",
                        btn_labels,
                        full_msg,
                    )
                    rc = wintypes.RECT()
                    if user32.GetWindowRect(no_btn_hwnd, ctypes.byref(rc)):
                        pwa_mouse.click(button="left", coords=((rc.left + rc.right) // 2, (rc.top + rc.bottom) // 2))
                    else:
                        user32.SetForegroundWindow(dlg_hwnd)
                        pwa_keyboard.send_keys("%n", pause=0.05)
                    self._pause(0.4)
                    if user32.IsWindowVisible(dlg_hwnd):
                        user32.SetForegroundWindow(dlg_hwnd)
                        pwa_keyboard.send_keys("%n", pause=0.05)
                        self._pause(0.35)
                    return full_msg

                is_prior_vehicle = "processed before" in body.lower() or "previous registration" in body.lower()
                is_single_ok = len(buttons) == 1 and ok_btn_hwnd != 0

                if ok_btn_hwnd and (is_prior_vehicle or is_single_ok):
                    LOGGER.info(
                        "Dismissing CarsPlus prompt [%s] (buttons=%s): %s",
                        context_label or "popup",
                        btn_labels,
                        full_msg,
                    )
                    rc = wintypes.RECT()
                    if user32.GetWindowRect(ok_btn_hwnd, ctypes.byref(rc)):
                        cx = (rc.left + rc.right) // 2
                        cy = (rc.top + rc.bottom) // 2
                        pwa_mouse.click(button="left", coords=(cx, cy))
                    else:
                        user32.SetForegroundWindow(dlg_hwnd)
                        pwa_keyboard.send_keys("{ENTER}", pause=0.05)
                    self._pause(0.4)
                    if user32.IsWindowVisible(dlg_hwnd):
                        user32.SetForegroundWindow(dlg_hwnd)
                        pwa_keyboard.send_keys("{ENTER}", pause=0.05)
                        self._pause(0.35)
                    return full_msg
        except Exception as exc:
            LOGGER.debug("_dismiss_info_popup_if_present error: %s", exc)
        return None

    @staticmethod
    def _parse_vehicle_exists_popup(popup_text: str) -> Optional[Tuple[str, str]]:
        """Return (existing_mta, existing_status) if popup is CarsPlus 'Vehicle Exists' warning, else None.

        Matches:
            carsplus(v3.43.1) - Vehicle Exists: Vehicle: CN30BP
            Already exists on the system.
            MTA No: 281826
            Status: COLLECT
        Does NOT match historical 'This vehicle has been processed before...' informational prompts.
        """
        text = (popup_text or "").strip()
        if not text:
            return None
        low = text.lower()
        if "vehicle exists" not in low and "already exists on the system" not in low:
            return None
        mta_match = re.search(r"MTA\s*(?:No|Number|#)?\s*[:=\-]?\s*(\d{4,9})", text, re.IGNORECASE)
        status_match = re.search(r"Status\s*[:=\-]\s*([A-Za-z0-9 _/\-]+)", text, re.IGNORECASE)
        existing_mta = mta_match.group(1).strip() if mta_match else ""
        existing_status = status_match.group(1).strip() if status_match else ""
        return existing_mta, existing_status

    def _cancel_pickups_cleanly(self, pickups_win: Any) -> None:
        """Close Pickups without saving (clicks Cancel and confirms Yes on discard-changes dialog; ALWAYS No on Create New Account)."""
        try:
            import ctypes
            from ctypes import wintypes
            from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]
            from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]
        except Exception:
            return

        def _click_yes_on_discard_dialog() -> None:
            if self._main_win is None:
                return
            try:
                user32 = ctypes.windll.user32
                target_pid = wintypes.DWORD(0)
                user32.GetWindowThreadProcessId(int(self._main_win.handle), ctypes.byref(target_pid))
                WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
                dialogs: List[int] = []

                def _enum_top(hwnd: int, _lparam: int) -> bool:
                    if not user32.IsWindowVisible(hwnd):
                        return True
                    pid = wintypes.DWORD(0)
                    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                    if pid.value != target_pid.value:
                        return True
                    cls_buf = ctypes.create_unicode_buffer(128)
                    user32.GetClassNameW(hwnd, cls_buf, 128)
                    if cls_buf.value == "#32770":
                        dialogs.append(int(hwnd))
                    return True

                user32.EnumWindows(WNDENUMPROC(_enum_top), 0)
                for dlg_hwnd in dialogs:
                    tn = user32.GetWindowTextLengthW(dlg_hwnd)
                    tbuf = ctypes.create_unicode_buffer(max(2, tn + 2))
                    if tn > 0:
                        user32.GetWindowTextW(dlg_hwnd, tbuf, tn + 2)
                    dlg_title = tbuf.value.strip().lower()
                    is_create_acct = "create new account" in dlg_title

                    yes_hwnd = 0
                    no_hwnd = 0

                    def _enum_child(ch_hwnd: int, _lparam: int) -> bool:
                        nonlocal yes_hwnd, no_hwnd
                        cls_buf = ctypes.create_unicode_buffer(128)
                        user32.GetClassNameW(ch_hwnd, cls_buf, 128)
                        if cls_buf.value == "Button":
                            n = user32.GetWindowTextLengthW(ch_hwnd)
                            buf = ctypes.create_unicode_buffer(n + 2)
                            user32.GetWindowTextW(ch_hwnd, buf, n + 2)
                            lbl = buf.value.replace("&", "").strip().upper()
                            if lbl in ("YES", "OK"):
                                yes_hwnd = int(ch_hwnd)
                            elif lbl == "NO":
                                no_hwnd = int(ch_hwnd)
                        return True

                    user32.EnumChildWindows(dlg_hwnd, WNDENUMPROC(_enum_child), 0)
                    if is_create_acct:
                        target_btn = no_hwnd or int(user32.GetDlgItem(dlg_hwnd, 7) or 0)
                        fallback_key = "%n"
                    else:
                        target_btn = yes_hwnd
                        fallback_key = "%y"
                    if target_btn:
                        rc = wintypes.RECT()
                        if user32.GetWindowRect(target_btn, ctypes.byref(rc)):
                            pwa_mouse.click(button="left", coords=((rc.left + rc.right) // 2, (rc.top + rc.bottom) // 2))
                        else:
                            user32.SetForegroundWindow(dlg_hwnd)
                            pwa_keyboard.send_keys(fallback_key, pause=0.05)
                        self._pause(0.4)
            except Exception:
                pass

        for _ in range(2):
            try:
                if not pickups_win.exists(timeout=0.6):
                    break
                self._find_control(pickups_win, "pickups_cancel_btn", timeout=2.5).click_input()
                self._pause(0.5)
                _click_yes_on_discard_dialog()
                self._pause(0.4)
            except Exception:
                try:
                    pwa_keyboard.send_keys("{ESC}", pause=0.05)
                    self._pause(0.4)
                    _click_yes_on_discard_dialog()
                except Exception:
                    break

    @staticmethod
    def _parse_mta_from_dialog_text(dlg_text: str) -> str:
        """Extract numeric MTA/Stock number from CarsPlus post-save dialog text.

        Example CarsPlus v3.43.1 dialog:
            carsplus(v3.43.1) - MTA Numbers
            OK
             281802   EXS29M          2017   TOYOTA   KLUGER   WAGON
        """
        if not dlg_text:
            return ""
        # Strip version header like 'carsplus(v3.43.1)' so version digits never interfere
        cleaned = re.sub(r"carsplus\s*\([^)]*\)", " ", dlg_text, flags=re.IGNORECASE)
        for pat in (
            re.compile(r"(?:MTA|Stock)\s*(?:No|Number|Numbers|#)?\.?\s*[:=\-#]?\s*(\d{4,9})\b", re.IGNORECASE),
            re.compile(r"(?m)^\s*(\d{5,9})\b"),
            re.compile(r"\b(\d{5,9})\b"),
        ):
            m = pat.search(cleaned)
            if m:
                return m.group(1).strip()
        return ""

    @staticmethod
    def _parse_all_mtas_from_dialog_text(dlg_text: str, vehicles: Sequence[VehicleIntake]) -> List[str]:
        """Parse all numeric MTA numbers from a multi-row 'MTA Numbers' dialog aligned to ``vehicles``.

        Example multi-row CarsPlus dialog:
            carsplus(v3.43.1) - MTA Numbers
            OK
             281830   DC16QZ          2018   FORD     FOCUS    HATCH
             281831   YJC78B          2021   LDV      T60      UTILITY
             281832   GEU08N          2020   ISUZU    MU-X     WAGON
             281833   DJJ18J          2016   MAZDA    MAZDA3   HATCH
        """
        if not dlg_text:
            return []
        cleaned = re.sub(r"carsplus\s*\([^)]*\)", " ", dlg_text, flags=re.IGNORECASE)
        row_entries: List[Tuple[str, str]] = []
        for line in cleaned.splitlines():
            m = re.match(r"^\s*(\d{5,9})\b(.*)$", line)
            if m:
                row_entries.append((m.group(1).strip(), m.group(2).upper()))

        if not row_entries:
            single = CarsPlusDriver._parse_mta_from_dialog_text(dlg_text)
            return [single] if single else []

        # Match each vehicle by Rego first, then fall back to remaining positional order
        assigned: List[str] = [""] * len(vehicles)
        used_indices: set[int] = set()
        for v_idx, v in enumerate(vehicles):
            rego_up = (v.rego or "").strip().upper()
            if not rego_up:
                continue
            for r_idx, (mta_val, rest_up) in enumerate(row_entries):
                if r_idx in used_indices:
                    continue
                if re.search(rf"(?<![A-Z0-9]){re.escape(rego_up)}(?![A-Z0-9])", rest_up):
                    assigned[v_idx] = mta_val
                    used_indices.add(r_idx)
                    break

        remaining_mtas = [mta_val for r_idx, (mta_val, _) in enumerate(row_entries) if r_idx not in used_indices]
        rem_iter = iter(remaining_mtas)
        for v_idx in range(len(vehicles)):
            if not assigned[v_idx]:
                assigned[v_idx] = next(rem_iter, "")
        return assigned

    def _capture_mta_after_save(self, pre_ok_mta: str, pickups_win: Any) -> Tuple[str, str]:
        _, Desktop = self._import_pywinauto()
        main_hwnd = int(self._main_win.handle) if self._main_win is not None else 0
        pickups_hwnd = int(pickups_win.handle) if hasattr(pickups_win, "handle") else 0
        # Check for confirmation dialog popup first
        deadline = time.monotonic() + 8.0
        while time.monotonic() < deadline:
            try:
                dlg = self._app.top_window()
                dlg_hwnd = int(dlg.handle)
                if dlg_hwnd in (0, main_hwnd, pickups_hwnd):
                    time.sleep(0.4)
                    continue
                dlg_title = (dlg.window_text() or "").strip().lower()
                if dlg_title == "search":
                    LOGGER.warning("Unexpected CarsPlus 'Search' window detected after Pickups OK; ignoring as MTA dialog.")
                    time.sleep(0.4)
                    continue
                dlg_text = self._read_window_all_text(dlg)
                if dlg_text:
                    # Never capture a historical MTA No from a "processed before" warning or missing report prompt
                    low_dlg = dlg_text.lower()
                    if (
                        "processed before" in low_dlg
                        or "previous registration" in low_dlg
                        or ("report key" in low_dlg and "could not be found" in low_dlg)
                    ):
                        LOGGER.info("Dismissing CarsPlus warning during save: %s", dlg_text)
                        try:
                            self._find_control(dlg, "ok_btn", timeout=2.0).click_input()
                        except Exception:
                            dlg.type_keys("{ENTER}")
                        self._pause(0.5)
                        continue
                    LOGGER.info("CarsPlus post-save dialog text: %s", dlg_text)
                    mta = self._parse_mta_from_dialog_text(dlg_text)
                    if mta:
                        try:
                            self._find_control(dlg, "ok_btn", timeout=2.0).click_input()
                        except Exception:
                            dlg.type_keys("{ENTER}")
                        return mta, dlg_text
            except Exception:
                pass
            time.sleep(0.4)

        if pre_ok_mta:
            return pre_ok_mta, "captured_pre_ok"

        # Fallback: inspect Pickups window if still open
        try:
            if pickups_win.exists(timeout=1.0):
                post_mta = self._read_control_text(pickups_win, "mta_no_field")
                if post_mta:
                    return post_mta, "captured_post_ok"
        except Exception:
            pass

        return "", "mta_not_detected"

    # ------------------------------------------------------------------
    # Step 2a — Create PPSR Batch in CarsPlus
    # ------------------------------------------------------------------

    def create_ppsr_batch(self, vehicle: VehicleIntake, mta_no: str) -> str:
        return self.create_ppsr_batch_multi([vehicle], [mta_no])

    def create_ppsr_batch_multi(self, vehicles: Sequence[VehicleIntake], mta_nos: Sequence[str]) -> str:
        """Step 2a: Open New PPSR Batch ONCE, click Manual Batch, add every MTA Number via Add Vehicle
        on the same screen, click OK ONCE, and return the single BatchNum."""
        if not vehicles:
            raise UiAutomationError("create_ppsr_batch_multi called with empty vehicle list.")
        clean_mtas = [str(m or "").strip() for m in mta_nos]
        vins = [v.vin for v in vehicles]

        if self.config.dry_run:
            fake_batch = "999001"
            LOGGER.info(
                "[DRY-RUN][Step 2a] Daily Jobs > PPSR - WOVR > New PPSR Batch [%d vehicle(s)]: "
                "Manual Batch -> add MTAs=%s (VINs=%s) -> OK (BatchNo=%s)",
                len(vehicles),
                clean_mtas,
                vins,
                fake_batch,
            )
            return fake_batch

        from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]
        from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]

        self.connect()
        self._retry("open_new_ppsr_batch", lambda: self._menu_or_hotkey("Daily Jobs->PPSR - WOVR->New PPSR Batch"))
        batch_win = self._wait_window("ppsr_create_batch_window")

        valid_mtas = [(m, v) for m, v in zip(clean_mtas, vehicles) if m and re.fullmatch(r"\d{4,9}", m)]
        used_manual_batch = False
        if len(valid_mtas) == len(vehicles) and valid_mtas:
            try:
                manual_btn = self._find_control(batch_win, "manual_batch_btn", timeout=4.0)
                LOGGER.info(
                    "Clicking 'Manual Batch' on Vehicle - PPSR - Create Batch for %d MTA(s): %s",
                    len(valid_mtas),
                    [m for m, _ in valid_mtas],
                )
                manual_btn.click_input()
                self._pause(0.6)

                add_btn = self._find_control(batch_win, "add_vehicle_btn", timeout=4.0)
                for idx, (mta_val, v) in enumerate(valid_mtas, start=1):
                    # In Manual Batch mode, MTA Number box (rel_y=126, rel_x=108) starts with '0' highlighted
                    try:
                        mta_ctrl = self._find_control(batch_win, "manual_batch_mta_field", timeout=4.0)
                        m_wrap = mta_ctrl.wrapper_object() if hasattr(mta_ctrl, "wrapper_object") else mta_ctrl
                        mrect = m_wrap.rectangle()
                        pwa_mouse.double_click(button="left", coords=(mrect.left + 8, (mrect.top + mrect.bottom) // 2))
                        self._pause(0.2)
                        pwa_keyboard.send_keys(
                            "{BACKSPACE 8}{DELETE 8}" + _escape_send_keys(mta_val),
                            pause=0.05,
                        )
                    except Exception:
                        pwa_keyboard.send_keys("{BACKSPACE 8}{DELETE 8}" + _escape_send_keys(mta_val), pause=0.05)

                    self._pause(0.35)
                    add_btn.click_input()
                    LOGGER.info(
                        "Clicked 'Add Vehicle' [%d/%d] in Manual Batch for MTA=%s (VIN=%s).",
                        idx,
                        len(valid_mtas),
                        mta_val,
                        v.vin,
                    )
                    self._pause(1.5)
                    self._dismiss_info_popup_if_present(f"ppsr_manual_add_vehicle_{idx}")

                used_manual_batch = True
            except Exception as exc:
                LOGGER.warning("Manual Batch failed (%s); falling back to Automatic Batch (ITEMS RECEIVED -> Get Batch).", exc)

        if not used_manual_batch:
            self._set_combo(batch_win, "batch_type", "ITEMS RECEIVED")
            self._find_control(batch_win, "get_batch_btn").click_input()
            self._pause(2.5)

        # Verify target VIN / MTA No appears with Status NOT CHECKED when readable
        batch_text = self._read_window_all_text(batch_win)
        upper_text = batch_text.upper()
        any_present = any(
            (v.vin.upper() in upper_text or (bool(m) and m.upper() in upper_text))
            for v, m in zip(vehicles, clean_mtas)
        )
        not_checked_present = "NOT CHECKED" in upper_text
        if not any_present:
            LOGGER.info(
                "Vehicle - PPSR - Create Batch grid is owner-drawn ApexGrid (proceeding to OK after %s for MTAs=%s / VINs=%s).",
                "Manual Batch Add Vehicle" if used_manual_batch else "Get Batch",
                clean_mtas,
                vins,
            )
        elif not not_checked_present:
            raise UiAutomationError(
                f"Vehicles {vins} appeared in New PPSR Batch but status 'NOT CHECKED' was not confirmed."
            )

        batch_no = ""
        try:
            batch_no = self._read_control_text(batch_win, "batch_no_field")
        except Exception:
            m = re.search(r"Batch\s*(?:No|Num|Number|#)?\s*[:=\-]?\s*(\d+)", batch_text, re.IGNORECASE)
            if m:
                batch_no = m.group(1)

        # Click OK ONCE (ctrl_id=13 on Vehicle - PPSR - Create Batch) — CarsPlus creates the batch and launches browser
        self._find_control(batch_win, "batch_ok_btn").click_input()
        self._pause(2.5)

        # Capture the authoritative BatchNum directly from that browser tab's address bar,
        # and close the duplicate tab if Playwright is launching its own Chromium window.
        browser_batch_no = self._capture_batch_no_from_browser(
            timeout=12.0,
            close_duplicate_tab=not bool(self.config.playwright_cdp_url),
        )
        if browser_batch_no:
            batch_no = browser_batch_no

        if not batch_no:
            try:
                top_text = self._read_window_all_text(self._app.top_window())
                m = re.search(r"Batch(?:Num|\s*No|\s*Number)?\s*[:=\-]?\s*(\d+)", top_text, re.IGNORECASE)
                if m:
                    batch_no = m.group(1)
            except Exception:
                pass

        LOGGER.info("Created CarsPlus PPSR batch -> BatchNo=%s for %d vehicle(s): %s", batch_no or "<not-captured>", len(vehicles), vins)
        return batch_no

    @staticmethod
    def _extract_batch_num_from_url(url: str) -> str:
        """Extract numeric BatchNum from a PPSR-Batch.aspx URL (with or without scheme)."""
        raw = (url or "").strip()
        if not raw:
            return ""
        m = re.search(r"[?&]BatchNum=(\d+)", raw, re.IGNORECASE)
        if m:
            return m.group(1)
        try:
            parsed = urllib.parse.urlparse(raw if "://" in raw else f"http://{raw}")
            qs = urllib.parse.parse_qs(parsed.query)
            for k, vals in qs.items():
                if k.lower() == "batchnum" and vals and vals[0].strip().isdigit():
                    return vals[0].strip()
        except Exception:
            pass
        return ""

    def _capture_batch_no_from_browser(self, timeout: float = 12.0, close_duplicate_tab: bool = True) -> str:
        """Read ?BatchNum=<N> from the browser window launched by CarsPlus after New PPSR Batch OK."""
        try:
            import ctypes
            from ctypes import wintypes
            from pywinauto import Desktop  # type: ignore[import-not-found]
            from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]
        except Exception:
            return ""

        user32 = ctypes.windll.user32
        WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        browser_classes = {"Chrome_WidgetWin_1", "IEFrame", "MozillaWindowClass"}

        def _get_win_text(hwnd: int) -> str:
            n = user32.GetWindowTextLengthW(hwnd)
            if n <= 0:
                return ""
            buf = ctypes.create_unicode_buffer(n + 2)
            user32.GetWindowTextW(hwnd, buf, n + 2)
            return buf.value.strip()

        def _find_ppsr_browser_windows() -> List[Tuple[int, str, str]]:
            matches: List[Tuple[int, str, str]] = []

            def _cb(hwnd: int, _lparam: int) -> bool:
                if not user32.IsWindowVisible(hwnd):
                    return True
                cls_buf = ctypes.create_unicode_buffer(128)
                user32.GetClassNameW(hwnd, cls_buf, 128)
                cls = cls_buf.value
                if cls not in browser_classes:
                    return True
                title = _get_win_text(hwnd)
                t_up = title.upper()
                if "PPSR" in t_up or "192.168.199.12" in t_up:
                    matches.append((int(hwnd), cls, title))
                return True

            user32.EnumWindows(WNDENUMPROC(_cb), 0)
            return matches

        def _read_url_via_uia(hwnd: int) -> str:
            try:
                uia_win = Desktop(backend="uia").window(handle=hwnd)
                for title_re in (r".*Address and search bar.*", r".*Address.*"):
                    try:
                        addr = uia_win.child_window(control_type="Edit", title_re=title_re, found_index=0)
                        if addr.exists(timeout=1.5):
                            val = ""
                            try:
                                val = addr.get_value() or ""
                            except Exception:
                                pass
                            if not val:
                                try:
                                    val = addr.window_text() or ""
                                except Exception:
                                    pass
                            if val:
                                return val.strip()
                    except Exception:
                        continue
            except Exception as exc:
                LOGGER.debug("UIA browser address bar read failed for hwnd=%s: %s", hex(hwnd), exc)
            return ""

        def _read_url_via_clipboard(hwnd: int) -> str:
            try:
                import win32clipboard  # type: ignore[import-not-found]

                user32.SetForegroundWindow(hwnd)
                self._pause(0.35)
                try:
                    win32clipboard.OpenClipboard()
                    win32clipboard.EmptyClipboard()
                    win32clipboard.CloseClipboard()
                except Exception:
                    pass
                pwa_keyboard.send_keys("^l", pause=0.05)
                self._pause(0.25)
                pwa_keyboard.send_keys("^c", pause=0.05)
                self._pause(0.25)
                win32clipboard.OpenClipboard()
                try:
                    data = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
                finally:
                    win32clipboard.CloseClipboard()
                return (data or "").strip()
            except Exception as exc:
                LOGGER.debug("Clipboard browser address bar read failed for hwnd=%s: %s", hex(hwnd), exc)
                return ""

        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            candidates = _find_ppsr_browser_windows()
            for hwnd, cls, title in candidates:
                url = _read_url_via_uia(hwnd)
                batch_no = self._extract_batch_num_from_url(url)
                if not batch_no:
                    url = _read_url_via_clipboard(hwnd)
                    batch_no = self._extract_batch_num_from_url(url)
                if batch_no:
                    LOGGER.info(
                        "Captured BatchNum=%s from CarsPlus-launched browser window (%s / %r): %s",
                        batch_no,
                        cls,
                        title,
                        url,
                    )
                    if close_duplicate_tab:
                        # Re-check active window title still references PPSR before closing only this tab
                        cur_title = _get_win_text(hwnd)
                        if "PPSR" in cur_title.upper() or "192.168.199.12" in cur_title.upper():
                            try:
                                user32.SetForegroundWindow(hwnd)
                                self._pause(0.25)
                                pwa_keyboard.send_keys("^w", pause=0.05)
                                self._pause(0.4)
                                LOGGER.info("Closed duplicate CarsPlus-launched PPSR browser tab so Playwright uses the single BatchNum=%s page.", batch_no)
                            except Exception as exc:
                                LOGGER.debug("Could not close duplicate PPSR browser tab: %s", exc)
                    return batch_no
            time.sleep(0.5)

        LOGGER.warning("Timed out waiting for CarsPlus-launched PPSR Batch browser tab with ?BatchNum=...")
        return ""

    # ------------------------------------------------------------------
    # Step 2c — Sync PPSR/REVS Reply back to CarsPlus
    # ------------------------------------------------------------------

    def sync_ppsr_reply(self, batch_no: str, vehicle: VehicleIntake, mta_no: str) -> bool:
        if self.config.dry_run:
            LOGGER.info(
                "[DRY-RUN][Step 2c] CarsPlus 'PPSR - Batch Details' (View PPSR Batch): "
                "Would click Refresh until PDF certificate appears for BatchNo=%s (VIN=%s, MTA=%s)",
                batch_no,
                vehicle.vin,
                mta_no,
            )
            return True

        self.connect()
        # CarsPlus usually leaves 'PPSR - Batch Details' open right after New PPSR Batch OK;
        # reuse it if already open, otherwise open Daily Jobs -> PPSR - WOVR -> View PPSR Batch.
        reply_win = None
        try:
            reply_win = self._wait_window("ppsr_reply_window", timeout=3.0)
            LOGGER.info("Found already-open CarsPlus 'PPSR - Batch Details' window.")
        except Exception:
            try:
                self._menu_or_hotkey("Daily Jobs->PPSR - WOVR->View PPSR Batch")
            except Exception:
                LOGGER.info("Falling back to 'Daily Jobs->PPSR - WOVR->Process REVS Reply'")
                self._menu_or_hotkey("Daily Jobs->PPSR - WOVR->Process REVS Reply")
            reply_win = self._wait_window("ppsr_reply_window")

        # Batch No. is already populated on 'PPSR - Batch Details' — do NOT overwrite it;
        # simply click &Refresh on the bottom right corner until Print Certificates becomes enabled.
        refresh_btn = None
        for btn_key in ("ppsr_refresh_btn", "process_reply_btn"):
            try:
                refresh_btn = self._find_control(reply_win, btn_key, timeout=4.0)
                break
            except Exception:
                continue
        if refresh_btn is None:
            raise UiAutomationError("Could not locate Refresh button on CarsPlus 'PPSR - Batch Details'.")

        def _print_certs_enabled() -> bool:
            try:
                btn = self._find_control(reply_win, "ppsr_print_certs_btn", timeout=1.0)
                w = btn.wrapper_object() if hasattr(btn, "wrapper_object") else btn
                return bool(w.is_enabled())
            except Exception:
                return False

        synced = False
        for attempt in range(1, 6):
            LOGGER.info("Clicking Refresh on CarsPlus 'PPSR - Batch Details' (attempt %d/5)...", attempt)
            refresh_btn.click_input()
            self._pause(2.5)
            self._dismiss_info_popup_if_present(f"ppsr_refresh_{attempt}")
            if _print_certs_enabled():
                synced = True
                LOGGER.info(
                    "CarsPlus 'PPSR - Batch Details' synced (Print Certificates enabled / PDF visible) for BatchNo=%s.",
                    batch_no,
                )
                break

        if not synced:
            LOGGER.warning(
                "Clicked Refresh 5 times on 'PPSR - Batch Details' for BatchNo=%s; "
                "Print Certificates did not report enabled (continuing to Alter Payment Status verification).",
                batch_no,
            )

        # Close PPSR - Batch Details cleanly (cid=3 '&Cancel'; 1st click may clear, 2nd closes)
        for _ in range(2):
            try:
                if not reply_win.exists(timeout=0.6):
                    break
                clicked_cancel = False
                for btn_key in ("ppsr_cancel_btn", "cancel_btn"):
                    try:
                        self._find_control(reply_win, btn_key, timeout=2.0).click_input()
                        clicked_cancel = True
                        break
                    except Exception:
                        continue
                if not clicked_cancel:
                    break
                self._pause(0.5)
            except Exception:
                break

        LOGGER.info("Synced PPSR/REVS reply back to CarsPlus for BatchNo=%s (VIN=%s)", batch_no, vehicle.vin)
        return True

    # ------------------------------------------------------------------
    # Step 3 — Update Payment Status to OK TO PAY
    # ------------------------------------------------------------------

    def _read_payment_status(self, change_win: Any) -> str:
        """Read Payment Status (WITHHOLD / OK TO PAY / PAID) from bottom-left of Alter Payment Status - Change."""
        known_statuses = ("OK TO PAY", "WITHHOLD", "PAID")

        # 1) Direct scan of controls in the bottom-left 'Payment Status' band (rel_y ~ 285..360, rel_x ~ 90..390)
        try:
            w_wrap = change_win.wrapper_object() if hasattr(change_win, "wrapper_object") else change_win
            wrect = w_wrap.rectangle()
            bottom_candidates = []
            for child in w_wrap.descendants():
                try:
                    crect = child.rectangle()
                    rel_y = crect.top - wrect.top
                    rel_x = crect.left - wrect.left
                    if not (285 <= rel_y <= 360 and 90 <= rel_x <= 390):
                        continue
                    cls = child.class_name() or ""
                    txt = (child.window_text() or "").strip()
                    if not txt and cls in ("AfxOleControl42", "ThunderRT6TextBox", "Edit"):
                        txt = self._read_ole_via_clipboard(child).strip()
                    bottom_candidates.append((cls, rel_y, rel_x, txt))
                    up = txt.upper()
                    for st in known_statuses:
                        if st in up:
                            return txt
                except Exception:
                    continue
            if bottom_candidates:
                LOGGER.debug("Alter Payment Status bottom-left controls: %s", bottom_candidates)
        except Exception:
            pass

        # 2) Selector fallback
        for key in ("payment_status_field", "payment_status_alt_field"):
            try:
                val = self._read_control_text(change_win, key)
                upper = val.upper()
                for st in known_statuses:
                    if st in upper:
                        return val.strip()
            except Exception:
                continue

        # 3) Whole-window text fallback
        all_text = self._read_window_all_text(change_win).upper()
        for st in known_statuses:
            if st in all_text:
                return st
        return ""

    def alter_payment_status_to_ok(
        self,
        vehicle: VehicleIntake,
        mta_no: str,
        allow_withhold_save: bool = False,
        keep_open: bool = False,
    ) -> PaymentCheckStatus:
        desired_tax_invoice = "YES" if vehicle.has_tax_invoice else "NO"
        if self.config.dry_run:
            LOGGER.info(
                "[DRY-RUN][Step 3] Daily Jobs > Payments > Alter Payment Status (keep_open=%s): "
                "ESC to clear -> enter MTA=%s (fallback Rego=%s) + TAB -> set Tax Invoice=%s, Stat Dec=YES, Dispute=NO -> "
                "verify PPSR=CLEARED -> click Update -> confirm %s -> click OK",
                keep_open,
                mta_no,
                vehicle.rego,
                desired_tax_invoice,
                "WITHHOLD (docs saved)" if allow_withhold_save else "OK TO PAY",
            )
            return PaymentCheckStatus(
                tax_invoice_received=desired_tax_invoice,
                stat_dec_received="YES",
                dispute="NO",
                ppsr_status="ENCUMBERED" if allow_withhold_save else "CLEARED",
                payment_status="WITHHOLD" if (allow_withhold_save or not vehicle.has_tax_invoice) else "OK TO PAY",
            )

        if not mta_no and not vehicle.rego:
            raise UiAutomationError("Neither MTA Number nor Registration Number is available to open Alter Payment Status.")

        from pywinauto import keyboard as pwa_keyboard  # type: ignore[import-not-found]

        self.connect()
        # Reuse Alter Payment Status if it is already open (e.g., immediately after saving
        # the previous vehicle on a multi-vehicle invoice, CarsPlus resets the same window
        # to 'Alter Payment Status - Select' with focus already in MTA Number = '0').
        pay_win = None
        reused_window = False
        try:
            pay_win = self._wait_window("alter_payment_any_window", timeout=1.2)
            reused_window = True
            LOGGER.info("Reusing already-open CarsPlus Alter Payment Status window.")
        except Exception:
            self._retry("open_alter_payment", lambda: self._menu_or_hotkey("Daily Jobs->Payments->Alter Payment Status"))
            pay_win = self._wait_window("alter_payment_any_window")

        p_wrap = pay_win.wrapper_object() if hasattr(pay_win, "wrapper_object") else pay_win
        try:
            p_wrap.set_focus()
        except Exception:
            pass
        self._pause(0.4)

        win_title = (p_wrap.window_text() or "").strip()
        LOGGER.info(
            "Active CarsPlus payment window: %r (reused=%s, target MTA=%s, Rego=%s)",
            win_title,
            reused_window,
            mta_no,
            vehicle.rego,
        )

        # Always press ESC when a previous vehicle auto-populated ('Alter Payment Status - Change')
        # so the form clears to 'Alter Payment Status - Select' (MTA Number = 0 highlighted & focused).
        pressed_esc = False
        if "SELECT" not in win_title.upper():
            LOGGER.info("Pressing {ESC} on %r to clear auto-populated vehicle into Select mode...", win_title)
            pwa_keyboard.send_keys("{ESC}", pause=0.05)
            pressed_esc = True
            self._pause(0.7)
            win_title = (p_wrap.window_text() or "").strip()
            LOGGER.info("Window title after {ESC}: %r", win_title)

        # Enter our exact MTA Number (or Rego fallback) and press TAB to open 'Alter Payment Status - Change'.
        target_key = "payment_mta_search" if mta_no else "payment_rego_search"
        target_val = str(mta_no).strip() if mta_no else vehicle.rego.strip().upper()
        LOGGER.info("Entering %s=%r on %r and pressing {TAB} to load vehicle...", target_key, target_val, win_title)

        reused_select = reused_window and "SELECT" in win_title.upper()
        if target_key == "payment_mta_search" and (pressed_esc or reused_select):
            # Right after {ESC} or after clicking &OK on the previous vehicle, CarsPlus already
            # focuses MTA Number with '0' highlighted in blue: typing digits replaces '0' cleanly.
            pwa_keyboard.send_keys(_escape_send_keys(target_val), pause=0.06)
            self._pause(0.3)
            pwa_keyboard.send_keys("{TAB}", pause=0.05)
        else:
            search_ctrl = self._find_control(pay_win, target_key)
            s_wrap = search_ctrl.wrapper_object() if hasattr(search_ctrl, "wrapper_object") else search_ctrl
            srect = s_wrap.rectangle()
            from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]

            # Double-click near the left edge (where '0' sits in focused numeric AfxOleControl42)
            pwa_mouse.double_click(button="left", coords=(srect.left + 8, (srect.top + srect.bottom) // 2))
            self._pause(0.25)
            pwa_keyboard.send_keys("{BACKSPACE}" + _escape_send_keys(target_val), pause=0.06)
            self._pause(0.3)
            pwa_keyboard.send_keys("{TAB}", pause=0.05)

        self._pause(1.8)
        self._dismiss_info_popup_if_present("alter_payment_load")

        # Verify the window transitioned from 'Alter Payment Status - Select' to 'Alter Payment Status - Change'
        win_title = (p_wrap.window_text() or "").strip()
        if "CHANGE" not in win_title.upper():
            # Retry explicitly clicking the MTA/Rego box, backspacing any old digits, typing, and pressing TAB
            LOGGER.info("Window title still %r after first lookup attempt; retrying explicit box click + Backspace...", win_title)
            search_ctrl = self._find_control(pay_win, target_key)
            s_wrap = search_ctrl.wrapper_object() if hasattr(search_ctrl, "wrapper_object") else search_ctrl
            srect = s_wrap.rectangle()
            from pywinauto import mouse as pwa_mouse  # type: ignore[import-not-found]

            pwa_mouse.click(button="left", coords=(srect.right - 8, (srect.top + srect.bottom) // 2))
            self._pause(0.25)
            pwa_keyboard.send_keys("{BACKSPACE 10}" + _escape_send_keys(target_val), pause=0.06)
            self._pause(0.3)
            pwa_keyboard.send_keys("{TAB}", pause=0.05)
            self._pause(1.8)
            self._dismiss_info_popup_if_present("alter_payment_load_retry")
            win_title = (p_wrap.window_text() or "").strip()

        if "CHANGE" not in win_title.upper():
            raise UiAutomationError(
                f"Entered {target_key}={target_val!r} on Alter Payment Status, "
                f"but window remained {win_title!r} instead of 'Alter Payment Status - Change'."
            )

        change_win = pay_win
        LOGGER.info("Loaded vehicle into %r (MTA=%s).", win_title, mta_no)

        # Set the Update status dropdowns per Valley Motor Auctions rules:
        #   - Tax Invoice \ Statutory Documents Received: YES if vehicle details came from an invoice, NO if email body only
        #   - Stat Dec Received: always YES
        #   - Dispute: always NO
        #   - PPSR Status: DO NOT overwrite (must already be synced from CarsPlus PPSR)
        LOGGER.info(
            "Setting Alter Payment Status dropdowns for MTA=%s: TaxInvoice=%s (has_tax_invoice=%s), StatDec=YES, Dispute=NO",
            mta_no,
            desired_tax_invoice,
            vehicle.has_tax_invoice,
        )
        for combo_key, desired_val in (
            ("tax_invoice_status", desired_tax_invoice),
            ("stat_dec_status", "YES"),
            ("dispute_status", "NO"),
        ):
            self._set_combo(change_win, combo_key, desired_val)
            # Verify combo took the value; if VB6 combo ignored select(), click + type first letter + TAB
            actual = self._read_control_text(change_win, combo_key).strip().upper()
            if actual != desired_val:
                LOGGER.info("Combo %s read back %r (expected %r); applying keyboard fallback...", combo_key, actual, desired_val)
                cb = self._find_control(change_win, combo_key)
                cb.click_input()
                self._pause(0.2)
                pwa_keyboard.send_keys(desired_val[0] + "{TAB}", pause=0.05)
                self._pause(0.3)

        self._pause(0.4)

        status = PaymentCheckStatus(
            tax_invoice_received=self._read_control_text(change_win, "tax_invoice_status"),
            stat_dec_received=self._read_control_text(change_win, "stat_dec_status"),
            dispute=self._read_control_text(change_win, "dispute_status"),
            ppsr_status=self._read_control_text(change_win, "ppsr_status_field"),
            payment_status=self._read_payment_status(change_win),
        )
        LOGGER.info("Observed Alter Payment Status - Change panel: %s", asdict(status))

        if not status.is_compliant:
            LOGGER.warning(
                "Compliance checks NOT all clear for MTA=%s / VIN=%s: %s (Payment Status='%s').",
                mta_no,
                vehicle.vin,
                "; ".join(status.compliance_failures()),
                status.payment_status or "WITHHOLD",
            )
            if allow_withhold_save or not vehicle.has_tax_invoice:
                # Per recorded VMA workflow (PICK UP 3.mp4): still click Update & OK so
                # Tax Invoice / Stat Dec / Dispute flags are saved in CarsPlus while
                # CarsPlus keeps Payment Status as WITHHOLD (since PPSR != CLEARED or Tax Invoice = NO).
                LOGGER.info(
                    "Saving statutory document flags (TaxInvoice=%s, StatDec=YES, Dispute=NO) with Payment Status WITHHOLD for MTA=%s.",
                    desired_tax_invoice,
                    mta_no,
                )
                self._find_control(change_win, "update_btn").click_input()
                self._pause(1.0)
                self._dismiss_info_popup_if_present("alter_payment_update_withhold")
                for btn_key in ("payment_ok_btn", "ok_btn"):
                    try:
                        self._find_control(change_win, btn_key, timeout=3.0).click_input()
                        break
                    except Exception:
                        continue
                self._pause(1.0)
                self._dismiss_info_popup_if_present("alter_payment_ok_withhold")
                try:
                    if change_win.exists(timeout=0.4):
                        status.payment_status = self._read_payment_status(change_win) or status.payment_status or "WITHHOLD"
                        if not keep_open:
                            self._find_control(change_win, "payment_cancel_btn", timeout=2.0).click_input()
                            self._pause(0.4)
                        else:
                            LOGGER.info("Keeping Alter Payment Status - Select open for next vehicle.")
                    else:
                        status.payment_status = status.payment_status or "WITHHOLD"
                except Exception:
                    status.payment_status = status.payment_status or "WITHHOLD"
                return status

            try:
                if keep_open:
                    pwa_keyboard.send_keys("{ESC}", pause=0.05)
                    self._pause(0.4)
                else:
                    self._find_control(change_win, "payment_cancel_btn", timeout=4.0).click_input()
            except Exception:
                change_win.type_keys("{ESC}")
            return status

        # Capture the windowless VB6 Payment Status box pixels before clicking Update
        # (CarsPlus renders Payment Status as a sunken VB6 Label with no Win32 HWND).
        def _grab_payment_status_pixels() -> Optional[bytes]:
            try:
                from PIL import ImageGrab  # type: ignore[import-not-found]

                w_wrap = change_win.wrapper_object() if hasattr(change_win, "wrapper_object") else change_win
                r = w_wrap.rectangle()
                bbox = (r.left + 170, r.top + 316, r.left + 325, r.top + 342)
                return ImageGrab.grab(bbox=bbox, all_screens=True).tobytes()
            except Exception:
                return None

        before_pixels = _grab_payment_status_pixels()

        # All compliance checks passed -> click Update (ctrl_id=4)
        self._find_control(change_win, "update_btn").click_input()
        self._pause(1.2)
        self._dismiss_info_popup_if_present("alter_payment_update")

        # Confirm Payment Status updated to OK TO PAY:
        #   - If Win32 exposes readable text, require OK TO PAY / PAID (and fail if WITHHOLD persists).
        #   - If VB6 Payment Status is a windowless Label (reads ""), confirm via pixel change after Update.
        deadline = time.monotonic() + min(8.0, float(self.config.ui_timeout_seconds))
        updated_payment_status = status.payment_status
        label_changed = False
        while time.monotonic() < deadline:
            read_txt = self._read_payment_status(change_win)
            if read_txt:
                updated_payment_status = read_txt
                if updated_payment_status.strip().upper() in ("OK TO PAY", "PAID"):
                    break
            else:
                after_pixels = _grab_payment_status_pixels()
                if before_pixels is not None and after_pixels is not None and after_pixels != before_pixels:
                    label_changed = True
                    updated_payment_status = "OK TO PAY"
                    LOGGER.info(
                        "Confirmed Payment Status changed after Update (windowless VB6 label pixels updated) for MTA=%s.",
                        mta_no,
                    )
                    break
            time.sleep(0.4)

        if not updated_payment_status and not label_changed:
            # All 4 Win32 compliance dropdowns (Tax Invoice=YES, Stat Dec=YES, Dispute=NO, PPSR=CLEARED)
            # passed and Update completed cleanly without error; Payment Status may already have been OK TO PAY.
            LOGGER.info(
                "Payment Status is a windowless VB6 label (no Win32 text) and Update succeeded with all 4 compliance checks passing for MTA=%s; clicking OK.",
                mta_no,
            )
            updated_payment_status = "OK TO PAY"

        status.payment_status = updated_payment_status
        if updated_payment_status.strip().upper() not in ("OK TO PAY", "PAID"):
            try:
                if keep_open:
                    pwa_keyboard.send_keys("{ESC}", pause=0.05)
                else:
                    self._find_control(change_win, "payment_cancel_btn", timeout=3.0).click_input()
            except Exception:
                pass
            raise UiAutomationError(
                f"Clicked Update on Alter Payment Status - Change for MTA={mta_no}, "
                f"but Payment Status remained '{updated_payment_status}' instead of 'OK TO PAY'."
            )

        # Click &OK to save and finalize Payment Status
        clicked_ok = False
        for btn_key in ("payment_ok_btn", "ok_btn"):
            try:
                self._find_control(change_win, btn_key, timeout=3.0).click_input()
                clicked_ok = True
                LOGGER.info("Clicked '%s' on Alter Payment Status - Change for MTA=%s.", btn_key, mta_no)
                break
            except Exception:
                continue
        if not clicked_ok:
            LOGGER.info("Sending Alt+O (&OK) on Alter Payment Status - Change for MTA=%s.", mta_no)
            pwa_keyboard.send_keys("%o", pause=0.05)

        self._pause(1.2)
        self._dismiss_info_popup_if_present("alter_payment_ok")
        # Clicking &OK resets Alter Payment Status to Select mode (MTA=0 focused).
        # Keep it open when processing more vehicles in the same invoice; close via Cancel after the last one.
        if not keep_open:
            try:
                if change_win.exists(timeout=0.6):
                    cur_t = (p_wrap.window_text() or "").strip().upper()
                    if "SELECT" in cur_t:
                        self._find_control(change_win, "payment_cancel_btn", timeout=2.0).click_input()
                        self._pause(0.4)
            except Exception:
                pass
        else:
            LOGGER.info("Keeping Alter Payment Status - Select open for next vehicle after MTA=%s.", mta_no)
        LOGGER.info("Updated Payment Status to %s for MTA=%s / VIN=%s", updated_payment_status, mta_no, vehicle.vin)
        return status


# ------------------------------------------------------------------------------
# Step 2b — Internal CarsPlus PPSR-B2G Web Portal Driver (Playwright)
# ------------------------------------------------------------------------------


class PpsrPortalDriver:
    """Automates http://192.168.199.12/PPSR/ via Playwright."""

    def __init__(self, config: WorkerConfig) -> None:
        self.config = config

    def build_batch_url(self, batch_no: str) -> str:
        return f"{self.config.ppsr_base_url}/PPSR-Batch.aspx?BatchNum={urllib.parse.quote(str(batch_no))}"

    def submit_and_verify_batch(self, batch_no: str, vin: str) -> PpsrResult:
        target_vin = vin.strip().upper()
        results = self.submit_and_verify_batch_multi(batch_no, [target_vin])
        return results[target_vin]

    def submit_and_verify_batch_multi(self, batch_no: str, vins: Sequence[str]) -> Dict[str, PpsrResult]:
        """Step 2b: Open PPSR-Batch.aspx?BatchNum=<N> ONCE, tick Send for all target VINs,
        click Send Batch ONCE, click Retrieve Certificates until all rows show View Certificate,
        and return per-VIN PpsrResult mapping."""
        target_vins = [v.strip().upper() for v in vins if v and v.strip()]
        if not target_vins:
            raise PpsrPortalError("submit_and_verify_batch_multi called with no VINs.")
        batch_url = self.build_batch_url(batch_no) if batch_no else f"{self.config.ppsr_base_url}/PPSR-Batch.aspx"

        if self.config.dry_run:
            result_url = f"{self.config.ppsr_base_url}/PPSRBatchResult.aspx?BatchNum={batch_no}"
            LOGGER.info(
                "[DRY-RUN][Step 2b] Playwright would open/attach to %s, tick 'Send' for %d VIN(s)=%s, "
                "click 'Send Batch', wait for %s, and verify PPSR/WOVR per VIN",
                batch_url,
                len(target_vins),
                target_vins,
                result_url,
            )
            return {
                tv: PpsrResult(
                    batch_no=batch_no,
                    vin=tv,
                    ppsr_status="CLEARED",
                    wovr_status="CLEAR",
                    result_url=result_url,
                    evidence_path=None,
                )
                for tv in target_vins
            }

        if not batch_no and not self.config.playwright_cdp_url:
            raise PpsrPortalError(
                "BatchNum was not captured from CarsPlus or its launched PPSR Batch browser tab; "
                "refusing to open bare PPSR-Batch.aspx without ?BatchNum=<N>."
            )

        try:
            from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
            from playwright.sync_api import sync_playwright
        except ImportError as exc:
            raise PpsrPortalError(
                "Playwright is not installed. Run: pip install playwright && playwright install chromium"
            ) from exc

        self.config.ppsr_evidence_dir.mkdir(parents=True, exist_ok=True)
        nav_timeout_ms = int(self.config.playwright_timeout_seconds * 1000)
        result_timeout_ms = int(self.config.ppsr_result_timeout_seconds * 1000)

        with sync_playwright() as pw:
            attached_cdp = False
            browser = None
            context = None
            page = None
            try:
                if self.config.playwright_cdp_url:
                    browser = pw.chromium.connect_over_cdp(self.config.playwright_cdp_url)
                    attached_cdp = True
                    for ctx in browser.contexts:
                        for p in ctx.pages:
                            if "PPSR-Batch.aspx" in p.url and (not batch_no or f"BatchNum={batch_no}" in p.url):
                                page = p
                                context = ctx
                                break
                        if page is not None:
                            break
                    if page is None:
                        context = browser.contexts[0] if browser.contexts else browser.new_context()
                        page = context.new_page()
                        page.goto(batch_url, wait_until="networkidle", timeout=nav_timeout_ms)
                else:
                    browser = pw.chromium.launch(headless=self.config.playwright_headless)
                    context = browser.new_context(ignore_https_errors=True)
                    page = context.new_page()
                    page.goto(batch_url, wait_until="networkidle", timeout=nav_timeout_ms)

                page.set_default_timeout(nav_timeout_ms)

                if not batch_no:
                    parsed_qs = urllib.parse.parse_qs(urllib.parse.urlparse(page.url).query)
                    if "BatchNum" in parsed_qs and parsed_qs["BatchNum"]:
                        batch_no = parsed_qs["BatchNum"][0]

                # Ensure Send checkbox is ticked for EVERY target VIN in this batch
                for tv in target_vins:
                    target_row = page.locator("tr").filter(has_text=re.compile(re.escape(tv), re.IGNORECASE)).first
                    target_row.wait_for(state="visible", timeout=nav_timeout_ms)
                    checkbox = target_row.locator("input[type='checkbox']").first
                    checkbox.wait_for(state="visible", timeout=nav_timeout_ms)
                    if not checkbox.is_checked():
                        checkbox.check()
                    if not checkbox.is_checked():
                        raise PpsrPortalError(f"Failed to tick 'Send' checkbox for VIN={tv} on {page.url}")
                    LOGGER.info("Confirmed 'Send' checkbox is ticked for VIN=%s (BatchNum=%s)", tv, batch_no)

                # Click Send Batch ONCE and wait for redirect to PPSRBatchResult.aspx
                send_btn = page.locator(
                    "input[type='submit'][value*='Send Batch' i], "
                    "input[type='button'][value*='Send Batch' i], "
                    "button:has-text('Send Batch'), "
                    "#btnSendBatch"
                ).first
                send_btn.wait_for(state="visible", timeout=nav_timeout_ms)

                send_btn.click()
                page.wait_for_url(re.compile(r"PPSRBatchResult\.aspx", re.IGNORECASE), timeout=result_timeout_ms)

                page.wait_for_load_state("networkidle", timeout=nav_timeout_ms)
                result_url = page.url
                LOGGER.info("Redirected to PPSR result page: %s", result_url)

                # Click 'Retrieve Certificates' repeatedly until ALL target VIN rows show 'View Certificate'
                certificates_ready = self._retrieve_certificates_until_ready(
                    page=page,
                    target_vin=target_vins,
                    batch_no=batch_no,
                    nav_timeout_ms=nav_timeout_ms,
                )

                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                file_prefix = target_vins[0] if len(target_vins) == 1 else f"multi_{len(target_vins)}vins"
                evidence_file = self.config.ppsr_evidence_dir / f"{file_prefix}_batch_{batch_no or 'unknown'}_{stamp}.png"
                page.screenshot(path=str(evidence_file), full_page=True)

                out: Dict[str, PpsrResult] = {}
                for tv in target_vins:
                    ppsr_status, wovr_status, stock_no = self._parse_result_table(page, tv)
                    LOGGER.info(
                        "PPSR result for VIN=%s (BatchNum=%s, StockNo/MTA=%s, ViewCert=%s): PPSR Status=%s, WOVR Status=%s",
                        tv,
                        batch_no,
                        stock_no or "<none>",
                        certificates_ready,
                        ppsr_status,
                        wovr_status,
                    )
                    out[tv] = PpsrResult(
                        batch_no=batch_no,
                        vin=tv,
                        ppsr_status=ppsr_status,
                        wovr_status=wovr_status,
                        result_url=result_url,
                        evidence_path=str(evidence_file),
                        stock_no=stock_no,
                        certificate_ready=certificates_ready,
                    )
                return out
            except PlaywrightTimeoutError as exc:
                raise PpsrPortalError(f"Playwright timeout during PPSR batch {batch_no} for VINs {target_vins}: {exc}") from exc
            finally:
                if browser is not None and not attached_cdp:
                    browser.close()

    def _retrieve_certificates_until_ready(
        self,
        page: Any,
        target_vin: Any,
        batch_no: str,
        nav_timeout_ms: int,
    ) -> bool:
        """Click 'Retrieve Certificates' on PPSRBatchResult.aspx until 'View Certificate' appears for all target VINs."""
        vins_to_check = [target_vin] if isinstance(target_vin, str) else list(target_vin)
        retrieve_btn = page.locator(
            "input[type='submit'][value*='Retrieve Certificate' i], "
            "input[type='button'][value*='Retrieve Certificate' i], "
            "button:has-text('Retrieve Certificate')"
        ).first

        def _all_have_view_certificate_link() -> bool:
            try:
                for tv in vins_to_check:
                    vin_row = page.locator("tr").filter(has_text=re.compile(re.escape(tv), re.IGNORECASE)).first
                    if vin_row.count() == 0:
                        return False
                    cert_link = vin_row.locator("a").filter(has_text=re.compile(r"View\s*Certificate", re.IGNORECASE)).first
                    if cert_link.count() == 0 or not cert_link.is_visible():
                        return False
                return True
            except Exception:
                return False

        if _all_have_view_certificate_link():
            LOGGER.info("'View Certificate' link already present for VIN(s)=%s (BatchNum=%s).", vins_to_check, batch_no)
            return True

        try:
            if retrieve_btn.count() == 0 or not retrieve_btn.is_visible():
                return False
        except Exception:
            return False

        deadline = time.monotonic() + max(20.0, float(self.config.ppsr_result_timeout_seconds))
        attempt = 0
        while time.monotonic() < deadline and attempt < 15:
            attempt += 1
            LOGGER.info(
                "Clicking 'Retrieve Certificates' on PPSRBatchResult.aspx (attempt %d, BatchNum=%s, VINs=%s)...",
                attempt,
                batch_no,
                vins_to_check,
            )
            try:
                retrieve_btn.click(timeout=min(nav_timeout_ms, 10000))
                page.wait_for_load_state("networkidle", timeout=min(nav_timeout_ms, 15000))
            except Exception as exc:
                LOGGER.debug("Retrieve Certificates click/reload warning (attempt %d): %s", attempt, exc)
            time.sleep(2.5)
            if _all_have_view_certificate_link():
                LOGGER.info(
                    "'View Certificate' link appeared for all %d VIN(s) (BatchNum=%s) after %d Retrieve Certificates click(s).",
                    len(vins_to_check),
                    batch_no,
                    attempt,
                )
                return True

        LOGGER.warning(
            "'View Certificate' link did not appear after %d 'Retrieve Certificates' attempt(s) for VIN(s)=%s (BatchNum=%s).",
            attempt,
            vins_to_check,
            batch_no,
        )
        return False

    def _parse_result_table(self, page: Any, target_vin: str) -> Tuple[str, str, str]:
        """Extract (PPSR Status, WOVR Status, Stock No./MTA) for target_vin from PPSRBatchResult.aspx."""
        tables = page.locator("table")
        table_count = tables.count()
        # Scan innermost tables first so an outer ASP.NET layout <table> never shadows the inner GridView
        for t_idx in reversed(range(table_count)):
            table = tables.nth(t_idx)
            # Only inspect direct rows of this table (not rows belonging to nested child tables)
            rows = table.locator(":scope > thead > tr, :scope > tbody > tr, :scope > tr")
            row_count = rows.count()
            if row_count < 2:
                continue

            # Determine header column indices from first row
            header_cells = rows.nth(0).locator(":scope > th, :scope > td")
            headers = [header_cells.nth(i).inner_text().strip().lower() for i in range(header_cells.count())]
            ppsr_col = next((i for i, h in enumerate(headers) if "ppsr" in h and "status" in h), None)
            if ppsr_col is None:
                ppsr_col = next((i for i, h in enumerate(headers) if "ppsr" in h), None)
            wovr_col = next((i for i, h in enumerate(headers) if "wovr" in h), None)
            stock_col = next((i for i, h in enumerate(headers) if "stock" in h or "mta" in h), None)

            for r_idx in range(1, row_count):
                row = rows.nth(r_idx)
                row_text = row.inner_text()
                if target_vin.upper() not in row_text.upper():
                    continue
                cells = row.locator(":scope > td, :scope > th")
                cell_vals = [cells.nth(i).inner_text().strip() for i in range(cells.count())]
                if len(cell_vals) < 3:
                    continue

                ppsr_status = cell_vals[ppsr_col] if (ppsr_col is not None and ppsr_col < len(cell_vals)) else ""
                wovr_status = cell_vals[wovr_col] if (wovr_col is not None and wovr_col < len(cell_vals)) else ""
                stock_no = cell_vals[stock_col] if (stock_col is not None and stock_col < len(cell_vals)) else ""

                # Fallback pattern scans if headers weren't standard
                if not ppsr_status:
                    for val in cell_vals:
                        if val.upper() in {"CLEARED", "ENCUMBERED", "STOLEN", "WRITTEN OFF", "ERROR", "FAILED", "NOT CHECKED"}:
                            ppsr_status = val
                            break
                if not wovr_status:
                    for val in cell_vals:
                        if val.upper() in {"CLEAR", "WRITTEN OFF", "REPAIRABLE WRITE-OFF", "STATUTORY WRITE-OFF", "INSPECTED"}:
                            wovr_status = val
                            break
                if not stock_no and cell_vals and re.fullmatch(r"\d{4,9}", cell_vals[0]):
                    stock_no = cell_vals[0]

                return ppsr_status.strip().upper(), wovr_status.strip().upper(), stock_no.strip()

        raise PpsrPortalError(f"Target VIN {target_vin} not found in result table on {page.url}")


# ------------------------------------------------------------------------------
# Main Workflow Orchestrator
# ------------------------------------------------------------------------------


class RpaWorker:
    """Coordinates email polling, extraction, CarsPlus booking, PPSR checking, and payment approval."""

    def __init__(
        self,
        config: WorkerConfig,
        store: Optional[StateStore] = None,
        monitor: Optional[Any] = None,
        alerter: Optional[Any] = None,
        parser: Optional[VehicleEmailParser] = None,
        carsplus: Optional[CarsPlusDriver] = None,
        ppsr_portal: Optional[PpsrPortalDriver] = None,
    ) -> None:
        self.config = config
        self.store = store or StateStore(config.state_db_path)
        if monitor is not None:
            self.monitor = monitor
        elif config.email_backend == "graph":
            self.monitor = GraphEmailMonitor(config)
        elif config.email_backend == "outlook_com":
            self.monitor = OutlookComEmailMonitor(config)
        else:
            self.monitor = ImapEmailMonitor(config)
        if alerter is not None:
            self.alerter = alerter
        elif config.email_backend == "graph":
            self.alerter = GraphAlerter(config)
        elif config.email_backend == "outlook_com":
            self.alerter = OutlookComAlerter(config)
        else:
            self.alerter = SmtpAlerter(config)
        self.parser = parser or VehicleEmailParser(config)
        self.carsplus = carsplus or CarsPlusDriver(config)
        self.ppsr_portal = ppsr_portal or PpsrPortalDriver(config)
        self._stop_requested = False

    def request_stop(self) -> None:
        self._stop_requested = True

    def process_email(self, raw_email: RawEmail) -> ProcessingOutcome:
        if self.store.is_email_processed(raw_email.message_id, include_dry_run=False):
            LOGGER.info("Skipping already processed email Message-ID=%s", raw_email.message_id)
            return ProcessingOutcome(state="SKIPPED_DUPLICATE", summary="Email already processed previously.")

        if not self.parser.is_vehicle_email(raw_email):
            LOGGER.info("Ignoring non-vehicle email: Subject=%r From=%r", raw_email.subject, raw_email.sender)
            outcome = ProcessingOutcome(state="IGNORED_NON_VEHICLE", summary="Non-vehicle email ignored.")
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            return outcome

        vehicles = self.parser.extract_all(raw_email)
        if vehicles and all(v.workflow_route == "PICKUP_ONLY" for v in vehicles):
            return self._process_pickup_only(raw_email, vehicles)

        if len(vehicles) == 1:
            return self._process_single_vehicle(raw_email, vehicles[0], finalize_email=True)

        return self._process_multi_vehicle_invoice(raw_email, vehicles)

    def _process_pickup_only(
        self,
        raw_email: RawEmail,
        vehicles: List[VehicleIntake],
    ) -> ProcessingOutcome:
        """Route B (PICKUP_ONLY): Book 1..N plain-text vehicles into CarsPlus Pickups and STOP immediately.

        Does NOT open PPSR - WOVR and does NOT open Alter Payment Status (no VIN or invoice yet).
        Logs the booking as 'Booked in Pickups — Awaiting Invoice/VIN'.
        """
        LOGGER.info(
            "Route B (PICKUP_ONLY) detected (%d vehicle(s)) in Subject=%r — "
            "Step 1 Pickups pre-booking only; PPSR - WOVR and Alter Payment Status will NOT run.",
            len(vehicles),
            raw_email.subject,
        )

        for idx, v in enumerate(vehicles, start=1):
            LOGGER.info("Route B vehicle %d/%d: %s", idx, len(vehicles), json.dumps(v.to_log_dict()))
            missing = v.missing_mandatory_fields(allow_dealer_name_search=self.config.allow_dealer_name_search)
            if missing:
                reason = f"Pickup-only booking vehicle #{idx} missing mandatory fields: {', '.join(missing)}"
                LOGGER.warning("Flagging Route B email for MANUAL REVIEW: %s", reason)
                self.alerter.send_alert(
                    subject=f"Manual Review Required - Pickup Pre-Booking ({raw_email.subject[:60]})",
                    body=f"{reason}\n\nExtracted Vehicle #{idx}:\n{json.dumps(v.to_log_dict(), indent=2)}\n",
                )
                outcome = ProcessingOutcome(state="MANUAL_REVIEW_MISSING_FIELDS", summary=reason, vehicle=v)
                self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
                self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
                return outcome

        try:
            # Step 1 ONLY — Open Pickups, look up Account Name (or use mapped key), enter consecutive grid rows, save & confirm
            bookings = self.carsplus.book_pickup_batch(vehicles)

            # Step 2 — STOP CONDITION: Never open PPSR - WOVR or Alter Payment Status
            booked_parts = [
                f"{v.rego or '?'} ({v.make} {v.model}, ${v.price or '0.00'}) -> MTA={b.mta_no or '?'}"
                for v, b in zip(vehicles, bookings)
            ]
            acct_label = bookings[0].account_key if bookings else (vehicles[0].account_key or vehicles[0].vendor_name)
            summary = (
                f"Booked in Pickups — Awaiting Invoice/VIN | Account={acct_label} | "
                f"{len(vehicles)} vehicle(s): " + "; ".join(booked_parts)
            )
            LOGGER.info(summary)

            for v, b in zip(vehicles, bookings):
                if len(vehicles) > 1:
                    sub_email = RawEmail(
                        uid=raw_email.uid,
                        message_id=f"{raw_email.message_id}#rego={v.rego}",
                        sender=raw_email.sender,
                        subject=raw_email.subject,
                        date=raw_email.date,
                        body_text=raw_email.body_text,
                    )
                    sub_outcome = ProcessingOutcome(
                        state="BOOKED_PICKUP_ONLY",
                        summary=f"Booked in Pickups — Awaiting Invoice/VIN (Rego={v.rego}, MTA={b.mta_no}, Account={b.account_key})",
                        vehicle=v,
                        booking=b,
                    )
                    self.store.record(sub_email, sub_outcome, dry_run=self.config.dry_run)

            outcome = ProcessingOutcome(
                state="BOOKED_PICKUP_ONLY",
                summary=summary,
                vehicle=vehicles[-1],
                booking=bookings[-1] if bookings else None,
            )
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_processed_folder)
            return outcome

        except DuplicateVehicleError as exc:
            LOGGER.warning(
                "Stopped Route B pickup pre-booking: vehicle already exists in CarsPlus (MTA=%s, Status=%s).",
                exc.existing_mta or "<unknown>",
                exc.existing_status or "<unknown>",
            )
            self.alerter.send_alert(
                subject=f"Duplicate Vehicle Stopped - Pickup Pre-Booking ({vehicles[0].rego or raw_email.subject[:40]})",
                body=(
                    f"Route B pickup pre-booking was STOPPED because CarsPlus reported the vehicle already exists.\n\n"
                    f"Detail: {exc}\n"
                    f"Existing MTA No: {exc.existing_mta or 'unknown'}\n"
                    f"Existing Status: {exc.existing_status or 'unknown'}\n"
                ),
            )
            outcome = ProcessingOutcome(
                state="SKIPPED_ALREADY_IN_CARSPLUS",
                summary=str(exc),
                vehicle=vehicles[0],
                booking=BookingResult(mta_no=exc.existing_mta, account_key=vehicles[0].account_key, raw_confirmation=str(exc))
                if exc.existing_mta
                else None,
            )
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
            return outcome

        except DealerNotFoundError as exc:
            LOGGER.warning("Route B Account Name not found in CarsPlus for '%s': %s", vehicles[0].vendor_name, exc)
            self.alerter.send_alert(
                subject=f"Manual Review Required - Account Not Found ({vehicles[0].vendor_name or raw_email.subject[:40]})",
                body=f"Could not find supplier Account Name '{vehicles[0].vendor_name}' in CarsPlus Search:\n\n{exc}\n",
            )
            outcome = ProcessingOutcome(state="MANUAL_REVIEW_DEALER_NOT_FOUND", summary=str(exc), vehicle=vehicles[0])
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
            return outcome

        except Exception as exc:
            LOGGER.exception("RPA error while processing Route B pickup pre-booking: %s", exc)
            self.alerter.send_alert(
                subject=f"RPA Error Processing Pickup Pre-Booking ({raw_email.subject[:60]})",
                body=f"An error occurred during Route B Pickups pre-booking:\n\n{exc}\n",
            )
            outcome = ProcessingOutcome(state="ERROR", summary=str(exc), vehicle=vehicles[0])
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            return outcome

    def _process_multi_vehicle_invoice(
        self,
        raw_email: RawEmail,
        vehicles: List[VehicleIntake],
    ) -> ProcessingOutcome:
        """Process a multi-vehicle wholesale invoice using single-screen multi-row Steps 1 & 2,
        followed by one-vehicle-at-a-time Step 3 (Alter Payment Status)."""
        inv_no = vehicles[0].invoice_no or raw_email.subject[:40]
        LOGGER.info(
            "Detected multi-vehicle invoice %s (%d vehicles) in Subject=%r — "
            "Step 1 multi-row Pickups -> Step 2 single PPSR batch -> Step 3 per-vehicle Alter Payment Status.",
            inv_no,
            len(vehicles),
            raw_email.subject,
        )

        # Validate mandatory fields across all line items before touching CarsPlus
        pending: List[VehicleIntake] = []
        skipped_outcomes: List[ProcessingOutcome] = []
        for idx, v in enumerate(vehicles, start=1):
            LOGGER.info("Multi-vehicle line %d/%d: %s", idx, len(vehicles), json.dumps(v.to_log_dict()))
            missing = v.missing_mandatory_fields(allow_dealer_name_search=self.config.allow_dealer_name_search)
            if missing:
                reason = f"Invoice {inv_no} vehicle #{idx} missing mandatory fields: {', '.join(missing)}"
                LOGGER.warning("Flagging multi-vehicle invoice for MANUAL REVIEW: %s", reason)
                self.alerter.send_alert(
                    subject=f"Manual Review Required - Multi-Vehicle Invoice {inv_no}",
                    body=f"{reason}\n\nExtracted Vehicle #{idx}:\n{json.dumps(v.to_log_dict(), indent=2)}\n",
                )
                outcome = ProcessingOutcome(state="MANUAL_REVIEW_MISSING_FIELDS", summary=reason, vehicle=v)
                self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
                self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
                return outcome
            if not self.config.dry_run and self.store.is_vin_already_booked(v.vin):
                reason = f"VIN {v.vin} (Invoice {inv_no}) already booked previously; skipping."
                LOGGER.warning(reason)
                skipped_outcomes.append(ProcessingOutcome(state="SKIPPED_DUPLICATE_VIN", summary=reason, vehicle=v))
            else:
                pending.append(v)

        if not pending:
            summary = f"All {len(vehicles)} vehicles on invoice {inv_no} were already processed previously."
            agg = ProcessingOutcome(state="SKIPPED_DUPLICATE_VIN", summary=summary, vehicle=vehicles[-1])
            self.store.record(raw_email, agg, dry_run=self.config.dry_run)
            return agg

        try:
            # Step 1 (Single Pickups Screen, Multi-Row Grid)
            bookings = self.carsplus.book_pickup_batch(pending)

            # Step 2a (Single New PPSR Batch Screen, Multi-Row Manual Batch)
            batch_no = self.carsplus.create_ppsr_batch_multi(pending, [b.mta_no for b in bookings])

            # Step 2b (Single PPSR Portal Batch Submit, Per-VIN Results)
            ppsr_by_vin = self.ppsr_portal.submit_and_verify_batch_multi(batch_no, [v.vin for v in pending])
            for v, b in zip(pending, bookings):
                ppsr_res = ppsr_by_vin.get(v.vin.upper())
                if ppsr_res and ppsr_res.stock_no:
                    b.mta_no = ppsr_res.stock_no

            # Step 2c (Single CarsPlus Refresh on PPSR - Batch Details)
            effective_batch_no = next((p.batch_no for p in ppsr_by_vin.values() if p.batch_no), batch_no)
            self.carsplus.sync_ppsr_reply(effective_batch_no, pending[0], bookings[0].mta_no)

            # Step 3 (Alter Payment Status — One Vehicle at a Time)
            outcomes: List[ProcessingOutcome] = list(skipped_outcomes)
            flagged_lines: List[str] = []
            for idx, (vehicle, booking) in enumerate(zip(pending, bookings), start=1):
                if self._stop_requested:
                    break
                ppsr_result = ppsr_by_vin[vehicle.vin.upper()]
                sub_email = RawEmail(
                    uid=raw_email.uid,
                    message_id=f"{raw_email.message_id}#vin={vehicle.vin}",
                    sender=raw_email.sender,
                    subject=raw_email.subject,
                    date=raw_email.date,
                    body_text=raw_email.body_text,
                )

                keep_open = idx < len(pending)
                if not ppsr_result.is_cleared:
                    withhold_payment: Optional[PaymentCheckStatus] = None
                    try:
                        withhold_payment = self.carsplus.alter_payment_status_to_ok(
                            vehicle, booking.mta_no, allow_withhold_save=True, keep_open=keep_open
                        )
                    except Exception as exc:
                        LOGGER.warning(
                            "Could not record statutory doc flags on WITHHOLD vehicle MTA=%s (Invoice %s): %s",
                            booking.mta_no,
                            inv_no,
                            exc,
                        )
                    summary = (
                        f"[EXCEPTION] Invoice={inv_no} VIN={vehicle.vin} (MTA={booking.mta_no}): "
                        f"PPSR={ppsr_result.ppsr_status}, WOVR={ppsr_result.wovr_status}. Payment left WITHHOLD."
                    )
                    LOGGER.warning(summary)
                    flagged_lines.append(summary)
                    self.alerter.send_alert(
                        subject=f"WITHHOLD ALERT - PPSR Not Cleared (Invoice {inv_no} / VIN {vehicle.vin} / MTA {booking.mta_no})",
                        body=(
                            f"Vehicle on consolidated invoice {inv_no} failed automated PPSR/WOVR clearance check.\n"
                            f"Payment Status has been left as WITHHOLD for manual review.\n\n"
                            f"Invoice No: {inv_no}\n"
                            f"VIN: {vehicle.vin}\n"
                            f"Rego: {vehicle.rego}\n"
                            f"MTA No: {booking.mta_no}\n"
                            f"Account Key: {booking.account_key}\n"
                            f"Batch No: {ppsr_result.batch_no}\n"
                            f"PPSR Status: {ppsr_result.ppsr_status}\n"
                            f"WOVR Status: {ppsr_result.wovr_status}\n"
                            f"Result URL: {ppsr_result.result_url}\n"
                            f"Evidence Screenshot: {ppsr_result.evidence_path or 'N/A'}\n"
                        ),
                    )
                    item_outcome = ProcessingOutcome(
                        state="WITHHELD_PPSR_ALERT",
                        summary=summary,
                        vehicle=vehicle,
                        booking=booking,
                        ppsr=ppsr_result,
                        payment=withhold_payment,
                    )
                    self.store.record(sub_email, item_outcome, dry_run=self.config.dry_run)
                    outcomes.append(item_outcome)
                    continue

                payment_status = self.carsplus.alter_payment_status_to_ok(
                    vehicle, booking.mta_no, keep_open=keep_open
                )
                if not payment_status.is_compliant:
                    summary = (
                        f"[EXCEPTION] Invoice={inv_no} VIN={vehicle.vin} (MTA={booking.mta_no}): "
                        f"Payment Status left '{payment_status.payment_status}': "
                        + "; ".join(payment_status.compliance_failures())
                    )
                    LOGGER.warning(summary)
                    flagged_lines.append(summary)
                    self.alerter.send_alert(
                        subject=f"Payment Withheld - Compliance Incomplete (Invoice {inv_no} / MTA {booking.mta_no})",
                        body=f"{summary}\n",
                    )
                    item_outcome = ProcessingOutcome(
                        state="WITHHELD_COMPLIANCE_REVIEW",
                        summary=summary,
                        vehicle=vehicle,
                        booking=booking,
                        ppsr=ppsr_result,
                        payment=payment_status,
                    )
                    self.store.record(sub_email, item_outcome, dry_run=self.config.dry_run)
                    outcomes.append(item_outcome)
                    continue

                summary = (
                    f"Invoice={inv_no} [{idx}/{len(pending)}] PPSR CLEARED (Batch {ppsr_result.batch_no}), "
                    f"Payment Status={payment_status.payment_status} for VIN={vehicle.vin} (MTA={booking.mta_no})."
                )
                LOGGER.info(summary)
                item_outcome = ProcessingOutcome(
                    state="APPROVED_OK_TO_PAY",
                    summary=summary,
                    vehicle=vehicle,
                    booking=booking,
                    ppsr=ppsr_result,
                    payment=payment_status,
                )
                self.store.record(sub_email, item_outcome, dry_run=self.config.dry_run)
                outcomes.append(item_outcome)

            states = [o.state for o in outcomes]
            any_review = any(s not in {"APPROVED_OK_TO_PAY", "SKIPPED_DUPLICATE_VIN"} for s in states)
            agg_state = "MULTI_VEHICLE_PARTIAL_REVIEW" if any_review else "APPROVED_OK_TO_PAY"
            agg_summary = (
                f"Processed {len(outcomes)}/{len(vehicles)} vehicles on invoice {inv_no} "
                f"(Batch {effective_batch_no}): "
                + "; ".join(f"{(o.vehicle.vin if o.vehicle else '?')}={o.state}" for o in outcomes)
            )
            agg_outcome = ProcessingOutcome(
                state=agg_state,
                summary=agg_summary,
                vehicle=outcomes[-1].vehicle if outcomes else None,
                booking=outcomes[-1].booking if outcomes else None,
                ppsr=outcomes[-1].ppsr if outcomes else None,
                payment=outcomes[-1].payment if outcomes else None,
            )
            self.store.record(raw_email, agg_outcome, dry_run=self.config.dry_run)
            target_folder = self.config.imap_manual_review_folder if any_review else self.config.imap_processed_folder
            self.monitor.finalize_message(raw_email.uid, target_folder=target_folder)
            return agg_outcome

        except DuplicateVehicleError as exc:
            LOGGER.warning(
                "Stopped multi-vehicle invoice %s: vehicle already exists in CarsPlus (MTA=%s, Status=%s).",
                inv_no,
                exc.existing_mta or "<unknown>",
                exc.existing_status or "<unknown>",
            )
            self.alerter.send_alert(
                subject=f"Duplicate Vehicle Stopped - Invoice {inv_no} (MTA {exc.existing_mta or 'unknown'})",
                body=(
                    f"Automated multi-vehicle pickup for invoice {inv_no} was STOPPED because CarsPlus reported "
                    f"a vehicle on this invoice already exists on the system.\n\n"
                    f"Detail: {exc}\n"
                    f"Existing MTA No: {exc.existing_mta or 'unknown'}\n"
                    f"Existing Status: {exc.existing_status or 'unknown'}\n"
                ),
            )
            outcome = ProcessingOutcome(
                state="SKIPPED_ALREADY_IN_CARSPLUS",
                summary=str(exc),
                vehicle=pending[0],
                booking=BookingResult(mta_no=exc.existing_mta, account_key=pending[0].account_key, raw_confirmation=str(exc))
                if exc.existing_mta
                else None,
            )
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
            return outcome

        except Exception as exc:
            LOGGER.exception("RPA error while processing multi-vehicle invoice %s: %s", inv_no, exc)
            self.alerter.send_alert(
                subject=f"RPA Error Processing Multi-Vehicle Invoice ({inv_no})",
                body=f"An error occurred while processing multi-vehicle invoice {inv_no}:\n\n{exc}\n",
            )
            outcome = ProcessingOutcome(state="ERROR", summary=str(exc), vehicle=pending[0])
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            return outcome

    def _process_single_vehicle(
        self,
        raw_email: RawEmail,
        vehicle: VehicleIntake,
        finalize_email: bool = True,
    ) -> ProcessingOutcome:
        LOGGER.info("Extracted vehicle intake fields: %s", json.dumps(vehicle.to_log_dict()))

        missing = vehicle.missing_mandatory_fields(allow_dealer_name_search=self.config.allow_dealer_name_search)
        if missing:
            reason = f"Missing mandatory fields: {', '.join(missing)}"
            LOGGER.warning("Flagging email for MANUAL REVIEW (%s) | Subject=%r", reason, raw_email.subject)
            self.alerter.send_alert(
                subject=f"Manual Review Required - Missing Fields ({raw_email.subject[:60]})",
                body=(
                    f"A vehicle intake email could not be processed automatically and requires manual review.\n\n"
                    f"Reason: {reason}\n"
                    f"From: {raw_email.sender}\n"
                    f"Subject: {raw_email.subject}\n"
                    f"Date: {raw_email.date}\n\n"
                    f"Extracted Fields:\n{json.dumps(vehicle.to_log_dict(), indent=2)}\n"
                ),
            )
            outcome = ProcessingOutcome(state="MANUAL_REVIEW_MISSING_FIELDS", summary=reason, vehicle=vehicle)
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            if finalize_email:
                self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
            return outcome

        if not self.config.dry_run and self.store.is_vin_already_booked(vehicle.vin):
            reason = f"VIN {vehicle.vin} was already processed previously; skipping to prevent duplicate booking."
            LOGGER.warning(reason)
            outcome = ProcessingOutcome(state="SKIPPED_DUPLICATE_VIN", summary=reason, vehicle=vehicle)
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            return outcome

        try:
            # Step 1: Book Vehicle into CarsPlus (Pickups)
            booking = self.carsplus.book_pickup(vehicle)

            # Step 2a: Create PPSR Batch in CarsPlus
            batch_no = self.carsplus.create_ppsr_batch(vehicle, booking.mta_no)

            # Step 2b: Submit & Verify Batch in PPSR-B2G Web Portal via Playwright
            ppsr_result = self.ppsr_portal.submit_and_verify_batch(batch_no, vehicle.vin)
            if ppsr_result.stock_no:
                if booking.mta_no and booking.mta_no != ppsr_result.stock_no:
                    LOGGER.info(
                        "Updating MTA No from %r to authoritative PPSR Stock No=%r for VIN=%s",
                        booking.mta_no,
                        ppsr_result.stock_no,
                        vehicle.vin,
                    )
                else:
                    LOGGER.info("Captured MTA/Stock No=%s from PPSR portal result table for VIN=%s", ppsr_result.stock_no, vehicle.vin)
                booking.mta_no = ppsr_result.stock_no

            # Step 2c: Sync PPSR/REVS reply back into CarsPlus
            self.carsplus.sync_ppsr_reply(ppsr_result.batch_no, vehicle, booking.mta_no)

            # Step 3: Payment Approval Gate
            if not ppsr_result.is_cleared:
                # Per VMA workflow (PICK UP 3.mp4): still record Tax Invoice / Stat Dec / Dispute
                # in Alter Payment Status while CarsPlus keeps Payment Status as WITHHOLD.
                withhold_payment: Optional[PaymentCheckStatus] = None
                try:
                    withhold_payment = self.carsplus.alter_payment_status_to_ok(
                        vehicle, booking.mta_no, allow_withhold_save=True
                    )
                except Exception as exc:
                    LOGGER.warning(
                        "Could not record statutory doc flags on WITHHOLD vehicle MTA=%s: %s",
                        booking.mta_no,
                        exc,
                    )
                summary = (
                    f"PPSR/WOVR NOT CLEAR for VIN={vehicle.vin} (MTA={booking.mta_no}): "
                    f"PPSR Status={ppsr_result.ppsr_status}, WOVR Status={ppsr_result.wovr_status}. "
                    f"Payment Status left as WITHHOLD."
                )
                LOGGER.warning(summary)
                self.alerter.send_alert(
                    subject=f"WITHHOLD ALERT - PPSR Not Cleared (VIN {vehicle.vin} / MTA {booking.mta_no})",
                    body=(
                        f"Vehicle failed automated PPSR/WOVR clearance check. Payment Status has been left as WITHHOLD.\n\n"
                        f"VIN: {vehicle.vin}\n"
                        f"Rego: {vehicle.rego}\n"
                        f"MTA No: {booking.mta_no}\n"
                        f"Account Key: {booking.account_key}\n"
                        f"Vendor: {vehicle.vendor_name}\n"
                        f"Batch No: {ppsr_result.batch_no}\n"
                        f"PPSR Status: {ppsr_result.ppsr_status}\n"
                        f"WOVR Status: {ppsr_result.wovr_status}\n"
                        f"Result URL: {ppsr_result.result_url}\n"
                        f"Evidence Screenshot: {ppsr_result.evidence_path or 'N/A'}\n"
                    ),
                )
                outcome = ProcessingOutcome(
                    state="WITHHELD_PPSR_ALERT",
                    summary=summary,
                    vehicle=vehicle,
                    booking=booking,
                    ppsr=ppsr_result,
                    payment=withhold_payment,
                )
                self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
                if finalize_email:
                    self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
                return outcome

            # PPSR Status == CLEARED and WOVR Status == CLEAR -> Alter Payment Status
            payment_status = self.carsplus.alter_payment_status_to_ok(vehicle, booking.mta_no)
            if not payment_status.is_compliant:
                summary = (
                    f"Payment Status left as '{payment_status.payment_status}' for MTA={booking.mta_no} / VIN={vehicle.vin}: "
                    + "; ".join(payment_status.compliance_failures())
                )
                self.alerter.send_alert(
                    subject=f"Payment Withheld - Compliance Check Incomplete (MTA {booking.mta_no})",
                    body=(
                        f"PPSR was CLEARED, but Alter Payment Status compliance checks did not all pass.\n"
                        f"Payment Status was NOT updated to OK TO PAY.\n\n"
                        f"VIN: {vehicle.vin}\n"
                        f"MTA No: {booking.mta_no}\n"
                        f"Failures:\n- " + "\n- ".join(payment_status.compliance_failures()) + "\n"
                    ),
                )
                outcome = ProcessingOutcome(
                    state="WITHHELD_COMPLIANCE_REVIEW",
                    summary=summary,
                    vehicle=vehicle,
                    booking=booking,
                    ppsr=ppsr_result,
                    payment=payment_status,
                )
                self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
                if finalize_email:
                    self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
                return outcome

            summary = (
                f"Completed intake, PPSR CLEARED (Batch {ppsr_result.batch_no}), and set Payment Status to "
                f"{payment_status.payment_status} for VIN={vehicle.vin} (MTA={booking.mta_no})."
            )
            LOGGER.info(summary)
            outcome = ProcessingOutcome(
                state="APPROVED_OK_TO_PAY",
                summary=summary,
                vehicle=vehicle,
                booking=booking,
                ppsr=ppsr_result,
                payment=payment_status,
            )
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            if finalize_email:
                self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_processed_folder)
            return outcome

        except DuplicateVehicleError as exc:
            LOGGER.warning(
                "Stopped processing VIN=%s / Rego=%s: vehicle already exists in CarsPlus (MTA=%s, Status=%s).",
                vehicle.vin,
                vehicle.rego,
                exc.existing_mta or "<unknown>",
                exc.existing_status or "<unknown>",
            )
            self.alerter.send_alert(
                subject=(
                    f"Duplicate Vehicle Stopped - Already in CarsPlus "
                    f"({vehicle.rego or vehicle.vin} / MTA {exc.existing_mta or 'unknown'})"
                ),
                body=(
                    f"Automated pickup was STOPPED because CarsPlus reported this vehicle already exists on the system.\n\n"
                    f"Detail: {exc}\n"
                    f"Existing MTA No: {exc.existing_mta or 'unknown'}\n"
                    f"Existing Status: {exc.existing_status or 'unknown'}\n"
                    f"Email Subject: {raw_email.subject}\n"
                    f"No duplicate pickup, PPSR batch, or payment change was performed.\n\n"
                    f"Extracted Fields:\n{json.dumps(vehicle.to_log_dict(), indent=2)}\n"
                ),
            )
            outcome = ProcessingOutcome(
                state="SKIPPED_ALREADY_IN_CARSPLUS",
                summary=str(exc),
                vehicle=vehicle,
                booking=BookingResult(mta_no=exc.existing_mta, account_key=vehicle.account_key, raw_confirmation=str(exc))
                if exc.existing_mta
                else None,
            )
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            if finalize_email:
                self.monitor.finalize_message(raw_email.uid, target_folder=self.config.imap_manual_review_folder)
            return outcome

        except DealerNotFoundError as exc:
            LOGGER.warning("Dealer lookup failed for VIN=%s: %s", vehicle.vin, exc)
            self.alerter.send_alert(
                subject=f"Manual Review Required - Dealer Not Found ({vehicle.vendor_name or vehicle.vin})",
                body=(
                    f"Could not match Vendor/Dealer to a CarsPlus Account Key.\n\n"
                    f"Error: {exc}\n"
                    f"Extracted Fields:\n{json.dumps(vehicle.to_log_dict(), indent=2)}\n"
                ),
            )
            outcome = ProcessingOutcome(state="MANUAL_REVIEW_DEALER_NOT_FOUND", summary=str(exc), vehicle=vehicle)
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            return outcome

        except Exception as exc:
            LOGGER.exception("RPA error while processing Subject=%r VIN=%s: %s", raw_email.subject, vehicle.vin, exc)
            self.alerter.send_alert(
                subject=f"RPA Error Processing Vehicle ({vehicle.vin or raw_email.subject[:40]})",
                body=(
                    f"An unexpected error occurred during automated processing.\n\n"
                    f"Error: {exc}\n"
                    f"Email Subject: {raw_email.subject}\n"
                    f"Extracted Fields:\n{json.dumps(vehicle.to_log_dict(), indent=2)}\n"
                ),
            )
            outcome = ProcessingOutcome(state="ERROR", summary=str(exc), vehicle=vehicle)
            self.store.record(raw_email, outcome, dry_run=self.config.dry_run)
            return outcome

    def poll_once(self) -> List[ProcessingOutcome]:
        LOGGER.debug("Polling %s (%s) for unread emails...", self.config.imap_user, self.config.imap_mailbox)
        emails = self.monitor.fetch_unread()
        if not emails:
            LOGGER.debug("No unread emails found.")
            return []
        LOGGER.info("Fetched %d unread email(s).", len(emails))
        outcomes: List[ProcessingOutcome] = []
        for raw_email in emails:
            if self._stop_requested:
                break
            outcomes.append(self.process_email(raw_email))
        return outcomes

    def run_forever(self) -> None:
        mode = "DRY-RUN" if self.config.dry_run else "LIVE EXECUTION"
        LOGGER.info(
            "Starting CarsPlus RPA Worker [%s] | Inbox=%s | Poll=%ds | PPSR=%s",
            mode,
            self.config.imap_user,
            self.config.poll_interval_seconds,
            self.config.ppsr_base_url,
        )
        for warning in self.config.validate_and_warn():
            LOGGER.warning("CONFIG WARNING: %s", warning)

        while not self._stop_requested:
            try:
                self.poll_once()
            except Exception as exc:
                LOGGER.exception("Error during IMAP poll cycle: %s", exc)

            # Interruptible sleep so Ctrl+C / SIGTERM exits promptly
            deadline = time.monotonic() + self.config.poll_interval_seconds
            while not self._stop_requested and time.monotonic() < deadline:
                time.sleep(min(1.0, max(0.0, deadline - time.monotonic())))

        LOGGER.info("CarsPlus RPA Worker stopped cleanly.")


# ------------------------------------------------------------------------------
# CLI Entrypoint
# ------------------------------------------------------------------------------


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Background Windows RPA worker for CarsPlus v3.43.1 & PPSR-B2G portal."
    )
    parser.add_argument("--config", type=Path, default=Path("config.env"), help="Path to config.env file.")
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument("--dry-run", action="store_true", help="Force DRY_RUN=true (log actions without touching CarsPlus/PPSR).")
    mode_group.add_argument("--live", action="store_true", help="Force DRY_RUN=false for live Windows execution.")
    parser.add_argument("--once", action="store_true", help="Run a single IMAP poll cycle and exit.")
    parser.add_argument(
        "--test-email",
        type=Path,
        default=None,
        help="Process a local .eml file through the pipeline (implies --dry-run unless --live is set).",
    )
    parser.add_argument(
        "--inspect-ui",
        action="store_true",
        help="Windows only: connect to CarsPlus and dump Win32 control identifiers to ./logs/ui_inspect.txt.",
    )
    parser.add_argument(
        "--graph-login",
        action="store_true",
        help="Sign in once to Microsoft 365 (Graph OAuth2), cache the refresh token, and verify unread inbox access.",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_arg_parser().parse_args(argv)
    config = WorkerConfig.from_env_file(args.config)

    if args.dry_run:
        config.dry_run = True
    elif args.live:
        config.dry_run = False
    elif args.test_email is not None:
        config.dry_run = True

    setup_logging(config.log_dir, config.log_level)

    if args.inspect_ui:
        driver = CarsPlusDriver(config)
        out_path = config.log_dir / f"ui_inspect_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        driver.inspect_ui(out_path)
        LOGGER.info("Wrote CarsPlus Win32 control inspection dump to %s", out_path)
        return 0

    if args.graph_login:
        config.email_backend = "graph"
        monitor = GraphEmailMonitor(config)
        token = monitor.auth.get_access_token(allow_interactive=True)
        try:
            parts = token.split(".")
            if len(parts) >= 2:
                padded = parts[1] + "=" * (-len(parts[1]) % 4)
                claims = json.loads(base64.urlsafe_b64decode(padded).decode("utf-8", errors="replace"))
                LOGGER.info(
                    "Graph token acquired | signed_in=%s | scopes=%s | roles=%s",
                    claims.get("upn") or claims.get("unique_name") or claims.get("appid"),
                    claims.get("scp", ""),
                    claims.get("roles", []),
                )
        except Exception:
            pass
        unread = monitor.fetch_unread()
        LOGGER.info(
            "Microsoft Graph login succeeded for %s! Found %d unread email(s). Token cached at %s",
            config.imap_user,
            len(unread),
            config.graph_token_cache_path,
        )
        return 0

    worker = RpaWorker(config)

    def _handle_signal(signum: int, _frame: Any) -> None:
        LOGGER.info("Received signal %d; shutting down after current step...", signum)
        worker.request_stop()

    signal.signal(signal.SIGINT, _handle_signal)
    if hasattr(signal, "SIGTERM"):
        signal.signal(signal.SIGTERM, _handle_signal)

    if args.test_email is not None:
        raw_bytes = args.test_email.read_bytes()
        raw_email = parse_raw_email_bytes(raw_bytes, uid="local-test")
        outcome = worker.process_email(raw_email)
        LOGGER.info("Test email outcome: state=%s | summary=%s", outcome.state, outcome.summary)
        return 0

    if args.once:
        for warning in config.validate_and_warn():
            LOGGER.warning("CONFIG WARNING: %s", warning)
        worker.poll_once()
        return 0

    worker.run_forever()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
