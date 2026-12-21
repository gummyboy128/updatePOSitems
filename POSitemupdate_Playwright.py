"""
OSPOS Item Update Automation Script
Automates the process of updating item prices in OSPOS using Playwright.
Reads Excel files containing item information and updates/creates items in the POS system.

Requirements:
    pip install playwright openpyxl coloredlogs pandas
    playwright install chromium

Run:
    python POSitemupdate_Playwright.py      (opens the settings window)
"""

from playwright.async_api import async_playwright, Page, Browser, BrowserContext, Playwright
from typing import List, Tuple, Optional, Dict, Any
import openpyxl
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.workbook.workbook import Workbook
import os
import re
import json
from urllib.parse import unquote_plus
import logging
import coloredlogs
from datetime import datetime
import asyncio
from dataclasses import dataclass, field
import pandas as pd
import queue
import threading
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, simpledialog, filedialog
import sys

# ---- Support for running as a PyInstaller .exe ----
IS_FROZEN = getattr(sys, "frozen", False)
if IS_FROZEN:
    # A windowed exe has no console: give logging somewhere harmless to write.
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w")
    # Use the Chromium bundled inside the exe (added at build time as
    # "ms-playwright"); if the exe was built without it, fall back to the
    # normally installed browsers (from `playwright install chromium`).
    _bundled_browsers = os.path.join(getattr(sys, "_MEIPASS", ""), "ms-playwright")
    os.environ.setdefault(
        "PLAYWRIGHT_BROWSERS_PATH",
        _bundled_browsers if os.path.isdir(_bundled_browsers)
        else os.path.join(os.environ.get("LOCALAPPDATA", ""), "ms-playwright"),
    )
    # Run relative paths (reports/, screenshots/, logs) next to the exe.
    os.chdir(os.path.dirname(sys.executable))

APP_DIR = os.path.dirname(sys.executable) if IS_FROZEN else os.path.dirname(os.path.abspath(__file__))


# ==================== Configuration ====================
class Config:
    """Configuration settings for the automation script"""
    # Browser settings
    HEADLESS = False
    DEFAULT_TIMEOUT = 10000
    SCREENSHOT_DIR = "screenshots"

    # URL options shown in the UI dropdown (first one is the default)
    LOGIN_URL_OPTIONS = [
        "http://88.88.88.88/login"
    ]
    LOGIN_URL = LOGIN_URL_OPTIONS[0]

    # Settings saved by the UI (username, password if remembered, last URL...).
    # Kept next to this script and excluded from git via .gitignore.
    SETTINGS_FILE = os.path.join(APP_DIR, "ospos_settings.json")

    # Excel column indices (1-based)
    COL_BARCODE = 3
    COL_BRAND = 5
    COL_PRICE = 7
    COL_UNIT_PRICE = 8
    HEADER_ROW = 3
    DATA_START_ROW = 4

    # OSPOS items results table: <td> positions (1-based)
    TD_BARCODE = 3
    TD_NAME = 4
    TD_CATEGORY = 5
    TD_SUPPLIER = 6
    TD_COST_PRICE = 7

    # Search timing. The script waits for OSPOS's search request to come back
    # (URL containing SEARCH_URL_PART) instead of a fixed pause. If that keeps failing,
    # it falls back to the old fixed wait (FALLBACK_SEARCH_WAIT_S) for the rest of the run.
    SEARCH_URL_PART = "items/search"
    SEARCH_RESPONSE_TIMEOUT_MS = 8000
    SEARCH_SETTLE_S = 0.3        # time for the table to redraw after results arrive
    FALLBACK_SEARCH_WAIT_S = 2
    MAX_SEARCH_MISSES = 3        # consecutive misses before switching to the fixed wait

    # Default supplier when no filename match is found
    DEFAULT_SUPPLIER = 'Sheng Siong'

    # Logging
    DEBUG = True
    LOG_LEVEL = logging.INFO


# ==================== Supplier Mapping ====================
SUPPLIER_MAP: Dict[str, str] = {
    'hw': 'Heartwarmers',
    'fruits_xs': 'SKC Trading',
    'ugroup': 'U-Group Holdings',
    'legacy': 'Legacy Food',
}


def get_supplier_name(file_name: str) -> str:
    """Resolve supplier name from Excel file name using SUPPLIER_MAP."""
    base = os.path.splitext(file_name)[0].lower()
    for keyword, supplier in SUPPLIER_MAP.items():
        if keyword in base:
            return supplier
    return Config.DEFAULT_SUPPLIER


# ==================== Helpers ====================
def normalize_text(value: Any) -> str:
    """Lower-case and collapse whitespace, for comparing names/categories."""
    return " ".join(str(value or "").split()).lower()


def normalize_barcode(value: Any) -> str:
    """Turn an Excel barcode cell into a string (8888123456789.0 -> '8888123456789')."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def parse_money(value: Any) -> Optional[float]:
    """Parse '$1,200.50', 'S$3.50', 3.5 etc. into a float. Returns None if unreadable."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = re.sub(r"[^\d.\-]", "", str(value))
    try:
        return float(cleaned)
    except ValueError:
        return None


def prices_equal(a: Optional[float], b: Optional[float]) -> bool:
    """Compare two prices to the cent."""
    return a is not None and b is not None and abs(a - b) < 0.005


def list_excel_files(folder: str) -> List[str]:
    """Excel input files in a folder (skips Excel lock files and generated reports)."""
    try:
        names = os.listdir(folder)
    except OSError:
        return []
    return sorted(
        f for f in names
        if os.path.isfile(os.path.join(folder, f))
        and f.lower().endswith('.xlsx')
        and not f.startswith('~$')
        and '_detailed_report' not in f
        and '_preview_report' not in f
    )


def load_settings() -> Dict[str, Any]:
    try:
        with open(Config.SETTINGS_FILE, encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(data: Dict[str, Any]) -> None:
    try:
        with open(Config.SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except OSError as e:
        logging.getLogger(__name__).warning(f"[WARNING] Could not save settings: {e}")


# ==================== Custom Exceptions ====================
class OSPOSException(Exception):
    """Base exception for OSPOS automation errors"""
    pass


class ExcelValidationError(OSPOSException):
    """Raised when Excel file validation fails"""
    pass


class LoginError(OSPOSException):
    """Raised when login fails"""
    pass


class ItemUpdateError(OSPOSException):
    """Raised when item update fails"""
    pass


# ==================== Data Classes ====================
@dataclass
class ProductInfo:
    """Data class to hold product information"""
    name: str
    barcode: Any
    price: float
    row_number: int

    @property
    def barcodes_list(self) -> List[str]:
        """Parse barcode cell into list, handling multiple barcodes separated by '/'"""
        raw = normalize_barcode(self.barcode)
        return [bc.strip() for bc in raw.split("/") if bc.strip()]


@dataclass
class TableRow:
    """One row of the OSPOS items search results table"""
    index: int  # 1-based position in the table
    barcode: str
    name: str
    category: str
    supplier: str
    cost_price_text: str
    cost_price: Optional[float]

    @property
    def key(self) -> str:
        """Identifies the same item again after the table refreshes."""
        return self.barcode if self.barcode else f"name:{normalize_text(self.name)}"


@dataclass
class ChangeRecord:
    """Record of a change made to an item"""
    item_name: str
    category: str
    barcode: str
    change_type: str  # 'price_update', 'category_update', 'supplier_update', 'new_item', 'name_update', 'error'
    old_value: str
    new_value: str
    details: str


@dataclass
class UpdateSummary:
    """Summary of updates performed on a worksheet"""
    worksheet_name: str
    updated_items: List[str]
    new_items: List[str]
    error_items: List[str]
    error_count: int
    change_records: List[ChangeRecord] = field(default_factory=list)


# ==================== Logging Setup ====================
class Logger:
    """Enhanced logging wrapper"""

    def __init__(self):
        """Set up coloured console output. The log file is opened per run (start_run_log)."""
        logging.getLogger().setLevel(Config.LOG_LEVEL)
        coloredlogs.install()
        self.logger = logging.getLogger(__name__)
        self.file_handler: Optional[logging.FileHandler] = None

    def start_run_log(self, preview: bool = False) -> str:
        """
        Start a new log file for this run, e.g. 2026_12_15_143210_results.txt or
        2026_12_15_143210_preview_results.txt. The time is included so runs never
        overwrite each other. Returns the file name.
        """
        self.end_run_log()
        suffix = "preview_results" if preview else "results"
        log_filename = datetime.now().strftime(f'%Y_%m_%d_%H%M%S_{suffix}.txt')
        self.file_handler = logging.FileHandler(log_filename, mode="w", encoding="utf-8")
        self.file_handler.setFormatter(logging.Formatter('%(asctime)s - %(levelname)s - %(message)s'))
        logging.getLogger().addHandler(self.file_handler)
        return log_filename

    def end_run_log(self) -> None:
        """Close the current run's log file, if any."""
        if self.file_handler is not None:
            logging.getLogger().removeHandler(self.file_handler)
            self.file_handler.close()
            self.file_handler = None

    def info(self, msg: str) -> None:
        if Config.DEBUG:
            self.logger.info(f"[INFO] {msg}")

    def error(self, msg: str) -> None:
        self.logger.error(f"[ERROR] {msg}")

    def warning(self, msg: str) -> None:
        self.logger.warning(f"[WARNING] {msg}")

    def info_list(self, items: List[str]) -> None:
        for item in items:
            self.info(item)

    def error_list(self, items: List[str]) -> None:
        for item in items:
            self.error(item)


# Global logger instance
logger = Logger()


# ==================== Excel Processing ====================
class ExcelProcessor:
    """Handles Excel file reading and validation"""

    def __init__(self, file_path: str):
        self.file_path = file_path
        self.workbook: Optional[Workbook] = None

    def load_workbook(self) -> Workbook:
        """Load Excel workbook"""
        try:
            self.workbook = openpyxl.load_workbook(self.file_path)
            logger.info(f"Opened stock list: {self.file_path}")
            return self.workbook
        except Exception as e:
            raise ExcelValidationError(f"Failed to load workbook: {e}")

    def validate_headers(self, worksheet: Worksheet) -> bool:
        """Validate price/unit-price column headers"""
        price_header = str(worksheet.cell(row=Config.HEADER_ROW, column=Config.COL_PRICE).value).lower()
        unit_price_header = str(worksheet.cell(row=Config.HEADER_ROW, column=Config.COL_UNIT_PRICE).value).lower()
        return "price" in price_header and "unit price" in unit_price_header

    def validate_item_headers(self, worksheet: Worksheet) -> bool:
        """Validate barcode and brand column headers"""
        barcode_header = str(worksheet.cell(row=Config.HEADER_ROW, column=Config.COL_BARCODE).value).lower()
        brand_header = str(worksheet.cell(row=Config.HEADER_ROW, column=Config.COL_BRAND).value).lower()
        return "barcode" in barcode_header and "brand" in brand_header

    def check_price_consistency(self) -> Tuple[bool, List[str]]:
        """
        Validate that 'Price' and 'Unit Price' columns match for all items.
        Returns: (is_valid, error_list)
        """
        if not self.workbook:
            self.load_workbook()

        error_list = []

        for sheet_name in self.workbook.sheetnames:
            worksheet = self.workbook[sheet_name]

            if not self.validate_headers(worksheet):
                continue

            logger.info(f"[{sheet_name}] Heading matches! Proceeding to check price...")

            current_row = Config.DATA_START_ROW
            while worksheet.cell(row=current_row, column=Config.COL_PRICE).value is not None:
                price = worksheet.cell(row=current_row, column=Config.COL_PRICE).value
                unit_price = worksheet.cell(row=current_row, column=Config.COL_UNIT_PRICE).value

                if price != unit_price:
                    item_name = worksheet.cell(row=current_row, column=Config.COL_BRAND).value
                    error_msg = f"{sheet_name} -- {item_name} (Row: {current_row})"
                    error_list.append(error_msg)
                    logger.error(f"Price mismatch: {error_msg}")

                current_row += 1

        if error_list:
            logger.error("SUMMARY: Price check FAILED")
            logger.error("SUMMARY: Please check the following items:")
            logger.error_list(error_list)
            return False, error_list

        logger.info("All price checks: PASS!")
        logger.info("#" * 65)
        return True, []


# ==================== Playwright Automation ====================
class OSPOSAutomation:
    """Main automation class for OSPOS item updates"""

    def __init__(self, supplier_name: str, login_url: str = Config.LOGIN_URL,
                 dry_run: bool = False, stop_event: Optional[threading.Event] = None):
        self.supplier_name = supplier_name
        self.login_url = login_url
        self.dry_run = dry_run  # Preview mode: read OSPOS but never save
        self.stop_event = stop_event
        self.stopped = False  # True if processing ended early because Stop was pressed
        self.fast_search = True  # wait for the search response instead of a fixed pause
        self.search_misses = 0
        self.playwright: Optional[Playwright] = None
        self.browser: Optional[Browser] = None
        self.context: Optional[BrowserContext] = None
        self.page: Optional[Page] = None

    @property
    def stop_requested(self) -> bool:
        return self.stop_event is not None and self.stop_event.is_set()

    @property
    def _preview_prefix(self) -> str:
        return "[Preview] " if self.dry_run else ""

    async def start_browser(self) -> None:
        """Initialize and start browser"""
        try:
            self.playwright = await async_playwright().start()
            try:
                self.browser = await self.playwright.chromium.launch(
                    headless=Config.HEADLESS,
                    args=["--start-maximized"]
                )
            except Exception as e:
                # Playwright's Chromium isn't installed (e.g. on another PC): use Edge.
                logger.warning(f"Bundled Chromium unavailable ({e}); trying Microsoft Edge")
                self.browser = await self.playwright.chromium.launch(
                    channel="msedge",
                    headless=Config.HEADLESS,
                    args=["--start-maximized"]
                )
            self.context = await self.browser.new_context(no_viewport=True)
            self.page = await self.context.new_page()
            self.page.set_default_timeout(Config.DEFAULT_TIMEOUT)

            await self.page.goto(self.login_url, wait_until="networkidle")
            logger.info("Browser started successfully")
        except Exception as e:
            raise OSPOSException(f"Failed to start browser: {e}")

    @property
    def session_alive(self) -> bool:
        return self.page is not None and not self.page.is_closed()

    async def ensure_session(self, username: str, password: str) -> None:
        """
        Make sure we are logged in and on the Items page. The browser is started and
        logged in once, then reused for every file; it is only restarted if it was
        closed (e.g. after an error).
        """
        if self.session_alive:
            await self.navigate_to_items()  # back to a clean Items page
            return
        await self.close_browser()  # clean up anything left from a failed session
        await self.start_browser()
        await self.login(username, password)
        await self.navigate_to_items()

    async def close_browser(self) -> None:
        """Close browser and cleanup (safe to call even if start_browser failed part-way)"""
        if not (self.context or self.browser or self.playwright):
            return
        try:
            if self.context:
                await self.context.close()
            if self.browser:
                await self.browser.close()
            if self.playwright:
                await self.playwright.stop()
            logger.info("Browser closed successfully")
        except Exception as e:
            logger.error(f"Error closing browser: {e}")
        finally:
            self.context = self.browser = self.playwright = self.page = None

    async def take_screenshot(self, step_name: str = "step") -> str:
        """Take and save screenshot. Never raises."""
        try:
            os.makedirs(Config.SCREENSHOT_DIR, exist_ok=True)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            filename = f"{Config.SCREENSHOT_DIR}/{step_name}_{timestamp}.png"
            await self.page.screenshot(path=filename)
            logger.info(f"Screenshot saved: {filename}")
            return filename
        except Exception as e:
            logger.warning(f"Could not take screenshot: {e}")
            return ""

    # ── Auth & Navigation ──────────────────────────────────────────────────

    async def login(self, username: str, password: str) -> None:
        """Perform login to OSPOS"""
        try:
            username_input = self.page.locator("xpath=//input[@placeholder='Username']")
            await username_input.wait_for(state="visible")

            password_input = self.page.locator("xpath=//input[@placeholder='Password']")
            login_button = self.page.locator("xpath=//*[@name='login-button']")

            await username_input.fill(username)
            await password_input.fill(password)
            await login_button.click()

            welcome_message = self.page.locator("text=Welcome to OSPOS")
            await welcome_message.wait_for(state="visible", timeout=10000)
            logger.info("Login successful")
        except Exception as e:
            await self.take_screenshot("login_error")
            raise LoginError(f"Login failed (check username/password and URL): {e}")

    async def navigate_to_items(self) -> None:
        """Navigate to Items tab"""
        try:
            items_menu = self.page.locator("xpath=//a[@title='Items']")
            await items_menu.wait_for(state="visible")
            await items_menu.click()

            search_bar = self.page.locator("xpath=//input[@placeholder='Search']")
            await search_bar.wait_for(state="visible")
            logger.info("Navigated to Items tab")
        except Exception as e:
            raise OSPOSException(f"Failed to navigate to Items tab: {e}")

    # ── Search & Table Helpers ─────────────────────────────────────────────

    async def search_item(self, search_term: str, timeout: int = 3000) -> bool:
        """
        Search for an item and wait for results.
        Returns True if records found, False if no records.
        """
        search_bar = self.page.locator("xpath=//input[@placeholder='Search']")
        await search_bar.fill("")

        if self.fast_search:
            await self._search_and_wait_for_response(search_bar, search_term)
        else:
            await search_bar.fill(search_term)
            try:
                await self.page.wait_for_selector("xpath=//table[@id='table']/tbody/tr", timeout=timeout)
            except Exception:
                pass
            await asyncio.sleep(Config.FALLBACK_SEARCH_WAIT_S)

        content = await self.page.content()
        return "no-records-found" not in content

    async def _search_and_wait_for_response(self, search_bar, search_term: str) -> None:
        """Type the search and wait for OSPOS to return the results for this exact term."""
        def is_search_response(response) -> bool:
            url = unquote_plus(response.url)
            return Config.SEARCH_URL_PART in url and search_term in url

        try:
            async with self.page.expect_response(
                is_search_response, timeout=Config.SEARCH_RESPONSE_TIMEOUT_MS
            ) as response_info:
                await search_bar.fill(search_term)
            await response_info.value
            await asyncio.sleep(Config.SEARCH_SETTLE_S)
            self.search_misses = 0
        except Exception:
            # No matching response seen (e.g. a different OSPOS version); give the page time anyway
            self.search_misses += 1
            await asyncio.sleep(Config.FALLBACK_SEARCH_WAIT_S)
            if self.search_misses >= Config.MAX_SEARCH_MISSES:
                self.fast_search = False
                logger.warning(
                    "Search results could not be detected directly; "
                    f"using a fixed {Config.FALLBACK_SEARCH_WAIT_S}s wait per search from now on"
                )

    async def read_result_rows(self) -> List[TableRow]:
        """Read every row of the current search results table."""
        rows_locator = self.page.locator("xpath=//table[@id='table']/tbody/tr")
        rows: List[TableRow] = []

        for i in range(await rows_locator.count()):
            row = rows_locator.nth(i)
            if "no-records-found" in (await row.get_attribute("class") or ""):
                continue

            cells = [c.strip() for c in await row.locator("xpath=./td").all_text_contents()]

            def col(n: int) -> str:
                return cells[n - 1] if len(cells) >= n else ""

            rows.append(TableRow(
                index=i + 1,
                barcode=col(Config.TD_BARCODE),
                name=col(Config.TD_NAME),
                category=col(Config.TD_CATEGORY),
                supplier=col(Config.TD_SUPPLIER),
                cost_price_text=col(Config.TD_COST_PRICE),
                cost_price=parse_money(col(Config.TD_COST_PRICE)),
            ))
        return rows

    @staticmethod
    def _row_belongs_to(row: TableRow, product: ProductInfo) -> bool:
        """
        A search result belongs to the product only if the name matches exactly or the
        barcode is one of the product's barcodes. OSPOS search also returns partial
        matches (searching 'Apple' finds 'Apple Juice'); those must not be touched.
        """
        if row.barcode and row.barcode in product.barcodes_list:
            return True
        return normalize_text(row.name) == normalize_text(product.name)

    async def _verify_success_message(self, message_text: str) -> None:
        """Wait for success message to appear"""
        try:
            success_message = self.page.locator(f"xpath=(//*[contains(text(), '{message_text}')])[1]")
            await success_message.wait_for(state="visible", timeout=20000)
        except Exception as e:
            logger.warning(f"Success message verification timeout: {e}")

    async def _close_modal_if_open(self) -> None:
        """Close an edit/create dialog left open after an error, so the next search works."""
        try:
            close_button = self.page.locator("xpath=//button[@aria-label='close']")
            if await close_button.count() and await close_button.first.is_visible():
                await close_button.first.click()
                await asyncio.sleep(0.5)
        except Exception:
            pass

    # ── Item Operations ────────────────────────────────────────────────────

    async def create_new_item(self, product: ProductInfo, category: str, barcode: str) -> Tuple[bool, Optional[ChangeRecord]]:
        """
        Create a new item in OSPOS.
        Returns: (success, change_record)
        """
        if self.dry_run:
            details = f"[Preview] Would create new item with barcode {barcode or '(none)'} at ${product.price}"
            logger.info(f"{details}: {product.name}")
            return True, ChangeRecord(
                item_name=product.name, category=category, barcode=barcode or "N/A",
                change_type='new_item', old_value='N/A', new_value=f"${product.price}",
                details=details
            )

        try:
            create_button = self.page.locator("xpath=//button[@title='New Item']")
            await create_button.wait_for(state="visible")
            await create_button.click()

            barcode_input = self.page.locator("xpath=//*[@name='item_number']")
            await barcode_input.wait_for(state="visible", timeout=5000)

            name_input = self.page.locator("xpath=//*[@name='name']")
            category_input = self.page.locator("xpath=//*[@name='category']")
            type_input = self.page.locator("xpath=//*[@name='stock_type'][@value='1']")
            supplier_input = self.page.locator("xpath=//*[@name='supplier_id']")
            wholesale_input = self.page.locator("xpath=//*[@name='cost_price']")
            retail_input = self.page.locator("xpath=//*[@name='unit_price']")

            await barcode_input.fill(barcode)
            await name_input.fill(product.name)
            await category_input.fill(category)
            await type_input.click()
            await supplier_input.select_option(label=self.supplier_name)

            await wholesale_input.clear()
            await retail_input.clear()
            await asyncio.sleep(0.3)
            await wholesale_input.fill(str(product.price))
            await asyncio.sleep(0.3)
            await retail_input.fill(str(product.price))

            close_button = self.page.locator("xpath=//button[@aria-label='close']")
            submit_button = self.page.locator("xpath=//button[@id='submit']")
            await submit_button.wait_for(state="visible")

            content = await self.page.content()
            if "form-group form-group-sm has-error" in content:
                logger.warning(f"Barcode already exists for: {product.name}")
                await close_button.click()
                await self.take_screenshot("barcode_error")
                return False, ChangeRecord(
                    item_name=product.name, category=category, barcode=barcode,
                    change_type='error', old_value='N/A', new_value='N/A',
                    details=f"Failed to create - Barcode {barcode} already exists"
                )

            await submit_button.click()
            await asyncio.sleep(1)
            await self._verify_success_message(f"You have successfully added item {product.name}")
            logger.info(f"Created new item: {product.name}")

            return True, ChangeRecord(
                item_name=product.name, category=category, barcode=barcode,
                change_type='new_item', old_value='N/A', new_value=f"${product.price}",
                details=f"Created new item with barcode {barcode} at ${product.price}"
            )

        except Exception as e:
            logger.error(f"Failed to create item {product.name}: {e}")
            await self.take_screenshot("create_item_error")
            await self._close_modal_if_open()
            return False, ChangeRecord(
                item_name=product.name, category=category, barcode=barcode,
                change_type='error', old_value='N/A', new_value='N/A',
                details=f"Failed to create - Error: {str(e)}"
            )

    async def _update_row(self, row: TableRow, product: ProductInfo, category: str) -> List[ChangeRecord]:
        """
        Bring one OSPOS item in line with the Excel product (name, category, supplier, price).
        In preview mode nothing is opened or saved; the would-be changes are returned.
        Returns the change records (empty if nothing needed changing).
        """
        barcode = row.barcode or "N/A"
        prefix = self._preview_prefix

        name_differs = normalize_text(row.name) != normalize_text(product.name)
        category_differs = normalize_text(row.category) != normalize_text(category)
        price_differs = not prices_equal(row.cost_price, product.price)
        supplier_differs = normalize_text(row.supplier) != normalize_text(self.supplier_name)

        if row.cost_price is None:
            logger.warning(
                f"Could not read current price '{row.cost_price_text}' for {row.name}; "
                f"price will be set to ${product.price}"
            )

        if not (name_differs or category_differs or price_differs or supplier_differs):
            return []

        def make_record(change_type: str, old: str, new: str, details: str) -> ChangeRecord:
            logger.info(f"{prefix}{details} for: {product.name} ({barcode})")
            return ChangeRecord(
                item_name=product.name, category=category, barcode=barcode,
                change_type=change_type, old_value=old, new_value=new, details=prefix + details
            )

        old_price = row.cost_price_text or "?"
        price_record_args = (
            'price_update', old_price, f"${product.price}",
            f"Price changed from {old_price} to ${product.price}"
        )

        if self.dry_run:
            records = []
            if name_differs:
                records.append(make_record('name_update', row.name, product.name,
                                           f"Name changed from '{row.name}' to '{product.name}'"))
            if category_differs:
                records.append(make_record('category_update', row.category, category,
                                           f"Category changed from '{row.category}' to '{category}'"))
            if supplier_differs:
                records.append(make_record('supplier_update', row.supplier, self.supplier_name,
                                           f"Supplier changed from '{row.supplier}' to '{self.supplier_name}'"))
            if price_differs:
                records.append(make_record(*price_record_args))
            return records

        # Open this row's edit dialog (button scoped to the row, not the Nth button on the page)
        row_locator = self.page.locator("xpath=//table[@id='table']/tbody/tr").nth(row.index - 1)
        update_button = row_locator.locator("xpath=.//*[@title='Update Item']")
        await update_button.wait_for(state="visible")
        await update_button.click()

        wholesale_input = self.page.locator("xpath=//*[@name='cost_price']")
        await wholesale_input.wait_for(state="visible", timeout=5000)

        name_input = self.page.locator("xpath=//*[@name='name']")
        category_input = self.page.locator("xpath=//*[@name='category']")
        supplier_input = self.page.locator("xpath=//*[@name='supplier_id']")
        retail_input = self.page.locator("xpath=//*[@name='unit_price']")
        submit_button = self.page.locator("xpath=//button[@id='submit']")

        records: List[ChangeRecord] = []

        if name_differs:
            await name_input.fill(product.name)
            records.append(make_record('name_update', row.name, product.name,
                                       f"Name changed from '{row.name}' to '{product.name}'"))

        if category_differs:
            await category_input.fill(category)
            records.append(make_record('category_update', row.category, category,
                                       f"Category changed from '{row.category}' to '{category}'"))

        # The dropdown is the source of truth for the supplier
        current_supplier = (await supplier_input.evaluate(
            "el => el.options[el.selectedIndex]?.text ?? ''")).strip()
        if normalize_text(current_supplier) != normalize_text(self.supplier_name):
            await supplier_input.select_option(label=self.supplier_name)
            records.append(make_record('supplier_update', current_supplier, self.supplier_name,
                                       f"Supplier changed from '{current_supplier}' to '{self.supplier_name}'"))

        if price_differs:
            await wholesale_input.clear()
            await retail_input.clear()
            await asyncio.sleep(0.3)
            await wholesale_input.fill(str(product.price))
            await asyncio.sleep(0.3)
            await retail_input.fill(str(product.price))
            records.append(make_record(*price_record_args))

        if not records:
            await self._close_modal_if_open()
            return []

        await submit_button.click()
        await asyncio.sleep(1)
        await self._verify_success_message("You have successfully updated item")
        return records

    async def _update_rows(self, targets: List[TableRow], product: ProductInfo,
                           category: str, summary: UpdateSummary) -> None:
        """Update each target row; one failing row does not stop the others."""
        for n, target in enumerate(targets):
            row: Optional[TableRow] = target
            if n > 0 and not self.dry_run:
                # The table refreshes after each save, so find the row again by barcode/name
                fresh_rows = await self.read_result_rows()
                row = next((r for r in fresh_rows if r.key == target.key), None)
                if row is None:
                    logger.warning(f"Could not find '{target.name}' ({target.barcode}) again after saving; skipped")
                    continue

            try:
                records = await self._update_row(row, product, category)
            except Exception as e:
                logger.error(f"Failed to update {product.name} ({row.barcode or 'no barcode'}): {e}")
                await self.take_screenshot("update_item_error")
                await self._close_modal_if_open()
                summary.error_items.append(product.name)
                summary.error_count += 1
                summary.change_records.append(ChangeRecord(
                    item_name=product.name, category=category, barcode=row.barcode or "N/A",
                    change_type='error', old_value='N/A', new_value='N/A',
                    details=f"Failed to update - Error: {e}"
                ))
                continue

            if records:
                summary.change_records.extend(records)
                summary.updated_items.append(product.name)

    def _record_create(self, success: bool, record: Optional[ChangeRecord],
                       product: ProductInfo, summary: UpdateSummary) -> None:
        if record:
            summary.change_records.append(record)
        if success:
            summary.new_items.append(product.name)
        else:
            summary.error_items.append(product.name)
            summary.error_count += 1

    # ── Worksheet / File Processing ────────────────────────────────────────

    async def process_excel_file(self, file_path: str) -> List[UpdateSummary]:
        """Process all worksheets in an Excel file and return summaries"""
        excel_processor = ExcelProcessor(file_path)
        workbook = excel_processor.load_workbook()

        logger.info(f"{self._preview_prefix}Starting to update OSPOS...")
        all_summaries = []

        for sheet_name in workbook.sheetnames:
            if self.stopped:
                break
            worksheet = workbook[sheet_name]

            if not excel_processor.validate_item_headers(worksheet):
                logger.warning(f"[{sheet_name}] Headers do not match, skipping worksheet")
                continue

            logger.info(f"[Worksheet] Working on: {sheet_name}")
            summary = await self._process_worksheet(worksheet, sheet_name.strip())
            self._print_summary(summary)
            all_summaries.append(summary)

        return all_summaries

    async def _process_worksheet(self, worksheet: Worksheet, sheet_name: str) -> UpdateSummary:
        """Process a single worksheet"""
        summary = UpdateSummary(
            worksheet_name=sheet_name,
            updated_items=[],
            new_items=[],
            error_items=[],
            error_count=0
        )

        current_row = Config.DATA_START_ROW
        while True:
            cell_value = worksheet.cell(row=current_row, column=Config.COL_BRAND).value
            if cell_value is None or normalize_text(cell_value) == "total":
                break

            if self.stop_requested:
                logger.warning(f"[{sheet_name}] Stop requested - stopping before row {current_row}")
                self.stopped = True
                break

            name = str(cell_value).strip()
            barcode_value = worksheet.cell(row=current_row, column=Config.COL_BARCODE).value
            price = parse_money(worksheet.cell(row=current_row, column=Config.COL_PRICE).value)

            if price is None:
                logger.error(f"[{sheet_name}] Row {current_row}: price for '{name}' is empty or invalid, skipped")
                summary.error_items.append(name)
                summary.error_count += 1
                summary.change_records.append(ChangeRecord(
                    item_name=name, category=sheet_name, barcode=normalize_barcode(barcode_value) or "N/A",
                    change_type='error', old_value='N/A', new_value='N/A',
                    details=f"Row {current_row}: invalid price in Excel - skipped"
                ))
            else:
                product = ProductInfo(name=name, barcode=barcode_value, price=price, row_number=current_row)
                try:
                    await self._process_product(product, sheet_name, summary)
                except Exception as e:
                    if self.page is None or self.page.is_closed():
                        raise  # browser is gone; no point continuing
                    logger.error(f"Failed to process '{name}' (row {current_row}): {e}")
                    await self.take_screenshot("process_item_error")
                    await self._close_modal_if_open()
                    summary.error_items.append(name)
                    summary.error_count += 1

            current_row += 1

        return summary

    async def _process_product(self, product: ProductInfo, category: str, summary: UpdateSummary) -> None:
        """
        Search, update, or create a single product:
          1. Search by name; update rows with the exact name or one of the product's barcodes.
          2. For each barcode not handled yet, search by barcode: update the exact match
             (renaming it if needed) or create a new item with that barcode.
          3. If the product has no barcode and wasn't found by name, create it without one.
        """
        handled_barcodes = set()
        found_any = False

        if await self.search_item(product.name):
            targets = [r for r in await self.read_result_rows() if self._row_belongs_to(r, product)]
            if targets:
                found_any = True
                handled_barcodes.update(r.barcode for r in targets if r.barcode)
                await self._update_rows(targets, product, category, summary)

        for barcode in product.barcodes_list:
            if barcode in handled_barcodes:
                continue

            match = None
            if await self.search_item(barcode):
                match = next((r for r in await self.read_result_rows() if r.barcode == barcode), None)

            if match:
                await self._update_rows([match], product, category, summary)
            else:
                logger.info(f"No record found for barcode {barcode}, creating new item: {product.name}")
                success, record = await self.create_new_item(product, category, barcode)
                self._record_create(success, record, product, summary)
            found_any = True

        if not found_any and not product.barcodes_list:
            logger.info(f"No record found and no barcode in Excel, creating new item: {product.name}")
            success, record = await self.create_new_item(product, category, "")
            self._record_create(success, record, product, summary)

    def _print_summary(self, summary: UpdateSummary) -> None:
        """Print summary of worksheet processing"""
        updated = list(dict.fromkeys(summary.updated_items))
        added = list(dict.fromkeys(summary.new_items))
        errors = list(dict.fromkeys(summary.error_items))
        verb = "would be " if self.dry_run else ""

        logger.info("-" * 55)
        logger.info(f"[{summary.worksheet_name}] - {self._preview_prefix}Summary:")
        logger.info(f"[{summary.worksheet_name}] - Items {verb}updated:")
        logger.info_list(updated if updated else ["None"])
        logger.info(f"[{summary.worksheet_name}] - Items {verb}added:")
        logger.info_list(added if added else ["None"])
        logger.info(f"[{summary.worksheet_name}] - Items with errors:")
        logger.error_list(errors if errors else ["None"])
        logger.info("-" * 55)

    # ── Report Generation ──────────────────────────────────────────────────

    @staticmethod
    def generate_detailed_report(summaries: List[UpdateSummary], filename: str, preview: bool = False) -> str:
        """
        Generate detailed Excel report with all changes.
        Returns path to generated report, or empty string on failure.
        """
        timestamp = datetime.now().strftime('%Y_%m_%d_%H%M%S')
        suffix = "preview_report" if preview else "detailed_report"
        report_path = f"reports/{filename}_{timestamp}_{suffix}.xlsx"

        all_changes = [record for summary in summaries for record in summary.change_records]

        if not all_changes:
            logger.warning("No changes to report")
            return ""

        changes_data = [
            {
                'Item Name': r.item_name,
                'Category': r.category,
                'Barcode': r.barcode,
                'Change Type': r.change_type.replace('_', ' ').title(),
                'Old Value': r.old_value,
                'New Value': r.new_value,
                'Details': r.details,
            }
            for r in all_changes
        ]
        df_changes = pd.DataFrame(changes_data)

        summary_data = [
            {
                'Worksheet': s.worksheet_name,
                'Items Updated': len(set(s.updated_items)),
                'Items Added': len(set(s.new_items)),
                'Errors': s.error_count,
                'Total Changes': len(s.change_records),
            }
            for s in summaries
        ]
        df_summary = pd.DataFrame(summary_data)
        change_types_data = df_changes.groupby('Change Type').size().reset_index(name='Count')

        try:
            os.makedirs("reports", exist_ok=True)
            with pd.ExcelWriter(report_path, engine='openpyxl') as writer:
                df_summary.to_excel(writer, sheet_name='Summary', index=False)
                df_changes.to_excel(writer, sheet_name='All Changes', index=False)
                change_types_data.to_excel(writer, sheet_name='Change Types', index=False)

                for change_type in df_changes['Change Type'].unique():
                    df_type = df_changes[df_changes['Change Type'] == change_type]
                    df_type.to_excel(writer, sheet_name=change_type[:31], index=False)

                for sheet_name, worksheet in writer.sheets.items():
                    for column in worksheet.columns:
                        max_length = max(
                            (len(str(cell.value)) for cell in column if cell.value),
                            default=0
                        )
                        worksheet.column_dimensions[column[0].column_letter].width = min(max_length + 2, 50)

            logger.info(f"Detailed report generated: {report_path}")
            return report_path

        except Exception as e:
            logger.error(f"Failed to generate report: {e}")
            return ""


# ==================== Main Execution ====================
async def main(file_paths: List[str], login_url: str, username: str, password: str,
               supplier_override: Optional[str] = None, dry_run: bool = False,
               stop_event: Optional[threading.Event] = None) -> int:
    """
    Process the given Excel files. Returns the number of files fully processed.
    supplier_override: supplier to use for every file; None = detect from file name.
    dry_run: preview mode - read OSPOS and report what would change, but save nothing.
    stop_event: set it to stop after the current item.
    Each run writes its own log file; preview runs have 'preview' in the name.
    """
    log_filename = logger.start_run_log(preview=dry_run)
    try:
        logger.info(f"Log file: {log_filename}")
        return await _process_files(file_paths, login_url, username, password,
                                    supplier_override, dry_run, stop_event)
    finally:
        logger.end_run_log()


async def _process_files(file_paths: List[str], login_url: str, username: str, password: str,
                         supplier_override: Optional[str], dry_run: bool,
                         stop_event: Optional[threading.Event]) -> int:
    files_processed = 0

    logger.info("=" * 65)
    logger.info("OSPOS Item Update Automation Started"
                + (" - PREVIEW ONLY, nothing will be saved" if dry_run else ""))
    logger.info("=" * 65)

    if not file_paths:
        logger.error("No Excel files selected!")
        return 0

    logger.info(f"{len(file_paths)} Excel file(s) to process")
    logger.info(f"Login URL: {login_url}")

    # One browser session is shared by all files (logged in once). The supplier is set per file.
    automation = OSPOSAutomation(supplier_name=Config.DEFAULT_SUPPLIER, login_url=login_url,
                                 dry_run=dry_run, stop_event=stop_event)
    try:
        for file_path in file_paths:
            if stop_event is not None and stop_event.is_set():
                logger.warning("Stop requested - remaining files skipped")
                break

            file_name = os.path.basename(file_path)
            supplier_name = supplier_override or get_supplier_name(file_name)

            logger.info(f"Processing file: {file_name}")
            logger.info(f"Supplier: {supplier_name}")

            try:
                excel_processor = ExcelProcessor(file_path)
                is_valid, _ = excel_processor.check_price_consistency()

                if not is_valid:
                    logger.error(f"Price validation failed for {file_name}")
                    logger.error("Please check with supplier on the price mismatch for 'Price' and 'Unit Price'")
                    continue

                automation.supplier_name = supplier_name
                await automation.ensure_session(username, password)
                summaries = await automation.process_excel_file(file_path)

                if summaries:
                    base_filename = os.path.splitext(file_name)[0]
                    report_path = OSPOSAutomation.generate_detailed_report(summaries, base_filename, preview=dry_run)
                    if report_path:
                        logger.info(f"Detailed report saved: {report_path}")

                if automation.stopped:
                    logger.warning(f"Stopped part-way through: {file_name}")
                    break

                files_processed += 1
                logger.info(f"Successfully processed: {file_name}")

            except ExcelValidationError as e:
                logger.error(f"Excel validation error for {file_name}: {e}")
            except LoginError as e:
                # Same login is used for every file, so there's no point trying the rest
                logger.error(f"Login error: {e}")
                logger.error("Remaining files skipped - check the username, password and URL")
                break
            except Exception as e:
                if isinstance(e, OSPOSException):
                    logger.error(f"OSPOS automation error for {file_name}: {e}")
                else:
                    logger.error(f"Unexpected error processing {file_name}: {e}")
                    import traceback
                    logger.error(traceback.format_exc())
                # Start the next file with a fresh browser in case this one is in a bad state
                await automation.close_browser()
    finally:
        await automation.close_browser()  # always close, even after an error

    logger.info("=" * 65)
    if files_processed > 0:
        logger.info(f"FINISHED PROCESSING - {files_processed} file(s) completed")
    else:
        logger.error("Zero files processed successfully!")
    logger.info("=" * 65)
    return files_processed


# ==================== UI ====================
class QueueLogHandler(logging.Handler):
    """Logging handler that pushes formatted records into a queue for the UI."""

    def __init__(self, log_queue: "queue.Queue[Tuple[str, str]]"):
        super().__init__()
        self.log_queue = log_queue
        self.setFormatter(logging.Formatter('%(asctime)s - %(message)s', '%H:%M:%S'))

    def emit(self, record: logging.LogRecord) -> None:
        self.log_queue.put((record.levelname, self.format(record)))


class AppUI:
    """Tkinter window: choose URL, login, supplier and files, then run the update."""

    CUSTOM_URL_OPTION = "Custom..."
    AUTO_SUPPLIER_OPTION = "Auto-detect from file name"

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("OSPOS Item Update")
        self.root.minsize(720, 700)
        self.worker: Optional[threading.Thread] = None
        self.stop_event = threading.Event()
        self.settings = load_settings()

        self.log_queue: "queue.Queue[Tuple[str, str]]" = queue.Queue()
        logging.getLogger().addHandler(QueueLogHandler(self.log_queue))

        self._build_widgets()
        self.last_url = self.url_var.get()  # restored if the custom URL popup is cancelled
        self._refresh_files()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(100, self._poll_log_queue)

    # ── Layout ─────────────────────────────────────────────────────────────

    def _build_widgets(self) -> None:
        s = self.settings
        self.lockable_widgets: List[tk.Widget] = []  # disabled while a run is in progress

        # ---- Settings ----
        form = ttk.LabelFrame(self.root, text="Settings", padding=10)
        form.pack(fill="x", padx=10, pady=(10, 5))
        form.columnconfigure(1, weight=1)

        # Login URL (built-in options + custom URLs saved from earlier sessions)
        ttk.Label(form, text="Login URL:").grid(row=0, column=0, sticky="w", pady=4)
        self.custom_urls: List[str] = [
            u for u in s.get("custom_urls", []) if u not in Config.LOGIN_URL_OPTIONS
        ]
        url_values = Config.LOGIN_URL_OPTIONS + self.custom_urls
        saved_url = s.get("login_url")
        self.url_var = tk.StringVar(value=saved_url if saved_url in url_values else url_values[0])
        self.url_combo = ttk.Combobox(
            form, textvariable=self.url_var, state="readonly",
            values=url_values + [self.CUSTOM_URL_OPTION],
        )
        self.url_combo.grid(row=0, column=1, sticky="ew", pady=4)
        self.url_combo.bind("<<ComboboxSelected>>", self._on_url_selected)

        # Username
        ttk.Label(form, text="Username:").grid(row=1, column=0, sticky="w", pady=4)
        self.username_var = tk.StringVar(value=s.get("username", ""))
        username_entry = ttk.Entry(form, textvariable=self.username_var)
        username_entry.grid(row=1, column=1, sticky="ew", pady=4)

        # Password + remember
        ttk.Label(form, text="Password:").grid(row=2, column=0, sticky="w", pady=4)
        pw_frame = ttk.Frame(form)
        pw_frame.grid(row=2, column=1, sticky="ew", pady=4)
        pw_frame.columnconfigure(0, weight=1)
        self.password_var = tk.StringVar(value=s.get("password", ""))
        password_entry = ttk.Entry(pw_frame, textvariable=self.password_var, show="*")
        password_entry.grid(row=0, column=0, sticky="ew")
        self.remember_var = tk.BooleanVar(value=bool(s.get("remember_password", False)))
        remember_check = ttk.Checkbutton(pw_frame, text="Remember password", variable=self.remember_var)
        remember_check.grid(row=0, column=1, padx=(8, 0))

        # Supplier (editable so a supplier not in the list can be typed in)
        ttk.Label(form, text="Supplier:").grid(row=3, column=0, sticky="w", pady=4)
        suppliers = sorted(set(SUPPLIER_MAP.values()) | {Config.DEFAULT_SUPPLIER})
        self.supplier_var = tk.StringVar(value=s.get("supplier") or self.AUTO_SUPPLIER_OPTION)
        self.supplier_combo = ttk.Combobox(
            form, textvariable=self.supplier_var,
            values=[self.AUTO_SUPPLIER_OPTION] + suppliers,
        )
        self.supplier_combo.grid(row=3, column=1, sticky="ew", pady=4)

        # Preview mode
        self.preview_var = tk.BooleanVar(value=bool(s.get("preview", False)))
        preview_check = ttk.Checkbutton(
            form, variable=self.preview_var,
            text="Preview only - show what would change in a report, don't save anything to OSPOS",
        )
        preview_check.grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 0))

        # ---- Excel files ----
        files = ttk.LabelFrame(self.root, text="Excel files to process", padding=10)
        files.pack(fill="x", padx=10, pady=5)
        files.columnconfigure(0, weight=1)

        saved_folder = s.get("folder") or ""
        self.folder_var = tk.StringVar(value=saved_folder if os.path.isdir(saved_folder) else os.getcwd())

        top = ttk.Frame(files)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        ttk.Label(top, textvariable=self.folder_var, foreground="gray").grid(row=0, column=0, sticky="w")
        change_folder_btn = ttk.Button(top, text="Change folder...", command=self._on_change_folder)
        change_folder_btn.grid(row=0, column=1, padx=(8, 0))
        refresh_btn = ttk.Button(top, text="Refresh", command=self._refresh_files)
        refresh_btn.grid(row=0, column=2, padx=(4, 0))

        list_frame = ttk.Frame(files)
        list_frame.grid(row=1, column=0, sticky="ew", pady=5)
        list_frame.columnconfigure(0, weight=1)
        self.file_list = tk.Listbox(list_frame, selectmode="multiple", height=6, exportselection=False)
        self.file_list.grid(row=0, column=0, sticky="ew")
        file_scroll = ttk.Scrollbar(list_frame, orient="vertical", command=self.file_list.yview)
        file_scroll.grid(row=0, column=1, sticky="ns")
        self.file_list.config(yscrollcommand=file_scroll.set)

        select_btns = ttk.Frame(files)
        select_btns.grid(row=2, column=0, sticky="w")
        select_all_btn = ttk.Button(select_btns, text="Select all",
                                    command=lambda: self.file_list.select_set(0, "end"))
        select_all_btn.pack(side="left")
        select_none_btn = ttk.Button(select_btns, text="Select none",
                                     command=lambda: self.file_list.select_clear(0, "end"))
        select_none_btn.pack(side="left", padx=(4, 0))

        self.lockable_widgets += [
            username_entry, password_entry, remember_check, self.supplier_combo, preview_check,
            change_folder_btn, refresh_btn, select_all_btn, select_none_btn, self.file_list,
        ]

        # ---- Start / Stop ----
        actions = ttk.Frame(self.root)
        actions.pack(pady=5)
        self.start_button = ttk.Button(actions, text="Start Update", command=self._on_start)
        self.start_button.pack(side="left", padx=5)
        self.stop_button = ttk.Button(actions, text="Stop", command=self._on_stop, state="disabled")
        self.stop_button.pack(side="left", padx=5)

        # ---- Log ----
        log_frame = ttk.LabelFrame(self.root, text="Log", padding=5)
        log_frame.pack(fill="both", expand=True, padx=10, pady=(5, 10))
        self.log_text = scrolledtext.ScrolledText(log_frame, state="disabled", height=16, wrap="word")
        self.log_text.pack(fill="both", expand=True)
        self.log_text.tag_config("ERROR", foreground="red")
        self.log_text.tag_config("WARNING", foreground="darkorange")

    # ── Files ──────────────────────────────────────────────────────────────

    def _refresh_files(self) -> None:
        self.file_names = list_excel_files(self.folder_var.get())
        self.file_list.delete(0, "end")
        for name in self.file_names:
            self.file_list.insert("end", name)
        self.file_list.select_set(0, "end")

    def _on_change_folder(self) -> None:
        folder = filedialog.askdirectory(initialdir=self.folder_var.get(), parent=self.root)
        if folder:
            self.folder_var.set(os.path.normpath(folder))
            self._refresh_files()

    def _selected_file_paths(self) -> List[str]:
        folder = self.folder_var.get()
        return [os.path.join(folder, self.file_names[i]) for i in self.file_list.curselection()]

    # ── Event handlers ─────────────────────────────────────────────────────

    def _on_url_selected(self, _event=None) -> None:
        """Open a popup to enter a custom URL when 'Custom...' is selected."""
        if self.url_var.get() != self.CUSTOM_URL_OPTION:
            self.last_url = self.url_var.get()
            return

        url = simpledialog.askstring(
            "Custom Login URL",
            "Enter the OSPOS login URL:",
            initialvalue="http://",
            parent=self.root,
        )
        url = (url or "").strip()
        if not url or url.lower() in ("http://", "https://"):
            self.url_var.set(self.last_url)  # cancelled or empty: revert
            return

        if not url.lower().startswith(("http://", "https://")):
            url = "http://" + url

        # Add the custom URL to the dropdown (just above 'Custom...') and select it
        values = list(self.url_combo["values"])
        if url not in values:
            values.insert(len(values) - 1, url)
            self.url_combo.config(values=values)
            self.custom_urls.append(url)
        self.url_var.set(url)
        self.last_url = url

    def _get_supplier_override(self) -> Optional[str]:
        supplier = self.supplier_var.get().strip()
        if not supplier or supplier == self.AUTO_SUPPLIER_OPTION:
            return None
        return supplier

    def _save_settings(self) -> None:
        remember = self.remember_var.get()
        save_settings({
            "login_url": self.url_var.get() if self.url_var.get() != self.CUSTOM_URL_OPTION else self.last_url,
            "custom_urls": self.custom_urls,
            "username": self.username_var.get().strip(),
            "remember_password": remember,
            "password": self.password_var.get() if remember else "",
            "supplier": self.supplier_var.get().strip(),
            "folder": self.folder_var.get(),
            "preview": self.preview_var.get(),
        })

    def _on_start(self) -> None:
        login_url = self.url_var.get()
        username = self.username_var.get().strip()
        password = self.password_var.get()
        file_paths = self._selected_file_paths()
        dry_run = self.preview_var.get()
        supplier = self._get_supplier_override()

        if login_url == self.CUSTOM_URL_OPTION:
            messagebox.showerror("Missing URL", "Please choose or enter a login URL.")
            return
        if not username or not password:
            messagebox.showerror("Missing login", "Please enter the OSPOS username and password.")
            return
        if not file_paths:
            messagebox.showerror("No files", "Please select at least one Excel file.")
            return

        if not dry_run:
            names = "\n".join(f"  - {os.path.basename(p)}" for p in file_paths)
            ok = messagebox.askyesno(
                "Confirm update",
                f"This will update OSPOS at:\n  {login_url}\n\n"
                f"Supplier: {supplier or self.AUTO_SUPPLIER_OPTION}\n\n"
                f"Files ({len(file_paths)}):\n{names}\n\nContinue?",
                parent=self.root,
            )
            if not ok:
                return

        self._save_settings()
        self.stop_event.clear()
        self._set_running(True)
        self.worker = threading.Thread(
            target=self._run_automation,
            args=(file_paths, login_url, username, password, supplier, dry_run),
            daemon=True,
        )
        self.worker.start()

    def _run_automation(self, file_paths: List[str], login_url: str, username: str, password: str,
                        supplier: Optional[str], dry_run: bool) -> None:
        processed = 0
        try:
            processed = asyncio.run(main(
                file_paths=file_paths, login_url=login_url, username=username, password=password,
                supplier_override=supplier, dry_run=dry_run, stop_event=self.stop_event,
            ))
        except Exception as e:
            logger.error(f"Unexpected error: {e}")
        finally:
            self.root.after(0, self._on_finished, processed, len(file_paths), dry_run)

    def _on_finished(self, processed: int, total: int, dry_run: bool) -> None:
        self._set_running(False)
        stopped = self.stop_event.is_set()
        title = "Preview finished" if dry_run else "Update finished"
        if stopped:
            title = "Stopped"
        report_word = "preview report" if dry_run else "report"
        message = (
            f"{processed} of {total} file(s) processed"
            + (" before stopping." if stopped else ".")
            + f"\n\nThe {report_word} is in the 'reports' folder; check the log for any errors."
        )
        if processed < total and not stopped:
            messagebox.showwarning(title, message, parent=self.root)
        else:
            messagebox.showinfo(title, message, parent=self.root)

    def _on_stop(self) -> None:
        self.stop_event.set()
        self.stop_button.config(state="disabled", text="Stopping...")
        logger.warning("Stop requested - will stop after the current item")

    def _on_close(self) -> None:
        if self.worker is not None and self.worker.is_alive():
            if not messagebox.askyesno(
                "Update running",
                "An update is still running. Stop it and close the window?\n"
                "(The item being saved right now may not finish.)",
                parent=self.root,
            ):
                return
            self.stop_event.set()
        self._save_settings()
        self.root.destroy()

    def _set_running(self, running: bool) -> None:
        state = "disabled" if running else "normal"
        for widget in self.lockable_widgets:
            widget.config(state=state)
        self.url_combo.config(state="disabled" if running else "readonly")
        self.start_button.config(state=state, text="Running..." if running else "Start Update")
        self.stop_button.config(state="normal" if running else "disabled", text="Stop")

    def _poll_log_queue(self) -> None:
        """Move queued log lines into the text widget (runs on the UI thread)."""
        while not self.log_queue.empty():
            level, message = self.log_queue.get_nowait()
            self.log_text.config(state="normal")
            self.log_text.insert("end", message + "\n", level)
            self.log_text.see("end")
            self.log_text.config(state="disabled")
        self.root.after(100, self._poll_log_queue)


def run_ui() -> None:
    root = tk.Tk()
    AppUI(root)
    root.after(200, _close_splash)
    root.mainloop()


def _close_splash() -> None:
    """Close the exe's start-up splash screen (only exists in an exe built with --splash)."""
    try:
        import pyi_splash  # type: ignore
        pyi_splash.close()
    except Exception:
        pass


if __name__ == "__main__":
    run_ui()
