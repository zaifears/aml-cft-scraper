#!/usr/bin/env python3
import os
import re
import time
import openpyxl
from datetime import datetime, timezone
from urllib.parse import urlparse
from playwright.sync_api import sync_playwright, ViewportSize, TimeoutError as PlaywrightTimeoutError

# GUI Imports
import tkinter as tk
from tkinter import messagebox, ttk

# ==============================================================================
# CONFIGURATION
# ==============================================================================
EDGE_USER_DATA_DIR = os.path.abspath("./edge_automation_profile")
EXCEL_FILE = "bkash_pgw_tracker.xlsx"
SCREENSHOT_DIR = "./screenshots"

VIEWPORT: ViewportSize = {"width": 1920, "height": 1080}
NAV_TIMEOUT_MS = 15000
LOCATOR_TIMEOUT_MS = 4000

DEFAULT_UID = "1032092353"

BKASH_PATTERN = re.compile(r"b\-?kash|বিকাশ", re.IGNORECASE)
PHONE_REGEX = re.compile(r"(?<!\d)01[3-9]\d{8}(?!\d)")
PHONE_CANDIDATE_REGEX = re.compile(
    r"(?<!\d)(?:\+?880[\s\-()]*|0)?1[3-9](?:[\s\-()]*\d){8}(?!\d)"
)
PAYMENT_CTA_PATTERN = re.compile(
    r"pay(?:\s+(?:৳|tk\.?|bdt)\s*[\d,.]+)?\s+via\s+(?:b\-?kash|বিকাশ)",
    re.IGNORECASE,
)
VERIFIED_PATTERN = re.compile(r"\bverified\b|verification\s+(?:successful|complete)|যাচাই.*(?:সফল|হয়েছে)", re.IGNORECASE)
BENGALI_DIGIT_TRANSLATION = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")
OFFICIAL_BKASH_DOMAINS = (
    "checkout.pay.bkash.com",
    "shop.bkash.com",
    "payment.bkash.com",
    "acs.bkash.com",
)
CODMSHOP_HOSTS = {"codmshopbd.com", "www.codmshopbd.com"}
CODMSHOP_PRODUCT_PATH = "/ff-diamond-top-up/"
MANUAL_PAYMENT_INSTRUCTION_PATTERN = re.compile(
    r"(?:send[\s\-]*money|cash[\s\-]*out|copy\s*(?:number|account)|"
    r"merchant\s*(?:number|account)|personal\s*(?:number|account)|"
    r"সেন্ড[\s\-]*মানি|ক্যাশ[\s\-]*আউট|বিকাশ\s*নাম্বারে|"
    r"নাম্বারে\s*টাকা\s*(?:সেন্ড|পাঠান)|পেমেন্ট\s*নির্দেশনা|"
    r"b\-?kash[\s\S]{0,80}(?:number|নাম্বার))",
    re.IGNORECASE,
)

OVERLAY_CLOSE_SELECTORS = [
    "button[class*='close']", ".modal-close", "[aria-label='Close']", 
    ".fa-times", ".btn-close", ".popup-close", ".close-btn", "i.close"
]
OVERLAY_CLOSE_TEXTS = [
    r"^x$", r"close", r"dismiss", r"এখন নয়", r"cancel", r"✕"
]

def is_dummy_number(phone: str) -> bool:
    dummy_patterns = [
        r"^01[3-9]00000000$", 
        r"^01310000000$",     
        r"^01910000001$",     
        r"^01711111111$",
        r"^01811111111$",
        r"^01[3-9]12345678$"
    ]
    return any(re.match(p, phone) for p in dummy_patterns)

# ==============================================================================
# EXCEL SETUP & LOGGING
# ==============================================================================
def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Scrape Results"
        ws.append(["Website Name", "Number Found", "Type", "Comment"])
        wb.save(EXCEL_FILE)

def log_to_excel(site_url: str, phone_number: str = "N/A", trx_type: str = "N/A", comment: str = "New"):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    assert ws is not None
    
    if phone_number != "N/A":
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] == site_url and row[1] == phone_number:
                print(f"  [EXCEL LOG] {site_url} | {phone_number} | Already logged — skipped duplicate.")
                wb.close()
                return
                
    ws.append([site_url, phone_number, trx_type, comment])
    wb.save(EXCEL_FILE)
    print(f"  [EXCEL LOG] {site_url} | {phone_number} | {comment}")

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================
def sanitize_filename(url: str) -> str:
    netloc = urlparse(url).netloc or "site"
    return re.sub(r"[^\w\-]", "_", netloc)[:30]

def dismiss_popups(page):
    for selector in OVERLAY_CLOSE_SELECTORS:
        try:
            btn = page.locator(selector).first
            if btn.is_visible(timeout=800):
                btn.click(timeout=800)
                page.wait_for_timeout(300)
        except Exception:
            pass
    for pattern in OVERLAY_CLOSE_TEXTS:
        try:
            btn = page.get_by_text(re.compile(pattern, re.IGNORECASE)).first
            if btn.is_visible(timeout=800):
                btn.click(timeout=800)
                page.wait_for_timeout(300)
        except Exception:
            pass

def detect_transaction_type(text: str) -> str:
    # Use RegEx to catch missing spaces, hyphens, and Bengali spelling variations
    if re.search(r"send[\s\-]*money|personal|পার্সোনাল|সেন্ড[\s\-]*মানি", text, re.IGNORECASE):
        return "Send Money"
    elif re.search(r"cash[\s\-]*out|agent|এজেন্ট|ক্যাশ[\s\-]*আউট", text, re.IGNORECASE):
        return "Cash Out"
    elif re.search(r"payment|merchant|মার্চেন্ট|পেমেন্ট", text, re.IGNORECASE):
        return "Payment"
    return "Unknown"

def normalize_phone_number(value: str):
    """Return a Bangladesh mobile number in 01XXXXXXXXX form, if valid."""
    digits = re.sub(r"\D", "", value.translate(BENGALI_DIGIT_TRANSLATION))
    if digits.startswith("880") and len(digits) == 13:
        digits = "0" + digits[3:]
    elif digits.startswith("1") and len(digits) == 10:
        digits = "0" + digits
    return digits if PHONE_REGEX.fullmatch(digits) else None

def extract_phone_numbers(text: str) -> set[str]:
    normalized_text = text.translate(BENGALI_DIGIT_TRANSLATION)
    numbers = set()
    for candidate in PHONE_CANDIDATE_REGEX.findall(normalized_text):
        number = normalize_phone_number(candidate)
        if number:
            numbers.add(number)
    return numbers

def extract_manual_payment_phone_numbers(text: str) -> set[str]:
    """Return only numbers located beside an actual manual-payment instruction."""
    normalized_text = text.translate(BENGALI_DIGIT_TRANSLATION)
    numbers = set()
    for match in PHONE_CANDIDATE_REGEX.finditer(normalized_text):
        number = normalize_phone_number(match.group())
        if not number:
            continue
        nearby_text = normalized_text[max(0, match.start() - 250):match.end() + 250]
        if MANUAL_PAYMENT_INSTRUCTION_PATTERN.search(nearby_text):
            numbers.add(number)
    return numbers

def is_codmshop_url(value: str) -> bool:
    return (urlparse(value).hostname or "").lower() in CODMSHOP_HOSTS

def ensure_codmshop_product_page(page) -> bool:
    """Codmshop's home-card anchor is zero-size; use its stable product route."""
    current = urlparse(page.url)
    if not is_codmshop_url(page.url):
        return False
    if current.path.rstrip("/") == CODMSHOP_PRODUCT_PATH.rstrip("/"):
        return True

    product_url = f"{current.scheme}://{current.netloc}{CODMSHOP_PRODUCT_PATH}"
    response = page.goto(product_url, timeout=NAV_TIMEOUT_MS, wait_until="domcontentloaded")
    if response and response.status >= 400:
        return False
    try:
        page.wait_for_load_state("networkidle", timeout=8000)
    except PlaywrightTimeoutError:
        pass
    return urlparse(page.url).path.rstrip("/") == CODMSHOP_PRODUCT_PATH.rstrip("/")

def select_codmshop_package(page) -> bool:
    """Use Codmshop's recorded package control and prove its hidden radio changed."""
    try:
        package = page.get_by_text("Diamonds 19৳").first
        if package.is_visible(timeout=3000):
            package.click()
            page.wait_for_timeout(300)
            if page.locator("input[name='selected_product_id']:checked").count() > 0:
                return True
    except Exception:
        pass

    try:
        card = page.locator("div.clickable-card[data-product-id]").first
        if is_locator_actionable(card):
            card.click(force=True)
            page.wait_for_timeout(300)
            return page.locator("input[name='selected_product_id']:checked").count() > 0
    except Exception:
        pass
    return False

def extract_codmshop_payment_numbers(page) -> set[str]:
    """Read Codmshop's revealed payment panel, never its footer/support number."""
    try:
        details = page.locator("#payment-details").first
        number = page.locator("#payment-number").first
        if details.is_visible(timeout=500) and number.is_visible(timeout=500):
            return extract_phone_numbers(number.inner_text())
    except Exception:
        pass
    return set()

def is_locator_actionable(locator) -> bool:
    """Check actual browser state, including common CSS/ARIA disabled states."""
    try:
        if not locator.is_visible(timeout=300):
            return False
            
        # .is_enabled() throws errors on non-form elements (like div or label). 
        # Catch it gracefully and proceed to CSS checks.
        try:
            if not locator.is_enabled(timeout=300):
                return False
        except Exception:
            pass
            
        classes = (locator.get_attribute("class") or "").lower()
        aria_disabled = (locator.get_attribute("aria-disabled") or "").lower()
        disabled = locator.get_attribute("disabled")
        return (
            disabled is None
            and aria_disabled != "true"
            and "cursor-not-allowed" not in classes
            and "pointer-events-none" not in classes
            and "opacity-50" not in classes
        )
    except Exception:
        return False

def first_actionable(locator, limit: int = 8):
    try:
        for index in range(min(locator.count(), limit)):
            candidate = locator.nth(index)
            if is_locator_actionable(candidate):
                return candidate
    except Exception:
        pass
    return None

def find_bkash_payment_control(page):
    """Find an interactive bKash method control, not arbitrary page text."""
    for role in ("radio", "button", "img"):
        control = first_actionable(page.get_by_role(role, name=BKASH_PATTERN))
        if control:
            # If it's an image, try to click its parent wrapper to ensure the click registers
            if role == "img":
                try:
                    parent = control.locator("xpath=..")
                    if is_locator_actionable(parent):
                        return parent
                except Exception:
                    pass
            return control

    # Added img[alt*='bkash'] to support image-only buttons
    controls = page.locator("label, button, div.cursor-pointer, [role='radio'], [role='button'], .payment-method").filter(has_text=BKASH_PATTERN)
    control = first_actionable(controls)
    if control:
        return control
        
    # Fallback to pure image locators without requiring surrounding text
    image_controls = page.locator("img[alt*='bkash' i], img[src*='bkash' i]")
    control = first_actionable(image_controls)
    if control:
        return control

    # Some sites expose only a text node inside the clickable payment card.
    text_node = page.get_by_text(re.compile(r"^\s*(?:b\-?kash|বিকাশ)\s*$", re.IGNORECASE)).first
    try:
        if text_node.is_visible(timeout=300):
            ancestor = text_node.locator(
                "xpath=ancestor-or-self::*[self::button or self::label or @role='radio' or @role='button'][1]"
            )
            return ancestor if is_locator_actionable(ancestor) else text_node
    except Exception:
        pass
    return None

def find_enabled_bkash_payment_cta(page):
    """Find the final Pay/Checkout button."""
    # Priority 1: Explicit 'Pay via bKash' buttons
    for role in ("button", "link"):
        cta = first_actionable(page.get_by_role(role, name=PAYMENT_CTA_PATTERN))
        if cta:
            return cta
    ctas = page.locator("button, a, [role='button']").filter(has_text=PAYMENT_CTA_PATTERN)
    cta = first_actionable(ctas)
    if cta:
        return cta
        
    # Priority 2: Standard checkout buttons
    PRIORITY_ORDER_SELECTORS = [
        "button:has-text('Buy Now')", "a:has-text('Buy Now')",
        "button:has-text('Pay ৳')", "button:has-text('Pay via')", "button:has-text('Pay')", "a:has-text('Pay')",
        "button:has-text('Order')", "button:has-text('Checkout')", "button:has-text('Continue')", 
        "button:has-text('Proceed')", "button:has-text('অর্ডার')", "button:has-text('ক্রয়')",
        "button:has-text('Buy')"
    ]
    
    for sel in PRIORITY_ORDER_SELECTORS:
        ctas = page.locator(sel)
        for i in range(ctas.count()):
            cta = ctas.nth(i)
            if is_locator_actionable(cta):
                try:
                    # CRITICAL: Prevent clicking expanding accordions by limiting button text length
                    if len(cta.inner_text().strip()) < 40:
                        return cta
                except Exception:
                    pass
                    
    return None

def wait_for_enabled_bkash_payment_cta(page, timeout_ms: int = 20000):
    deadline = time.monotonic() + (timeout_ms / 1000)
    while time.monotonic() < deadline:
        cta = find_enabled_bkash_payment_cta(page)
        if cta:
            return cta
        page.wait_for_timeout(250)
    return None

def verification_or_payment_ready(page) -> bool:
    try:
        if page.get_by_text(VERIFIED_PATTERN).first.is_visible(timeout=300):
            return True
    except Exception:
        pass
    return find_enabled_bkash_payment_cta(page) is not None

def wait_for_verification_or_payment_ready(page, timeout_ms: int = 20000) -> bool:
    deadline = time.monotonic() + (timeout_ms / 1000)
    while time.monotonic() < deadline:
        if verification_or_payment_ready(page):
            return True
        page.wait_for_timeout(250)
    return False

def has_explicit_payment_instructions(page) -> bool:
    """Require both a number and nearby manual-payment wording.

    This deliberately ignores unrelated footer/support numbers that appear on
    many product pages.
    """
    try:
        text = page.inner_text("body", timeout=1000)
    except Exception:
        return False
    return bool(extract_manual_payment_phone_numbers(text))

def wait_for_checkout_page(context, source_page, source_url: str, pages_before, timeout_ms: int = 20000):
    """Return the page that actually contains checkout, including a popup/new tab."""
    deadline = time.monotonic() + (timeout_ms / 1000)
    while time.monotonic() < deadline:
        new_pages = [candidate for candidate in context.pages if candidate not in pages_before and not candidate.is_closed()]
        if new_pages:
            checkout_page = new_pages[-1]
            # A popup is often created as about:blank before its gateway URL is
            # assigned.  It is not a confirmed handoff until that navigation starts.
            if checkout_page.url not in ("", "about:blank") or has_explicit_payment_instructions(checkout_page):
                try:
                    checkout_page.wait_for_load_state("domcontentloaded", timeout=5000)
                except Exception:
                    pass
                return checkout_page
        if source_page.url != source_url or has_explicit_payment_instructions(source_page):
            return source_page
        source_page.wait_for_timeout(250)
    return None

def collect_checkout_text(page) -> str:
    """Collect visible text and form values from the checkout page and its frames."""
    fragments = []
    for frame in page.frames:
        try:
            fragments.append(frame.locator("body").inner_text(timeout=1500))
        except Exception:
            pass
        try:
            values = frame.locator("input, textarea").evaluate_all(
                "nodes => nodes.map(node => node.value || '').filter(Boolean).join('\\n')"
            )
            if values:
                fragments.append(values)
        except Exception:
            pass
    return "\n".join(fragments)

def is_official_bkash_gateway(page_url: str) -> bool:
    host = (urlparse(page_url).hostname or "").lower()
    return any(host == domain or host.endswith("." + domain) for domain in OFFICIAL_BKASH_DOMAINS)

# ==============================================================================
# CORE SCRAPER
# ==============================================================================
def process_website(context, url: str):
    print(f"\n==================================================")
    print(f"Processing Target: {url}")
    print(f"==================================================")
    
    os.makedirs(SCREENSHOT_DIR, exist_ok=True)
    
    # In-Memory Screenshot Storage
    shot_homepage = None
    shot_pgw = None
    shot_number = None
    
    # A persistent browser profile can restore unrelated tabs.  Always give each
    # target its own page so a payment popup can be identified reliably later.
    page = context.new_page()

    try:
        print("[Step 1] Navigating to target product page...")
        response = page.goto(url, timeout=NAV_TIMEOUT_MS, wait_until="domcontentloaded")
        if response and response.status >= 400:
            print(f"  [ERROR] HTTP {response.status}.")
            log_to_excel(url, comment="Website not accessible (HTTP Error)")
            return

        # Rely on domcontentloaded (already in goto) and allow a brief window for React hydration
        page.wait_for_timeout(1000)
        dismiss_popups(page)

        # Codmshop's homepage card uses a zero-size stretched-link.  It is not
        # considered visible by Playwright, even though the recorded click works
        # interactively, so take its stable in-site product route instead.
        site_is_codmshop = is_codmshop_url(url) or is_codmshop_url(page.url)
        if site_is_codmshop:
            print("  [Step 1.5] Opening Codmshop UID Top Up product page...")
            if not ensure_codmshop_product_page(page):
                print("  [ERROR] Codmshop UID Top Up product page could not be opened.")
                log_to_excel(url, comment="Codmshop product page not accessible")
                return
            dismiss_popups(page)
            print(f"  [OK] Codmshop product page opened: {page.url}")

        # 📸 SCREENSHOT 1: Homepage / Product Page
        shot_homepage = page.screenshot()

        # Step 2: Multi-layer Product Selection using strict patterns
        print("[Step 2] Selecting product category...")
        PRODUCT_LINK_PATTERNS = [] if site_is_codmshop else [
            re.compile(r"Uid Topup.*BD SERVER", re.IGNORECASE),
            re.compile(r"View.*UID.*Top\s*Up", re.IGNORECASE),
            re.compile(r"Free\s*Fire.*Event", re.IGNORECASE),         # Catches "Free Fire TOP-UP: FF Event"
            re.compile(r"Free\s*Fire.*Diamond", re.IGNORECASE),       # Catches "Free Fire Diamond BD Free"
            re.compile(r"Free\s*Fire.*BD", re.IGNORECASE),
            re.compile(r"Free\s*Fire.*Top\s*Up", re.IGNORECASE),
            re.compile(r"UID Topup", re.IGNORECASE),
            re.compile(r"Free Fire", re.IGNORECASE)
        ]
        
        old_url = page.url
        category_clicked = site_is_codmshop
        if site_is_codmshop:
            print("  [OK] Using Codmshop UID Top Up product route.")
        
        for pattern in PRODUCT_LINK_PATTERNS:
            try:
                # Target explicit links, buttons, and clickable cards
                link_locators = [
                    page.get_by_role("link", name=pattern),
                    page.locator("a, button, div.cursor-pointer").filter(has_text=pattern)
                ]
                
                for loc in link_locators:
                    game_link = first_actionable(loc)
                    if game_link:
                        # Prevent clicking massive layout blocks by checking text length
                        if len(game_link.inner_text().strip()) < 150:
                            game_link.click(force=True)
                            page.wait_for_timeout(1000)
                            
                            if page.url != old_url:
                                print(f"  [OK] Navigated to product category via: {pattern.pattern}")
                                category_clicked = True
                                break
                            elif page.locator("[placeholder*='ID' i], [name*='uid' i], [aria-label*='player' i]").count() > 0:
                                # Confirm it's a valid single-page app by checking if UID input exists
                                print(f"  [INFO] Clicked category via: {pattern.pattern} (single-page flow confirmed)")
                                category_clicked = True
                                break
                if category_clicked:
                    break
            except Exception:
                continue

        if not category_clicked:
            print("  [WARN] Product category link not found or URL did not change. Proceeding anyway in case we are already on the product page.")

        print("  [Step 2.1] Selecting specific package...")
        package_clicked = False

        if site_is_codmshop:
            package_clicked = select_codmshop_package(page)
            if package_clicked:
                print("  [OK] Codmshop package selected and radio state confirmed.")
        
        # Dynamic Wait: Force script to wait until the grid is actually attached (up to 10s)
        if not site_is_codmshop:
            try:
                page.wait_for_selector(".h-5.w-5.rounded-full, .flex.h-full.items-center, div.cursor-pointer", state="attached", timeout=10000)
                page.wait_for_timeout(500) # Quick breather for React listeners to attach
            except Exception:
                pass
        
        # Priority 1: Exact Tailwind classes from Codegen for the package radio selection circles
        for sel in ([] if package_clicked else [".h-5.w-5.rounded-full", ".flex.h-full.items-center", "input[type='radio']"]):
            try:
                pkg_btns = page.locator(sel)
                # Wait up to 5 seconds for the specific element
                if pkg_btns.first.is_visible(timeout=5000):
                    for i in range(min(pkg_btns.count(), 12)):
                        btn = pkg_btns.nth(i)
                        if btn.is_visible():
                            btn.click(force=True)
                            page.wait_for_timeout(500)
                            print(f"  [OK] Selected package via structural selector: {sel}")
                            package_clicked = True
                            break
            except Exception:
                continue
            if package_clicked:
                break

        # Priority 2: Clickable package cards, heavily expanded to support labels and generic wrappers
        if not package_clicked:
            try:
                # Catch standard WooCommerce labels, list items, and varied grid items
                pkg_cards = page.locator(
                    "label, button, li, div.cursor-pointer, div.border.rounded-md, div[class*='package'], div[class*='item'], div.rounded"
                ).filter(has_text=re.compile(r"৳|Tk\.?|BDT|Diamonds?", re.IGNORECASE))
                
                if pkg_cards.first.is_visible(timeout=4000):
                    for i in range(min(pkg_cards.count(), 20)):
                        card = pkg_cards.nth(i)
                        if card.is_visible():
                            card_text = card.inner_text().lower()
                            # Prevent clicking giant layout wrappers or description accordions
                            if len(card_text.strip()) < 100 and "details" not in card_text and "description" not in card_text and "uid" not in card_text:
                                card.click(force=True)
                                page.wait_for_timeout(500)
                                print("  [OK] Selected package via comprehensive price/card selector.")
                                package_clicked = True
                                break
            except Exception:
                pass

        # Priority 3: Direct text click using flexible Regular Expressions
        if not package_clicked:
            PACKAGE_TEXT_PATTERNS = [
                r"\d+\s*Diamonds?",           # Matches e.g. "25 Diamonds"
                r"Diamonds?\s*৳?\s*\d+",      # Matches e.g. "Diamonds৳80"
                r"Weekly", r"Monthly", r"Level\s*Up"
            ]
            for text_pat in PACKAGE_TEXT_PATTERNS:
                try:
                    pkg_btn = page.get_by_text(re.compile(text_pat, re.IGNORECASE)).first
                    if pkg_btn.is_visible(timeout=1500):
                        if len(pkg_btn.inner_text().strip()) < 100:
                            pkg_btn.click(force=True) 
                            page.wait_for_timeout(500)
                            print(f"  [OK] Selected package via regex text match: {text_pat}")
                            package_clicked = True
                            break
                except Exception:
                    continue

        if not package_clicked:
            print("  [ERROR] No selectable package control was found.")
            log_to_excel(url, comment="Package not selected")
            return

        # Handle delayed popups before trying to input UID
        page.wait_for_timeout(1500)
        dismiss_popups(page)
        # Fallback: Press Escape to close un-targetable generic modals
        try:
            page.keyboard.press("Escape")
            page.wait_for_timeout(500)
        except Exception:
            pass

        # Step 3: Enter UID / Player ID
        print("[Step 3] Entering UID / Player ID...")
        uid_entered = False
        
        # Smart Role Locator: Checks accessible labels, placeholders, and aria-labels simultaneously
        try:
            uid_regex = re.compile(r"player\s*id|uid|আইডি|কোড|123456789|account", re.IGNORECASE)
            uid_inputs = page.get_by_role("textbox", name=uid_regex)
            
            if uid_inputs.first.is_visible(timeout=1500):
                uid_input = uid_inputs.first
                uid_input.click(force=True)
                uid_input.fill(DEFAULT_UID)
                uid_input.blur()
                page.wait_for_timeout(300)
                if uid_input.input_value() == DEFAULT_UID:
                    uid_entered = True
                    print("  [OK] UID entered via smart role locator.")
        except Exception:
            pass
            
        if not uid_entered:
            UID_SELECTORS = [
                "[placeholder*='প্লেয়ার আইডি' i]", "[placeholder*='ID' i]", 
                "[placeholder*='আইডি' i]", "[placeholder*='player' i]",
                "[placeholder*='123456789']",
                "[name*='player' i]", "[name*='uid' i]", "[name*='account' i]",
                "[aria-label*='player' i]", "[aria-label*='uid' i]"
            ]
            for uid_sel in UID_SELECTORS:
                try:
                    uid_input = page.locator(uid_sel).first
                    if uid_input.is_visible(timeout=1000):
                        uid_input.click(force=True)
                        uid_input.fill(DEFAULT_UID)
                        uid_input.blur()
                        page.wait_for_timeout(300)
                        if uid_input.input_value() == DEFAULT_UID:
                            uid_entered = True
                            print(f"  [OK] UID '{DEFAULT_UID}' entered via {uid_sel}.")
                            break
                except Exception:
                    continue
                
        if not uid_entered:
            print("  [ERROR] UID input was not found or could not be filled.")
            log_to_excel(url, comment="UID input failure")
            return

        # Step 4: Click player-verify / check button
        print("[Step 4] Clicking player-verify / check button...")
        verify_clicked = False
        
        try:
            exact_verify_btn = page.get_by_text("আপনার গেম আইডির নাম চেক করুন").first
            if exact_verify_btn.is_visible(timeout=1500):
                exact_verify_btn.click()
                verify_clicked = True
        except Exception:
            pass

        if not verify_clicked:
            verify_locators = [
                "button:has-text('check')", "button:has-text('verify')", 
                "button:has-text('confirm')", "button:has-text('চেক')",
                "button:has-text('Go Payment')", "a:has-text('Go Payment')",
                "button:has-text('Proceed')", "a:has-text('Proceed')"
            ]
            for loc in verify_locators:
                try:
                    btn = page.locator(loc).first
                    if is_locator_actionable(btn):
                        btn.click()
                        verify_clicked = True
                        break
                except Exception:
                    continue

        if verify_clicked:
            print("  [INFO] Verify/Proceed button clicked. Waiting for transition...")
            try:
                page.wait_for_load_state("domcontentloaded", timeout=3000)
            except Exception:
                pass
            page.wait_for_timeout(1000) # Buffer for React/AJAX billing forms to mount
            if wait_for_verification_or_payment_ready(page):
                print("  [OK] Verification completed or payment is ready.")
            else:
                print("  [WARN] Verification state was not identified; the final payment CTA remains the required gate.")
        else:
            print("  [WARN] Verify/Proceed button not found or not needed. Proceeding...")

        # Step 4.5: Select in-page wallet/gateway if required
        print("  [Step 4.5] Selecting in-page wallet if present...")
        wallet_clicked = False
        
        try:
            wallet_exact = page.get_by_role("img", name="wallet", exact=True).first
            if wallet_exact.is_visible(timeout=1500):
                wallet_exact.click()
                wallet_clicked = True
        except Exception:
            pass
            
        if not wallet_clicked:
            wallet_generic = page.locator("img[alt='wallet' i], [class*='wallet'], [class*='payment-method']").first
            if wallet_generic.is_visible(timeout=1000):
                wallet_generic.click()
                wallet_clicked = True
                
        if wallet_clicked:
            page.wait_for_timeout(300)
            print("  [OK] Wallet/Payment icon clicked.")
            
        # Step 4.75: Fill comprehensive billing/contact details if requested
        print("  [Step 4.75] Checking for billing/contact form fields...")
        billing_fields = [
            {"name": "Phone", "value": "01310000000", "selectors": ["input[name*='phone' i]", "input[type='tel' i]", "input[placeholder*='phone' i]", "input[placeholder*='1XXX' i]"]},
            {"name": "Name", "value": "RandomBuyer", "selectors": ["input[name*='name' i]", "input[placeholder*='name' i]", "input[id*='name' i]"]},
            {"name": "Email", "value": "buyer@example.com", "selectors": ["input[name*='email' i]", "input[type='email' i]", "input[placeholder*='email' i]"]}
        ]
        
        for field in billing_fields:
            for sel in field["selectors"]:
                try:
                    inputs = page.locator(sel)
                    filled = False
                    for i in range(inputs.count()):
                        input_el = inputs.nth(i)
                        if input_el.is_visible(timeout=500):
                            # Only fill the field if it is currently empty
                            if not input_el.input_value():
                                input_el.click(force=True)
                                input_el.fill(field["value"])
                                input_el.blur()
                                page.wait_for_timeout(200)
                                print(f"  [OK] Filled {field['name']} field.")
                            filled = True
                            break
                    if filled:
                        break
                except Exception:
                    continue

        # Step 4.8: select only an interactive bKash payment method control.
        print("  [Step 4.8] Selecting bKash payment method if required...")
        bkash_control = None
        if site_is_codmshop:
            try:
                codm_bkash_image = page.get_by_role(
                    "img", name=re.compile(r"^b\-?kash$", re.IGNORECASE)
                ).first
                if codm_bkash_image.is_visible(timeout=1500):
                    bkash_control = codm_bkash_image
            except Exception:
                pass
        if not bkash_control:
            bkash_control = find_bkash_payment_control(page)
        if bkash_control:
            try:
                bkash_control.click()
                page.wait_for_timeout(500)
                if site_is_codmshop:
                    print("  [OK] Codmshop bKash image clicked; waiting for its payment panel.")
                else:
                    print("  [OK] bKash payment control clicked; final CTA will confirm the selection.")
            except Exception:
                print("  [WARN] bKash payment control could not be clicked.")
        else:
            print("  [INFO] No separate bKash method control found; it may already be selected.")

        # Step 5: Check if payment instructions are already revealed (In-Page Accordion PGWs).
        print("[Step 5] Checking for immediate payment instructions or checkout CTA...")
        skip_step_6 = False
        payment_cta = None
        
        # Give page a moment in case clicking bKash in Step 4.8 triggered an accordion animation
        page.wait_for_timeout(1000)

        in_page_payment_numbers = extract_codmshop_payment_numbers(page) if site_is_codmshop else set()
        if in_page_payment_numbers:
            print("  [OK] Codmshop in-page bKash payment panel detected. Skipping Place Order.")
            skip_step_6 = True
        elif has_explicit_payment_instructions(page):
            print("  [OK] In-page payment instructions (accordion/modal) detected. Skipping CTA click.")
            skip_step_6 = True
        else:
            payment_cta = wait_for_enabled_bkash_payment_cta(page)
            if not payment_cta:
                print("  [RESULT] Package selection, verification, or bKash payment readiness was not completed.")
                log_to_excel(url, comment="Checkout not ready (package/verification/payment method)")
                return

            try:
                cta_text = " ".join(payment_cta.inner_text().split())
            except Exception:
                cta_text = "Pay via bKash"
            print(f"  [OK] Confirmed enabled checkout CTA: {cta_text}")

        # 📸 SCREENSHOT 2: PGW Option / Method Selected
        shot_pgw = page.screenshot()

        if not skip_step_6:
            if payment_cta is None:
                print("  [ERROR] Payment CTA is missing.")
                log_to_excel(url, comment="Payment CTA missing")
                return

            # Step 6: click exactly once, then observe a same-tab redirect, popup, or
            # specific in-page payment instructions.  Do not click again after a wait.
            print("[Step 6] Opening the bKash checkout...")
            source_url = page.url
            pages_before = list(context.pages)
            try:
                payment_cta.click()
            except Exception as exc:
                print(f"  [ERROR] Final bKash payment button could not be clicked: {exc}")
                log_to_excel(url, comment="Final bKash payment button click failed")
                return

            checkout_page = wait_for_checkout_page(context, page, source_url, pages_before)
            if not checkout_page:
                print("  [RESULT] Checkout handoff was not confirmed; the original page was not scanned.")
                log_to_excel(url, comment="Checkout not reached (payment handoff not confirmed)")
                return

            page = checkout_page
            try:
                page.wait_for_load_state("domcontentloaded", timeout=5000)
            except Exception:
                pass
            print(f"  [OK] Checkout handoff confirmed: {page.url}")
        else:
            print("[Step 6] Skipped (In-page payment instructions already visible).")

        # Step 7: extract only after a checkout handoff has been confirmed.
        print("[Step 7] Extracting bKash numbers from the confirmed checkout page...")
        
        # Allow the PGW modal/page a moment to animate in
        page.wait_for_timeout(800)

        manual_payment_mode = skip_step_6 or has_explicit_payment_instructions(page)
        
        # If the custom PGW requires selecting bKash again to reveal the number
        try:
            pgw_bkash_locators = [] if manual_payment_mode else [
                page.locator("img[alt*='bkash' i], img[src*='bkash' i]"), # Target clickable gateway images
                page.get_by_role("link", name=re.compile(r"bkash|বিকাশ", re.IGNORECASE)),
                page.get_by_role("button", name=re.compile(r"bkash|বিকাশ", re.IGNORECASE)),
                page.locator("a, button, div.cursor-pointer, label, li").filter(has_text=re.compile(r"bkash|বিকাশ", re.IGNORECASE))
            ]
            
            pgw_clicked = False
            for loc in pgw_bkash_locators:
                try:
                    if loc.first.is_visible(timeout=2000):
                        for i in range(loc.count()):
                            opt = loc.nth(i)
                            if opt.is_visible():
                                text_content = opt.inner_text() or ""
                                # Limit text length to avoid clicking the entire page body
                                if len(text_content.strip()) < 100:
                                    opt.click(force=True)
                                    page.wait_for_timeout(1000) # Wait for number reveal transition
                                    print("  [OK] Clicked bKash option on the PGW page.")
                                    pgw_clicked = True
                                    break
                except Exception:
                    continue
                if pgw_clicked:
                    break
        except Exception:
            pass

        # Dynamic Polling: Wait for numbers and transaction types to fully render (modals animating in)
        print("  [INFO] Scanning for payment instructions...")
        unique_numbers = []
        found_numbers = set()
        page_text = ""
        trx_type = "Unknown"
        
        for _ in range(20): # Poll for up to 10 seconds
            page_text = collect_checkout_text(page)
            if site_is_codmshop:
                current_numbers = extract_codmshop_payment_numbers(page)
            elif manual_payment_mode:
                current_numbers = extract_manual_payment_phone_numbers(page_text)
            else:
                current_numbers = extract_phone_numbers(page_text)
            found_numbers.update(current_numbers)
            unique_numbers = sorted(number for number in found_numbers if not is_dummy_number(number))
            
            if unique_numbers:
                trx_type = detect_transaction_type(page_text)
                # Keep polling until we extract the transaction type, or timeout is reached
                if trx_type != "Unknown":
                    break
            
            page.wait_for_timeout(500)

        # 📸 SCREENSHOT 3: Number Visible / Final State
        shot_number = page.screenshot()

        # ==============================================================================
        # SAVE SCREENSHOTS WITH EXTRACTED NUMBER AS FILENAME
        # ==============================================================================
        prefix = unique_numbers[0] if unique_numbers else sanitize_filename(url)
        
        if shot_homepage:
            with open(os.path.join(SCREENSHOT_DIR, f"{prefix}_Homepage.png"), "wb") as f:
                f.write(shot_homepage)
        if shot_pgw:
            with open(os.path.join(SCREENSHOT_DIR, f"{prefix}_PGW.png"), "wb") as f:
                f.write(shot_pgw)
        if shot_number:
            with open(os.path.join(SCREENSHOT_DIR, f"{prefix}_Number.png"), "wb") as f:
                f.write(shot_number)

        if unique_numbers:
            print(f"\n  >>> SUCCESS: {unique_numbers} | Type: {trx_type}")
            for num in unique_numbers:
                log_to_excel(url, phone_number=num, trx_type=trx_type)
        elif found_numbers:
            print("  [RESULT] Only dummy/placeholder numbers found on the confirmed checkout page.")
            log_to_excel(url, comment="Only dummy numbers found on confirmed checkout")
        elif is_official_bkash_gateway(page.url) or any(is_official_bkash_gateway(frame.url) for frame in page.frames):
            print("  [RESULT] Uses an official bKash gateway; no personal number is expected.")
            log_to_excel(url, comment="Official bKash Gateway (API)")
        else:
            print("  [RESULT] No bKash mobile number found on the confirmed checkout page.")
            log_to_excel(url, comment="No number on confirmed checkout page")

    except PlaywrightTimeoutError:
        print("  [ERROR] Website timed out.")
        log_to_excel(url, comment="Website not accessible (Timeout)")
    except Exception as e:
        print(f"  [ERROR] Execution error: {e}")
        log_to_excel(url, comment="Execution error")

# ==============================================================================
# GUI & BATCH RUNNER
# ==============================================================================
def show_excel_summary(title="Excel Records"):
    summary_win = tk.Tk()
    summary_win.title(title)
    summary_win.geometry("750x450")
    label = tk.Label(summary_win, text="Extracted bKash Numbers & Logs", font=("Arial", 12, "bold"))
    label.pack(pady=10)
    frame = tk.Frame(summary_win)
    frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)
    scrollbar = tk.Scrollbar(frame)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    text_area = tk.Text(frame, yscrollcommand=scrollbar.set, font=("Consolas", 10), wrap=tk.NONE)
    text_area.pack(fill=tk.BOTH, expand=True)
    scrollbar.config(command=text_area.yview)

    if not os.path.exists(EXCEL_FILE):
        text_area.insert(tk.END, "No Excel file found yet.")
    else:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        assert ws is not None
        rows = list(ws.iter_rows(values_only=True))
        if len(rows) <= 1:
            text_area.insert(tk.END, "Excel file is currently empty.")
        else:
            text_area.insert(tk.END, f"{'WEBSITE':<25} | {'NUMBER':<15} | {'TYPE':<12} | {'COMMENT'}\n")
            text_area.insert(tk.END, "="*85 + "\n")
            for row in rows[1:]:
                site, phone, trx, comment = [str(x) if x else "" for x in row]
                text_area.insert(tk.END, f"{site[:25]:<25} | {phone:<15} | {trx:<12} | {comment}\n")

    text_area.config(state=tk.DISABLED)
    close_btn = tk.Button(summary_win, text="Close", command=summary_win.destroy, font=("Arial", 10, "bold"))
    close_btn.pack(pady=10)
    summary_win.mainloop()
# ==============================================================================
# CONCURRENT BATCH RUNNER
# ==============================================================================
def run_manual_login(target_url: str):
    """Launch Edge visibly with the persistent profile paused for manual login."""
    print(f"\n[INFO] Launching Edge for manual login at: {target_url}")
    print("[INFO] The Playwright Inspector will open. Complete your login, then resume/close the inspector.")
    
    try:
        with sync_playwright() as p:
            context = p.chromium.launch_persistent_context(
                user_data_dir=EDGE_USER_DATA_DIR,
                headless=False,
                viewport=VIEWPORT,
                channel="msedge",
                ignore_default_args=["--enable-automation"],
                args=[
                    "--disable-restore-session-state",
                    "--disable-blink-features=AutomationControlled",
                    "--no-sandbox",
                    "--disable-infobars"
                ],
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
            )
            
            # Mask the webdriver property
            context.add_init_script("""
                Object.defineProperty(navigator, 'webdriver', {
                    get: () => undefined
                });
            """)

            page = context.pages[0] if len(context.pages) > 0 else context.new_page()
            page.goto(target_url)
            
            # Pause execution for manual interaction
            page.pause()
            
            context.close()
            print("[INFO] Manual login session closed.")
    except Exception as e:
        messagebox.showerror("Profile Error", f"Failed to launch Edge for manual login.\n\nError: {e}")

def run_automation(target_urls, is_headless=True):
    init_excel()
    mode_str = "Headless Mode" if is_headless else "Visible Browser Mode"
    print(f"Launching Microsoft Edge ({mode_str})...")
    
    with sync_playwright() as p:
        try:
            context = p.chromium.launch_persistent_context(
                user_data_dir=EDGE_USER_DATA_DIR,
                headless=is_headless,
                viewport=VIEWPORT,
                channel="msedge",
                # Strip Playwright's default automation flags
                ignore_default_args=["--enable-automation"],
                args=[
                    "--disable-restore-session-state",
                    "--disable-blink-features=AutomationControlled", # Hides automation status
                    "--no-sandbox",
                    "--disable-infobars"
                ], 
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
            )
            
            # Mask the webdriver property at the JavaScript level before any page loads
            context.add_init_script("""
                Object.defineProperty(navigator, 'webdriver', {
                    get: () => undefined
                });
            """)

            for url in target_urls:
                process_website(context, url)

            context.close()
            print("\nBatch processing complete.")
        except Exception as e:
            messagebox.showerror("Profile Error", f"Failed to launch Edge.\n\nError: {e}")
            return
            
    show_excel_summary("Scan Completed — Results Summary")

def open_gui():
    def on_start():
        raw_text = text_box.get("1.0", tk.END).strip()
        if not raw_text:
            messagebox.showwarning("Warning", "Please enter at least one URL.")
            return
        urls = [url.strip() for url in raw_text.splitlines() if url.strip()]
        is_headless = headless_var.get()
        root.destroy()
        run_automation(urls, is_headless=is_headless)

    def on_login():
        raw_text = text_box.get("1.0", tk.END).strip()
        if not raw_text:
            messagebox.showwarning("Warning", "Please enter at least one URL to access for login.")
            return
        target_url = [url.strip() for url in raw_text.splitlines() if url.strip()][0]
        
        # Disable buttons while inspector is open
        login_btn.config(state=tk.DISABLED)
        start_btn.config(state=tk.DISABLED)
        root.update()
        
        run_manual_login(target_url)
        
        login_btn.config(state=tk.NORMAL)
        start_btn.config(state=tk.NORMAL)
        messagebox.showinfo("Session Closed", "Manual login session ended. You can now start processing.")

    root = tk.Tk()
    root.title("bKash PGW Automation Control Panel")
    root.geometry("800x550")

    # Create Tabbed Interface
    notebook = ttk.Notebook(root)
    notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    # ==========================================
    # TAB 1: DASHBOARD
    # ==========================================
    tab_dashboard = ttk.Frame(notebook)
    notebook.add(tab_dashboard, text=" Dashboard ")

    label = tk.Label(tab_dashboard, text="Paste Website URLs below (one per line):", font=("Arial", 11, "bold"))
    label.pack(pady=(15, 5))

    text_box = tk.Text(tab_dashboard, width=85, height=13, font=("Arial", 10))
    text_box.pack(padx=20, pady=5)

    headless_var = tk.BooleanVar(value=True)
    headless_check = tk.Checkbutton(
        tab_dashboard, text="Run In Background / Headless Mode", 
        variable=headless_var, font=("Arial", 10)
    )
    headless_check.pack(pady=5)

    warning_lbl = tk.Label(tab_dashboard, text="⚠️ CRITICAL: Ensure bkash_pgw_tracker.xlsx is CLOSED before starting.", fg="red", font=("Arial", 10, "bold"))
    warning_lbl.pack(pady=5)

    btn_frame = tk.Frame(tab_dashboard)
    btn_frame.pack(pady=15)
    
    login_btn = tk.Button(btn_frame, text="Manual Login Mode", command=on_login, font=("Arial", 11, "bold"), bg="#ffc107", fg="black", padx=10, pady=5)
    login_btn.pack(side=tk.LEFT, padx=10)
    
    start_btn = tk.Button(btn_frame, text="Start Processing", command=on_start, font=("Arial", 11, "bold"), bg="#28a745", fg="white", padx=10, pady=5)
    start_btn.pack(side=tk.LEFT, padx=10)
    
    view_db_btn = tk.Button(btn_frame, text="View Saved Excel Data", command=lambda: show_excel_summary("Excel Records"), font=("Arial", 11), bg="#17a2b8", fg="white", padx=10, pady=5)
    view_db_btn.pack(side=tk.LEFT, padx=10)

    # ==========================================
    # TAB 2: USER GUIDE
    # ==========================================
    tab_guide = ttk.Frame(notebook)
    notebook.add(tab_guide, text=" User Guide & Rules ")

    guide_text = """bKash Gateway Scraper: Quick Start Guide
==================================================

This tool automates the extraction of bKash payment numbers from e-commerce websites. It is completely portable and requires no installation.

🚀 HOW TO RUN
--------------------------------------------------
1. Place the bkash_pgw.exe file into a dedicated folder (e.g., Desktop\\bKash_Scraper). Do not run it directly from a ZIP file or your Downloads folder.
2. Paste your target URLs into the Dashboard tab (exactly one URL per line).
3. Select your mode:
   • Run In Background (Checked): Runs silently and faster.
   • Run In Background (Unchecked): Edge will physically open so you can watch the automation.
4. (Optional) Manual Login: If a site requires an account or Google Login, click "Manual Login Mode". This uses the first URL in the list to open Edge and the Playwright Inspector. Complete your login manually, close the Inspector, and the session will be saved.
5. Click 'Start Processing'. A black command-line window will show the live extraction logs. Do not close it.

📁 WHERE DOES THE DATA GO?
--------------------------------------------------
The tool generates data in the exact same folder where you placed the .exe:

• bkash_pgw_tracker.xlsx: An Excel file containing the scanned websites, mobile numbers, transaction types, and status comments.
• screenshots/ folder: Saves 3 images (Homepage, PGW, Number) per successful scan, named using the extracted mobile number.

⚠️ CRITICAL TROUBLESHOOTING
--------------------------------------------------
• EXCEL CORRUPTION: If you have bkash_pgw_tracker.xlsx open in Microsoft Excel while the tool is running, the script will crash and data will be lost. Always close Excel before clicking Start.
• WINDOWS PROTECTED YOUR PC: Click 'More info', then click 'Run anyway'.
• INSTANT CRASH: Ensure the .exe is in a standard folder where you have read/write permissions.
"""
    
    guide_scroll = tk.Scrollbar(tab_guide)
    guide_scroll.pack(side=tk.RIGHT, fill=tk.Y)
    
    guide_box = tk.Text(tab_guide, wrap=tk.WORD, font=("Consolas", 10), bg="#f9f9f9", yscrollcommand=guide_scroll.set)
    guide_box.insert(tk.END, guide_text)
    guide_box.config(state=tk.DISABLED) # Make it read-only
    guide_box.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)
    
    guide_scroll.config(command=guide_box.yview)

    root.mainloop()

if __name__ == "__main__":
    open_gui()