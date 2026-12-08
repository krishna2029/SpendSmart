"""
SpendSmart — Merchant Normalization & Rule-Based Categorization Engine
Transforms canonical transactions into records with normalized merchant/counterparty names
and deterministic spending categories.
"""

import re
from typing import Dict, Any, List, Tuple


# =====================================================================
# 1. MERCHANT NORMALIZATION DICTIONARY & PATTERNS
# =====================================================================

# Direct merchant pattern mappings: (keyword_pattern, normalized_name, category)
KNOWN_MERCHANT_RULES = [
    # Food & Dining / Groceries / Delivery
    (r"\b(swiggy|swiggyinstamart)\b", "Swiggy", "Food"),
    (r"\bzomato\b", "Zomato", "Food"),
    (r"\bblinkit\b", "Blinkit", "Food"),
    (r"\bzepto\b|\bzepton\s*ow\b", "Zepto", "Food"),
    (r"\bbigbasket\b|\bbigbaske\b", "BigBasket", "Food"),
    (r"\bdomino['s]?\b", "Domino's Pizza", "Food"),
    (r"\broms\s*piz\b|\brom['s]?\s*pizza\b", "Roms Pizza", "Food"),
    (r"\bburger\s*k\w*\b", "Burger King", "Food"),
    (r"\bpizza\s*hut\b", "Pizza Hut", "Food"),
    (r"\bt2\s*barfi\w*\b", "T2 Barfi", "Food"),
    (r"\bjadhav\s*caterers?\b", "Jadhav Caterers", "Food"),
    (r"\bajay\s*caf\w*\b|\bm\s*s\s*ajay\b", "Ajay Cafe", "Food"),
    (r"\bgoel['s]?\s*dai\w*\b", "Goel Daily", "Food"),
    (r"\bjoy\s*mart\b", "Joy Mart", "Food"),
    (r"\bbalaji\s*d\w*\b", "Balaji Dairy", "Food"),
    (r"\bkwality\b", "Kwality", "Food"),
    (r"\bherbaltea\b|\bayushherbaltea\b", "Ayush Herbal Tea", "Food"),
    (r"\bdmart\b|\bavenue\s*s\w*\b|\bpinedmartup\b", "DMart", "Food"),
    (r"\btamatar\b", "Tamatar (Vegetables)", "Food"),
    (r"\bsirohi\s*c\w*\b", "Sirohi Confectionery", "Food"),
    (r"\blaxmi\s*jui\w*\b", "Laxmi Juice", "Food"),
    (r"\bmaxfry\b", "Maxfry", "Food"),
    (r"\bdepart\s*men\w*\b", "Departmental Store", "Food"),
    (r"\bhaldiram\b", "Haldiram's", "Food"),
    (r"\bmcdonald\b", "McDonald's", "Food"),
    (r"\bkfc\b", "KFC", "Food"),
    (r"\bstarbucks\b", "Starbucks", "Food"),

    # Shopping & E-Commerce
    (r"\bflipkart\b", "Flipkart", "Shopping"),
    (r"\bamazon\b", "Amazon", "Shopping"),
    (r"\bmyntra\b", "Myntra", "Shopping"),
    (r"\bekart\b", "Ekart", "Shopping"),
    (r"\bnykaa\b", "Nykaa", "Shopping"),
    (r"\bmeesho\b", "Meesho", "Shopping"),
    (r"\bzudio\b", "Zudio", "Shopping"),

    # Transport & Travel
    (r"\buber\b", "Uber", "Transport"),
    (r"\brapido\b", "Rapido", "Transport"),
    (r"\bola\b|\bola\s*cabs?\b", "Ola", "Transport"),
    (r"\bpetroleum\b|\bwaheguru\s*petroleum\b", "Waheguru Petroleum", "Transport"),
    (r"\bindian\s*r\w*\b|\birctc\b", "Indian Railways (IRCTC)", "Travel"),
    (r"\bixigo\b", "Ixigo", "Travel"),
    (r"\bmakemytrip\b|\bmmt\b", "MakeMyTrip", "Travel"),
    (r"\bgoibibo\b", "Goibibo", "Travel"),
    (r"\bredbus\b", "RedBus", "Travel"),
    (r"\bcleartrip\b", "Cleartrip", "Travel"),

    # Utilities, Telecom & Subscriptions
    (r"\bjio\b|\bjiomar\s*t\b|\bjiopbl\b", "Jio", "Utilities"),
    (r"\bairtel\b", "Airtel", "Utilities"),
    (r"\bgoogle\b|\bgoog-payments\b", "Google", "Utilities"),
    (r"\baws\b|\bamazon\s*web\s*services\b", "AWS", "Utilities"),
    (r"\bcognizant\s*broadband\b", "Cognizant Broadband", "Utilities"),
    (r"\bhdfcve\b|\bbillpay\b", "HDFC BillPay", "Utilities"),
    (r"\beuronet\b|\bgpayrecharge\b", "Euronet Recharge", "Utilities"),
    (r"\bvodafone\b|\bvi\s*postpaid\b|\bvi\s*prepaid\b", "Vi (Vodafone Idea)", "Utilities"),
    (r"\bbsnl\b", "BSNL", "Utilities"),
    (r"\belectricity\b|\bbescom\b|\btpdsl\b|\buppcl\b|\bcesc\b", "Electricity Board", "Utilities"),

    # Entertainment
    (r"\bnetflix\b", "Netflix", "Entertainment"),
    (r"\bspotify\b", "Spotify", "Entertainment"),
    (r"\bbookmyshow\b", "BookMyShow", "Entertainment"),
    (r"\bpvr\b|\binox\b", "PVR INOX", "Entertainment"),

    # Rent & Housing
    (r"\bnobroker\b", "NoBroker", "Rent"),

    # Healthcare
    (r"\bapollo\b", "Apollo Pharmacy", "Healthcare"),
    (r"\bpharmeasy\b", "PharmEasy", "Healthcare"),
    (r"\b1mg\b|\btata\s*1mg\b", "Tata 1mg", "Healthcare"),
    (r"\bmedplus\b", "MedPlus", "Healthcare"),
    (r"\bnetmeds\b", "Netmeds", "Healthcare"),
]

# Account Holder representations (Self)
# General keyword-to-category rules for description / merchant tokens
CATEGORY_KEYWORD_RULES = [
    # Food
    (r"\b(cafe|caterer|caterers|restaurant|dhaba|bakery|bakes|sweets|mithai|dairy|bites|kitchen|dining|tiffin|meals|pizza|burger|chai|tea|coffee)\b", "Food"),
    # Transport
    (r"\b(petrol|diesel|cng|fuel|hpcl|bpcl|ioc|iocnl|indianoil|metro|toll|fastag|cab|taxi|auto|auto-rickshaw)\b", "Transport"),
    # Utilities
    (r"\b(recharge|billpay|electric|electricity|power|broadband|wifi|water\s*supply|dth|postpaid|prepaid)\b", "Utilities"),
    # Healthcare
    (r"\b(pharmacy|chemist|medical|hospital|clinic|diagnostic|pathology|dental|doctor|healthcare)\b", "Healthcare"),
    # Entertainment
    (r"\b(cinema|theatre|movies|multiplex|gaming|game\s*zone|music|streaming)\b", "Entertainment"),
    # Travel
    (r"\b(hotel|resort|lodge|travels|tours|flight|airways|boarding)\b", "Travel"),
    # Education
    (r"\b(school|college|university|tuition|academy|classes|coaching|books|stationery)\b", "Education"),
]


# =====================================================================
# 2. HELPER FUNCTIONS
# =====================================================================

def clean_ocr_name(raw_name: str) -> str:
    """
    Clean OCR/PDF extraction character spacing artifacts.
    E.g. 'PRADEE P K' -> 'Pradeep K', 'RAJKUM AR' -> 'Rajkumar', 'MR MANOJ' -> 'Manoj'
    """
    if not raw_name:
        return ""

    text = raw_name.strip()
    # Remove honorifics
    text = re.sub(r"^(Mr|Mrs|Ms|M/s|Master)\b\.?\s*", "", text, flags=re.IGNORECASE).strip()

    # Fix single letter space concatenations (e.g. 'PRADEE P' -> 'PRADEEP')
    text = re.sub(r"(\b[A-Za-z]{2,})\s+([A-Za-z])\b", r"\1\2", text)

    # Capitalize title case if uppercase
    if text.isupper():
        text = text.title()

    return text.strip()


def safe_str(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.lower() in ("nan", "none", "null", "<na>"):
        return ""
    return s


# =====================================================================
# 3. MERCHANT NORMALIZATION
# =====================================================================

def normalize_merchant(name: Any, upi_id: Any, description: Any) -> Tuple[str, str]:
    """
    Normalize merchant or counterparty name across diverse source representations.
    Ensures that bank names (e.g., Airtel Payments Bank, Jio Payments Bank) and
    PSP handles (@airtel, @jio) do not override actual person/counterparty names.
    Returns: (normalized_name, method)
    """
    name_str = safe_str(name)
    upi_str = safe_str(upi_id)
    desc_str = safe_str(description)
    upi_prefix = upi_str.split("@")[0] if "@" in upi_str else upi_str
    clean_n = re.sub(r"\s+", " ", name_str.lower()).strip()

    # Step 3: Check Known Merchants on name (if name is present and not purely numeric)
    is_numeric_name = bool(re.match(r"^\d+$", name_str))
    if name_str and not is_numeric_name:
        for pattern, norm_name, _ in KNOWN_MERCHANT_RULES:
            if re.search(pattern, name_str, re.IGNORECASE):
                return norm_name, "rule_known_merchant"

    # Step 4: If name is absent, purely numeric, or a payment aggregator (Razorpay, BharatPe, etc.)
    is_aggregator = bool(re.search(r"^(razorpay|bharatpe|paytm|billdesk|cashfree|payu)\b", name_str, re.IGNORECASE))
    if not name_str or is_numeric_name or is_aggregator:
        # Check merchants against UPI username prefix (e.g. 'ixigo.tra', 'jiopbl', 'relianceretail', 'airtelmoney')
        for pattern, norm_name, _ in KNOWN_MERCHANT_RULES:
            if re.search(pattern, upi_prefix, re.IGNORECASE):
                return norm_name, "rule_known_merchant"

        # Check merchants against cleaned description, stripping out remitter/beneficiary bank names
        cleaned_desc = re.sub(
            r"\b(airtel pay|airtel payments bank|jio payments bank|union bank|canara bank|hdfc bank|sbi|icici bank|axis bank)\b",
            "",
            desc_str,
            flags=re.IGNORECASE
        )
        for pattern, norm_name, _ in KNOWN_MERCHANT_RULES:
            if re.search(pattern, cleaned_desc, re.IGNORECASE):
                return norm_name, "rule_known_merchant"

    # Step 5: Fallback to cleaned original name if present
    if name_str and not is_numeric_name:
        cleaned = clean_ocr_name(name_str)
        if cleaned:
            return cleaned, "rule_cleaned_name"

    # Step 6: System description patterns when name is completely missing
    if not name_str:
        if re.search(r"SMS CHARGES", desc_str, re.IGNORECASE):
            return "Bank Charges", "rule_description_service"
        if re.search(r"IMPS SC", desc_str, re.IGNORECASE):
            return "IMPS Service Charge", "rule_description_service"
        if re.search(r"SBINT", desc_str, re.IGNORECASE):
            return "Savings Bank Interest", "rule_description_service"
        if re.search(r"APY CONTRI", desc_str, re.IGNORECASE):
            return "Atal Pension Yojana", "rule_description_service"
        if re.search(r"PMSBY", desc_str, re.IGNORECASE):
            return "PMSBY Insurance", "rule_description_service"
        if re.search(r"PMJJBY", desc_str, re.IGNORECASE):
            return "PMJJBY Insurance", "rule_description_service"
        if re.search(r"SBI FUNDS MANAGEMENT|GROWW|NSE GROWW", desc_str, re.IGNORECASE):
            return "Groww / ASBA Mutual Fund", "rule_description_investment"
        if re.search(r"BharatPe Merchant", desc_str, re.IGNORECASE):
            return "BharatPe Merchant", "rule_description_vendor"

    return "", "uncategorized"


# =====================================================================
# 4. RULE-BASED TRANSACTION CATEGORIZATION
# =====================================================================

def categorize_transaction(record: Dict[str, Any], normalized_name: str) -> Tuple[str, str, float]:
    """
    Deterministic rule-based categorization.

    Priority Order:
    1. Explicit non-spending / system transactions (duplicate, self-transfer, refund/reversal, credit/income)
    2. Account Holder (Self) transfers -> Money Transfer
    3. Verified P2P contacts -> Money Transfer
    4. Exact / strong merchant rule
    5. Merchant & description keyword rule
    6. Unknown / Uncategorized

    Returns: (predicted_category, category_method, category_confidence)
    """
    is_duplicate = int(record.get("is_duplicate", 0) or 0)
    is_self_transfer = int(record.get("is_self_transfer", 0) or 0)
    is_refund = int(record.get("is_refund", 0) or 0)
    source_label = safe_str(record.get("source_label")).upper()
    tx_type = safe_str(record.get("type")).upper()
    desc = safe_str(record.get("description"))
    upi_id = safe_str(record.get("upi_id"))
    raw_name = safe_str(record.get("name"))

    # -----------------------------------------------------------------
    # PRIORITY 1: Explicit Non-Spending Transactions
    # -----------------------------------------------------------------
    if is_duplicate == 1:
        return "Duplicate", "system_duplicate", 1.0

    if is_self_transfer == 1:
        return "Money Transfer", "system_self_transfer", 1.0

    if is_refund == 1 or source_label == "REVERSAL":
        method = "system_reversal" if source_label == "REVERSAL" else "system_refund"
        return "Refund / Reversal", method, 1.0

    if tx_type == "CREDIT":
        # Any regular incoming money is Income
        if "cashback" in desc.lower() or source_label == "CASHBACK":
            return "Income", "rule_cashback", 1.0
        if "sbint" in desc.lower() or "interest" in desc.lower():
            return "Income", "rule_interest_income", 1.0
        return "Income", "system_credit", 1.0


    # -----------------------------------------------------------------
    # PRIORITY 4: Exact / Strong Merchant Rule (DEBITS)
    # -----------------------------------------------------------------
    for pattern, norm_name, cat in KNOWN_MERCHANT_RULES:
        if normalized_name.lower() == norm_name.lower():
            return cat, "rule_exact_merchant", 1.0
        if raw_name and re.search(pattern, raw_name, re.IGNORECASE):
            return cat, "rule_exact_merchant", 1.0

    # -----------------------------------------------------------------
    # PRIORITY 5: Description / Merchant Keyword Rules
    # -----------------------------------------------------------------
    cleaned_desc = re.sub(
        r"\b(airtel pay|airtel payments bank|jio payments bank|union bank|canara bank|hdfc bank|sbi|icici bank|axis bank)\b",
        "",
        desc,
        flags=re.IGNORECASE
    )
    for pattern, cat in CATEGORY_KEYWORD_RULES:
        if re.search(pattern, cleaned_desc, re.IGNORECASE):
            return cat, "rule_keyword", 0.90

    if re.search(r"Money sent to\b|Sent to\b", desc, re.IGNORECASE):
        return "Money Transfer", "rule_description_p2p", 0.85

    # -----------------------------------------------------------------
    # PRIORITY 6: Uncategorized / Unknown
    # -----------------------------------------------------------------
    return "Uncategorized", "uncategorized", 0.0


# =====================================================================
# 5. PIPELINE BATCH PROCESSOR
# =====================================================================

def enrich_and_categorize_records(records: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Enrich canonical transaction records with merchant normalization and rule-based categorization.
    Adds:
    - normalized_name
    - predicted_category
    - category_method
    - category_confidence
    """
    enriched = []
    for r in records:
        rec = dict(r)

        name = rec.get("name") or ""
        upi_id = rec.get("upi_id") or ""
        desc = rec.get("description") or ""

        # Phase 2: Merchant Normalization
        norm_name, _ = normalize_merchant(name, upi_id, desc)
        rec["normalized_name"] = norm_name

        # Phase 3: Rule-Based Categorization
        cat, method, conf = categorize_transaction(rec, norm_name)
        rec["predicted_category"] = cat
        rec["category_method"] = method
        rec["category_confidence"] = conf

        enriched.append(rec)

    return enriched
