"""Core logic: load field list -> extract with Gemini -> merge -> Excel."""
import difflib, hashlib, io, os, re, threading, time, datetime as dt, unicodedata
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pydantic import BaseModel

MAX_FILES = 50
MAX_BYTES = 18 * 1024 * 1024
MAX_RAW_BYTES = 150 * 1024 * 1024
COMPRESS_ABOVE = int(os.getenv("COMPRESS_ABOVE_MB", "1")) * 1024 * 1024    # start compressing above this
COMPRESS_TARGET = int(os.getenv("COMPRESS_TARGET_MB", "4")) * 1024 * 1024  # stop once under this
NA_TEXT = "NA"
LOW_CONF = 0.7
SUPPORTED = {".pdf": "application/pdf", ".png": "image/png", ".jpg": "image/jpeg",
             ".jpeg": "image/jpeg", ".webp": "image/webp"}
_prep_cache, _prep_lock = {}, threading.Lock()

# ---------------------------------------------------------------- field list
SECTION_DEFAULT = {"Application": "application", "Applicant / Co-applicant": "applicant",
                   "Property": "property", "Loan Request": "loan_request",
                   "Declarations & consent": "declarations"}
GROUP_START = {"Financial Year": "fy", "Bank Name": "bank", "Lender / Bank / Financier": "loan",
               "Card Issuer": "card", "Asset Type": "asset", "Party Role": "party"}
GROUP_END = {"GST Turnover", "Average Monthly Balance",
             "Restructured / Settled / Written-off Flag", "Payment Status", "Maturity Date"}
PERSON_GROUPS = {"applicant", "fy", "bank", "loan", "card", "asset"}
REPEAT_GROUPS = {"fy": "Financial Years", "bank": "Bank Accounts", "loan": "Existing Loans",
                 "card": "Credit Cards", "asset": "Assets", "party": "Parties"}
SINGLE_SHEET_GROUPS = ["application", "property", "loan_request", "declarations"]
MASK_FIELDS = {"Aadhaar Number / Reference", "Card Number"}

DOC_TYPES = ["PAN Card", "Aadhaar", "Passport", "Voter ID", "Driving Licence",
             "Certificate of Incorporation", "MOA", "AOA", "Partnership Deed", "LLP Agreement",
             "GST Certificate", "Udyam / Registration", "Utility Bill", "Address Proof",
             "Salary Slip", "Form 16", "ITR", "ITR Acknowledgement", "Tax Computation",
             "Balance Sheet", "Tax Audit", "Bank Statement", "Loan Statement",
             "Credit Card Statement", "Property Document", "Other"]
ENTITY_TYPES = ["Salaried", "Self-employed Professional", "Self-employed Business",
                "Proprietorship", "Private Limited Company", "Public Limited Company",
                "Partnership Firm", "LLP", "HUF", "Trust / Society", "Unknown"]

_ID = {"Aadhaar", "Passport", "Voter ID", "Driving Licence"}
_ADDR = _ID | {"Utility Bill", "Address Proof"}
_ANY_INCOME = ("Income", "Any one of: ITR; ITR Acknowledgement; Balance Sheet; Tax Audit; Bank Statement",
               {"ITR", "ITR Acknowledgement", "Balance Sheet", "Tax Audit", "Bank Statement"})
_PAN = ("KYC", "PAN Card", {"PAN Card"})
_IND_KYC = [_PAN, ("KYC", "Identity Proof (Aadhaar / Passport / Voter ID / Driving Licence)", _ID),
            ("KYC", "Address Proof", _ADDR)]
_CO_KYC = [_PAN, ("KYC", "Certificate of Incorporation", {"Certificate of Incorporation"}),
           ("KYC", "MOA", {"MOA"}), ("KYC", "AOA", {"AOA"}),
           ("KYC", "Address Proof", _ADDR | {"GST Certificate"})]
_BIZ = ("KYC", "Business Proof (GST / Udyam / Registration)", {"GST Certificate", "Udyam / Registration"})
CHECKLISTS = {
    "Salaried": _IND_KYC + [("Income", "Salary Slip", {"Salary Slip"}),
                            ("Income", "Bank Statement", {"Bank Statement"}),
                            ("Income", "Any one of: Form 16; ITR; ITR Acknowledgement",
                             {"Form 16", "ITR", "ITR Acknowledgement"})],
    "Self-employed Professional": _IND_KYC + [_ANY_INCOME],
    "Self-employed Business": _IND_KYC + [_BIZ, _ANY_INCOME],
    "Proprietorship": _IND_KYC + [_BIZ, _ANY_INCOME],
    "Private Limited Company": _CO_KYC + [_ANY_INCOME],
    "Public Limited Company": _CO_KYC + [_ANY_INCOME],
    "Partnership Firm": [_PAN, ("KYC", "Partnership Deed", {"Partnership Deed"}),
                         ("KYC", "Address Proof", _ADDR | {"GST Certificate"}), _ANY_INCOME],
    "LLP": [_PAN, ("KYC", "LLP Agreement", {"LLP Agreement"}),
            ("KYC", "Certificate of Incorporation", {"Certificate of Incorporation"}),
            ("KYC", "Address Proof", _ADDR | {"GST Certificate"}), _ANY_INCOME],
    "Unknown": [_PAN, ("KYC", "Address Proof", _ADDR), _ANY_INCOME],
}
for _t in ("HUF", "Trust / Society"):
    CHECKLISTS[_t] = CHECKLISTS["Unknown"]

REQ_COMMON = ["PAN Number", "Mobile Number", "Email Address", "Current Address Line 1",
              "Current PIN Code"]
REQ_BY_TYPE = {
    "Salaried": ["Date of Birth", "Employer / Business Name", "Net Monthly Salary"],
    "Self-employed Professional": ["Date of Birth", "Business Turnover"],
    "Self-employed Business": ["Date of Birth", "Business Registration Number", "Business Start Date",
                               "Business Turnover"],
    "Proprietorship": ["Date of Birth", "Business Registration Number", "Business Start Date",
                       "Business Turnover"],
}
for _t in ("Private Limited Company", "Public Limited Company", "Partnership Firm", "LLP"):
    REQ_BY_TYPE[_t] = ["Business Registration Number", "Business Start Date", "Business Turnover"]


@dataclass
class Field:
    id: str
    section: str
    group: str
    name: str
    options: str


def load_fields(path):
    ws = load_workbook(path, read_only=True).active
    fields, group, last_section = [], None, None
    for row in ws.iter_rows(min_row=2, values_only=True):
        section, name, opts = row[0], row[1], row[2]
        if not name:
            continue
        name, opts = str(name).strip(), (str(opts).strip() if opts else "")
        if section != last_section:
            group, last_section = SECTION_DEFAULT.get(section), section
        if name in GROUP_START:
            group = GROUP_START[name]
        skip = (group is None or opts.lower().startswith(("system-generated", "calculated"))
                and name != "Age")
        if not skip:
            fields.append(Field(f"F{len(fields) + 1:03d}", section, group, name, opts))
        if name in GROUP_END:
            group = SECTION_DEFAULT.get(section)
    return fields


# ---------------------------------------------------------------- Gemini
class Item(BaseModel):
    field_id: str
    value: str
    holder: str
    instance: str
    page: int
    confidence: float
    doc_type: str


class DocResult(BaseModel):
    doc_type: str
    other_doc_types: list[str]
    period_end_year: int
    doc_holder: str
    holder_type: str
    holder_type_evidence: str
    items: list[Item]


RULES = """You extract data from ONE loan-application document (scan, phone photo or PDF) into a fixed field list.

RULES
- Return ONLY fields whose value is clearly visible in the document. Never guess, infer or invent. Omit anything absent.
- field_id must be copied from the list below.
- holder: full legal name of the applicant/borrower (person OR company) the data belongs to, as on PAN/registration. NOT signatories, directors, bank officers or counterparties unless the document is about them. Required for groups applicant, fy, bank, loan, card, asset. Empty string for other groups.
- UNIT / TRADE NAMES: if the name reads 'A UNIT OF X', 'DIVISION OF X', 'BRANCH OF X' or 'T/A', the holder and doc_holder are the parent X exactly as written after 'UNIT OF' (never the unit's own name). A bank account in a unit/trade name belongs to the parent entity.
- instance: identifies a repeated record. fy -> 'AY 2024-25' if the document calls it Assessment Year, or 'FY 2023-24' if it is a Financial/Previous year or books year ended 31 March (do NOT convert yourself); bank -> last 4 digits of account number; loan -> last 4 digits of loan account number (else lender name); card -> last 4 digits; asset -> asset description or last 4 digits of folio/policy no.; party -> party name. Empty string for other groups.
- YEARS: Assessment Year (AY) = Financial Year (FY) + 1. Put each value under the year it belongs to (a 'preceding previous year' column belongs to the earlier year).
- Dates as YYYY-MM-DD. Amounts as plain numbers in INR (no commas or symbols). Percentages as a number only.
- Aadhaar and card numbers: return ONLY the last 4 digits.
- If a field lists options, answer with exactly one option text when the document supports it.
- Computed values are allowed only if the data is visible; use lower confidence.
- confidence between 0 and 1. page = 1-based page number (0 for single images).
- doc_type (top level): the main document type, choose EXACTLY one of: @DOC_TYPES@.
- other_doc_types: every OTHER type from the same list that is also bundled inside this file (a file may contain ITR ack + computation + audit report + P&L/balance sheet). Empty list if none.
- Each item's doc_type: the type of the document part that value was read from (same list).
- CLASSIFY BY TITLE, not filename: 'Form 3CB/3CD' or 'audit report u/s 44AB' -> Tax Audit; 'Indian Income Tax Return Acknowledgement'/ITR-V -> ITR Acknowledgement; 'Computation of income' -> Tax Computation; 'Trading and Profit & Loss', 'Balance Sheet' -> Balance Sheet.
- period_end_year: calendar year in which the document's period ends (FY 2023-24 or AY 2024-25 -> 2024; AY 2023-24 -> 2023). 0 if none.
- EXACT MEANING: map a figure to a field only if its meaning matches. Never copy one figure into several fields.
- ZERO vs ABSENT: if the document explicitly shows NIL, '-' or 0 for a listed amount field, return "0". If the line does not appear at all, omit the field. Never return 0 for something that is simply not in the document.
- TURNOVER: Business Turnover = sales/turnover/gross receipts per P&L / Trading account / Form 3CD clause 40. NEVER use GST-return or GST-certificate turnover for it. GST Turnover = turnover per GST returns / GSTR-3B / GSTR-9 / GST documents only. If both appear, fill BOTH fields separately.
- INCOME LEVELS (different things, keep them apart): Gross Profit; Profit Before Tax (net profit before income tax per P&L); Profit After Tax (only if tax is deducted in the P&L, else omit); Business Income (PGBP) = 'profits and gains of business or profession' in the computation/ITR; Gross Total Income; Total Taxable Income = final total income after deductions and set-off of brought-forward losses/depreciation (can be NIL); Brought-forward Loss / Depreciation Set-off = amount set off; Total Tax Payable.
- Business Start Date = date of incorporation/commencement/registration. Business Nature = nature of business/sector/sub-sector (Form 3CD clause 10). Search every part of the file.
- BANK STATEMENTS (only for a document that is a bank statement): bank-statement fields (period, opening/closing balance, credits, debits, minimum balance, salary credits, cash deposits, bounces, OD/CC limit) may be read ONLY from the bank statement itself, never from a computation, ITR or audit report, and their item doc_type must be 'Bank Statement'.
  Account Type: copy the product printed on the statement header (e.g. 'Business Loan DOD / Overdraft' or 'OD'/'CC' -> the Overdraft or Cash Credit option); never assume Current.
  Statement Period From/To = printed period, else first/last transaction date.
  Opening Balance = printed opening/brought-forward balance, else the balance before the first transaction. Closing Balance = running balance after the last transaction.
  Total Credit Amount / Total Debit Amount = printed summary totals; if not printed, add up every credit/debit across ALL pages and set confidence <= 0.6.
  Minimum Balance = lowest running balance in the period. Average Monthly Credit Amount = total credits / number of months in the period (2 decimals); confidence <= 0.6 if computed.
  Salary Credit Amount (Monthly) = recurring credits labelled salary only, omit if none. Cash Deposit Amount = entries marked cash deposit only. Cheque / EMI Bounce Count = returned cheques/ECS/EMI entries, omit if unsure. Average Monthly Balance = only if printed.
- ADDRESS: copy as printed, never mix lines. Line 1 = house/flat/plot/shop no. plus building/society; Line 2 = street/road/sector/colony/area; Line 3 = landmark/post office. Never put city, district, state or PIN inside the lines. Do not repeat text across lines. District = revenue district (e.g. Gurgaon), never a post office (B.O/S.O/H.O) or locality. Locality = colony/society/sector name (e.g. PACE CITY-2). City = actual city (e.g. GURGAON), never the post office. Copy city names letter by letter and recheck the first letter. No trailing commas.
- CONTACTS: mobile/email only if they belong to the applicant/firm. If the document was prepared by a CA/consultant and the contact could be theirs, set confidence <= 0.5.
- GST: if several GSTINs exist, return the one whose state code matches the principal place of business address.
- PAN: exactly 10 characters (AAAAA9999A), never truncated.
- Indian-format numbers: 55,03,841.93 -> 5503841.93. Copy digit by digit and recount the digits.
- COMPLETENESS: check every page and extract EVERY listed field that is visible, for every year shown. Missing a visible field is as bad as a wrong one.
- Gross Profit = 'Gross Profit carried to P&L' / Form 3CD clause 40(b).
- Net Worth = total of partners'/owners' capital accounts at year end (capital schedule / balance sheet).
- Balance sheet: Total Borrowings = secured + unsecured loans only (not creditors). Current Assets / Current Liabilities = the stated totals; if not stated, add the visible schedule items and set confidence <= 0.6.
- Number of Partners = count of partners in Form 3CD clause 9(a) or the P&L appropriation; add one party entry per partner with profit-sharing %.
- Firm net profit with no tax charged in the P&L is Profit BEFORE Tax, for every year.
- Business Nature: list ALL sector/sub-sector lines in Form 3CD clause 10, joined with '; '.
- 'Acknowledgement Receipt of Income Tax Forms' for Form 3CB-3CD, and the 3CB/3CD report itself -> Tax Audit (not ITR Acknowledgement).
- Financial Year field value must equal the instance year (AY 2024-25 -> 2023-24).
- holder_type: choose EXACTLY one of: @ENTITY_TYPES@ (e.g. ITR status '7-Private company' -> Private Limited Company; ITR status 'Firm' / Form 3CD partners listed -> Partnership Firm; salary slip -> Salaried). Unknown if not evident. holder_type_evidence: a short phrase from the document.
- doc_holder: the applicant/borrower (person or company) this document is about.

- PROPRIETORSHIP: if the document shows 'PROP', 'PROPRIETOR' or 'PROP OF' linking a person and a trade name, holder and doc_holder must be the TRADE NAME / FIRM name (not the person alone). Put the person name only where a person field is required; do not invent a second applicant.
- DATE OF BIRTH: only for natural persons. Never put date of incorporation / commencement of a firm or company into Date of Birth.
- CITY: must be a real city (e.g. NEW DELHI, GURGAON). Never put a district (WEST DELHI, CENTRAL DELHI) or locality (UTTAM NAGAR, PAHARGANJ, PACE CITY-2) in City.
- PAT: leave blank unless a tax expense line is visible in the P&L. Firm 'Net profit' with no tax line = Profit Before Tax only.

FIELD LIST (id | field name [hint/options])"""
RULES = RULES.replace("@DOC_TYPES@", "; ".join(DOC_TYPES)).replace("@ENTITY_TYPES@", "; ".join(ENTITY_TYPES))


def build_system_prompt(fields):
    lines, cur = [RULES], None
    for f in fields:
        if f.group != cur:
            cur = f.group
            lines.append(f"\n## GROUP: {cur}")
        hint = f" [{f.options}]" if f.options else ""
        lines.append(f"{f.id} | {f.name}{hint}")
    return "\n".join(lines)



# ---------------------------------------------------------------- Post-process helpers (quality fixes)
_DELHI_DISTRICTS = {
    "WEST DELHI", "EAST DELHI", "NORTH DELHI", "SOUTH DELHI", "CENTRAL DELHI",
    "NORTH WEST DELHI", "SOUTH WEST DELHI", "NORTH EAST DELHI", "SOUTH EAST DELHI", "SHAHDARA",
}
_BUSINESS_TYPES = {
    "Proprietorship", "Private Limited Company", "Public Limited Company",
    "Partnership Firm", "LLP", "HUF", "Trust / Society", "Self-employed Business",
}
_PROP_HINTS = re.compile(r"\b(?:prop\.?|proprietor|prop\s+of|m/s\.?)\b", re.I)
_UNIT_HINTS = re.compile(r"\b(?:a\s+unit\s+of|division\s+of|branch\s+of|t/a|trading\s+as)\b", re.I)


def _norm_name(s: str) -> str:
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"\s+", " ", s).strip().upper()
    s = re.sub(r"\b(M/S\.?|MESSRS\.?|MR\.?|MRS\.?|MS\.?)\b", "", s)
    s = re.sub(r"[^A-Z0-9 &]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _is_person_name(name: str) -> bool:
    n = _norm_name(name)
    if any(k in n for k in ("PVT", "PRIVATE", "LIMITED", "LTD", "LLP", "FIRM",
                            "EXPORT", "TEXTILE", "AUTO", "APPAREL", "INDUSTRIES",
                            "ENTERPRISE", "TRADING", "COMPANY")):
        return False
    parts = [p for p in n.split() if p]
    return 1 < len(parts) <= 4


def _extract_prop_person(text: str) -> str:
    if not text:
        return ""
    m = re.search(
        r"(?:prop(?:rietor)?\.?\s+(?:of\s+)?)([A-Z][A-Za-z]+(?:\s+[A-Z][A-Za-z]+){0,3})\s*$",
        text, re.I,
    )
    if m:
        return m.group(1).strip()
    m = re.search(r"prop(?:rietor)?\.?\s+([A-Z][A-Za-z]+(?:\s+[A-Z][A-Za-z]+){0,3})", text, re.I)
    return m.group(1).strip() if m else ""


def _merge_holder_map(docs, resolved):
    holders = set()
    for d in docs:
        if d.get("holder"):
            holders.add(d["holder"])
    for r in resolved:
        if r.get("holder"):
            holders.add(r["holder"])

    pan_of = {}
    for r in resolved:
        if r.get("field") and getattr(r["field"], "name", "") == "PAN Number" and r.get("value"):
            pan_of[r["holder"]] = str(r["value"]).strip().upper()

    type_of = {}
    votes = defaultdict(Counter)
    for d in docs:
        t = (d.get("holder_type") or "").strip()
        if d.get("holder") and t in ENTITY_TYPES and t != "Unknown":
            votes[d["holder"]][t] += 1
    type_of = {h: c.most_common(1)[0][0] for h, c in votes.items()}

    alias = {h: h for h in holders}

    for h in list(holders):
        if _UNIT_HINTS.search(h or ""):
            parts = re.split(_UNIT_HINTS, h, maxsplit=1)
            if len(parts) > 1 and parts[1].strip():
                parent_name = parts[1].strip(" -/|")
                for cand in holders:
                    if _norm_name(cand) in _norm_name(parent_name) or _norm_name(parent_name) in _norm_name(cand):
                        alias[h] = cand
                        break

    firms = [h for h in holders if type_of.get(h) == "Proprietorship" or any(
        k in _norm_name(h) for k in ("EXPORT", "TEXTILE", "TRADING", "ENTERPRISE", "INDUSTRIES")
    )]
    people = [h for h in holders if _is_person_name(h)]

    for firm in firms:
        prop_person = None
        for r in resolved:
            if r.get("holder") == firm and r.get("field") and "Account Holder" in getattr(r["field"], "name", ""):
                prop_person = _extract_prop_person(r.get("value") or "") or prop_person
        if not prop_person:
            prop_person = _extract_prop_person(firm)
        for person in people:
            same_pan = pan_of.get(firm) and pan_of.get(person) and pan_of[firm] == pan_of[person]
            name_link = prop_person and _norm_name(prop_person) == _norm_name(person)
            if same_pan or name_link:
                alias[person] = firm
                for h in holders:
                    if h != firm and _norm_name(h) == _norm_name(firm):
                        alias[h] = firm

    by_pan = defaultdict(list)
    for h, p in pan_of.items():
        if p:
            by_pan[p].append(h)
    for p, hs in by_pan.items():
        if len(hs) < 2:
            continue
        primary = sorted(hs, key=lambda x: (0 if not _is_person_name(x) else 1, -len(x)))[0]
        for h in hs:
            alias[h] = primary

    def root(x):
        seen = set()
        while alias.get(x, x) != x and x not in seen:
            seen.add(x)
            x = alias[x]
        return x

    return {h: root(h) for h in holders}


def _apply_holder_aliases(docs, result, alias):
    for d in docs:
        if d.get("holder") in alias:
            d["holder"] = alias[d["holder"]]
    for r in result.get("resolved", []):
        if r.get("holder") in alias:
            r["holder"] = alias[r["holder"]]
    for r in result.get("raw", []):
        if r.get("holder") in alias:
            r["holder"] = alias[r["holder"]]


def _strip_dob_for_business(result, docs):
    type_of = {}
    for d in docs:
        t = (d.get("holder_type") or "").strip()
        if d.get("holder") and t in _BUSINESS_TYPES:
            type_of[d["holder"]] = t
    new_resolved = []
    for r in result["resolved"]:
        fname = getattr(r.get("field"), "name", "")
        if fname in ("Date of Birth", "Age"):
            if type_of.get(r["holder"]) in _BUSINESS_TYPES or not _is_person_name(r["holder"]):
                continue
        new_resolved.append(r)
    result["resolved"] = new_resolved


def _fix_city_district(result):
    city_f = district_f = locality_f = None
    for r in result["resolved"]:
        n = getattr(r.get("field"), "name", "")
        if n == "Current City / Town / Village":
            city_f = r["field"]
        elif n == "Current District":
            district_f = r["field"]
        elif n == "Current Locality":
            locality_f = r["field"]
    if not city_f:
        return
    extras = []
    for r in result["resolved"]:
        if getattr(r.get("field"), "name", "") != "Current City / Town / Village":
            continue
        val = (r.get("value") or "").strip().upper()
        if val in _DELHI_DISTRICTS:
            if district_f:
                extras.append(dict(
                    group=r["group"], holder=r["holder"], instance=r.get("instance", ""),
                    field=district_f, value=r["value"], conf=r.get("conf", 0.8),
                    page=r.get("page", ""), source=r.get("source", ""),
                    flag="NOTE: moved from City", srcs=r.get("srcs", []),
                ))
            r["value"] = "NEW DELHI"
            r["flag"] = ((r.get("flag") or "") + " | City normalised from district").strip(" |")
        elif re.search(r"\b(GALI|SECTOR|COLONY|ENCLAVE|NAGAR|VIHAR|BAGH)\b", val) and locality_f:
            extras.append(dict(
                group=r["group"], holder=r["holder"], instance=r.get("instance", ""),
                field=locality_f, value=r["value"], conf=r.get("conf", 0.8),
                page=r.get("page", ""), source=r.get("source", ""),
                flag="NOTE: moved from City", srcs=r.get("srcs", []),
            ))
            r["flag"] = ((r.get("flag") or "") + " | looks like locality").strip(" |")
    result["resolved"].extend(extras)


def _num_val(rec):
    if not rec:
        return None
    try:
        return float(re.sub(r"[^\d.\-]", "", str(rec.get("value", ""))))
    except Exception:
        return None


def _sanity_financials(result):
    by = defaultdict(dict)
    for r in result["resolved"]:
        if r.get("group") != "fy":
            continue
        by[(r["holder"], r.get("instance", ""))][getattr(r["field"], "name", "")] = r

    drop = []
    for (holder, inst), rows in by.items():
        ta = _num_val(rows.get("Total Assets"))
        ca = _num_val(rows.get("Current Assets"))
        inv = _num_val(rows.get("Inventory / Stock"))
        pbt = _num_val(rows.get("Profit Before Tax"))
        pat = _num_val(rows.get("Profit After Tax"))
        t = _num_val(rows.get("Business Turnover"))
        gp = _num_val(rows.get("Gross Profit"))
        gst = _num_val(rows.get("GST Turnover"))

        if ta and ca and ca > ta * 1.05 and "Current Assets" in rows:
            rows["Current Assets"]["flag"] = "CHECK: Current Assets > Total Assets"
        if ta and inv and inv > ta * 1.05 and "Inventory / Stock" in rows:
            rows["Inventory / Stock"]["flag"] = "CHECK: Inventory > Total Assets (possible extra digit)"
        if pbt is not None and pat is not None and abs(pbt - pat) < 1.0 and "Profit After Tax" in rows:
            rows["Profit After Tax"]["flag"] = "CHECK: PAT equals PBT — tax line not confirmed"
            drop.append(rows["Profit After Tax"])
        # Gross Profit must not equal Turnover (impossible ~100% margin)
        if t and gp and t > 0 and abs(gp - t) / t < 0.02 and "Gross Profit" in rows:
            rows["Gross Profit"]["flag"] = "CHECK: GP ≈ Turnover — likely mis-read; ignore"
            drop.append(rows["Gross Profit"])
        # GST turnover wildly off books
        if t and gst and t > 0:
            ratio = abs(gst - t) / t
            if ratio > 0.5 and "GST Turnover" in rows:
                rows["GST Turnover"]["flag"] = "CHECK: GST turnover far from books — prefer Tax Audit"

    if drop:
        drop_ids = {id(r) for r in drop}
        result["resolved"] = [r for r in result["resolved"] if id(r) not in drop_ids]


def _prefer_tax_audit_over_bs(result):
    for r in result["resolved"]:
        src = (r.get("source") or "") + " " + str(r.get("srcs") or "")
        name = getattr(r.get("field"), "name", "")
        if name in ("Business Turnover", "Gross Profit", "Inventory / Stock",
                    "Profit Before Tax", "GST Turnover"):
            if "Tax Audit" in src or "Form 3CB" in src or "3CD" in src:
                r["conf"] = max(float(r.get("conf") or 0.9), 0.97)
            elif "Balance Sheet" in src:
                r["conf"] = min(float(r.get("conf") or 0.9), 0.90)


def _clean_review_text(result):
    """Never leave 'REVIEW: a | b' as the main display value."""
    for r in result["resolved"]:
        v = r.get("value")
        if not isinstance(v, str) or not v.startswith("REVIEW:"):
            continue
        body = v[len("REVIEW:"):].strip()
        first = body.split("|")[0].strip()
        if first:
            r["value"] = first
            r["flag"] = ((r.get("flag") or "") + " | cleaned from REVIEW").strip(" |")


def _fix_occupation_type(result, docs):
    """Partners/promoters are Self-employed business, not Salaried, unless a salary slip exists."""
    has_salary_slip = set()
    firm_types = {}
    for d in docs:
        if d.get("doc_type") == "Salary Slip" and d.get("holder"):
            has_salary_slip.add(d["holder"])
        t = (d.get("holder_type") or "").strip()
        if d.get("holder") and t in ("Partnership Firm", "Proprietorship", "Private Limited Company",
                                      "LLP", "Public Limited Company"):
            firm_types[d["holder"]] = t

    if not firm_types:
        return
    for r in result["resolved"]:
        fname = getattr(r.get("field"), "name", "")
        if fname != "Occupation Type":
            continue
        if r.get("value") != "Salaried":
            continue
        h = r.get("holder") or ""
        if h in has_salary_slip:
            continue
        if _is_person_name(h):
            r["value"] = "Self-employed business"
            r["flag"] = ((r.get("flag") or "") + " | partner/promoter not salaried").strip(" |")
            r["conf"] = min(float(r.get("conf") or 0.8), 0.85)


def _fix_mixed_type_from_bank(docs):
    """Bank 'Current A/C' must not flip a Partnership Firm into Mixed."""
    for d in docs:
        ev = (d.get("evidence") or "").lower()
        if any(x in ev for x in ("a/c type", "account type", "caa", "current a/c", "savings a/c")):
            if not any(x in ev for x in ("partner", "firm", "private company", "proprietorship",
                                         "status firm", "status 7", "status individual")):
                d["holder_type"] = "Unknown"
                d["evidence"] = (d.get("evidence") or "") + " [ignored bank A/C type]"


def _drop_weak_holders(docs, result):
    """Mark thin group/sister concerns (no PAN/turnover/KYC) so applicants list stays clean."""
    strong = set()
    for r in result["resolved"]:
        fname = getattr(r.get("field"), "name", "")
        if fname in ("PAN Number", "Business Turnover", "Gross Profit", "Date of Birth",
                     "Business Registration Number", "Net Worth", "Profit Before Tax",
                     "Aadhaar Number / Reference"):
            if r.get("holder"):
                strong.add(r["holder"])
    for d in docs:
        if d.get("doc_type") in ("ITR Acknowledgement", "Tax Audit", "Balance Sheet",
                                  "Tax Computation", "PAN Card", "GST Certificate",
                                  "Udyam / Registration", "ITR", "Aadhaar", "Bank Statement"):
            if d.get("holder"):
                strong.add(d["holder"])
    doc_count = Counter(d["holder"] for d in docs if d.get("holder") and d.get("status") == "OK")
    keep = set(strong) | {h for h, c in doc_count.items() if c >= 2}
    for d in docs:
        if d.get("holder") and d["holder"] not in keep:
            d["_weak"] = True


def post_process(result, docs, fields):
    """Quality fixes before Excel export."""
    alias = _merge_holder_map(docs, result["resolved"])
    _apply_holder_aliases(docs, result, alias)
    _strip_dob_for_business(result, docs)
    _fix_city_district(result)
    _prefer_tax_audit_over_bs(result)
    _sanity_financials(result)
    _clean_review_text(result)
    _fix_occupation_type(result, docs)
    _fix_mixed_type_from_bank(docs)
    _drop_weak_holders(docs, result)
    return result, docs



_lock, _last = threading.Lock(), [0.0]


def _throttle():
    gap = float(os.getenv("GEMINI_MIN_INTERVAL", "5"))
    with _lock:
        wait = _last[0] + gap - time.time()
        if wait > 0:
            time.sleep(wait)
        _last[0] = time.time()


# ---------------------------------------------------------------- compression
def _pymupdf():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        import fitz as pymupdf
        return pymupdf


def _rasterize_pdf(pm, data, dpi, quality):
    """Rebuild PDF as JPEG pages (big win for scans). Page size is preserved."""
    src = pm.open(stream=data, filetype="pdf")
    out = pm.open()
    try:
        for page in src:
            pix = page.get_pixmap(dpi=dpi, colorspace=pm.csRGB)
            img = pix.tobytes("jpeg", jpg_quality=quality)
            np_ = out.new_page(width=page.rect.width, height=page.rect.height)
            np_.insert_image(np_.rect, stream=img)
        return out.tobytes(garbage=4, deflate=True)
    finally:
        src.close()
        out.close()


def _compress_pdf(data, target=None):
    """Tiered compression. Stops at first tier under target; never returns bigger."""
    target = target or COMPRESS_TARGET
    try:
        pm = _pymupdf()
    except Exception:
        return data
    best = data
    tiers = [("rewrite", 200, 130, 70), ("rewrite", 150, 100, 55),
             ("raster", 110, 0, 60), ("raster", 85, 0, 50)]
    for kind, a, b, q in tiers:
        if len(best) <= target:
            break
        try:
            if kind == "rewrite":
                doc = pm.open(stream=data, filetype="pdf")
                if not hasattr(doc, "rewrite_images"):
                    doc.close()
                    continue
                doc.rewrite_images(dpi_threshold=a, dpi_target=b, quality=q)
                out = doc.tobytes(garbage=4, deflate=True, clean=True)
                doc.close()
            else:
                out = _rasterize_pdf(pm, data, a, q)
            if len(out) < len(best):
                best = out
        except Exception:
            continue
    return best


def _compress_image(data):
    try:
        from PIL import Image, ImageOps
        img = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGB")
        img.thumbnail((2000, 2000))
        for q in (85, 70, 55):
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=q, optimize=True)
            out = buf.getvalue()
            if len(out) <= COMPRESS_TARGET:
                break
        return (out, "image/jpeg") if len(out) < len(data) else (data, None)
    except Exception:
        return data, None


def _prepare(path):
    """Read + compress once per file (cached by content hash)."""
    suffix = Path(path).suffix.lower()
    data, mime = Path(path).read_bytes(), SUPPORTED[suffix]
    h = hashlib.sha1(data).hexdigest()
    with _prep_lock:
        if h in _prep_cache:
            return _prep_cache[h]
    if len(data) > COMPRESS_ABOVE:
        if suffix == ".pdf":
            data = _compress_pdf(data)
        else:
            data, new_mime = _compress_image(data)
            mime = new_mime or mime
    if len(data) > MAX_BYTES:
        raise ValueError("File is too large even after compression (max 18 MB)")
    with _prep_lock:
        _prep_cache[h] = (data, mime)
    return data, mime


def extract_file(path, client, model, system_prompt, prepared=None):
    from google.genai import types
    data, mime = prepared or _prepare(path)
    cfg = types.GenerateContentConfig(system_instruction=system_prompt, temperature=0,
                                      response_mime_type="application/json",
                                      response_schema=DocResult)
    part = types.Part.from_bytes(data=data, mime_type=mime)
    transient = ("500", "503", "504", "UNAVAILABLE", "DEADLINE")
    for attempt in range(6):
        _throttle()
        try:
            resp = client.models.generate_content(
                model=model, config=cfg,
                contents=[part, "Extract the fields from this document."])
            return resp.parsed or DocResult.model_validate_json(resp.text)
        except Exception as e:
            msg = str(e)
            if attempt == 5:
                raise
            if "429" in msg or "RESOURCE_EXHAUSTED" in msg:
                if "PerDay" in msg or "limit: 0" in msg:
                    raise RuntimeError(
                        "Daily quota used up, or this model is not free for your key. "
                        "Change GEMINI_MODEL, wait for the daily reset, or enable billing. "
                        + msg[:200])
                m = re.search(r"retry in ([\d.]+)s", msg) or re.search(r"retryDelay\W+(\d+)", msg)
                time.sleep((float(m.group(1)) if m else 20 * (attempt + 1)) + 2)
            elif any(c in msg for c in transient):
                time.sleep(min(3 * 2 ** attempt, 60))
            else:
                raise


def collect_files(folder):
    files, skipped = [], []
    for p in sorted(Path(folder).rglob("*")):
        if not p.is_file() or p.name.startswith("."):
            continue
        if p.suffix.lower() not in SUPPORTED:
            skipped.append((p.name, "unsupported type"))
        elif p.stat().st_size > MAX_RAW_BYTES:
            skipped.append((p.name, "file larger than 150 MB"))
        elif len(files) >= MAX_FILES:
            skipped.append((p.name, f"over the {MAX_FILES}-file limit"))
        else:
            files.append(p)
    return files, skipped


def extract_multi(p, client, model, sp, passes=None):
    """Compress ONCE, run several passes on the same bytes, union the items."""
    passes = passes or int(os.getenv("GEMINI_PASSES", "2"))
    prepared = _prepare(p)
    first = extract_file(p, client, model, sp, prepared)
    seen = {(i.field_id, i.instance, i.value) for i in first.items}
    for _ in range(passes - 1):
        try:
            r = extract_file(p, client, model, sp, prepared)
        except Exception:
            break
        for i in r.items:
            k = (i.field_id, i.instance, i.value)
            if k not in seen:
                seen.add(k)
                first.items.append(i)
    return first


def process(paths, api_key, model, fields, workers=4, progress=None):
    from google import genai
    client = genai.Client(api_key=api_key)
    system_prompt = build_system_prompt(fields)
    paths = sorted(paths, key=lambda p: Path(p).stat().st_size, reverse=True)   # big files first
    docs = []
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = {ex.submit(extract_multi, p, client, model, system_prompt): p for p in paths}
        for i, fut in enumerate(as_completed(futs), 1):
            p = futs[fut]
            try:
                r = fut.result()
                docs.append(dict(file=p.name, doc_type=r.doc_type,
                                 other_doc_types=list(r.other_doc_types),
                                 period=r.period_end_year, doc_holder=r.doc_holder,
                                 holder_type=r.holder_type, evidence=r.holder_type_evidence,
                                 items=r.items, status="OK"))
            except Exception as e:
                docs.append(dict(file=p.name, doc_type="", other_doc_types=[], period=0,
                                 doc_holder="", holder_type="", evidence="", items=[],
                                 status=f"FAILED: {str(e)[:150]}"))
            if progress:
                progress(i, len(paths), p.name)
    docs.sort(key=lambda d: d["file"])
    return merge(docs, fields), docs


# ---------------------------------------------------------------- merge
_ABBR = {"PVT": "PRIVATE", "LTD": "LIMITED", "CO": "COMPANY"}
_MONEY = ("turnover", "profit", "income", "salary", "balance", "amount", "depreciation", "tax",
          "sales", "emi", "limit", "value", "outstanding", "capital", "receipts", "expense")
VOLATILE = ("Current ", "Mobile Number", "Email Address", "Employer", "Designation")
MULTI_OK = {"Business Registration Number"}
STATE_CODE = {"HARYANA": "06", "DELHI": "07", "UTTAR PRADESH": "09", "RAJASTHAN": "08",
              "PUNJAB": "03", "GUJARAT": "24", "MAHARASHTRA": "27", "KARNATAKA": "29",
              "TAMIL NADU": "33", "TELANGANA": "36", "WEST BENGAL": "19"}
PLACES = ["GURGAON", "GURUGRAM", "DELHI", "NEW DELHI", "NOIDA", "GREATER NOIDA", "GHAZIABAD",
          "FARIDABAD", "FARIDABAD", "SONIPAT", "PANIPAT", "ROHTAK", "JHAJJAR", "REWARI", "MANESAR",
          "MUMBAI", "THANE", "PUNE", "NAGPUR", "NASHIK", "NAVI MUMBAI", "AHMEDABAD", "SURAT",
          "VADODARA", "RAJKOT", "JAIPUR", "JODHPUR", "UDAIPUR", "KOTA", "LUCKNOW", "KANPUR",
          "AGRA", "VARANASI", "MEERUT", "ALLAHABAD", "PRAYAGRAJ", "CHANDIGARH", "LUDHIANA",
          "AMRITSAR", "JALANDHAR", "DEHRADUN", "BANGALORE", "BENGALURU", "MYSORE", "HYDERABAD",
          "CHENNAI", "COIMBATORE", "MADURAI", "KOCHI", "THIRUVANANTHAPURAM", "KOLKATA", "HOWRAH",
          "PATNA", "RANCHI", "BHUBANESWAR", "INDORE", "BHOPAL", "RAIPUR", "GUWAHATI",
          *STATE_CODE]
_PLACE_FIELDS = ("city", "district", "state")

STMT_PERIOD = ("Statement Period From", "Statement Period To")
STMT_SUM = {"Total Credit Amount", "Total Debit Amount", "Cash Deposit Amount",
            "Cheque / EMI Bounce Count"}
STMT_LAST = {"Closing Balance", "Salary Credit Amount (Monthly)", "Overdraft / CC Limit"}
STMT_ALL = (set(STMT_PERIOD) | STMT_SUM | STMT_LAST |
            {"Opening Balance", "Minimum Balance", "Average Monthly Credit Amount"})
BANK_DOC = "Bank Statement"
_LEGAL = {"PRIVATE", "LIMITED", "PVT", "LTD", "LLP", "COMPANY", "CO", "AND", "THE", "M", "S"}
_UNIT = re.compile(r"\b(?:A\s+)?(?:UNIT|DIVISION|BRANCH)\s+OF\s+|\bT\s*/?\s*A\s+")


def _clean_name(h):
    h = re.sub(r"^(M/S|MR|MRS|MS|DR|SHRI|SMT)\.?\s+", "", (h or "").strip().upper())
    h = re.sub(r"[.,()]", " ", h.replace("&", " AND "))
    return " ".join(_ABBR.get(t, t) for t in h.split())


def _norm_fy(s):
    """'AY 2024-25' -> '2023-24'; 'FY 2023-24' -> '2023-24'."""
    s = (s or "").strip().upper()
    ys = re.findall(r"(?:19|20)\d{2}", s)
    if not ys:
        return s
    y = int(ys[0]) - (1 if s.startswith("AY") or "ASSESS" in s else 0)
    return f"{y}-{str(y + 1)[-2:]}"


def _num(v):
    try:
        return float(re.sub(r"[,\s₹]", "", str(v)))
    except ValueError:
        return None


def _toks(s):
    return set(re.findall(r"[a-z0-9]+", str(s).lower()))


def _same(a, b, money, addr=False):
    x, y = _num(a), _num(b)
    if money and x is not None and y is not None:
        return abs(x - y) <= 1.0            # rounding is not a conflict
    if addr:
        p, q = _toks(a), _toks(b)
        return bool(p and q) and (p <= q or q <= p)
    return re.sub(r"[^a-z0-9]", "", str(a).lower()) == re.sub(r"[^a-z0-9]", "", str(b).lower())


def _mask(v):
    d = re.sub(r"\D", "", v)
    return f"XXXX-{d[-4:]}" if len(d) >= 4 else v


def _core(n):
    """Name without 'A UNIT OF' prefix and legal suffixes: 'AGNUS A UNIT OF X PVT LTD' -> 'X'."""
    m = _UNIT.search(n)
    if m:
        n = n[m.end():]
    return " ".join(t for t in n.split() if t not in _LEGAL)


def _name_match(a, b):
    ca, cb = _core(a), _core(b)
    if not ca or not cb:
        return False
    xa, xb = ca.replace(" ", ""), cb.replace(" ", "")
    if xa == xb:
        return True
    if min(len(xa), len(xb)) >= 8 and (xa in xb or xb in xa):
        return True
    p, q = set(ca.split()), set(cb.split())
    return p <= q or q <= p


def _holder_map(names):
    """names: list of cleaned names (with repeats). Groups variants/units of one entity."""
    cnt = Counter(n for n in names if n)
    items = list(cnt)
    parent = {n: n for n in items}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    for i, a in enumerate(items):
        for b in items[i + 1:]:
            if _name_match(a, b):
                parent[find(a)] = find(b)
    groups = defaultdict(list)
    for n in items:
        groups[find(n)].append(n)
    mapping = {}
    for g in groups.values():
        canon = max(g, key=lambda n: (not _UNIT.search(n), cnt[n], len(n.split())))
        if _UNIT.search(canon):                      # only unit-form names exist: use the parent
            canon = _core(canon)
        for n in g:
            mapping[n] = canon
    return mapping


def _fix_place(v, known):
    u = re.sub(r"\s+", " ", v.upper()).strip(" ,.")
    if u in known:
        return u
    m = difflib.get_close_matches(u, known, 1, 0.85)
    return m[0] if m else v


def _d(s):
    try:
        return dt.date.fromisoformat(str(s).strip()[:10])
    except ValueError:
        return None


def _fmt(x):
    return str(int(round(x))) if abs(x - round(x)) < 1e-9 else f"{x:.2f}"


def _stmt_resolve(f, cs, per):
    """Combine one statement-level bank field across several bank statements of one account."""
    byf = {}
    for c in cs:
        if c["source"] not in byf or c["conf"] > byf[c["source"]]["conf"]:
            byf[c["source"]] = c
    flag = ""
    for c in cs:
        b = byf[c["source"]]
        if c is not b and not _same(b["value"], c["value"], True):
            flag = f"CONFLICT: also {c['value']} ({c['source']})"
            break
    files, name = list(byf), f.name
    if name in STMT_PERIOD:
        ds = [(_d(byf[x]["value"]), x) for x in files if _d(byf[x]["value"])]
        if not ds:
            c = max(byf.values(), key=lambda c: c["conf"])
            return c["value"], [c["source"]], flag
        pick = min(ds)[1] if name.endswith("From") else max(ds)[1]
        return byf[pick]["value"], files, flag
    if len(files) == 1:
        return byf[files[0]]["value"], files, flag
    span = {x: per.get(x) for x in files}
    if not all(span[x] and span[x][0] and span[x][1] for x in files):
        c = max(byf.values(), key=lambda c: c["conf"])
        return c["value"], [c["source"]], flag or "CHECK: statement period missing, one statement used"
    order = sorted(files, key=lambda x: span[x][0])
    if any(span[b][0] <= span[a][1] for a, b in zip(order, order[1:])):
        x = max(order, key=lambda x: (span[x][1] - span[x][0]).days)
        return byf[x]["value"], [x], flag or f"NOTE: statements overlap, only {x} used"
    note = ("NOTE: gap between statements, figures cover supplied statements only"
            if any((span[b][0] - span[a][1]).days > 45 for a, b in zip(order, order[1:])) else "")
    nums = {x: _num(byf[x]["value"]) for x in order}
    if any(v is None for v in nums.values()):
        return byf[order[-1]]["value"], [order[-1]], flag
    if name == "Opening Balance":
        v, used = byf[order[0]]["value"], [order[0]]
    elif name in STMT_LAST:
        v, used = byf[order[-1]]["value"], [order[-1]]
    elif name == "Minimum Balance":
        v, used = _fmt(min(nums.values())), order
    elif name in STMT_SUM:
        v, used = _fmt(sum(nums.values())), order
    else:                                            # average: weight by days covered
        days = {x: (span[x][1] - span[x][0]).days + 1 for x in order}
        v, used = _fmt(sum(nums[x] * days[x] for x in order) / sum(days.values())), order
    return v, used, flag or note


def merge(docs, fields):
    by_id = {f.id: f for f in fields}
    names = [_clean_name(d["doc_holder"]) for d in docs]
    names += [_clean_name(it.holder or d["doc_holder"]) for d in docs for it in d["items"]
              if by_id.get(it.field_id) and by_id[it.field_id].group in PERSON_GROUPS]
    hmap = _holder_map(names)
    for d in docs:
        d["holder"] = hmap.get(_clean_name(d["doc_holder"]), "")

    seen_places = Counter()                          # places seen twice count as known spellings
    for d in docs:
        for it in d["items"]:
            f = by_id.get(it.field_id)
            if f and any(k in f.name.lower() for k in _PLACE_FIELDS):
                seen_places[re.sub(r"\s+", " ", it.value.upper()).strip(" ,.")] += 1
    known_places = set(PLACES) | {p for p, n in seen_places.items() if n >= 2}

    cands, raw = defaultdict(list), []
    for d in docs:
        for it in d["items"]:
            f = by_id.get(it.field_id)
            val = it.value.strip().strip(",;").strip()
            if not f or not val:
                continue
            dtype = it.doc_type or d["doc_type"]
            if f.group == "bank" and f.name in STMT_ALL and dtype != BANK_DOC:
                continue                             # statement figures only from bank statements
            if f.name == "PAN Number":
                val = re.sub(r"\s", "", val).upper()
                if not re.fullmatch(r"[A-Z]{5}\d{4}[A-Z]", val):
                    continue
            if any(k in f.name.lower() for k in _PLACE_FIELDS) and "employ" not in f.name.lower():
                val = _fix_place(val, known_places)
            holder = hmap.get(_clean_name(it.holder or d["doc_holder"]), "") \
                if f.group in PERSON_GROUPS else ""
            inst = ""
            if f.group in REPEAT_GROUPS:
                digits = re.sub(r"\D", "", it.instance)
                if f.group == "fy":
                    inst = _norm_fy(it.instance)
                elif f.group in ("bank", "loan", "card") and len(digits) >= 4:
                    inst = digits[-4:]
                else:
                    inst = it.instance.strip().upper()
            if f.name == "Financial Year":
                val = inst or _norm_fy(val)
            if f.name in MASK_FIELDS:
                val = _mask(val)
            key = (f.group, holder, inst, f.id)
            conf0 = float(it.confidence)
            if f.name in ("Mobile Number", "Email Address") and dtype == "Tax Computation":
                conf0 = min(conf0, 0.5)              # may be the CA's contact
            c = dict(value=val, source=d["file"], page=it.page, conf=conf0,
                     period=d.get("period", 0), dt=dtype)
            cands[key].append(c)
            raw.append(dict(key=key, file=d["file"], doc_type=dtype,
                            doc_holder=d["holder"], holder=holder, field=f, instance=inst,
                            value=val, conf=c["conf"], period=c["period"]))

    per = defaultdict(dict)                          # (holder, account) -> file -> (from, to)
    for key, cs in cands.items():
        n = by_id[key[3]].name
        if key[0] == "bank" and n in STMT_PERIOD:
            for c in cs:
                dd = _d(c["value"])
                if dd:
                    lo, hi = per[(key[1], key[2])].get(c["source"], (None, None))
                    per[(key[1], key[2])][c["source"]] = (
                        min(filter(None, (lo, dd))) if n.endswith("From") else lo,
                        max(filter(None, (hi, dd))) if n.endswith("To") else hi)

    resolved, status, tops = {}, {}, {}
    ptop = max((c["period"] for k, cs in cands.items() if k[0] == "party" for c in cs), default=0)
    for key, cs in cands.items():
        f = by_id[key[3]]
        money = any(k in f.name.lower() for k in _MONEY)
        if key[0] == "bank" and f.name in STMT_ALL:
            v, used, flag = _stmt_resolve(f, cs, per[(key[1], key[2])])
            conf = min(max(c["conf"] for c in cs if c["source"] == x) for x in used)
            if flag.startswith("CONFLICT"):
                status[key] = "CONFLICT"
            elif conf < LOW_CONF and not flag:
                flag = "LOW CONFIDENCE"
            resolved[key] = dict(group=key[0], holder=key[1], instance=key[2], field=f, value=v,
                                 conf=conf, page="", source=", ".join(used), flag=flag,
                                 srcs=[(x, BANK_DOC) for x in used])
            continue
        pool = cs
        if key[0] == "party" and ptop:                 # only current partners/parties
            tops[key] = ptop
            pool = [c for c in cs if c["period"] == ptop]
            if not pool:
                continue
        if f.group == "applicant" and f.name.startswith(VOLATILE):   # newest document wins
            top = max(c["period"] for c in cs)
            pool = [c for c in cs if c["period"] == top]
            tops[key] = top
        buckets = []
        for c in pool:
            for b in buckets:
                if _same(b[0]["value"], c["value"], money,
                         any(k in f.name.lower() for k in ("address", "locality"))):
                    b.append(c)
                    break
            else:
                buckets.append([c])
        auth = (lambda g: any(c["dt"] == BANK_DOC for c in g)) if f.group == "bank" \
            else (lambda g: 0)
        best = max(buckets, key=lambda g: (auth(g), len(g), max(c["conf"] for c in g)))
        conf = max(c["conf"] for c in best)
        flag = ""
        if len(buckets) > 1:
            others = [g[0] for g in buckets if g is not best]
            if f.name in MULTI_OK:
                flag = "NOTE: other values: " + "; ".join(o["value"] for o in others)
            else:
                flag = "CONFLICT: also " + "; ".join(f"{o['value']} ({o['source']})" for o in others)
                status[key] = "CONFLICT"
        elif conf < LOW_CONF:
            flag = "LOW CONFIDENCE"
        resolved[key] = dict(group=key[0], holder=key[1], instance=key[2], field=f,
                             value=best[0]["value"], conf=conf, page=best[0]["page"] or "",
                             source=", ".join(dict.fromkeys(c["source"] for c in best)), flag=flag,
                             srcs=list(dict.fromkeys((c["source"], c["dt"]) for c in best)))

    # sanity check per statement: opening + credits - debits must equal closing
    sv = defaultdict(dict)
    for key, cs in cands.items():
        n = by_id[key[3]].name
        if key[0] == "bank" and n in ("Opening Balance", "Closing Balance", "Total Credit Amount",
                                      "Total Debit Amount"):
            for c in cs:
                if _num(c["value"]) is not None:
                    sv[(key[1], key[2], c["source"])][n] = _num(c["value"])
    bad = {k for k, v in sv.items() if len(v) == 4 and abs(
        v["Opening Balance"] + v["Total Credit Amount"] - v["Total Debit Amount"]
        - v["Closing Balance"]) > 1.5}
    for key, r in resolved.items():
        if key[0] == "bank" and r["field"].name in ("Opening Balance", "Closing Balance",
                                                     "Total Credit Amount", "Total Debit Amount"):
            hit = [s for s, _ in r["srcs"] if (key[1], key[2], s) in bad]
            if hit and not r["flag"].startswith("CONFLICT"):
                r["flag"] = f"CHECK: opening + credits - debits <> closing in {hit[0]}"

    for r in raw:
        r["status"] = status.get(r["key"]) or ("LOW CONFIDENCE" if r["conf"] < LOW_CONF
                                               else "EXTRACTED")
        if r["key"] in tops and r["period"] < tops[r["key"]]:
            r["status"] = "SUPERSEDED"

    # a firm's P&L net profit is before tax: drop 'Profit After Tax' that just repeats PBT
    pbt = {(r["holder"], r["instance"]): _num(r["value"]) for r in resolved.values()
           if r["field"].name == "Profit Before Tax"}
    drop = {k for k, r in resolved.items()
            if r["field"].name == "Profit After Tax" and pbt.get((r["holder"], r["instance"])) is not None
            and _num(r["value"]) is not None
            and abs(_num(r["value"]) - pbt[(r["holder"], r["instance"])]) <= 1.5}
    for k in drop:
        del resolved[k]
    raw[:] = [r for r in raw if r["key"] not in drop]

    state_f = next((f for f in fields if f.name == "Current State / UT"), None)
    for key, r in resolved.items():          # prefer the GSTIN of the business's own state
        if r["field"].name == "Business Registration Number" and state_f:
            st = resolved.get((key[0], key[1], "", state_f.id))
            code = STATE_CODE.get((st["value"] if st else "").upper())
            hit = next((c for c in cands[key] if code and c["value"].upper().startswith(code)), None)
            if hit:
                r["value"], r["source"] = hit["value"], hit["source"]
                oth = sorted({c["value"] for c in cands[key] if c["value"] != hit["value"]})
                r["flag"] = ("NOTE: other values: " + "; ".join(oth)) if oth else ""

    age_f = next((f for f in fields if f.name == "Age"), None)
    dob_f = next((f for f in fields if f.name == "Date of Birth"), None)
    if age_f and dob_f:
        for key, r in list(resolved.items()):
            if key[3] != dob_f.id or (key[0], key[1], "", age_f.id) in resolved:
                continue
            # Only natural persons get Age; skip firms / trade names
            if not _is_person_name(key[1]):
                continue
            try:
                b = dt.date.fromisoformat(r["value"])
                t = dt.date.today()
                age = t.year - b.year - ((t.month, t.day) < (b.month, b.day))
                if age < 15 or age > 100:
                    continue
                resolved[(key[0], key[1], "", age_f.id)] = dict(
                    group=key[0], holder=key[1], instance="", field=age_f, value=str(age),
                    conf=1.0, page="", source="Calculated from DOB", flag="", srcs=[])
            except ValueError:
                pass
    return dict(resolved=list(resolved.values()), raw=raw)


# ---------------------------------------------------------------- Excel
FONT = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F3864")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
BAD_FILL = PatternFill("solid", fgColor="F8CBAD")
STATUS_TEXT = {"EXTRACTED": "OK", "CONFLICT": "Conflict", "LOW CONFIDENCE": "Low confidence",
               "SUPERSEDED": "Older (superseded)"}


def _sheet(wb, title, cols, widths, rows):
    ws = wb.create_sheet(title)
    ws.append(cols)
    for i, w in enumerate(widths, 1):
        c = ws.cell(row=1, column=i)
        c.font, c.fill = Font(name=FONT, bold=True, color="FFFFFF"), HDR_FILL
        ws.column_dimensions[get_column_letter(i)].width = w
    for r in rows:
        ws.append([NA_TEXT if v is None or v == "" else v for v in r])   # 0 stays 0
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=FONT, size=10)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    return ws


def _show(r):
    """Prefer a single clean value; only show REVIEW when still conflicting numbers."""
    flag = r.get("flag") or ""
    val = r.get("value")
    if isinstance(val, str) and val.startswith("REVIEW:"):
        val = val[len("REVIEW:"):].split("|")[0].strip()
    if flag.startswith("CONFLICT") and _num(val) is None:
        # Text conflict already cleaned above; do not re-inject REVIEW into Applicants
        return val
    return val


def _applicants(result, docs):
    resolved = result["resolved"]
    # Ignore weak holders marked in post_process
    weak = {d["holder"] for d in docs if d.get("_weak") and d.get("holder")}
    doc_count = Counter(d["holder"] for d in docs if d.get("holder") and not d.get("_weak"))
    field_count = Counter(r["holder"] for r in resolved if r.get("group") == "applicant")

    holders = [h for h in set(doc_count) | set(field_count)
               if h and h not in weak and (doc_count[h] > 0 or field_count[h] >= 3)]

    strong = set()
    for r in resolved:
        fname = getattr(r.get("field"), "name", "")
        if fname in ("PAN Number", "Business Turnover", "Gross Profit",
                     "Date of Birth", "Business Registration Number", "Net Worth",
                     "Aadhaar Number / Reference", "Profit Before Tax"):
            if r.get("holder"):
                strong.add(r["holder"])
    for d in docs:
        if d.get("doc_type") in ("ITR Acknowledgement", "Tax Audit", "Balance Sheet",
                                  "Tax Computation", "PAN Card", "GST Certificate",
                                  "Udyam / Registration", "ITR", "Aadhaar", "Bank Statement"):
            if d.get("holder") and not d.get("_weak"):
                strong.add(d["holder"])

    filtered = [h for h in holders if h in strong or doc_count[h] >= 2 or field_count[h] >= 5]
    holders = filtered or holders
    holders.sort(key=lambda h: (-doc_count[h], -field_count[h], h))

    # Cap related concerns: if primary is a firm, keep at most firm + people with PAN/Aadhaar
    role_f = {r["holder"]: r["value"] for r in resolved
              if r.get("group") == "applicant" and getattr(r.get("field"), "name", "") == "Applicant Type"}
    out = []
    for i, h in enumerate(holders, 1):
        role = {"primary applicant": "Applicant", "co-applicant": "Co-applicant",
                "guarantor": "Guarantor"}.get(str(role_f.get(h, "")).lower(),
                                              "Applicant" if i == 1 else "Co-applicant")
        name = h
        if isinstance(name, str) and name.startswith("REVIEW:"):
            name = name.split("|")[0].replace("REVIEW:", "").strip()
        out.append(dict(id=f"applicant_{i}", role=role, name=name))
    return out


def _detect_type(h, docs):
    votes, evidence = Counter(), {}
    folder_has_firm = any(
        (d.get("holder_type") or "").strip() in (
            "Partnership Firm", "Proprietorship", "Private Limited Company", "LLP")
        for d in docs if d.get("status") == "OK"
    )
    has_salary_slip = any(
        d.get("doc_type") == "Salary Slip" and d.get("holder") == h for d in docs
    )
    for d in docs:
        if d.get("holder") != h:
            continue
        if d.get("_weak"):
            continue
        t = (d.get("holder_type") or "").strip()
        if t not in ENTITY_TYPES or t == "Unknown":
            continue
        # Ignore pure bank A/C type votes
        ev = (d.get("evidence") or "").lower()
        if any(x in ev for x in ("a/c type", "account type", "caa")) and \
           not any(x in ev for x in ("partner", "firm", "private", "proprietorship", "status")):
            continue
        # ITR "Individual" alone should not force Salaried when this is a partnership case
        if t == "Salaried" and folder_has_firm and not has_salary_slip and _is_person_name(h):
            t = "Self-employed Business"
        votes[t] += 1
        evidence.setdefault(t, f"{d['file']}: {d['evidence']}")
    if not votes:
        return "Unknown", "Not found", "", "Please confirm the type."
    ranked = votes.most_common()
    biz = {"Partnership Firm", "Proprietorship", "Private Limited Company",
           "Public Limited Company", "LLP", "Self-employed Business"}
    if len(ranked) > 1:
        top_biz = [t for t, _ in ranked if t in biz]
        if top_biz:
            t = top_biz[0]
            return t, "Found", evidence.get(t, ""), ""
        return (ranked[0][0], "Mixed", " | ".join(evidence.values()),
                "Documents show different types. Please confirm.")
    return ranked[0][0], "Found", evidence[ranked[0][0]], ""


def _short_error(status):
    for code, text in (("429", "Quota limit reached"), ("403", "Access denied by Google"),
                       ("404", "Model not available"), ("too large", "File too large")):
        if code in status:
            return text
    return status.replace("FAILED:", "").strip()[:80]


def _latest(recs):
    """Pick the record with the latest year instance (e.g. newest FY)."""
    return max(recs, key=lambda r: (r["instance"], r["conf"]))


# ---------------------------------------------------------------- 3 analysis sheets
_BS_KEYS = ("net worth", "capital", "reserve", "liabilit", "asset", "debtor", "creditor",
            "receivable", "payable", "borrowing", "secured", "stock", "inventory", "cash",
            "investment", "current ratio", "fixed", "equity")
_NUM_KEYS = _MONEY + ("worth", "reserve", "asset", "liabil", "stock", "cash", "borrow",
                      "debtor", "creditor", "inventory", "investment", "equity", "obligation")


def _is_bs(name):
    return any(k in name.lower() for k in _BS_KEYS)


def _cell(r):
    if not r:
        return NA_TEXT
    n = _num(r["value"]) if any(k in r["field"].name.lower() for k in _NUM_KEYS) else None
    return n if n is not None else _show(r)


def _find(rows, *keys, exclude=()):
    """First numeric value whose field name contains all keys (0 is a real value)."""
    for name, r in rows.items():
        low = name.lower()
        if all(k in low for k in keys) and not any(e in low for e in exclude):
            v = _num(r["value"])
            if v is not None:
                return v
    return None


def _first(*vals):
    return next((v for v in vals if v is not None), None)


def _ratio(a, b, pct=False, nd=2):
    if a is None or b is None or b == 0:
        return NA_TEXT
    return round(a / b * (100 if pct else 1), nd)


def _prev_fy(inst):
    m = re.match(r"(\d{4})-\d{2}", inst or "")
    if not m:
        return ""
    y = int(m.group(1)) - 1
    return f"{y}-{str(y + 1)[-2:]}"


def _turnover(rows):
    """Books turnover (P&L / audit). GST turnover is kept separate."""
    return _first(_find(rows, "turnover", exclude=("gst",)), _find(rows, "sales"),
                  _find(rows, "gross receipts"))


def _put(wb, title, cols, widths, rows, flags):
    ws = _sheet(wb, title, cols, widths, rows)
    for (ri, ci), flag in flags.items():
        ws.cell(row=ri, column=ci).fill = BAD_FILL if flag.startswith(("CONFLICT", "CHECK")) else WARN_FILL
    return ws


def add_analysis_sheets(wb, result, docs, fields, apps):
    resolved = result["resolved"]
    idx = defaultdict(dict)                       # (holder, group, instance) -> {field name: rec}
    for r in resolved:
        idx[(r["holder"], r["group"], r["instance"])][r["field"].name] = r
    fy_fields = [f.name for f in fields if f.group == "fy" and f.name != "Financial Year"]
    inc_cols = [n for n in fy_fields if not _is_bs(n)]
    bs_cols = [n for n in fy_fields if _is_bs(n)]
    app_inc = [f.name for f in fields if f.group == "applicant" and
               any(k in f.name.lower() for k in ("salary", "income", "turnover", "emi", "obligation"))]

    def fys(h):
        return sorted({k[2] for k in idx if k[0] == h and k[1] == "fy"})

    # ---- 1. Income Details
    extra = ["Turnover Growth %", "PBT Margin %", "PAT Margin %", "Gross Profit Margin %",
             "GST vs Books Turnover Diff %"]
    cols = ["Applicant ID", "Name / Entity", "Period"] + inc_cols + app_inc + extra
    rows, flags = [], {}
    for a in apps:
        for inst in fys(a["name"]):
            cur = idx[(a["name"], "fy", inst)]
            prev = idx.get((a["name"], "fy", _prev_fy(inst)), {})
            t, tp = _turnover(cur), _turnover(prev)
            gst = _find(cur, "gst turnover")
            row = [a["id"], a["name"], inst] + [_cell(cur.get(n)) for n in inc_cols] \
                + [NA_TEXT] * len(app_inc) \
                + [(_ratio(t - tp, tp, True) if t is not None and tp is not None else NA_TEXT),
                   _ratio(_find(cur, "profit before tax"), t, True),
                   _ratio(_find(cur, "profit after tax"), t, True),
                   _ratio(_find(cur, "gross profit"), t, True),
                   (_ratio(gst - t, t, True) if gst is not None and t is not None else NA_TEXT)]
            rows.append(row)
            for ci, n in enumerate(inc_cols, 4):
                if cur.get(n) and cur[n]["flag"]:
                    flags[(len(rows) + 1, ci)] = cur[n]["flag"]
        cur = idx.get((a["name"], "applicant", ""), {})
        if any(n in cur for n in app_inc):
            rows.append([a["id"], a["name"], "Current (declared)"] + [NA_TEXT] * len(inc_cols)
                        + [_cell(cur.get(n)) for n in app_inc] + [NA_TEXT] * len(extra))
            for ci, n in enumerate(app_inc, 4 + len(inc_cols)):
                if cur.get(n) and cur[n]["flag"]:
                    flags[(len(rows) + 1, ci)] = cur[n]["flag"]
    _put(wb, "Income Details", cols, [13, 32, 18] + [20] * (len(cols) - 3), rows, flags)

    # ---- 2. Balance Sheet Analysis
    ratios = ["Return on Net Worth % (PAT, else PBT)", "Debt / Net Worth (x)",
              "Current Ratio (x)", "Net Worth Growth %"]
    cols = ["Applicant ID", "Name / Entity", "Financial Year"] + bs_cols + ratios
    rows, flags = [], {}
    for a in apps:
        for inst in fys(a["name"]):
            cur = idx[(a["name"], "fy", inst)]
            prev = idx.get((a["name"], "fy", _prev_fy(inst)), {})
            profit = _first(_find(cur, "profit after tax"), _find(cur, "profit before tax"))
            nw, nwp = _find(cur, "net worth"), _find(prev, "net worth")
            debt = _first(_find(cur, "total borrowing"), _find(cur, "borrowing"),
                          _find(cur, "total debt"), _find(cur, "debt"))
            ca, cl = _find(cur, "current asset"), _find(cur, "current liabilit")
            if not any(n in cur for n in bs_cols) and nw is None:
                continue
            rows.append([a["id"], a["name"], inst] + [_cell(cur.get(n)) for n in bs_cols]
                        + [_ratio(profit, nw, True), _ratio(debt, nw), _ratio(ca, cl),
                           (_ratio(nw - nwp, nwp, True) if nw is not None and nwp is not None
                            else NA_TEXT)])
            for ci, n in enumerate(bs_cols, 4):
                if cur.get(n) and cur[n]["flag"]:
                    flags[(len(rows) + 1, ci)] = cur[n]["flag"]
    _put(wb, "Balance Sheet Analysis", cols, [13, 32, 16] + [20] * (len(cols) - 3), rows, flags)

    # ---- 3. Bank Statement (statement figures come only from bank statements)
    bank_cols = [f.name for f in fields if f.group == "bank"]
    cols = ["Applicant ID", "Name / Entity", "Account (last 4)"] + bank_cols + \
        ["Bank Statement File(s)", "Other Source(s) (details only)"]
    rows, flags = [], {}
    for a in apps:
        for inst in sorted({k[2] for k in idx if k[0] == a["name"] and k[1] == "bank"}):
            cur = idx[(a["name"], "bank", inst)]
            srcs = list(dict.fromkeys(s for r in cur.values() for s in r["srcs"]))
            stm = [f for f, t in srcs if t == BANK_DOC]
            oth = [f for f, t in srcs if t != BANK_DOC and f not in stm]
            rows.append([a["id"], a["name"], inst or NA_TEXT] + [_cell(cur.get(n)) for n in bank_cols]
                        + [", ".join(stm), ", ".join(oth)])
            for ci, n in enumerate(bank_cols, 4):
                if cur.get(n) and cur[n]["flag"]:
                    flags[(len(rows) + 1, ci)] = cur[n]["flag"]
    _put(wb, "Bank Statement", cols, [13, 32, 16] + [20] * (len(cols) - 3), rows, flags)


def export_xlsx(result, docs, fields, skipped=()):
    result, docs = post_process(result, docs, fields)
    resolved, raw = result["resolved"], result["raw"]
    apps = _applicants(result, docs)
    id_of = {a["name"]: a["id"] for a in apps}
    types, details = {}, {}
    for a in apps:
        details[a["id"]] = _detect_type(a["name"], docs)
        types[a["id"]] = details[a["id"]][0]
    shown = lambda t: NA_TEXT if t == "Unknown" else t      # noqa: E731
    wb = Workbook()
    wb.remove(wb.active)

    # 1. Applicants (values looked up by field name across all person groups; latest year wins)
    by_name = defaultdict(list)
    for r in resolved:
        if r["group"] in PERSON_GROUPS:
            by_name[(r["holder"], r["field"].name)].append(r)
    val = {k: _latest(v) for k, v in by_name.items()}
    key_names = set()
    for a in apps:
        key_names |= set(REQ_COMMON + REQ_BY_TYPE.get(types[a["id"]], ["Date of Birth"]))
    order = [f.name for f in fields if f.group == "applicant"]
    order += [f.name for f in fields if f.group in PERSON_GROUPS and f.group != "applicant"
              and f.name in key_names]
    cols = [n for n in dict.fromkeys(order)
            if n in key_names or any((a["name"], n) in val for a in apps)
            and any(f.name == n and f.group == "applicant" for f in fields)]
    rows = [[a["id"], a["role"], a["name"]] +
            [_show(val[(a["name"], n)]) if (a["name"], n) in val else NA_TEXT for n in cols]
            for a in apps]
    ws = _sheet(wb, "Applicants", ["Applicant ID", "Role", "Name / Entity"] + cols,
                [13, 14, 34] + [22] * len(cols), rows)
    for ri, a in enumerate(apps, 2):
        for ci, n in enumerate(cols, 4):
            r = val.get((a["name"], n))
            if r and r["flag"]:
                ws.cell(row=ri, column=ci).fill = BAD_FILL if r["flag"].startswith(("CONFLICT", "CHECK")) else WARN_FILL

    # 2. Applicant Type
    nature = {r["holder"]: r["value"] for r in resolved
              if r["field"].name in ("Nature of Business", "Employer Industry", "Business Nature", "Industry")}
    rows = [[a["id"], a["role"], a["name"], shown(details[a["id"]][0]), nature.get(a["name"]),
             details[a["id"]][1], details[a["id"]][2], details[a["id"]][3]] for a in apps]
    _sheet(wb, "Applicant Type", ["Applicant ID", "Role", "Name / Entity", "Type", "Business Nature",
                                  "Status", "Proof", "Note"], [13, 14, 34, 26, 24, 12, 60, 40], rows)

    # 3. Required Documents (a bundled file can satisfy several document types)
    rows, missing = [], []
    for a in apps:
        mine = [d for d in docs if d["holder"] == a["name"] and d["status"] == "OK"]
        for group, label, accept in CHECKLISTS.get(types[a["id"]], CHECKLISTS["Unknown"]):
            ok = {x.lower() for x in accept}
            files = [d["file"] for d in mine
                     if {d["doc_type"].strip().lower(),
                         *[t.strip().lower() for t in d["other_doc_types"]]} & ok]
            rows.append([a["id"], shown(types[a["id"]]), group, label,
                         "Present" if files else "Missing", ", ".join(files)])
            if not files:
                missing.append((a, group, label))
    _sheet(wb, "Required Documents", ["Applicant ID", "Type", "Group", "Document", "Status", "Files"],
           [13, 26, 12, 60, 11, 70], rows)

    # 4. Documents and Values
    rows = []
    for d in docs:
        aid = id_of.get(d["holder"], "Unassigned")
        rows.append([aid, d["holder"] if aid != "Unassigned" else "", d["file"], d["doc_type"],
                     "Document", "Received", d["file"], "", "Read" if d["status"] == "OK" else "Failed"])
        for r in (x for x in raw if x["file"] == d["file"]):
            h = r["holder"] or d["holder"]
            aid2 = id_of.get(h, "Common" if not h else "Unassigned")
            label = f"{r['field'].name} ({r['instance']})" if r["instance"] else r["field"].name
            rows.append([aid2, h if aid2 != "Common" else "Application / Property", d["file"],
                         r["doc_type"], label, r["value"], d["file"], round(r["conf"], 2),
                         STATUS_TEXT[r["status"]]])
    ws = _sheet(wb, "Documents and Values", ["Applicant ID", "Name / Entity", "File", "Document Type",
                                             "Field", "Value", "Source", "Confidence", "Status"],
                [13, 32, 34, 22, 34, 38, 34, 11, 15], rows)
    for row in ws.iter_rows(min_row=2):
        if row[8].value in ("Conflict", "Failed"):
            for c in row:
                c.fill = BAD_FILL
        elif row[8].value == "Low confidence":
            for c in row:
                c.fill = WARN_FILL

    # 5-7. Income Details, Balance Sheet Analysis, Bank Statement
    add_analysis_sheets(wb, result, docs, fields, apps)

    # 8. Data Not Available (checks every group, not just 'applicant')
    rows = []
    for a in apps:
        t = types[a["id"]]
        have = {r["field"].name for r in resolved if r["holder"] == a["name"]}
        for name in REQ_COMMON + REQ_BY_TYPE.get(t, ["Date of Birth"]):
            if name not in have:
                rows.append([a["id"], a["role"], shown(t), name, "Field", "Not found in documents.",
                             "Enter or check this value."])
    for a, group, label in missing:
        rows.append([a["id"], a["role"], shown(types[a["id"]]), label, "Document",
                     f"No {group} document found.", "Upload it, or mark as not needed."])
    for d in docs:
        aid = id_of.get(d["holder"], "Unassigned")
        role = next((a["role"] for a in apps if a["id"] == aid), "")
        if d["status"] != "OK":
            rows.append([aid, role, shown(types.get(aid, "Unknown")), d["file"], "Unreadable file",
                         _short_error(d["status"]), "Upload a clearer copy, or try again."])
        elif not d["items"]:
            rows.append([aid, role, shown(types.get(aid, "Unknown")), d["file"], "Unreadable file",
                         "No data found in this file.", "Check the file or upload a clearer copy."])
    for name, why in skipped:
        rows.append(["Unassigned", "", "", name, "Unreadable file", f"Skipped: {why}.",
                     "Upload as PDF, JPG or PNG."])
    _sheet(wb, "Data Not Available", ["Applicant ID", "Role", "Type", "Item", "Item Type", "Reason",
                                      "Action"], [13, 14, 26, 36, 16, 40, 40], rows)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()