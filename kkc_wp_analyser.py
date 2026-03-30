"""
KKC Workpaper Analyser
======================
Upload any audit workpaper file (PDF, Word, Excel, image, text).
Get a plain-language deficiency report checked against:
  ▸ Inflo Methodology (Planning Steps 1-5, Completion Steps 1-5, R&R)
  ▸ ICAI Standards on Auditing (all 38 SAs, June 2023 Checklist)
  ▸ KKC Audit Manual 2026 (v1.0)

Run:  streamlit run kkc_wp_analyser.py
"""

from __future__ import annotations
import streamlit as st
import anthropic
import pdfplumber
import openpyxl
import base64
import io
import json
import time
import re
from datetime import date
import html as html_module

try:
    from docx import Document as DocxDocument
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    from PIL import Image
    PIL_OK = True
except ImportError:
    PIL_OK = False

# ─────────────────────────────────────────────────────────────────────────────
# BRANDING
# ─────────────────────────────────────────────────────────────────────────────
KKC_GREEN = "#7CB542"
KKC_GREY  = "#808285"

st.set_page_config(
    page_title="KKC Workpaper Analyser",
    page_icon="🔍",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# MASTER KNOWLEDGE BASE  (embedded so Claude has full authority reference)
# ─────────────────────────────────────────────────────────────────────────────

MASTER_RULES = """
╔══════════════════════════════════════════════════════════════════════════════╗
║           KKC AUDIT QUALITY STANDARDS – MASTER REFERENCE                   ║
║   Source 1: Inflo Methodology  |  Source 2: ICAI SAs  |  Source 3: KKC Manual 2026
╚══════════════════════════════════════════════════════════════════════════════╝

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
SECTION A – INFLO AUDIT METHODOLOGY
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

A1. PLANNING STEPS (5 steps in sequence):

STEP 1 – COMMENCE:
  • Acceptance & Continuance workprogram must be completed
  • Independence declarations signed by all team members
  • Initial audit procedures if new engagement
  • Engagement plan finalized (fees, terms, resources)
  • PBC list created for planning phase
  • Non-audit services documented in Advanced Screen
  • Pre-conditions of audit assessed (SA 210)

STEP 2 – UNDERSTAND:
  • Understanding the Entity advanced screen completed
  • Understanding Internal Control advanced screen completed (5 COSO components)
  • Business Processes advanced screen with walkthroughs
  • Accounting Estimates identified and documented
  • Materiality workprogram completed (overall, performance, SAD threshold)
  • IT systems documented including ERP name, interfaces, key reports
  • Service organisations (RTA, outsourced processing) identified

STEP 3 – IDENTIFY & ASSESS:
  • Planning Analytics / Flux performed on Trial Balance
  • Going Concern workprogram completed
  • Fraud workprogram completed
  • Related Parties workprogram completed and Advanced Screen maintained
  • Litigation & Claims assessed
  • Risk Assessment (R&R Area) scoped and risks identified
  • Internal Team Meeting held and documented (Advanced Screen)
  • InfloHi used or manual risk assessment done
  • Risk levels assigned using L×M (Likelihood × Magnitude, 1-5 each)
  • Risk Classification: SCOTABD / Material Only / Other
  • Risk Levels: None (L×M=0) | Normal (1-5) | Elevated (6-10) | Significant-Fraud/Error/Other (12+)

STEP 4 – RESPOND:
  • Audit Plan workprogram completed
  • ITGC approach documented
  • Internal Audit reliance decision documented (if applicable)
  • Specialist/expert involvement planned
  • Data analytics approach documented
  • Controls testing approach finalized
  • External confirmation plan documented
  • Risk & Response Area FINALIZED (after this, changes need justifications)
  • 6 response types used: Accounting Estimates | Controls | SADAs | SAPs | Substantive Tests of Detail | Other

STEP 5 – APPROVE (Planning):
  • Planning Communications workprogram
  • Planning Approval: Engagement Leader
  • Planning Approval: Quality Reviewer (if high risk / listed entity)
  • Audit Planning Report prepared and sent to TCWG

A2. COMPLETION STEPS (5 steps):

STEP 1 – REVISIT:
  • Materiality reassessed with updated data
  • Risks and responses updated
  • Independence updated
  • Non-audit services updated
  • Completion timeline and PBC list created

STEP 2 – CONCLUDE:
  • All misstatements and findings assessed and concluded
  • Concluding analytical procedures performed
  • Subsequent events reviewed (minutes, management accounts, external info)
  • Management Representation Letter obtained (dated on/near report date)
  • Audit Conclusion Report prepared and communicated to TCWG

STEP 3 – REPORT:
  • Audit opinion form determined
  • KAMs identified for listed entities (SA 701)
  • Emphasis of Matter / Other Matter paragraphs considered
  • Going concern paragraph if applicable
  • Report reviewed by appropriate levels

STEP 4 – APPROVE (Completion):
  • Engagement Leader approval
  • EQCR approval (before report date, if listed/high risk)
  • Completion procedures extended to report date

STEP 5 – COMPLETE:
  • Audit file assembled within 60 days of report date

A3. RISK & RESPONSE AREA RULES:
  • SCOTABD: Significant Class of Transactions, Account Balance or Disclosure
  • Each SCOTABD risk needs: Likelihood (1-5), Magnitude (1-5), Justification
  • L×M=1-5 → Normal | 6-10 → Elevated | 12+ → Significant
  • Significant risks split into: Significant-Fraud | Significant-Error | Significant-Other
  • Each risk needs planned responses from 6 categories
  • After R&R finalization: changes tracked with user/date/justification
  • Assertions (B/S): Existence, Completeness, Rights & Obligations, Valuation & Allocation
  • Assertions (P&L): Occurrence, Accuracy, Cutoff, Completeness, Classification

A4. AREA-SPECIFIC RULES:

REVENUE:
  • Risk of fraud in revenue recognition: ALWAYS Significant-Fraud (presumed per SA 240 Para 26)
  • Revenue tested at disaggregated level (by product/segment/geography/month)
  • Substantive analytical procedures RARELY sufficient as sole response
  • Occurrence and Accuracy are priority assertions

CASH & CASH EQUIVALENTS:
  • Bank confirmation for all significant accounts
  • Bank reconciliation testing
  • Closed accounts also confirmed
  • Foreign currency translated correctly

TRADE RECEIVABLES:
  • Confirmation of balances or individual invoices
  • ECL/bad debt provision tested
  • Credit notes after period end tested
  • Cutoff testing around period end

PP&E / INTANGIBLES:
  • Movement schedule reconciled
  • Depreciation/amortisation recalculated
  • Physical existence verified
  • Impairment indicators assessed (Ind AS 36)

BORROWINGS:
  • Lender confirmations
  • Covenant compliance
  • Interest accrual cutoff
  • Classification (current/non-current)

RELATED PARTY TRANSACTIONS:
  • Complete list per Ind AS 24: subsidiaries, associates, JVs, KMP, close family, PF/Gratuity Trusts
  • PF/Gratuity Trusts COMMONLY MISSED – always flag if not included
  • SEBI LODR Reg. 23: AC approval + shareholder approval for material RPTs
  • Arm's length assessment

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
SECTION B – ICAI STANDARDS ON AUDITING (Key Requirements)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

SA 200: Reasonable assurance. Professional scepticism throughout. Audit objectives must be clear.

SA 210: Pre-conditions assessed. Engagement letter signed. No scope limitation accepted.

SA 220 – QUALITY CONTROL:
  ✦ Engagement Partner takes responsibility for overall quality
  ✦ Independence confirmed for all team members
  ✦ EQCR MANDATORY for listed entities and high-risk clients
  ✦ EQCR must be completed BEFORE audit report date
  ✦ Differences of opinion documented and resolved

SA 230 – DOCUMENTATION:
  ✦ Identifies: client, period, area, preparer, date, reviewer
  ✦ Sufficient for experienced auditor to understand: (a) work done, (b) evidence, (c) conclusions
  ✦ Significant matters and professional judgments documented
  ✦ Audit file assembled within 60 days of report date
  ✦ No substantive changes after final assembly

SA 240 – FRAUD:
  ✦ MANDATORY: Management override of controls = ALWAYS a Significant Risk on ALL engagements (Para 31)
  ✦ PRESUMED: Revenue recognition fraud risk = Significant unless documented rebuttal (Para 26-27)
  ✦ Engagement team discussion on fraud susceptibility (Para 15, SA 315)
  ✦ Inquiries of management, TCWG, internal audit on known/suspected fraud (Para 17-21)
  ✦ Journal entries tested for appropriateness including year-end entries (Para 32a)
  ✦ Accounting estimates reviewed for management bias (Para 32b)
  ✦ Significant unusual transactions assessed for business rationale (Para 32c)
  ✦ Unpredictability built into audit procedures (Para 29)

SA 250: Laws and regulations understood. Non-compliance assessed. TCWG communicated.

SA 260: TCWG communicated on: scope, significant findings, internal control deficiencies, independence.

SA 265: Significant deficiencies in internal control communicated to TCWG and management in writing.

SA 300 – PLANNING:
  ✦ Overall audit strategy documented
  ✦ Detailed audit plan prepared
  ✦ Changes to plan documented with reasons
  ✦ Planning analytics performed

SA 315 (Revised 2021) – RISK IDENTIFICATION:
  ✦ 5 components of internal control (COSO): Control Environment, Risk Assessment Process,
    Control Activities, Information & Communication, Monitoring Activities
  ✦ IT environment assessed separately – identify IT applications relevant to financial reporting
  ✦ IT-related risks assessed: access management, change management, computer operations
  ✦ Rule 11(g) Companies (Accounts) Rules: ALL companies using accounting software MUST maintain
    audit trail (edit log). Non-compliance must be evaluated and reported in audit report
  ✦ Entity understanding: business model, industry, regulatory, ownership, governance, KMP
  ✦ Risks at FS level and assertion level identified and assessed
  ✦ Significant risks require specific further procedures (cannot rely on controls alone)
  ✦ Business processes documented with walkthroughs for significant processes

SA 320 – MATERIALITY:
  ✦ Overall materiality determined with documented basis (typically % of PBT / Revenue / Total Assets)
  ✦ Performance materiality set lower than overall (typically 50-75% of overall)
  ✦ Clearly trivial threshold set (typically 5% of overall materiality)
  ✦ Basis for choice of benchmark documented
  ✦ Revision during audit documented with reasons

SA 330 – RESPONSES:
  ✦ Overall responses to FS-level risks
  ✦ Specific responses to assertion-level risks
  ✦ MANDATORY: Substantive procedures for EACH material FSLI regardless of controls assessment (Para 18)
  ✦ For significant risks: primarily substantive procedures (Para 21)
  ✦ Tests of controls if relying on controls
  ✦ Conclusion on sufficiency and appropriateness of evidence

SA 402: Service organisations identified. SOC report obtained or direct testing performed.
        Complementary user entity controls (CUECs) identified and tested.

SA 450: All misstatements accumulated. Management informed. Corrected/uncorrected documented.
        Aggregate evaluated for materiality.

SA 500: Evidence sufficient and appropriate. Sources assessed for reliability.

SA 505: External confirmations – design, control, response evaluation.

SA 520 – ANALYTICAL PROCEDURES:
  ✦ Expectation developed independently BEFORE comparing to actual
  ✦ Investigation threshold set and documented
  ✦ Unusual differences investigated and corroborated (don't just accept management explanation)
  ✦ Overall review at completion stage
  ✦ NOT sole response to significant risks

SA 530: Sampling methodology documented. Sample size determined. Results evaluated.

SA 540 – ACCOUNTING ESTIMATES:
  ✦ All estimates identified (ECL, impairment, provisions, fair values)
  ✦ Management's process evaluated
  ✦ Significant assumptions challenged
  ✦ Retrospective review of prior year estimates
  ✦ For NBFC: ECL model (Ind AS 109) assessed – Stage 1/2/3 classification, PD, LGD, EAD

SA 550 – RELATED PARTIES:
  ✦ Complete list obtained: parent, subsidiaries, associates, JVs, KMP, close family, PF/Gratuity Trusts
  ✦ PF/Gratuity Trusts MANDATORY in RPT list (Ind AS 24 Para 9(b))
  ✦ NEDs who receive remuneration = KMP (commonly missed)
  ✦ Procedures to find undisclosed RPTs
  ✦ Significant RPTs: arm's length assessed
  ✦ SEBI LODR Reg. 23 compliance for listed entities (AC approval + shareholder approval)
  ✦ Written management representation on completeness

SA 560: Subsequent events reviewed to report date. Board minutes, management accounts, external info.

SA 570: Going concern assessment. Minimum 12 months from balance sheet date.
        Stress testing if indicators exist. Disclosures adequate.

SA 580: Management Representation Letter – dated near report date, signed by appropriate management,
        covers all SA-required representations plus engagement-specific matters.

SA 610: Internal audit relevance, competence, objectivity assessed.
        Planned reliance on IA work documented.

SA 620: Expert involvement documented. Independence and competence assessed.
        Expert's scope agreed in writing.

SA 700 / 701 / 705 / 706:
  ✦ Audit opinion form correct (unmodified/qualified/adverse/disclaimer)
  ✦ KAMs communicated for listed entities (SA 701) – with description, auditor response, outcome
  ✦ Emphasis of Matter / Other Matter if applicable
  ✦ Going concern uncertainty paragraph if applicable
  ✦ CARO 2020 requirements addressed if applicable

SA 720: Other information in annual report reviewed for material inconsistencies.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
SECTION C – KKC AUDIT MANUAL 2026
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

C1. ENGAGEMENT MANAGEMENT (§4):
  ✦ EP takes responsibility for overall quality (§4.1)
  ✦ EQCR for listed entities and high-risk clients – assigned by KKC QC Team (§4.8)
  ✦ Entity Risk Level categorised: High / Medium / Low
  ✦ High Risk → mandatory EQCR via KKC Quality Control Team
  ✦ Direction to ET covers: responsibilities, objectives, entity nature, risk issues,
    detailed approach, scope, timelines, materiality, significant risks (§4.9)
  ✦ Internal Team Meeting must cover 20+ agenda items per §4.9 including:
    - Scope and reporting objectives
    - Previous year outcome
    - Entity understanding (entity, IT, IC, estimates, PAR, RPT, fraud, going concern)
    - Materiality
    - Identification of significant accounts
    - Significant risks identified
    - Risk Assessment Matrix discussion
    - Comprehensive Audit Programme and timelines
    - Details of experts / internal audit reliance / service org
    - External confirmations plan
    - Sampling approach
    - Use of CAAT
    - Unpredictability factor
  ✦ EP review: reviews critical judgments, significant risks, other important areas (§4.10)
  ✦ EP review documented in Inflo or Internal Clearance Memorandum
  ✦ Differences of opinion documented on Form QC2 (§4.13-4.14)
  ✦ Consultation on difficult/contentious matters (§4.11-4.12)

C2. ENGAGEMENT LETTER (§5):
  ✦ Pre-conditions of audit assessed (§5.1-5.6)
  ✦ Engagement letter signed – no scope limitation accepted
  ✦ Non-objection certificate from outgoing auditor reviewed

C3. PLANNING (§8-14):
  ✦ Entity understanding documented in Inflo Advanced Screens
  ✦ IT assessment form completed
  ✦ Rule 11(g) audit trail assessment MANDATORY for all companies using accounting software
  ✦ Business process walkthroughs for significant areas
  ✦ Materiality document: basis, benchmark, overall, performance, SAD
  ✦ PAR linked to risk register
  ✦ Related party list maintained and accessible throughout
  ✦ Fraud risk assessment (incentives, opportunities, rationalisation)
  ✦ Going concern preliminary assessment

C4. WORKPAPER QUALITY STANDARDS:
  ✦ Each workpaper must state: client name, financial year, area, preparer name, date, reviewer
  ✦ Workpaper must have clear objective/scope statement
  ✦ Conclusion must be clearly stated
  ✦ Cross-references to evidence must be clear
  ✦ Reviewer sign-off must be present
  ✦ Risk-linked: workpaper must identify which risk(s) it addresses
  ✦ Assertions tested must be stated
  ✦ Sampling details: population, method, sample size, items selected, exceptions noted

C5. NBFC/BFSI SPECIFIC (KKC BFSI Practice):
  ✦ NIM, GNPA, NNPA, PCR, CRAR, LCR must be in PAR for NBFC/Banking
  ✦ ECL model assessment: Stage 1/2/3 classification, PD/LGD/EAD reasonableness
  ✦ RBI Master Directions compliance assessed
  ✦ ALM (Asset Liability Management) gaps noted
  ✦ Concentration risk in loan portfolio assessed
  ✦ Related party lending (connected lending) assessed

C6. LISTED ENTITIES:
  ✦ SEBI LODR compliance assessed
  ✦ Quarterly limited review workpapers also maintained
  ✦ EQCR mandatory
  ✦ KAMs to be discussed with EQCR reviewer
  ✦ RPT – SEBI LODR Reg. 23 AC approval and shareholder approval verified

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
SECTION D – COMMON DEFICIENCIES (RED FLAGS)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

D1. DOCUMENTATION GAPS:
  - No clear objective/scope at top of workpaper
  - No conclusion stated at end
  - No preparer / reviewer / date
  - Client name or FY missing
  - Cross-references vague or absent

D2. PLANNING GAPS:
  - Management override risk not in risk register (CRITICAL – SA 240 Para 31)
  - Revenue recognition fraud not addressed (CRITICAL – SA 240 Para 26)
  - Materiality not computed or basis not documented
  - No internal team meeting documentation
  - Related party list missing PF/Gratuity Trusts
  - IT environment assessment absent
  - Rule 11(g) audit trail not assessed

D3. RISK ASSESSMENT GAPS:
  - Risk level not linked to L×M scores
  - Risks documented without assertion-level linkage
  - Generic/copy-paste risk descriptions without entity-specific tailoring
  - No connection between PAR findings and risk register
  - No documentation of how prior year risks were updated

D4. SUBSTANTIVE PROCEDURE GAPS:
  - Analytical procedures as SOLE response to significant risks
  - No expectation developed before comparing actuals (SA 520)
  - No investigation threshold documented
  - Management explanations accepted without corroboration
  - Sample size not justified
  - Population not clearly defined

D5. COMPLETION GAPS:
  - No subsequent events review documented
  - Management representation letter absent or not dated properly
  - Misstatements schedule incomplete or not evaluated for materiality
  - No concluding analytical procedures
  - EQCR not completed before audit report date

D6. NBFC-SPECIFIC GAPS:
  - ECL model not challenged (assumptions, staging criteria, PD/LGD)
  - Stage 2 watch-list criteria not documented
  - GNPA/NPA movement not explained
  - RBI inspection/audit report observations not addressed
  - Connected lending / related party loans not separately identified
"""

# ─────────────────────────────────────────────────────────────────────────────
# FILE EXTRACTION FUNCTIONS
# ─────────────────────────────────────────────────────────────────────────────

def extract_pdf(file_bytes: bytes) -> tuple[str, list]:
    """Return (text, list_of_page_images_base64)."""
    text   = ""
    images = []
    try:
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                t = page.extract_text() or ""
                text += t + "\n"
    except Exception as e:
        text = f"[PDF extraction error: {e}]"
    return text, images


def extract_docx(file_bytes: bytes) -> str:
    if not DOCX_OK:
        return "[python-docx not installed]"
    try:
        doc  = DocxDocument(io.BytesIO(file_bytes))
        lines = []
        for para in doc.paragraphs:
            if para.text.strip():
                lines.append(para.text)
        # Tables
        for table in doc.tables:
            for row in table.rows:
                cells = [c.text.strip() for c in row.cells if c.text.strip()]
                if cells:
                    lines.append(" | ".join(cells))
        return "\n".join(lines)
    except Exception as e:
        return f"[DOCX extraction error: {e}]"


def extract_xlsx(file_bytes: bytes) -> str:
    try:
        wb   = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        rows = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows.append(f"\n=== Sheet: {sheet_name} ===")
            for row in ws.iter_rows(values_only=True):
                cells = [str(c) if c is not None else "" for c in row]
                # Skip completely empty rows
                if any(c.strip() for c in cells):
                    rows.append(" | ".join(cells))
        return "\n".join(rows)
    except Exception as e:
        return f"[Excel extraction error: {e}]"


def extract_image_b64(file_bytes: bytes) -> str:
    """Return base64-encoded image for Claude vision."""
    return base64.standard_b64encode(file_bytes).decode("utf-8")


def process_uploaded_file(uploaded_file) -> dict:
    """
    Returns dict with:
      name, ext, text (str), image_b64 (str|None), media_type (str|None)
    """
    name  = uploaded_file.name
    ext   = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    data  = uploaded_file.read()

    text       = ""
    image_b64  = None
    media_type = None

    if ext == "pdf":
        text, _ = extract_pdf(data)
    elif ext in ("docx", "doc"):
        text = extract_docx(data)
    elif ext in ("xlsx", "xls", "xlsm"):
        text = extract_xlsx(data)
    elif ext in ("csv", "txt", "md"):
        text = data.decode("utf-8", errors="ignore")
    elif ext in ("png", "jpg", "jpeg", "gif", "webp", "bmp"):
        media_type = {
            "png":  "image/png",
            "jpg":  "image/jpeg",
            "jpeg": "image/jpeg",
            "gif":  "image/gif",
            "webp": "image/webp",
            "bmp":  "image/png",  # convert via PIL if needed
        }.get(ext, "image/png")
        image_b64 = extract_image_b64(data)
        text = f"[Image file: {name}]"
    else:
        try:
            text = data.decode("utf-8", errors="ignore")
        except Exception:
            text = f"[Cannot read file: {name}]"

    return {
        "name":       name,
        "ext":        ext,
        "text":       text[:50000],   # cap at 50k chars per file
        "image_b64":  image_b64,
        "media_type": media_type,
        "size_kb":    round(len(data) / 1024, 1),
    }


# ─────────────────────────────────────────────────────────────────────────────
# SYSTEM PROMPT
# ─────────────────────────────────────────────────────────────────────────────

SYSTEM_PROMPT = f"""You are a Senior Audit Quality Partner at KKC & Associates LLP, Mumbai.
You have 25 years of experience in statutory audit of listed companies, NBFCs, banks, and insurance companies.
You are reviewing audit workpapers prepared by the engagement team.

Your job is to:
1. Read the workpaper content carefully.
2. Check it against the three authority documents below.
3. Report your findings in plain, simple English that a junior CA or article clerk can understand.

══════════════════════════════════════════════════════════════
YOUR AUTHORITY DOCUMENTS (check workpaper against THESE):
══════════════════════════════════════════════════════════════
{MASTER_RULES}
══════════════════════════════════════════════════════════════

YOUR OUTPUT FORMAT (return ONLY this JSON, no other text):
{{
  "workpaper_type": "string – what type of workpaper is this (e.g. PAR, Risk Assessment, Bank Confirmation, ECL Testing, etc.)",
  "overall_status": "COMPLIANT" | "MINOR DEFICIENCIES" | "MAJOR DEFICIENCIES" | "CRITICAL ISSUES",
  "summary": "2-3 sentence plain English summary of what the workpaper covers and your overall verdict",
  "deficiencies": [
    {{
      "severity": "CRITICAL" | "MAJOR" | "MINOR",
      "area": "which SA / Inflo step / KKC Manual section this relates to",
      "what_is_wrong": "plain English description of the problem – be specific, not generic",
      "why_it_matters": "why this gap is important – risk or consequence",
      "how_to_fix": "specific step-by-step instructions to correct this – practical and actionable",
      "reference": "SA para / Inflo step / KKC Manual section"
    }}
  ],
  "compliant_aspects": [
    "list of things the workpaper has done correctly – be specific"
  ],
  "priority_actions": [
    "Top 3-5 immediate actions the preparer must take, in order of priority"
  ],
  "good_practices_to_add": [
    "Additional good practices that would elevate this workpaper from adequate to excellent"
  ]
}}

IMPORTANT RULES:
- Be specific to what you actually SEE in the workpaper – do not flag hypothetical issues
- If something is missing or unclear, flag it as a deficiency
- Use simple plain language – avoid jargon wherever possible
- For CRITICAL issues: management override risk absent, revenue fraud not addressed, EQCR missing
- Always check: (1) header info complete? (2) objective stated? (3) conclusion stated? (4) assertions addressed?
- For NBFC clients: also check ECL, GNPA, CRAR, NIM ratios if PAR workpaper
- For listed entities: check EQCR, KAMs, SEBI LODR
- Return ONLY the JSON. No markdown. No explanation outside JSON."""


# ─────────────────────────────────────────────────────────────────────────────
# CLAUDE API CALL
# ─────────────────────────────────────────────────────────────────────────────

def analyse_with_claude(
    api_key: str,
    files: list[dict],
    extra_context: str,
    retries: int = 2,
) -> str:
    """Build message with all file content and call Claude."""
    if not api_key:
        return json.dumps({
            "workpaper_type": "Unknown",
            "overall_status": "CRITICAL ISSUES",
            "summary": "No API key provided.",
            "deficiencies": [],
            "compliant_aspects": [],
            "priority_actions": ["Add your Anthropic API key in the sidebar."],
            "good_practices_to_add": [],
        })

    # Build the user message content blocks
    content_blocks = []

    # Text intro
    intro_text = f"""Please analyse the following audit workpaper(s) and return your findings as JSON.

ENGAGEMENT CONTEXT:
{extra_context}

NUMBER OF FILES: {len(files)}
"""
    content_blocks.append({"type": "text", "text": intro_text})

    # Add each file
    for i, f in enumerate(files, 1):
        file_header = f"\n\n{'='*60}\nFILE {i}: {f['name']} ({f['size_kb']} KB)\n{'='*60}\n"

        if f["image_b64"] and f["media_type"]:
            # Image file – use vision
            content_blocks.append({"type": "text", "text": file_header})
            content_blocks.append({
                "type": "image",
                "source": {
                    "type":       "base64",
                    "media_type": f["media_type"],
                    "data":       f["image_b64"],
                },
            })
        else:
            # Text file
            file_text = file_header + (f["text"] or "[No text extracted]")
            content_blocks.append({"type": "text", "text": file_text})

    content_blocks.append({
        "type": "text",
        "text": "\n\nNow analyse all the above workpaper content and return ONLY the JSON response.",
    })

    for attempt in range(retries + 1):
        try:
            client = anthropic.Anthropic(api_key=api_key)
            msg = client.messages.create(
                model="claude-sonnet-4-6",
                max_tokens=16000,
                system=SYSTEM_PROMPT,
                messages=[{"role": "user", "content": content_blocks}],
            )
            return msg.content[0].text
        except anthropic.RateLimitError:
            if attempt < retries:
                st.toast("Rate limit – waiting 15s …", icon="⏳")
                time.sleep(15)
            else:
                return json.dumps({"error": "Rate limit. Please wait and retry."})
        except anthropic.BadRequestError as e:
            msg = str(e)
            if "credit balance is too low" in msg or "billing" in msg.lower():
                return json.dumps({"error": "BILLING: Your Anthropic API credit balance is too low. Please top up at console.anthropic.com → Plans & Billing."})
            return json.dumps({"error": msg})
        except Exception as e:
            return json.dumps({"error": str(e)})
    return json.dumps({"error": "Failed after retries."})


# ─────────────────────────────────────────────────────────────────────────────
# RESULT RENDERER
# ─────────────────────────────────────────────────────────────────────────────

STATUS_COLOURS = {
    "COMPLIANT":           ("#28a745", "✅"),
    "MINOR DEFICIENCIES":  ("#fd7e14", "⚠️"),
    "MAJOR DEFICIENCIES":  ("#dc3545", "❌"),
    "CRITICAL ISSUES":     ("#6f0000", "🚨"),
}

SEVERITY_COLOURS = {
    "CRITICAL": "#dc3545",
    "MAJOR":    "#fd7e14",
    "MINOR":    "#ffc107",
}


def render_results(raw: str):
    """Parse JSON from Claude and render a nice report."""
    # ── DEBUG EXPANDER ───────────────────────────────────────────────────────
    with st.expander("🔍 Debug: Raw API response", expanded=False):
        st.code(raw[:5000], language="json")

    # Strip markdown fences if present
    raw = re.sub(r"```json\s*", "", raw)
    raw = re.sub(r"```\s*", "", raw)

    try:
        start = raw.find("{")
        end   = raw.rfind("}") + 1
        if start == -1 or end <= start:
            st.error("No JSON object found in API response.")
            return
        data  = json.loads(raw[start:end])
    except Exception as ex:
        st.warning(f"Response may be truncated (max_tokens hit). Attempting partial parse… ({ex})")
        # Try to recover by truncating to the last complete top-level field
        try:
            fragment = raw[raw.find("{"):]
            # Find last complete comma-separated entry by walking back from end
            for i in range(len(fragment) - 1, 0, -1):
                if fragment[i] in (",", "{"):
                    candidate = fragment[:i] + "\n}}"  # close deficiencies array + root object
                    try:
                        data = json.loads(candidate)
                        st.warning("⚠️ Response was truncated — some deficiencies may be missing. Increase credits or split the workpaper.")
                        break
                    except Exception:
                        continue
            else:
                st.error(f"Could not parse the AI response even after recovery: {ex}")
                st.code(raw[:3000])
                return
        except Exception:
            st.error(f"Could not parse the AI response: {ex}")
            st.code(raw[:3000])
            return

    # ── API ERROR CHECK ──────────────────────────────────────────────────────
    if "error" in data and len(data) == 1:
        err = data["error"]
        if err.startswith("BILLING:"):
            st.error(f"💳 {err[len('BILLING:'):].strip()}", icon="💳")
        else:
            st.error(f"API Error: {err}")
        return

    with st.expander("🔍 Debug: Parsed JSON keys", expanded=False):
        st.json({k: (v if not isinstance(v, list) else f"[{len(v)} items]") for k, v in data.items()})

    # ── HEADER ──────────────────────────────────────────────────────────────
    status = data.get("overall_status", "Unknown")
    colour, icon = STATUS_COLOURS.get(status, ("#808285", "ℹ️"))

    e = html_module.escape
    wp_type  = e(data.get("workpaper_type", "Unknown"))
    summary  = e(data.get("summary", ""))
    st.markdown(
        f"<div style='background:{colour}18;border:2px solid {colour};border-radius:10px;"
        f"padding:18px 24px;margin-bottom:16px;'>"
        f"<div style='font-size:22px;font-weight:700;color:{colour};'>{icon} {e(status)}</div>"
        f"<div style='font-size:13px;color:{colour};margin-top:2px;'>Workpaper Type: <b>{wp_type}</b></div>"
        f"<div style='font-size:13px;color:#333;margin-top:8px;'>{summary}</div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    # ── PRIORITY ACTIONS ────────────────────────────────────────────────────
    priority = data.get("priority_actions", [])
    if priority:
        st.markdown(f"### 🎯 Priority Actions")
        for i, action in enumerate(priority, 1):
            st.markdown(
                f"<div style='background:#fff3cd;border-left:4px solid #ffc107;border-radius:4px;"
                f"padding:8px 14px;margin-bottom:6px;'>"
                f"<b style='color:#856404;'>Action {i}:</b> {e(action)}</div>",
                unsafe_allow_html=True,
            )

    # ── DEFICIENCIES ─────────────────────────────────────────────────────────
    deficiencies = data.get("deficiencies", [])
    if deficiencies:
        # Sort: CRITICAL first, then MAJOR, then MINOR
        order = {"CRITICAL": 0, "MAJOR": 1, "MINOR": 2}
        deficiencies.sort(key=lambda x: order.get(x.get("severity","MINOR"), 3))

        st.markdown(f"### ❌ Deficiencies Found ({len(deficiencies)})")
        for i, d in enumerate(deficiencies, 1):
            sev    = d.get("severity", "MINOR")
            sev_c  = SEVERITY_COLOURS.get(sev, "#808285")
            with st.expander(
                f"{i}. [{sev}] {d.get('what_is_wrong','')[:80]}",
                expanded=(sev == "CRITICAL"),
            ):
                col1, col2 = st.columns([1, 1])
                with col1:
                    st.markdown(
                        f"<span style='background:{sev_c};color:white;border-radius:4px;"
                        f"padding:2px 8px;font-size:11px;font-weight:bold;'>{e(sev)}</span>"
                        f"&nbsp;&nbsp;<b>Area:</b> {e(d.get('area',''))}",
                        unsafe_allow_html=True,
                    )
                    st.markdown(f"**📌 What is wrong:**")
                    st.markdown(d.get("what_is_wrong",""))
                    st.markdown(f"**⚠️ Why it matters:**")
                    st.markdown(d.get("why_it_matters",""))
                with col2:
                    st.markdown(f"**🔧 How to fix it:**")
                    fix_text = d.get("how_to_fix", "")
                    # Format numbered steps nicely
                    for step in fix_text.split("\n"):
                        if step.strip():
                            st.markdown(f"• {step.strip()}")
                    st.markdown(
                        f"<span style='font-size:11px;color:#808285;'>"
                        f"📖 Reference: {e(d.get('reference',''))}</span>",
                        unsafe_allow_html=True,
                    )
    else:
        st.success("No deficiencies found! The workpaper appears to be compliant.")

    # ── COMPLIANT ASPECTS ────────────────────────────────────────────────────
    compliant = data.get("compliant_aspects", [])
    if compliant:
        with st.expander(f"✅ What is done correctly ({len(compliant)} items)", expanded=False):
            for item in compliant:
                st.markdown(
                    f"<div style='background:#e8f5e9;border-left:3px solid #28a745;"
                    f"border-radius:3px;padding:5px 10px;margin-bottom:4px;font-size:12px;'>✅ {e(item)}</div>",
                    unsafe_allow_html=True,
                )

    # ── GOOD PRACTICES TO ADD ────────────────────────────────────────────────
    good = data.get("good_practices_to_add", [])
    if good:
        with st.expander("💡 Good practices to elevate this workpaper", expanded=False):
            for item in good:
                st.markdown(f"💡 {item}")

    # ── DEFICIENCY SUMMARY TABLE ─────────────────────────────────────────────
    if deficiencies:
        st.markdown("---")
        st.markdown("### 📊 Deficiency Summary")
        c, m, mi = 0, 0, 0
        for d in deficiencies:
            s = d.get("severity","")
            if s == "CRITICAL": c += 1
            elif s == "MAJOR":  m += 1
            else:               mi += 1
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("🚨 Critical", c)
        col2.metric("❌ Major",    m)
        col3.metric("⚠️ Minor",   mi)
        col4.metric("Total",       c + m + mi)

    return data


# ─────────────────────────────────────────────────────────────────────────────
# EXPORT REPORT AS TEXT
# ─────────────────────────────────────────────────────────────────────────────

def build_text_report(data: dict, ctx: dict, filenames: list) -> str:
    lines = [
        "KKC & ASSOCIATES LLP – WORKPAPER REVIEW REPORT",
        "=" * 60,
        f"Client:       {ctx.get('client','N/A')}",
        f"Industry:     {ctx.get('industry','N/A')}",
        f"FY:           {ctx.get('fy','N/A')}",
        f"Reviewed by:  {ctx.get('reviewer','N/A')}",
        f"Date:         {date.today().strftime('%d %B %Y')}",
        f"Files:        {', '.join(filenames)}",
        "=" * 60,
        f"\nWORKPAPER TYPE: {data.get('workpaper_type','')}",
        f"OVERALL STATUS: {data.get('overall_status','')}",
        f"\nSUMMARY:\n{data.get('summary','')}",
        "\n" + "─" * 60,
        "PRIORITY ACTIONS",
        "─" * 60,
    ]
    for i, a in enumerate(data.get("priority_actions",[]), 1):
        lines.append(f"{i}. {a}")

    lines += ["\n" + "─"*60, "DEFICIENCIES", "─"*60]
    for i, d in enumerate(data.get("deficiencies",[]), 1):
        lines += [
            f"\n{i}. [{d.get('severity','')}] – {d.get('area','')}",
            f"   PROBLEM:    {d.get('what_is_wrong','')}",
            f"   WHY:        {d.get('why_it_matters','')}",
            f"   FIX:        {d.get('how_to_fix','')}",
            f"   REFERENCE:  {d.get('reference','')}",
        ]

    lines += ["\n" + "─"*60, "COMPLIANT ASPECTS", "─"*60]
    for c in data.get("compliant_aspects",[]):
        lines.append(f"✓ {c}")

    lines += ["\n" + "─"*60, "GOOD PRACTICES TO ADD", "─"*60]
    for g in data.get("good_practices_to_add",[]):
        lines.append(f"• {g}")

    lines += [
        "\n" + "="*60,
        "Basis: Inflo Methodology | ICAI SA Checklist 2023 | KKC Audit Manual 2026",
        "="*60,
    ]
    return "\n".join(lines)


# ─────────────────────────────────────────────────────────────────────────────
# EXPORT REPORT AS EXCEL
# ─────────────────────────────────────────────────────────────────────────────

def build_excel_report(data: dict, ctx: dict, filenames: list) -> bytes:
    wb = openpyxl.Workbook()

    # ── Colour palette ───────────────────────────────────────────────────────
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    GREEN       = "7CB542"
    GREY        = "808285"
    YELLOW_BG   = "FFF3CD"
    YELLOW_BORD = "FFC107"
    CRITICAL_C  = "DC3545"
    MAJOR_C     = "FD7E14"
    WHITE       = "FFFFFF"

    SEV_FILL = {
        "CRITICAL": PatternFill("solid", fgColor=CRITICAL_C),
        "MAJOR":    PatternFill("solid", fgColor=MAJOR_C),
        "MINOR":    PatternFill("solid", fgColor=YELLOW_BORD),
    }
    SEV_FONT = {
        "CRITICAL": Font(bold=True, color=WHITE),
        "MAJOR":    Font(bold=True, color=WHITE),
        "MINOR":    Font(bold=True, color="333333"),
    }

    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def hdr_font(size=11, bold=True, color=WHITE):
        return Font(name="Calibri", size=size, bold=bold, color=color)

    def cell_font(size=10, bold=False, color="222222"):
        return Font(name="Calibri", size=size, bold=bold, color=color)

    def wrap_align(horizontal="left"):
        return Alignment(wrap_text=True, vertical="top", horizontal=horizontal)

    def set_col_width(ws, col, width):
        ws.column_dimensions[get_column_letter(col)].width = width

    # ════════════════════════════════════════════════════════════════════════
    # SHEET 1 – SUMMARY
    # ════════════════════════════════════════════════════════════════════════
    ws = wb.active
    ws.title = "Summary"

    # Header banner
    ws.merge_cells("A1:D1")
    ws["A1"] = "KKC & ASSOCIATES LLP – WORKPAPER REVIEW REPORT"
    ws["A1"].fill = PatternFill("solid", fgColor=GREEN)
    ws["A1"].font = hdr_font(14)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # Engagement details
    eng_rows = [
        ("Client",        ctx.get("client", "N/A")),
        ("Industry",      ctx.get("industry", "N/A")),
        ("Financial Year",ctx.get("fy", "N/A")),
        ("Reviewed by",   ctx.get("reviewer", "N/A")),
        ("Date",          date.today().strftime("%d %B %Y")),
        ("Files",         ", ".join(filenames)),
        ("Workpaper Type",data.get("workpaper_type", "")),
        ("Overall Status",data.get("overall_status", "")),
    ]
    for r, (label, value) in enumerate(eng_rows, 2):
        ws.cell(r, 1, label).font  = cell_font(bold=True)
        ws.cell(r, 1).fill         = PatternFill("solid", fgColor="F2F2F2")
        ws.cell(r, 1).border       = border
        ws.cell(r, 2, value).font  = cell_font()
        ws.cell(r, 2).border       = border
        ws.cell(r, 2).alignment    = wrap_align()
        ws.merge_cells(f"B{r}:D{r}")

    # Status cell colour
    status_row = 9  # "Overall Status" is row 9
    status_val = data.get("overall_status", "")
    status_colours = {
        "COMPLIANT":          "28A745",
        "MINOR DEFICIENCIES": "FD7E14",
        "MAJOR DEFICIENCIES": "DC3545",
        "CRITICAL ISSUES":    "6F0000",
    }
    if status_val in status_colours:
        ws.cell(status_row, 2).fill = PatternFill("solid", fgColor=status_colours[status_val])
        ws.cell(status_row, 2).font = cell_font(bold=True, color=WHITE)

    # Summary text
    summary_row = len(eng_rows) + 3
    ws.cell(summary_row, 1, "SUMMARY").font = cell_font(bold=True)
    ws.cell(summary_row, 1).fill = PatternFill("solid", fgColor="F2F2F2")
    ws.merge_cells(f"A{summary_row}:D{summary_row}")
    ws.cell(summary_row, 1).border = border

    sr = summary_row + 1
    ws.merge_cells(f"A{sr}:D{sr}")
    ws.cell(sr, 1, data.get("summary", "")).font = cell_font()
    ws.cell(sr, 1).alignment = wrap_align()
    ws.cell(sr, 1).border = border
    ws.row_dimensions[sr].height = 80

    # Priority actions
    pa_start = sr + 2
    ws.cell(pa_start, 1, "PRIORITY ACTIONS").font = hdr_font(color="333333")
    ws.cell(pa_start, 1).fill = PatternFill("solid", fgColor=YELLOW_BG)
    ws.merge_cells(f"A{pa_start}:D{pa_start}")
    ws.cell(pa_start, 1).border = border

    for i, action in enumerate(data.get("priority_actions", []), 1):
        r = pa_start + i
        ws.cell(r, 1, f"{i}.").font = cell_font(bold=True)
        ws.cell(r, 1).border = border
        ws.merge_cells(f"B{r}:D{r}")
        ws.cell(r, 2, action).font = cell_font()
        ws.cell(r, 2).alignment = wrap_align()
        ws.cell(r, 2).border = border
        ws.row_dimensions[r].height = 40

    # Deficiency counts
    deficiencies = data.get("deficiencies", [])
    c = sum(1 for d in deficiencies if d.get("severity") == "CRITICAL")
    m = sum(1 for d in deficiencies if d.get("severity") == "MAJOR")
    mi = sum(1 for d in deficiencies if d.get("severity") == "MINOR")

    dc_start = pa_start + len(data.get("priority_actions", [])) + 3
    for col, (label, val, clr) in enumerate([
        ("🚨 Critical", c,  CRITICAL_C),
        ("❌ Major",    m,  MAJOR_C),
        ("⚠️ Minor",   mi, YELLOW_BORD),
        ("Total",      c+m+mi, GREY),
    ], 1):
        ws.cell(dc_start,   col, label).font = cell_font(bold=True)
        ws.cell(dc_start,   col).fill = PatternFill("solid", fgColor="F2F2F2")
        ws.cell(dc_start,   col).alignment = Alignment(horizontal="center")
        ws.cell(dc_start,   col).border = border
        ws.cell(dc_start+1, col, val).font = Font(name="Calibri", size=18, bold=True, color=clr)
        ws.cell(dc_start+1, col).alignment = Alignment(horizontal="center")
        ws.cell(dc_start+1, col).border = border

    set_col_width(ws, 1, 22)
    set_col_width(ws, 2, 35)
    set_col_width(ws, 3, 25)
    set_col_width(ws, 4, 25)

    # ════════════════════════════════════════════════════════════════════════
    # SHEET 2 – DEFICIENCIES
    # ════════════════════════════════════════════════════════════════════════
    ws2 = wb.create_sheet("Deficiencies")

    headers = ["#", "Severity", "Area / Reference", "What is Wrong", "Why it Matters", "How to Fix", "Reference"]
    col_widths = [4, 12, 28, 40, 35, 45, 28]

    for col, (hdr, w) in enumerate(zip(headers, col_widths), 1):
        c_obj = ws2.cell(1, col, hdr)
        c_obj.fill = PatternFill("solid", fgColor=GREEN)
        c_obj.font = hdr_font()
        c_obj.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c_obj.border = border
        set_col_width(ws2, col, w)
    ws2.row_dimensions[1].height = 22
    ws2.freeze_panes = "A2"

    for i, d in enumerate(deficiencies, 1):
        sev = d.get("severity", "MINOR")
        row_data = [
            i,
            sev,
            d.get("area", ""),
            d.get("what_is_wrong", ""),
            d.get("why_it_matters", ""),
            d.get("how_to_fix", ""),
            d.get("reference", ""),
        ]
        for col, val in enumerate(row_data, 1):
            cell = ws2.cell(i + 1, col, val)
            cell.font = cell_font()
            cell.alignment = wrap_align("center" if col <= 2 else "left")
            cell.border = border
            if col == 2:  # severity cell
                cell.fill = SEV_FILL.get(sev, PatternFill())
                cell.font = SEV_FONT.get(sev, cell_font())
        # row height based on longest text
        max_len = max(len(str(d.get(k, ""))) for k in ("what_is_wrong", "why_it_matters", "how_to_fix"))
        ws2.row_dimensions[i + 1].height = min(max(40, max_len // 3), 200)

    # ════════════════════════════════════════════════════════════════════════
    # SHEET 3 – COMPLIANT & GOOD PRACTICES
    # ════════════════════════════════════════════════════════════════════════
    ws3 = wb.create_sheet("Compliant & Good Practices")

    ws3.cell(1, 1, "✅ COMPLIANT ASPECTS").font = hdr_font(color="155724")
    ws3.cell(1, 1).fill = PatternFill("solid", fgColor="D4EDDA")
    ws3.merge_cells("A1:B1")
    ws3.cell(1, 1).border = border

    for i, item in enumerate(data.get("compliant_aspects", []), 2):
        ws3.cell(i, 1, "✓").font = cell_font(bold=True, color="28A745")
        ws3.cell(i, 1).border = border
        ws3.cell(i, 2, item).font = cell_font()
        ws3.cell(i, 2).alignment = wrap_align()
        ws3.cell(i, 2).border = border
        ws3.row_dimensions[i].height = 35

    gp_start = len(data.get("compliant_aspects", [])) + 4
    ws3.cell(gp_start, 1, "💡 GOOD PRACTICES TO ADD").font = hdr_font(color="856404")
    ws3.cell(gp_start, 1).fill = PatternFill("solid", fgColor=YELLOW_BG)
    ws3.merge_cells(f"A{gp_start}:B{gp_start}")
    ws3.cell(gp_start, 1).border = border

    for i, item in enumerate(data.get("good_practices_to_add", []), gp_start + 1):
        ws3.cell(i, 1, "•").font = cell_font(bold=True, color="856404")
        ws3.cell(i, 1).border = border
        ws3.cell(i, 2, item).font = cell_font()
        ws3.cell(i, 2).alignment = wrap_align()
        ws3.cell(i, 2).border = border
        ws3.row_dimensions[i].height = 35

    set_col_width(ws3, 1, 5)
    set_col_width(ws3, 2, 90)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────────────────────────────────────

with st.sidebar:
    st.markdown(
        f"""<div style='background:{KKC_GREEN};padding:14px 10px;border-radius:6px;margin-bottom:12px;'>
        <span style='color:white;font-weight:700;font-size:17px;'>KKC & Associates LLP</span><br>
        <span style='color:rgba(255,255,255,0.85);font-size:11px;'>Workpaper Analyser · AI-Powered</span>
        </div>""",
        unsafe_allow_html=True,
    )

    st.subheader("🔑 API Key")
    api_key = st.text_input(
        "Anthropic API Key",
        type="password",
        value=st.session_state.get("api_key", ""),
        placeholder="sk-ant-…",
    )
    if api_key:
        st.session_state["api_key"] = api_key
        st.success("API key set ✓")
    else:
        st.warning("Enter API key to run analysis")

    st.subheader("📋 Engagement Details")
    client   = st.text_input("Client Name",        value=st.session_state.get("client",""))
    industry = st.selectbox("Industry / Sector", [
        "NBFC", "Banking", "Insurance", "Share Broking / Investment Banking",
        "Manufacturing", "Services", "Other Financial Services", "General Commercial",
    ])
    fy       = st.text_input("Financial Year",      value=st.session_state.get("fy","FY 2025-26"))
    eng_type = st.selectbox("Engagement Type", [
        "Listed Entity – Statutory Audit",
        "Unlisted Entity – Statutory Audit",
        "Limited Review",
        "Tax Audit",
        "Other",
    ])
    reviewer = st.text_input("Reviewer / Partner",  value=st.session_state.get("reviewer","Devang Doshi"))
    preparer = st.text_input("Workpaper Preparer",  value="")

    st.session_state.update({
        "client": client, "fy": fy, "reviewer": reviewer,
    })

    st.subheader("⚙️ Analysis Settings")
    listed = "Listed" in eng_type
    nbfc   = industry in ("NBFC", "Banking")
    st.caption(f"{'✅ Listed entity rules applied' if listed else ''}  {'✅ NBFC rules applied' if nbfc else ''}")

    depth = st.select_slider(
        "Analysis depth",
        options=["Quick", "Standard", "Deep"],
        value="Deep",
    )

    st.markdown("---")
    st.markdown(
        f"""<div style='font-size:10px;color:{KKC_GREY};'>
        <b>Authority Basis:</b><br>
        📊 Inflo Methodology (© 2025 Inflo Group Ltd)<br>
        📖 ICAI SA Checklist, June 2023<br>
        📋 KKC Audit Manual 2026 (v1.0)
        </div>""",
        unsafe_allow_html=True,
    )


# ─────────────────────────────────────────────────────────────────────────────
# MAIN PAGE
# ─────────────────────────────────────────────────────────────────────────────

st.markdown(
    f"""<div style='background:linear-gradient(135deg,{KKC_GREEN},{KKC_GREEN}BB);
        padding:20px 26px;border-radius:10px;margin-bottom:20px;'>
        <h1 style='color:white;margin:0;font-size:24px;'>🔍 KKC Workpaper Analyser</h1>
        <p style='color:rgba(255,255,255,0.9);margin:6px 0 0;font-size:13px;'>
        Upload any audit workpaper → get plain-English deficiency report checked against
        <b>Inflo · ICAI SAs · KKC Manual 2026</b>
        </p>
    </div>""",
    unsafe_allow_html=True,
)

# Upload area
st.markdown("### 📂 Step 1 – Upload Workpaper Files")
st.caption("Accepted: PDF, Word (.docx), Excel (.xlsx/.xlsm), images (PNG/JPG), CSV, TXT. Multiple files allowed.")

uploaded_files = st.file_uploader(
    "Drop files here or click to browse",
    type=["pdf","docx","doc","xlsx","xls","xlsm","csv","txt","png","jpg","jpeg","gif","webp","md"],
    accept_multiple_files=True,
    label_visibility="collapsed",
)

# Optional notes
st.markdown("### 📝 Step 2 – Add Context (Optional)")
col_a, col_b = st.columns(2)
with col_a:
    wp_type_hint = st.text_input(
        "What type of workpaper is this?",
        placeholder="e.g. Risk Assessment, ECL Testing, Bank PAR, RPT Checklist …",
    )
with col_b:
    specific_area = st.text_input(
        "Specific area/concern to focus on",
        placeholder="e.g. Check if management override risk is documented …",
    )
extra_notes = st.text_area(
    "Any other context the analyser should know",
    height=80,
    placeholder="e.g. This is a first-year audit. Client is a deposit-taking NBFC regulated by RBI. …",
)

# Build context string
ctx = {
    "client":   client,
    "industry": industry,
    "fy":       fy,
    "eng_type": eng_type,
    "reviewer": reviewer,
    "preparer": preparer,
}
extra_context = f"""Client: {client or 'Not specified'}
Industry: {industry}
Financial Year: {fy}
Engagement Type: {eng_type}
Reviewer / Partner: {reviewer or 'Not specified'}
Preparer: {preparer or 'Not specified'}
Listed Entity: {'Yes' if listed else 'No'}
NBFC / Banking: {'Yes' if nbfc else 'No'}
Workpaper Type Hint: {wp_type_hint or 'Not specified'}
Specific Area to Focus On: {specific_area or 'None'}
Additional Context: {extra_notes or 'None'}
Analysis Depth: {depth}"""

# ─── ANALYSE BUTTON ──────────────────────────────────────────────────────────
st.markdown("### 🚀 Step 3 – Run Analysis")

if not uploaded_files:
    st.info("👆 Upload at least one workpaper file above to begin analysis.")
else:
    # Show file preview
    st.markdown(f"**{len(uploaded_files)} file(s) loaded:**")
    cols = st.columns(min(len(uploaded_files), 4))
    for i, f in enumerate(uploaded_files):
        ext = f.name.rsplit(".", 1)[-1].lower() if "." in f.name else "?"
        icon_map = {
            "pdf": "📄", "docx":"📝","doc":"📝","xlsx":"📊","xls":"📊",
            "xlsm":"📊","csv":"📋","txt":"📃","png":"🖼️","jpg":"🖼️",
            "jpeg":"🖼️","gif":"🖼️","webp":"🖼️",
        }
        icon = icon_map.get(ext, "📎")
        with cols[i % 4]:
            st.markdown(
                f"<div style='background:#f8f9fa;border:1px solid #dee2e6;border-radius:6px;"
                f"padding:8px 10px;font-size:12px;'>{icon} <b>{f.name}</b><br>"
                f"<span style='color:{KKC_GREY};'>{round(f.size/1024,1)} KB</span></div>",
                unsafe_allow_html=True,
            )

    run_disabled = not st.session_state.get("api_key")
    run_btn      = st.button(
        "🔍 Analyse Workpaper(s) Now",
        type="primary",
        disabled=run_disabled,
        use_container_width=True,
    )

    if run_disabled:
        st.error("⚠️ Enter your Anthropic API key in the sidebar to run analysis.")

    if run_btn and not run_disabled:
        # Process all files
        processed = []
        with st.spinner("Reading files …"):
            for uf in uploaded_files:
                result = process_uploaded_file(uf)
                processed.append(result)

        # Show extraction summary
        total_chars = sum(len(p["text"]) for p in processed)
        st.info(
            f"📥 Extracted {total_chars:,} characters from {len(processed)} file(s). "
            f"Sending to Claude for analysis …"
        )

        # Call Claude
        progress = st.progress(0, "Analysing workpaper(s) against Inflo, SA & KKC Manual …")
        with st.spinner("Deep analysis in progress … this may take 30-60 seconds …"):
            raw_response = analyse_with_claude(
                api_key   = st.session_state["api_key"],
                files     = processed,
                extra_context = extra_context,
            )
        progress.progress(100, "Analysis complete ✅")
        time.sleep(0.5)
        progress.empty()

        st.markdown("---")
        st.markdown("## 📋 Analysis Report")

        # Render results
        data = render_results(raw_response)

        # ── DOWNLOAD REPORT ──────────────────────────────────────────────
        if data and isinstance(data, dict) and "deficiencies" in data:
            st.markdown("---")
            filenames  = [p["name"] for p in processed]
            fname_base = f"KKC_WP_Review_{client or 'Client'}_{fy}"

            col_dl1, col_dl2, col_dl3 = st.columns(3)

            # Plain text report
            txt_report = build_text_report(data, ctx, filenames)
            col_dl1.download_button(
                "⬇️ Download Report (Text)",
                data=txt_report,
                file_name=f"{fname_base}.txt",
                mime="text/plain",
                use_container_width=True,
            )

            # Excel report
            xlsx_bytes = build_excel_report(data, ctx, filenames)
            col_dl2.download_button(
                "⬇️ Download Report (Excel)",
                data=xlsx_bytes,
                file_name=f"{fname_base}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

            # JSON export
            col_dl3.download_button(
                "⬇️ Download Report (JSON)",
                data=json.dumps(data, indent=2),
                file_name=f"{fname_base}.json",
                mime="application/json",
                use_container_width=True,
            )

        # ── REANALYSE ─────────────────────────────────────────────────────
        st.markdown("---")
        st.caption("Need a fresh analysis? Change the context above and click Analyse again.")


# ─────────────────────────────────────────────────────────────────────────────
# REFERENCE PANEL (expandable)
# ─────────────────────────────────────────────────────────────────────────────
with st.expander("📚 Quick Reference – What the analyser checks", expanded=False):
    t1, t2, t3, t4 = st.tabs([
        "📊 Inflo Steps",
        "📖 Key SAs",
        "📋 KKC Manual",
        "🚨 Common Deficiencies",
    ])

    with t1:
        st.markdown("""
**Planning (5 Steps):**
1. **Commence** – Acceptance, independence, engagement letter
2. **Understand** – Entity, IC, IT, materiality, business processes
3. **Identify & Assess** – PAR, going concern, fraud, RPT, litigation, R&R
4. **Respond** – Audit plan, ITGC, data analytics, confirmations
5. **Approve** – Planning report, EL approval, EQCR (if needed)

**Completion (5 Steps):**
1. **Revisit** – Update materiality, risks, independence
2. **Conclude** – Misstatements, analytics, subsequent events, MRL
3. **Report** – Audit opinion, KAMs, EOM/OM paragraphs
4. **Approve** – EL + EQCR approval before report date
5. **Complete** – File assembly within 60 days

**Risk & Response:**
- SCOTABD risks need Likelihood × Magnitude (1-5 each)
- L×M 1-5 = Normal | 6-10 = Elevated | 12+ = Significant
- 6 response types: Estimates | Controls | SADAs | SAPs | Tests of Detail | Other
        """)

    with t2:
        key_sas = [
            ("SA 220", "Quality Control – EQCR mandatory for listed/high-risk"),
            ("SA 230", "Documentation – 60-day file assembly rule"),
            ("SA 240", "Fraud – Management override ALWAYS significant. Revenue fraud PRESUMED"),
            ("SA 300", "Planning – Audit strategy + detailed plan"),
            ("SA 315", "Risk – COSO 5 components, IT, Rule 11(g), RAPD"),
            ("SA 320", "Materiality – Overall, performance, clearly trivial"),
            ("SA 330", "Responses – Substantive procedures MANDATORY for all material FSLIs"),
            ("SA 520", "Analytical – Expectation + threshold documented before comparing"),
            ("SA 540", "Estimates – ECL, impairment, provisions challenged"),
            ("SA 550", "RPT – PF/Gratuity Trusts included, SEBI LODR Reg. 23"),
            ("SA 570", "Going Concern – 12-month minimum assessment"),
            ("SA 580", "MRL – Dated near report, signed by management"),
            ("SA 700/701", "Report – KAMs for listed entities"),
        ]
        for sa, desc in key_sas:
            st.markdown(f"**{sa}** – {desc}")

    with t3:
        st.markdown("""
**§4.8** – EQCR mandatory for listed & high-risk clients (KKC QC Team assigns)
**§4.9** – Internal team meeting: 20+ agenda items documented
**§4.10** – EP review documented in Inflo or Internal Clearance Memo
**§4.13** – Differences of opinion → Form QC2
**§5.1-5.6** – Pre-conditions of audit assessed before engagement letter
**§8-14** – Planning: entity understanding, IT, materiality, PAR, RPT, fraud

**Every workpaper must have:**
- Client name, FY, area, preparer, date, reviewer
- Clear objective/scope
- Clear conclusion
- Risk it addresses
- Assertions tested
        """)

    with t4:
        critical_deficiencies = [
            "Management override risk NOT in risk register",
            "Revenue recognition fraud NOT addressed",
            "EQCR not conducted for listed entity",
            "Rule 11(g) audit trail not assessed",
            "PF/Gratuity Trust not in RPT list",
            "No management representation letter",
            "Audit file not assembled within 60 days",
        ]
        major_deficiencies = [
            "Materiality not computed or basis not documented",
            "No internal team meeting documented",
            "Risk level (L×M) not assigned to SCOTABD risks",
            "Analytical procedures sole response to significant risk",
            "No expectation developed before analytics (SA 520)",
            "Accounting estimates not challenged (SA 540)",
            "No subsequent events review documented",
        ]
        st.markdown("**🚨 Critical (must fix before report):**")
        for d in critical_deficiencies:
            st.markdown(f"• {d}")
        st.markdown("\n**❌ Major (fix before finalizing):**")
        for d in major_deficiencies:
            st.markdown(f"• {d}")

st.markdown(
    f"<div style='text-align:center;color:{KKC_GREY};font-size:10px;margin-top:20px;'>"
    f"KKC & Associates LLP · Workpaper Analyser · Model: claude-sonnet-4-6 · "
    f"Authority: Inflo Methodology © 2025 Inflo Group Ltd | ICAI SA Checklist June 2023 | KKC Audit Manual 2026"
    f"</div>",
    unsafe_allow_html=True,
)
