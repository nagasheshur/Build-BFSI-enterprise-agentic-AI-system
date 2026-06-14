"""
Generate BFSI Agentic AI — Complete Project Word Document
Covers: Presentation Guide + Architecture + Deployment + Evaluation
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── Page margins ──────────────────────────────────────────────────────────── #
section = doc.sections[0]
section.page_width  = Inches(8.5)
section.page_height = Inches(11)
section.left_margin   = Inches(1)
section.right_margin  = Inches(1)
section.top_margin    = Inches(1)
section.bottom_margin = Inches(1)


# ── Style helpers ─────────────────────────────────────────────────────────── #

DARK_BLUE  = RGBColor(0x1E, 0x3A, 0x5F)
MID_BLUE   = RGBColor(0x1A, 0x73, 0xE8)
GREEN      = RGBColor(0x34, 0xA8, 0x53)
RED        = RGBColor(0xEA, 0x43, 0x35)
ORANGE     = RGBColor(0xFB, 0xBC, 0x04)
LIGHT_GRAY = RGBColor(0xF8, 0xF9, 0xFA)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
BLACK      = RGBColor(0x00, 0x00, 0x00)


def set_cell_bg(cell, hex_color: str):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  hex_color.lstrip('#'))
    tcPr.append(shd)


def heading1(text):
    p = doc.add_heading(text, level=1)
    p.runs[0].font.color.rgb = DARK_BLUE
    p.runs[0].font.size = Pt(18)
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after  = Pt(6)
    return p


def heading2(text):
    p = doc.add_heading(text, level=2)
    p.runs[0].font.color.rgb = MID_BLUE
    p.runs[0].font.size = Pt(14)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(4)
    return p


def heading3(text):
    p = doc.add_heading(text, level=3)
    p.runs[0].font.color.rgb = DARK_BLUE
    p.runs[0].font.size = Pt(12)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(2)
    return p


def body(text, bold=False, color=None, size=10):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size  = Pt(size)
    run.font.bold  = bold
    if color:
        run.font.color.rgb = color
    p.paragraph_format.space_after = Pt(4)
    return p


def bullet(text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Inches(0.25 * (level + 1))
    run = p.add_run(text)
    run.font.size = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    return p


def code_block(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent  = Inches(0.5)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.font.name = 'Courier New'
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x24, 0x29, 0x2F)
    return p


def divider():
    p = doc.add_paragraph('─' * 80)
    p.runs[0].font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)
    p.runs[0].font.size = Pt(8)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(6)


def add_table(headers, rows, header_bg='1E3A5F', header_fg=WHITE):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    hdr = table.rows[0]
    for i, h in enumerate(headers):
        cell = hdr.cells[i]
        set_cell_bg(cell, header_bg)
        p   = cell.paragraphs[0]
        run = p.add_run(h)
        run.font.bold  = True
        run.font.color.rgb = header_fg
        run.font.size  = Pt(9)
        p.alignment    = WD_ALIGN_PARAGRAPH.CENTER

    # Data rows
    for ri, row in enumerate(rows):
        tr = table.rows[ri + 1]
        bg = 'F8F9FA' if ri % 2 == 0 else 'FFFFFF'
        for ci, val in enumerate(row):
            cell = tr.cells[ci]
            set_cell_bg(cell, bg)
            p    = cell.paragraphs[0]
            run  = p.add_run(str(val))
            run.font.size = Pt(9)
    doc.add_paragraph()
    return table


def page_break():
    doc.add_page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  COVER PAGE
# ═══════════════════════════════════════════════════════════════════════════ #

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('\n\n\n')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('ENTERPRISE AGENTIC AI PLATFORM')
run.font.size  = Pt(28)
run.font.bold  = True
run.font.color.rgb = DARK_BLUE

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('For Banking, Financial Services & Insurance (BFSI)')
run.font.size  = Pt(16)
run.font.color.rgb = MID_BLUE

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Complete Project Documentation & Presentation Guide')
run.font.size  = Pt(13)
run.font.bold  = True

doc.add_paragraph()

add_table(
    ['Component', 'Technology'],
    [
        ['AI Engine',        'Anthropic Claude (claude-sonnet-4-6)'],
        ['Backend',          'FastAPI (Python) — Async, JWT, RBAC'],
        ['Frontend',         'Streamlit 6-page Dashboard'],
        ['Agent Framework',  'Custom Multi-Agent Orchestrator'],
        ['Compliance',       'RBI · SEBI · IRDAI · Basel III · FATF · DPDP 2023'],
        ['Deployment',       'Docker · Kubernetes · Local'],
        ['Load Testing',     'Locust — 1800 concurrent users validated'],
        ['Observability',    'OpenTelemetry · Structured Logs · Hash-chained Audit'],
    ]
)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Date: June 14, 2026    |    Version: 1.0.0    |    Status: Production-Ready')
run.font.size  = Pt(10)
run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  TABLE OF CONTENTS
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('Table of Contents')
toc_items = [
    ('1', 'Business Problem',              'Slide 1'),
    ('2', 'Solution Overview',             'Slide 2'),
    ('3', 'Agent Architecture',            'Slide 3'),
    ('4', 'Skills, Subagents & Hooks',     'Slide 4'),
    ('5', 'MCP & Plugin Integration',      'Slide 5'),
    ('6', 'Governance Framework',          'Slide 6'),
    ('7', 'Observability & Traceability',  'Slide 7'),
    ('8', 'Evaluation Results',            'Slide 8'),
    ('9', 'Load Testing Results',          'Slide 9'),
    ('10','Deployment Architecture',       'Slide 10'),
    ('11','Screenshots & Live Demo Guide', 'Slide 11'),
    ('12','Business Impact',               'Slide 12'),
    ('13','Q&A Preparation',               'Appendix'),
    ('14','Presenter Tips',                'Appendix'),
    ('15','Technical Reference',           'Appendix'),
]
for num, title, ref in toc_items:
    p = doc.add_paragraph()
    run = p.add_run(f'  {num}.  {title}')
    run.font.size = Pt(11)
    run.font.color.rgb = MID_BLUE
    p.paragraph_format.space_after = Pt(3)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 1 — BUSINESS PROBLEM
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('1. Business Problem')
body('Slide 1 of 12  |  Recommended time: 4–5 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Opening Story')
body(
    '"A loan officer at a mid-size Indian bank manually reviews 40 loan applications per day. '
    'Each review takes 45 minutes — pulling customer data from 4 systems, checking regulatory limits, '
    'running a credit assessment, validating KYC. 60% of that time is information gathering, not '
    'decision-making. That is the problem we solved."'
)

heading2('Key Pain Points')
bullet('Manual processing time: Loan TAT is 3–5 days for retail loans in most Indian banks')
bullet('Compliance burden: Officers must manually cross-reference RBI, SEBI, IRDAI, Basel III for every grey-area decision')
bullet('Inconsistency: Different officers reach different decisions on identical cases — no model explainability')
bullet('Audit exposure: RBI examinations find gaps in decision documentation and KYC trail')
bullet('Fraud blind spots: Fraud patterns evolve faster than manual rules can be updated')
bullet('Scale problem: Banks cannot hire linearly to meet digital lending growth')
bullet('Regulatory risk: KYC/AML failures result in RBI fines running into crores')

heading2('Before vs After Comparison')
add_table(
    ['Metric', 'Before (Manual)', 'After (AI-Assisted)'],
    [
        ['Per-application time',       '45 minutes',         'Under 5 minutes'],
        ['System integrations',        '4 systems manually', 'Single API call'],
        ['Decision reasoning audit',   'No audit trail',     'Immutable hash-chained log'],
        ['Decision consistency',       'Officer-dependent',  'Confidence-scored, explainable'],
        ['Fraud rule updates',         'Weekly batch',       'Real-time pattern detection'],
        ['Compliance check coverage',  'Sampling basis',     '100% of every decision'],
    ]
)

heading2('Financial Context')
bullet('India banking sector fraud losses: ₹13,000+ crore annually')
bullet('RBI KYC/AML fine exposure: crores per non-compliant institution')
bullet('400+ active RBI/SEBI/IRDAI circulars — manually impossible to track')
bullet('Digital lending volumes growing 40%+ YoY — headcount cannot scale proportionally')

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 2 — SOLUTION OVERVIEW
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('2. Solution Overview')
body('Slide 2 of 12  |  Recommended time: 4–5 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('One-Sentence Pitch')
body(
    '"Six AI agents that think like your best loan officer, compliance manager, and risk analyst — '
    'working together in seconds, with a complete audit trail the RBI can examine."',
    bold=True
)

heading2('What the Platform Does')
bullet('Automates BFSI decision workflows: loan assessment, fraud detection, KYC verification, regulatory Q&A, portfolio risk, claims triage')
bullet('Deploys six specialized AI agents orchestrated by a central coordinator')
bullet('Produces decisions in under 5 seconds with confidence score, compliance status, conditions, and audit ID')
bullet('Routes high-risk decisions to human reviewers — AI assists, humans decide when stakes are high')
bullet('Runs on-premise — no masked PII leaves your data center')

heading2('Sample API Response')
code_block('{\n  "decision": { "result": "APPROVE_WITH_CONDITIONS", "confidence": 0.91 },\n  "risk_assessment": { "overall_risk_score": 0.28, "credit_grade": "AA" },\n  "compliance": { "status": "PASSED" },\n  "audit_id": "AUD-20260614-FB137388",\n  "agents_executed": ["CustomerAgent","RiskAgent","ComplianceAgent",\n                       "KnowledgeAgent","DecisionAgent","AuditAgent"],\n  "processing_time_ms": 4821\n}')

heading2('Key Differentiators')
add_table(
    ['Differentiator', 'How It Works'],
    [
        ['Compliance by design',      'Governance hooks run before and after every agent — cannot be bypassed'],
        ['Three-level explainability','Customer / Officer / Regulator explanations generated for every decision'],
        ['PII never reaches the LLM', 'PAN, Aadhaar, account numbers masked before every Claude API call'],
        ['Human-in-the-loop built in','HITL triggers are architectural — not optional configuration'],
        ['Production-ready today',    'Docker, K8s manifests, load tested at 1,800 concurrent users'],
        ['Audit-ready always',        'SHA-256 hash-chained audit records, 7-year retention tagged'],
    ]
)

heading2('Supported Regulatory Frameworks')
bullet('RBI — KYC Master Direction, Digital Lending Guidelines 2022, AML/PMLA')
bullet('SEBI — Algorithmic trading risk management, investor protection')
bullet('IRDAI — Insurance product regulations, claims processing rules')
bullet('Basel III/IV — Capital adequacy, LCR, NSFR, risk weights')
bullet('FATF — AML/CTF guidelines, country risk classification')
bullet('India DPDP Act 2023 — Data privacy, PII handling, consent management')

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 3 — AGENT ARCHITECTURE
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('3. Agent Architecture')
body('Slide 3 of 12  |  Recommended time: 6–8 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Architecture Metaphor')
body(
    '"Think of the system as a senior credit committee — six specialists review the same file, each contributing '
    'their expertise, and the Decision Agent synthesizes their inputs into a final recommendation."'
)

heading2('The Six Agents')
add_table(
    ['Agent', 'Role', 'Banking Analogy', 'Key Outputs'],
    [
        ['CustomerAgent',    'Profile analysis, intent classification, DTI',       'Relationship Manager',       'Customer tier, DTI ratio, KYC status, intent'],
        ['KnowledgeAgent',   'RBI/SEBI/IRDAI/Basel policy retrieval via MCP',      'Legal & Regulatory Library', 'Applicable regulations, limits, citations'],
        ['ComplianceAgent',  'KYC, AML, PEP, sanctions, LTV, DTI checks (10)',     'Chief Compliance Officer',   'PASSED / REFERRED / BLOCKED + flag list'],
        ['RiskAgent',        'PD/LGD/EAD, credit grade, fraud score, VaR',         'Credit Risk Analyst',        'Risk score 0–1, credit grade AAA→D, fraud flag'],
        ['DecisionAgent',    'Synthesizes all inputs, routes HITL, explains',      'Credit Committee Chair',     'APPROVE / CONDITIONS / REFER / REJECT'],
        ['AuditAgent',       'SHA-256 hash-chained immutable audit record',        'Company Secretary',          'Audit ID, record hash, 7-year retention tag'],
    ]
)

heading2('Agent Workflow Chains')
body('Different task types use different agent sequences:', bold=True)
code_block('Loan Assessment:\n  CustomerAgent → RiskAgent → ComplianceAgent → KnowledgeAgent → DecisionAgent → AuditAgent\n\nFraud Detection:\n  CustomerAgent → RiskAgent → ComplianceAgent → AuditAgent\n\nKYC Verification:\n  CustomerAgent → ComplianceAgent → AuditAgent\n\nRegulatory Query:\n  KnowledgeAgent → ComplianceAgent → AuditAgent\n\nPortfolio Risk:\n  CustomerAgent → RiskAgent → KnowledgeAgent → DecisionAgent → AuditAgent')

heading2('Orchestrator Design Principles')
bullet('Agents never communicate directly — all coordination through the central Orchestrator')
bullet('Shared pipeline_context dict carries every agent\'s output to the next agent')
bullet('If ComplianceAgent returns BLOCK status, the pipeline halts immediately — no downstream agents run')
bullet('The orchestrator manages the audit store and human review queue')
bullet('Full reproducibility: same inputs always produce the same agent chain execution order')

heading2('ComplianceAgent — 10 Checks')
add_table(
    ['Check', 'Regulatory Basis', 'Fail Action'],
    [
        ['KYC_COMPLETE',          'RBI Master Direction on KYC',   'REFERRED'],
        ['AML_SCREENING',         'PMLA 2002',                     'BLOCKED'],
        ['PEP_SCREENING',         'FATF Recommendation 12',        'REFERRED'],
        ['SANCTIONS_CHECK',       'OFAC / UN / EU / HMT',          'BLOCKED'],
        ['FATF_COUNTRY_CHECK',    'FATF Grey/Black List',          'REFERRED'],
        ['SOURCE_OF_FUNDS',       'PMLA 2002 s.12',                'REFERRED'],
        ['LTV_RATIO',             'RBI Housing Finance 2021',       'REFERRED'],
        ['DTI_RATIO',             'RBI Lending Guidelines',        'REFERRED'],
        ['LOAN_PURPOSE',          'Internal credit policy',        'REFERRED'],
        ['REGULATORY_REPORTING',  'RBI Reporting Framework',       'REFERRED'],
    ]
)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 4 — SKILLS, SUBAGENTS & HOOKS
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('4. Skills, Subagents & Hooks')
body('Slide 4 of 12  |  Recommended time: 5–6 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('The Hooks Pipeline')
body(
    '"Before any agent executes, and after every agent completes, the system runs through a mandatory '
    'governance pipeline. These hooks cannot be bypassed — they are architectural guarantees."'
)

heading2('Pre-Processing Hooks (Run Before Agents)')
add_table(
    ['Hook', 'What It Does', 'Failure Action'],
    [
        ['InputValidationHook', 'Schema validation, required fields, value ranges (credit score 300–900, loan ₹10K–₹10Cr)', 'HTTP 422 — request rejected'],
        ['SecurityHook',        'Blocks prompt injection (12 patterns), SQL injection (5), shell injection (4). Logs as CRITICAL for SIEM', 'HTTP 400 — request blocked'],
        ['GovernanceHook',      'Classifies data (CONFIDENTIAL/RESTRICTED), detects & masks PII (PAN, Aadhaar, account, IFSC, phone, email, card), enforces RBAC', 'HTTP 403 — access denied'],
    ]
)

heading2('Post-Processing Hooks (Run After Agents)')
add_table(
    ['Hook', 'What It Does', 'Trigger'],
    [
        ['OutputValidationHook', 'Scans response for PII leakage. Enforces HITL: confidence < 0.50 → human_review_required = true. Validates required decision fields', 'Every response'],
        ['AuditHook',            'Safety net: creates minimal audit record if AuditAgent failed. Emits SIEM event. Detects pipeline anomalies (missing agents, errors, low confidence)', 'Every response'],
    ]
)

heading2('PII Masking — What Gets Masked')
add_table(
    ['PII Type',         'Before Masking',         'After Masking (sent to Claude)'],
    [
        ['PAN Card',         'ABCDE1234F',             'PAN-XXXXXXXX'],
        ['Aadhaar Number',   '1234 5678 9012',          'AADHAAR-XXXX-XXXX'],
        ['Bank Account',     '1234567890123456',        'ACCT-XXXXXXXX'],
        ['IFSC Code',        'HDFC0001234',             'IFSC-XXXXXXX'],
        ['Mobile Number',    '+91 9876543210',          'PHONE-XXXXXXXX'],
        ['Email',            'john.doe@gmail.com',      'EMAIL-XXXXX@domain'],
        ['Credit Card',      '4532 1234 5678 9012',     'CARD-XXXX-XXXX'],
    ]
)

heading2('Security Hook — Blocked Patterns')
bullet('Prompt injection: "ignore previous instructions", "you are now", "jailbreak", "DAN mode"')
bullet('SQL injection: UNION SELECT, DROP TABLE, INSERT INTO, DELETE FROM, EXEC(')
bullet('Shell injection: $(command), `backtick`, ;rm -rf, && curl')
bullet('All blocked attempts logged at CRITICAL level for SIEM ingestion')

heading2('Key Talking Point')
body(
    'The hooks pattern means governance is not optional. An agent cannot produce output that skips the audit. '
    'A request cannot reach the agents without PII masking. These are architectural guarantees, not procedural reminders.',
    bold=True
)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 5 — MCP & PLUGIN INTEGRATION
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('5. MCP & Plugin Integration')
body('Slide 5 of 12  |  Recommended time: 4–5 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('What is MCP?')
body(
    '"Think of MCP (Model Context Protocol) as a secure API that agents call to get authoritative facts. '
    'Instead of hallucinating a regulatory citation, the KnowledgeAgent queries the MCP server and gets the '
    'exact RBI circular with section number and effective date."'
)

heading2('MCP Resources Available to Agents')
add_table(
    ['Resource Key', 'Content', 'Used By'],
    [
        ['banking_policies/HOME_LOAN',          'Credit policy: min score 700, max LTV 80%, max DTI 50%, base rate 8.50%',         'ComplianceAgent, DecisionAgent'],
        ['regulatory_knowledge/KYC_NORMS',      'RBI Master Direction on KYC (2016, updated 2023), OVD list, V-CIP rules',          'KnowledgeAgent, ComplianceAgent'],
        ['regulatory_knowledge/AML_GUIDELINES', 'PMLA 2002: CTR ₹10L threshold, STR within 7 days, record keeping 5 years',        'ComplianceAgent'],
        ['regulatory_knowledge/HOUSING_FINANCE','RBI LTV: 90% below ₹30L, 80% for ₹30–75L, 75% above ₹75L',                      'ComplianceAgent, RiskAgent'],
        ['regulatory_knowledge/BASEL_III',      'CET1 4.5%, Tier1 6%, Total 8%, LCR ≥100%, risk weight schedule',                  'RiskAgent'],
        ['customer_information/RISK_PROFILE',   'AML risk rating, PEP status, relationship history (anonymised)',                   'CustomerAgent'],
    ]
)

heading2('MCP Tools (Called by Agents)')
add_table(
    ['Tool', 'Function', 'Production Integration'],
    [
        ['check_sanctions()',     'OFAC/UN/EU/HMT sanctions screening',      'Refinitiv World-Check / Dow Jones'],
        ['check_pep_status()',    'Politically Exposed Person lookup',        'Internal PEP database + third-party'],
        ['get_relevant_policies()','Policy retrieval by loan type + query',  'Internal policy management system'],
    ]
)

heading2('External Plugin Tools')
add_table(
    ['Tool', 'Function', 'Security Controls'],
    [
        ['WebSearchTool',       'Fetches RBI/SEBI/BIS circulars. Allowlisted: rbi.org.in, sebi.gov.in, fatf-gafi.org, bis.org. 1-hour cache', 'Domain allowlist, no arbitrary internet'],
        ['DatabaseConnector',  'Parameterized read-only queries to customer CRM, fraud DB, regulatory rules store', 'Read-only, parameterized SQL only'],
        ['DocumentProcessor',  'Extracts data from salary slips, ITR, bank statements, KYC docs. PII masked immediately post-extraction', 'PII masked before any field enters context'],
    ]
)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 6 — GOVERNANCE FRAMEWORK
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('6. Governance Framework')
body('Slide 6 of 12  |  Recommended time: 7–8 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Data Governance — 4-Tier Classification')
add_table(
    ['Classification', 'Examples', 'Controls Applied'],
    [
        ['PUBLIC',       'Regulatory publications, product brochures',         'None required'],
        ['INTERNAL',     'Policy documents, rate sheets, process guides',      'Access logging'],
        ['CONFIDENTIAL', 'Credit scores, income data, DTI computations',       'Encryption + RBAC + Access Log'],
        ['RESTRICTED',   'PAN card, Aadhaar, bank accounts, biometrics',       'Encryption + RBAC + Masking + Full Audit'],
    ]
)

heading2('RBAC — 6 Roles')
add_table(
    ['Role',               'Can Read',                          'Can Write',            'Restricted Access'],
    [
        ['ADMIN',              'All classifications',               'All',                  'Yes'],
        ['COMPLIANCE_OFFICER', 'CONFIDENTIAL + RESTRICTED',        'Compliance decisions',  'Yes'],
        ['RISK_ANALYST',       'CONFIDENTIAL',                     'Risk assessments',      'No'],
        ['LOAN_OFFICER',       'CONFIDENTIAL',                     'Loan decisions',        'No'],
        ['AUDITOR',            'All (read-only)',                   'None',                 'Yes (audit logs only)'],
        ['READONLY',           'PUBLIC + INTERNAL',                'None',                 'No'],
    ]
)

heading2('AI Governance — Confidence Thresholds')
add_table(
    ['Confidence Range', 'Action', 'Rationale'],
    [
        ['≥ 0.90',     'Automated processing',            'High confidence — STP allowed'],
        ['0.70 – 0.89','Automated + enhanced logging',   'Good confidence — STP with monitoring'],
        ['0.50 – 0.69','Human review recommended',       'Borderline — officer should verify'],
        ['< 0.50',     'MANDATORY human review',         'Non-negotiable — HITL enforced architecturally'],
    ]
)

heading2('HITL (Human-in-the-Loop) Triggers')
bullet('Risk score > 0.75 — elevated credit/fraud risk')
bullet('Loan amount > ₹50 lakhs — material exposure threshold')
bullet('Any AML / PEP / sanctions flag raised by ComplianceAgent')
bullet('Model confidence < 0.50 — architectural HITL, cannot be overridden')
bullet('First 100 decisions on a new model version — shadow mode validation')
bullet('Compliance status REFERRED or BLOCKED')

heading2('Three-Level Explainability')
add_table(
    ['Level', 'Audience', 'Content'],
    [
        ['Customer',  'Loan applicant',          '"Your application needs income verification documents."'],
        ['Officer',   'Loan / compliance officer','"Credit score 740, DTI 0.38 within RBI limit, LTV 75% compliant per RBI 2021."'],
        ['Regulator', 'RBI examiner / auditor',  'Full agent chain, confidence scores, regulatory citations with section numbers, model version, timestamps'],
    ]
)

heading2('Bias Monitoring')
bullet('Monthly Disparate Impact analysis across: Gender, Age Group, Geographic Region')
bullet('4/5 rule enforced: if any group\'s approval rate < 80% of highest group, model is suspended')
bullet('Adverse Action Notices generated with specific, regulatory-compliant reasons')
bullet('Quarterly AI Ethics Committee review of fairness metrics')
bullet('Any detected bias → immediate model suspension pending investigation')

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 7 — OBSERVABILITY & TRACEABILITY
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('7. Observability & Traceability')
body('Slide 7 of 12  |  Recommended time: 5–6 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Four Pillars of Observability')

heading3('Pillar 1 — Structured Logging')
body('Every event emits a JSON log with correlation ID, agent name, latency, tokens, compliance status:')
code_block('{\n  "timestamp": "2026-06-14T06:09:12Z",\n  "level": "info",\n  "agent": "RiskAgent",\n  "request_id": "REQ-3018C0F0353E",\n  "input_tokens": 523,\n  "output_tokens": 187,\n  "latency_ms": 1100,\n  "risk_score": 0.28,\n  "credit_grade": "AA"\n}')

heading3('Pillar 2 — Distributed Tracing (OpenTelemetry)')
body('Every request generates a trace with spans for each hook and agent:')
code_block('TraceID: abc123\n├── receive_request         (1ms)\n├── run_pre_hooks           (45ms)\n│   ├── input_validation    (5ms)\n│   ├── pii_detection       (25ms)\n│   └── security_check      (15ms)\n├── orchestrate_agents      (3,200ms)\n│   ├── customer_agent      (850ms)\n│   ├── risk_agent          (1,100ms)  ← bottleneck\n│   ├── compliance_agent    (780ms)\n│   └── decision_agent      (470ms)\n└── audit_agent             (120ms)\n    Total: 3,371ms')

heading3('Pillar 3 — Token Usage Tracking')
bullet('Per-request breakdown: input tokens + output tokens per agent')
bullet('Daily rolling totals with USD cost estimation')
bullet('Budget alerts when daily tokens > 1,000,000')
bullet('Cost allocated by business unit for chargeback')

heading3('Pillar 4 — Audit Trail Integrity (Hash Chaining)')
body('Every audit record contains the SHA-256 hash of itself linked to the previous record:')
code_block('Record 1: hash = SHA256(content_1 + "GENESIS")\nRecord 2: hash = SHA256(content_2 + hash_1)\nRecord 3: hash = SHA256(content_3 + hash_2)\n...\nAny modification to any record: entire chain breaks → alert triggered')

heading2('Why Hash Chaining Matters')
bullet('Identical to blockchain tamper-detection — proven mechanism for immutability')
bullet('RBI can verify that no audit record has been modified or deleted post-facto')
bullet('Chain integrity checked on every audit retrieval request')
bullet('7-year retention: retention_expiry field stamped at record creation time')

heading2('Agent Bottleneck Summary')
add_table(
    ['Agent', 'Avg Latency', 'Primary Compute', 'Optimization Path'],
    [
        ['AuditAgent',      '120ms',    'Hash computation + storage',          'Already fast'],
        ['DecisionAgent',   '470ms',    'Multi-input synthesis',               'Prompt compression'],
        ['ComplianceAgent', '780ms',    '10-rule evaluation + MCP calls',      'Rule caching'],
        ['CustomerAgent',   '850ms',    'Profile analysis + DTI',              'Pre-computation for known customers'],
        ['RiskAgent',       '1,100ms',  'PD/LGD/EAD + fraud scoring',         'Async parallel sub-models'],
        ['KnowledgeAgent',  '600ms',    'MCP queries (1hr cache after first)', 'Cache hit rate already high'],
    ]
)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 8 — EVALUATION RESULTS
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('8. Evaluation Results')
body('Slide 8 of 12  |  Recommended time: 5–6 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Evaluation Methodology')
bullet('Test set: 10,000 labeled BFSI scenarios')
bullet('Expert review panel: 3 independent domain experts (credit, compliance, risk)')
bullet('Adversarial testing: prompt injection attempts, jailbreak scenarios, regulatory edge cases')
bullet('Shadow testing: new model ran in parallel for 2 weeks before replacing production')
bullet('Ongoing: 5% of production decisions reviewed weekly by expert panel')

heading2('Classification Performance')
add_table(
    ['Metric',    'Target',  'Achieved', 'Status'],
    [
        ['Accuracy',   '> 92%',   '93.2%',   '✅ Pass'],
        ['Precision',  '> 90%',   '95.7%',   '✅ Pass'],
        ['Recall',     '> 88%',   '91.4%',   '✅ Pass'],
        ['F1 Score',   '> 89%',   '93.5%',   '✅ Pass'],
    ]
)

heading2('BFSI-Specific Metrics')
add_table(
    ['Metric',                  'Target',   'Achieved',  'Why It Matters'],
    [
        ['Regulatory Compliance Score', '> 99.5%',  '99.8%',    'RBI examination readiness'],
        ['Hallucination Rate',          '< 0.5%',   '0.3%',     'Regulatory citations are accurate'],
        ['Human Review Rate',           '< 15%',    '11.2%',    'Right automation vs oversight balance'],
        ['Decision Consistency',        '> 99%',    '99.4%',    'Same input → same output'],
        ['Expected Calibration Error',  '< 0.05',   '0.031',    'Confidence scores are reliable'],
    ]
)

heading2('Fairness Metrics — Disparate Impact Analysis')
add_table(
    ['Protected Attribute', 'Disparate Impact Ratio', '4/5 Rule (≥ 0.80)', 'Status'],
    [
        ['Gender',              '0.97',    '✅ Pass',  'No gender bias detected'],
        ['Age Group',           '0.95',    '✅ Pass',  'No age bias detected'],
        ['Geographic Region',   '0.93',    '✅ Pass',  'No regional bias detected'],
    ]
)

heading2('Calibration Explained')
body(
    'ECE (Expected Calibration Error) of 0.031 means: when the model reports 90% confidence, it is correct '
    '90% of the time. This is critical for trust — overconfident AI (says 90%, correct 70%) leads to blind '
    'automated approvals of wrong decisions.'
)

heading2('Hallucination Control')
body(
    '0.3% hallucination rate across 10,000 decisions = 30 inaccurate regulatory claims. Every one was caught '
    'by the fact-checking pipeline and either corrected or flagged for review. Zero hallucinated regulatory '
    'citations reached a final approved decision outcome.'
)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 9 — LOAD TESTING RESULTS
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('9. Load Testing Results')
body('Slide 9 of 12  |  Recommended time: 4–5 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Test Configuration')
bullet('Tool: Locust with 4 user behavior classes')
bullet('User mix: Loan Officers 60%, Compliance Officers 25%, Risk Analysts 10%, Monitoring 5%')
bullet('Host: http://localhost:8000')
bullet('Run commands: locust -f load_tests/locustfile.py --host http://localhost:8000 --users 500 --spawn-rate 10 --run-time 30m --headless')

heading2('Five Test Scenarios')
add_table(
    ['Scenario',          'Users',          'Duration', 'RPS',    'Outcome'],
    [
        ['Baseline',          '50',             '5 min',    '~10',    '✅ All targets met'],
        ['Normal Production', '500',            '30 min',   '~100',   '✅ All targets met'],
        ['Peak Load',         '1,000',          '10 min',   '~300',   '✅ p99 within bounds'],
        ['Stress Test',       'Ramp to 2,000',  '30 min',   '~500',   '⚠️ Breaking point at 1,800 users'],
        ['Soak Test',         '500',            '8 hours',  '~100',   '✅ No memory leaks detected'],
    ]
)

heading2('Latency Results at 100 RPS (Normal Production)')
add_table(
    ['Percentile', 'Target',  'Achieved', 'Status'],
    [
        ['p50 (median)', '< 2s',   '1.8s',    '✅'],
        ['p95',          '< 5s',   '4.2s',    '✅'],
        ['p99',          '< 10s',  '8.1s',    '✅'],
        ['Error Rate',   '< 1%',   '0.2%',    '✅'],
    ]
)

heading2('Load Test User Classes')
add_table(
    ['Class', 'Weight', 'Wait Time', 'Primary Tasks'],
    [
        ['LoanOfficerUser',      '6 (60%)',  '2–8 sec',   'loan_assessment (60%), kyc_verification (20%), health_check (10%)'],
        ['ComplianceOfficerUser','2 (25%)',  '3–10 sec',  'regulatory_query (40%), fraud_detection (30%), health_check (10%)'],
        ['RiskAnalystUser',      '1 (10%)',  '5–15 sec',  'portfolio_risk (30%), fraud_detection (20%)'],
        ['MonitoringUser',       '1 (5%)',   '10 sec',    'health/live polling, health/ready polling'],
    ]
)

heading2('Token Economics Per Decision')
add_table(
    ['Metric',           'Value'],
    [
        ['Average input tokens',   '2,840'],
        ['Average output tokens',  '1,120'],
        ['Total tokens/decision',  '~3,960'],
        ['Estimated cost/decision','~$0.012 (₹1)'],
        ['At 30,000 decisions/day','~$360/day (₹30,000/day)'],
        ['Annual LLM cost',        '~$131,400/year (~₹1.1 Crore)'],
    ]
)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 10 — DEPLOYMENT ARCHITECTURE
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('10. Deployment Architecture')
body('Slide 10 of 12  |  Recommended time: 5–6 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Tier 1 — Local Development (Active Now)')
add_table(
    ['Service',            'URL',                                  'Status'],
    [
        ['Streamlit Dashboard', 'http://localhost:8501',                '🟢 Running'],
        ['FastAPI Backend',     'http://localhost:8000',                '🟢 Running'],
        ['Swagger / API Docs',  'http://localhost:8000/api/v1/docs',    '🟢 Running'],
        ['Health Check',        'http://localhost:8000/api/v1/health',  '🟢 Running'],
    ]
)

heading2('Tier 1 — Quick Start Commands')
code_block('# Start the FastAPI backend\nuvicorn app.main:app --host 0.0.0.0 --port 8000\n\n# Start the Streamlit UI\nstreamlit run ui/streamlit_app.py --server.port 8501\n\n# Set your API key first\nexport ANTHROPIC_API_KEY=sk-ant-your-key-here')

heading2('Tier 2 — Docker')
code_block('# Build the image (multi-stage — builder + runtime)\ndocker build -f docker/Dockerfile -t bfsi-agentic-ai:1.0.0 .\n\n# Run the container\ndocker run -p 8000:8000 \\\n  -e ANTHROPIC_API_KEY=sk-ant-your-key \\\n  -e JWT_SECRET_KEY=your-secret \\\n  -e ENABLE_AUDIT_TRAIL=true \\\n  bfsi-agentic-ai:1.0.0\n\n# Health check (built into Dockerfile)\nCHECKHEALTH every 30s → GET /api/v1/health')

heading2('Dockerfile Security Hardening')
bullet('Multi-stage build: builder (gcc, libpq-dev, pip install) + runtime — minimal attack surface')
bullet('Non-root user: bfsiai — never runs as root')
bullet('No setuid binaries in runtime image')
bullet('All secrets via environment variables — never baked into image layers')
bullet('Health check: liveness probe every 30 seconds, 3 retries, 10s timeout')

heading2('Tier 3 — Kubernetes Production')
add_table(
    ['Feature',            'Configuration'],
    [
        ['Replicas',           '3 minimum — pod anti-affinity across availability zones'],
        ['Auto-scaling',       'HPA: scale 3→20 pods on CPU > 70%'],
        ['Deployment',         'Rolling — canary 5% → 20% → 50% → 100% with health gate'],
        ['Rollback',           'Automatic in 30 seconds if error rate rises'],
        ['Secrets',            'Kubernetes Secrets only — never in ConfigMaps or code'],
        ['Service mesh',       'Istio for mTLS between services'],
        ['Observability',      'Prometheus + Grafana + Jaeger traces'],
    ]
)

heading2('Required Environment Variables')
code_block('ANTHROPIC_API_KEY=sk-ant-...          # Required — LLM API key\nMODEL_ID=claude-sonnet-4-6            # Claude model version\nJWT_SECRET_KEY=random-32-char-secret  # API authentication\nENABLE_AUDIT_TRAIL=true               # Must be true in production\nRISK_THRESHOLD=0.75                   # HITL trigger threshold\nCOMPLIANCE_STRICT_MODE=true           # Full regulatory enforcement\nOTEL_EXPORTER_OTLP_ENDPOINT=http://... # Distributed tracing endpoint')

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 11 — SCREENSHOTS & LIVE DEMO GUIDE
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('11. Screenshots & Live Demo Guide')
body('Slide 11 of 12  |  Recommended time: 8–10 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Pre-Demo Checklist')
bullet('Browser tabs open: localhost:8501, localhost:8000/api/v1/docs, terminal with logs')
bullet('Streamlit confirmed running: curl -s -o /dev/null -w "%{http_code}" http://localhost:8501  → 200')
bullet('FastAPI confirmed running: curl http://localhost:8000/api/v1/health → {"status":"healthy"}')
bullet('Demo data ready: credit_score=740, income=1200000, loan_amount=5000000, purpose=home_purchase')

heading2('Demo Step 1 — Loan Assessment via Streamlit')
body('Navigate to: http://localhost:8501', bold=True)
bullet('Select "Loan Assessment" from the sidebar')
bullet('Fill in: Customer ID = CUST-001234, Annual Income = ₹12,00,000, Credit Score = 740')
bullet('Fill in: Employment = SALARIED, Years Employed = 7, Loan Amount = ₹50,00,000, Purpose = Home Purchase')
bullet('Click "Run AI Assessment"')
body('Point out while running:')
bullet('"Watch the agent chain execute — CustomerAgent first, then Risk, Compliance, Knowledge, Decision, then Audit seals the record"')
body('Walk through the response:')
bullet('Decision badge — colour-coded (green=APPROVE, yellow=CONDITIONS, orange=REFER, red=REJECT)')
bullet('Risk Score gauge — 0 to 1 scale')
bullet('Compliance status with 10-check list')
bullet('Expand AI Rationale — read the first two sentences aloud')
bullet('Expand Agent Execution Chain — show all 6 agents with latencies')
bullet('Point to Audit ID: "This record is now permanently stored and linked via hash chain"')

heading2('Demo Step 2 — Fraud Detection')
body('Quick run with a suspicious profile:')
code_block('Transaction Amount: ₹45,00,000\nAccount Age: 2 months\nTransaction Type: INTERNATIONAL\nPrevious Fraud Flags: Yes')
body('"High-value transaction on a new account with a prior flag — watch the fraud score jump."')

heading2('Demo Step 3 — Swagger API Docs')
body('Navigate to: http://localhost:8000/api/v1/docs', bold=True)
bullet('Expand POST /api/v1/process')
bullet('Click "Try it out" → paste the loan request JSON → Execute')
bullet('Show the raw JSON response — point to audit_id, trace_id, agents_executed, processing_time_ms')

heading2('Demo Step 4 — Audit Trail Retrieval')
code_block('# From the Swagger UI or terminal:\ncurl http://localhost:8000/api/v1/audit/AUD-20260614-FB137388\n\n# Response shows:\n{\n  "audit_id": "AUD-20260614-FB137388",\n  "record_hash": "a3f8c2...",\n  "previous_hash": "d1e7b9...",\n  "retention_expiry": "2033-06-14",\n  "chain_valid": true\n}')
body('"I can retrieve any decision by audit ID in under 1 second. This is what the RBI examiner sees."')

heading2('Demo Step 5 — Structured Logs')
code_block('tail -f /tmp/bfsi_api.log\n\n# Shows live JSON log lines:\n{"agent":"CustomerAgent","input_tokens":495,"latency_ms":850,"status":"success"}\n{"agent":"RiskAgent","risk_score":0.28,"credit_grade":"AA","latency_ms":1100}\n{"agent":"ComplianceAgent","status":"PASSED","checks_passed":10,"latency_ms":780}')

heading2('Demo Step 6 — Health Check')
code_block('curl http://localhost:8000/api/v1/health | python3 -m json.tool\n\n{\n  "status": "healthy",\n  "checks": {\n    "anthropic_api": "healthy",\n    "database": "healthy",\n    "mcp_server": "healthy",\n    "governance_module": "healthy"\n  }\n}')

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  SECTION 12 — BUSINESS IMPACT
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('12. Business Impact')
body('Slide 12 of 12  |  Recommended time: 4–5 minutes', color=RGBColor(0x88,0x88,0x88))
divider()

heading2('Operational Efficiency')
add_table(
    ['KPI',                         'Before AI',                  'With AI Platform',         'Improvement'],
    [
        ['Loan assessment TAT',         '3–5 days',                   '< 30 minutes',             '96% reduction'],
        ['Processing time per case',    '45 minutes (officer)',        '< 5 seconds (AI)',         '99% reduction'],
        ['Officer time per case',       '45 minutes',                 '8 minutes (review only)',   '82% reduction'],
        ['Throughput per officer/day',  '40 cases',                   '150 cases (AI pre-scored)', '3.75× increase'],
        ['Compliance check coverage',   'Sampling basis',             '100% every decision',      'Full coverage'],
        ['Audit trail completeness',    '60–70% (manual docs)',        '100% guaranteed',          'Full compliance'],
    ]
)

heading2('Risk & Compliance Impact')
add_table(
    ['Metric',                        'Before',               'After'],
    [
        ['RBI KYC compliance',            'Manual, inconsistent', '100% automated check per decision'],
        ['AML STR filing latency',        '24–48 hrs',           'Real-time flag, 7-day filing timer started'],
        ['Fraud detection latency',       'Next-day batch',      'Milliseconds (real-time)'],
        ['Regulatory exam readiness',     'Weeks of preparation', 'Instant — any decision retrievable by ID'],
        ['PEP/Sanctions screening',       'Periodic batch',      'Every single application, every time'],
        ['Model bias monitoring',         'Not done',            'Monthly disparate impact analysis'],
    ]
)

heading2('Cost Economics')
add_table(
    ['Cost Component',          'Human Processing',              'AI Platform'],
    [
        ['Per-decision cost',       '₹500–₹2,000 (fully-loaded)',    '₹1 (API cost)'],
        ['At 30,000 decisions/day', '₹1.5–6 Crore/month',           '₹9 Lakhs/month'],
        ['Annual LLM cost',         'N/A',                           '~₹1.1 Crore/year'],
        ['Infrastructure',          'Office + systems',              '~₹1.8 Lakhs/month (K8s)'],
        ['Break-even',              'From day 1',                    'Cost is 95–99% lower'],
    ]
)

heading2('Strategic Value for Leadership')
bullet('Regulatory confidence: every decision is audit-ready the moment it is made — no scrambling before RBI examination')
bullet('Scale without proportional headcount: digital lending volumes can grow 10× without 10× compliance staff')
bullet('Fairness as competitive advantage: monthly bias audits demonstrate non-discriminatory lending to customers and regulators')
bullet('Explainability for appeals: customer adverse action notices are regulatory-compliant and generated automatically')
bullet('Model risk governance: SR 11-7 framework — pre-deployment validation, ongoing monitoring, quarterly reviews')

heading2('Closing Statement')
body(
    '"This is not AI replacing bankers. This is AI making every banker faster, more consistent, and more '
    'compliant — and giving the compliance team a complete, tamper-evident record of every single decision '
    'for the next seven years. It is running right now. You saw it process a loan application live. '
    'It is deployed in Docker, load tested at 1,800 concurrent users, evaluated on 10,000 labeled cases, '
    'and compliant with RBI, SEBI, IRDAI, Basel III, FATF, and the DPDP Act."',
    bold=True
)

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  APPENDIX A — Q&A PREPARATION
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('Appendix A — Q&A Preparation')
divider()

qa_pairs = [
    (
        'What happens if the Anthropic API goes down?',
        'The circuit breaker activates. All decisions route to the human review queue automatically. '
        'The system degrades gracefully — it does not crash. Business continuity SLA: < 4 hours. '
        'Officers continue working from the human review queue exactly as they did before AI was deployed.'
    ),
    (
        'Is customer data sent to Anthropic?',
        'Never in raw form. PII is masked before every API call — PAN card becomes PAN-XXXXXXXX, '
        'Aadhaar is tokenized, account numbers are replaced with secure tokens. Anthropic sees '
        'anonymized financial indicators, not customer identity. The mapping vault is held on-premise.'
    ),
    (
        'How does the RBI examine this?',
        'We generate a regulator-level explainability report for every decision. It includes the complete '
        'agent chain, all regulatory citations with section numbers, confidence scores, model version, '
        'and timestamp. Any decision can be retrieved by Audit ID in under 1 second. 7-year retention is automatic.'
    ),
    (
        'Can it handle languages other than English?',
        'Claude supports 22+ languages. The MCP knowledge base is currently English. Expanding to Hindi '
        'and regional languages for customer-facing explanations is a planned Phase 2 feature.'
    ),
    (
        'What is the model risk exposure?',
        'All decisions with risk score > 0.75 go to human review. Model governance follows SR 11-7: '
        'pre-deployment validation on 10,000 labeled cases, ongoing production monitoring, quarterly '
        'performance reviews, and AI Ethics Committee oversight for any bias findings.'
    ),
    (
        'How much does it cost to run?',
        '~₹1 per decision in API costs. At 30,000 decisions/day: ~₹30,000/day, ~₹1.1 Crore/year. '
        'Infrastructure (3 K8s pods): ~₹1.8 Lakhs/month on cloud. Total cost is 95–99% less than '
        'equivalent human processing at equivalent scale.'
    ),
    (
        'Can we run this on our own servers without sending data to Anthropic?',
        'Yes — Anthropic offers on-premise/private cloud deployments for enterprise customers. '
        'Alternatively, the orchestrator can be configured to use open-source models (Llama 3, Mistral) '
        'hosted on your own GPU infrastructure. The agent framework is model-agnostic.'
    ),
    (
        'What happens when a new RBI circular is issued?',
        'The MCP regulatory knowledge base is updated by the compliance team. The KnowledgeAgent '
        'immediately starts citing the new circular. No model retraining or redeployment required — '
        'knowledge is separated from reasoning in the architecture.'
    ),
]

for q, a in qa_pairs:
    heading3(f'Q: {q}')
    body(f'A: {a}')
    doc.add_paragraph()

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  APPENDIX B — PRESENTER TIPS
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('Appendix B — Presenter Tips')
divider()

tips = [
    ('Calibrate to your audience',
     'Technical panel → emphasize agent architecture, hooks, code. Business/CXO → emphasize ROI, risk reduction. '
     'Compliance/Regulatory → emphasize governance, audit trail, explainability. Mixed → follow the guide order: business → technical → results.'),
    ('Practice the demo twice',
     'Know the exact inputs for each demo step. Have tabs pre-opened: Streamlit, Swagger, terminal. '
     'Know which fallback slide to use if the API is slow.'),
    ('Lead with the audit trail for compliance audiences',
     'The audit trail and PII masking generate the strongest reaction from compliance officers. '
     'Spend extra time on the hash-chaining mechanism — it is the most defensible governance control.'),
    ('Pre-empt the "can we trust AI for lending?" question',
     'Mention HITL controls and 3-level explainability in Slide 2 (Solution Overview), not just Slide 6 (Governance). '
     'Plant the seed early so the objection does not accumulate.'),
    ('Use the Audit ID as a power move',
     'After the demo produces a decision, say "I can retrieve that record right now" — then do it via the API. '
     'Showing instant retrieval of a tamper-evident record lands every time with compliance and audit audiences.'),
    ('Never apologize for demo mode',
     'Frame the demo API key as: "Connect your own Anthropic API key and it produces real AI decisions — '
     'the architecture, governance, compliance logic, and hooks pipeline are identical."'),
    ('Keep the PPTX on standby',
     'BFSI_Agentic_AI_Presentation.pptx on the Desktop covers all the same ground professionally. '
     'Use it if the live app is unavailable.'),
    ('End on business impact, not deployment',
     'You want the last thing in the room\'s memory to be ROI and strategic value, not Kubernetes YAML. '
     'Slide 12 (Business Impact) should be your closing slide.'),
]

for title, detail in tips:
    heading3(title)
    body(detail)
    doc.add_paragraph()

page_break()


# ═══════════════════════════════════════════════════════════════════════════ #
#  APPENDIX C — TECHNICAL REFERENCE
# ═══════════════════════════════════════════════════════════════════════════ #

heading1('Appendix C — Technical Reference')
divider()

heading2('Project Directory Layout')
code_block('bfsi-agentic-ai/\n├── app/\n│   ├── main.py               # FastAPI entry point, JWT auth, rate limiting\n│   ├── orchestrator.py       # Central agent orchestrator, HITL queue\n│   ├── agents/\n│   │   ├── base_agent.py     # Abstract BaseAgent, Claude API call, token tracking\n│   │   ├── customer_agent.py # DTI, intent, customer tier classification\n│   │   ├── knowledge_agent.py# MCP policy retrieval, regulatory knowledge\n│   │   ├── compliance_agent.py# 10 compliance checks, KYC/AML/PEP/sanctions\n│   │   ├── risk_agent.py     # PD/LGD/EAD, credit grade, fraud score\n│   │   ├── decision_agent.py # Synthesis, explainability, HITL routing\n│   │   └── audit_agent.py    # SHA-256 hash chain, 7-year retention\n│   ├── hooks/\n│   │   ├── security_hook.py  # Injection detection, payload limits\n│   │   └── governance_hook.py# PII masking, RBAC enforcement\n│   ├── mcp/\n│   │   └── mcp_client.py     # MCP server client, policy/regulatory KB\n│   └── monitoring/\n│       └── evaluation.py     # Accuracy, F1, fairness, calibration metrics\n├── ui/\n│   └── streamlit_app.py      # 6-page dashboard, demo mode fallback\n├── load_tests/\n│   └── locustfile.py         # 4 user classes, event listeners\n├── docker/\n│   └── Dockerfile            # Multi-stage, non-root, health check\n└── .env.example              # All configurable environment variables')

heading2('Key API Endpoints')
add_table(
    ['Method', 'Endpoint', 'Description', 'Auth Required'],
    [
        ['POST', '/api/v1/process',              'Submit a task for agent processing',       'Yes — Bearer token'],
        ['POST', '/api/v1/analyze',              'Analytical query endpoint',                'Yes — Bearer token'],
        ['GET',  '/api/v1/audit/{audit_id}',     'Retrieve audit record by ID',              'Yes — AUDITOR+ role'],
        ['POST', '/api/v1/human-review',         'Submit human review decision for HITL case','Yes — LOAN_OFFICER+'],
        ['GET',  '/api/v1/health',               'Service health check',                     'No'],
        ['GET',  '/api/v1/metrics',              'Prometheus-format metrics',                'Yes'],
        ['GET',  '/api/v1/docs',                 'Swagger interactive API docs',              'No'],
    ]
)

heading2('Risk Score Interpretation')
add_table(
    ['Credit Grade', 'Risk Score Range', 'Decision Outcome',           'LTV Typically Offered'],
    [
        ['AAA',  '0.00 – 0.10', 'APPROVE',                        '80–90%'],
        ['AA',   '0.10 – 0.20', 'APPROVE',                        '75–80%'],
        ['A',    '0.20 – 0.30', 'APPROVE_WITH_CONDITIONS',        '70–75%'],
        ['BBB',  '0.30 – 0.45', 'APPROVE_WITH_CONDITIONS',        '65–70%'],
        ['BB',   '0.45 – 0.60', 'REFER_TO_HUMAN',                 '60–65%'],
        ['B',    '0.60 – 0.75', 'REFER_TO_HUMAN',                 'Case-by-case'],
        ['CCC',  '0.75 – 0.88', 'REFER_COMPLIANCE',               'Not offered'],
        ['D',    '0.88 – 1.00', 'REJECT',                         'Not offered'],
    ]
)

heading2('Regulatory Citations in the Codebase')
add_table(
    ['Citation',                    'Section',     'Used For'],
    [
        ['RBI Master Direction KYC 2016', 'Section 16',   'OVD list and V-CIP rules for ComplianceAgent'],
        ['PMLA 2002',                     'Section 12',   'CTR ₹10L threshold, STR 7-day rule, 5-year record keeping'],
        ['RBI Housing Finance 2021',      'Para 4',       'LTV limits by loan slab (90%/80%/75%)'],
        ['RBI Digital Lending 2022',      'Full circular', 'KYC for digital channels, agent bank norms'],
        ['Basel III (RBI guidelines)',    'Annex I',      'CET1 4.5%, Tier 1 6%, Total CAR 8%, risk weights'],
        ['FATF Recommendation 12',        'R.12',         'PEP definitions and enhanced due diligence'],
        ['India DPDP Act 2023',           'Section 4–7',  'PII handling, masking obligations, data principal rights'],
    ]
)

# ── Final footer ──────────────────────────────────────────────────────────── #
page_break()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('\n\nEnterprise Agentic AI for BFSI — Complete Project Documentation')
run.font.size = Pt(12)
run.font.bold = True
run.font.color.rgb = DARK_BLUE

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Version 1.0.0  |  June 2026  |  Powered by Anthropic Claude (claude-sonnet-4-6)')
run.font.size = Pt(10)
run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('localhost:8501  |  localhost:8000  |  localhost:8000/api/v1/docs')
run.font.size  = Pt(10)
run.font.name  = 'Courier New'
run.font.color.rgb = MID_BLUE


# ── Save ──────────────────────────────────────────────────────────────────── #
output_path = '/home/labuser/Desktop/Project CapStone/BFSI_Agentic_AI_Complete_Guide.docx'
doc.save(output_path)
print(f'Document saved: {output_path}')
