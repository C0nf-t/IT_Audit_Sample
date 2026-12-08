from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import sys

OUT = sys.argv[1]
NAVY = RGBColor(0x1B, 0x2A, 0x41)
GREY = RGBColor(0x55, 0x5F, 0x6B)
RATING = {"High": "C0392B", "Medium": "D68910", "Low": "1E8449"}

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.5), Inches(11)
for side in ("left_margin", "right_margin"):
    setattr(sec, side, Inches(0.8))
sec.top_margin = Inches(0.6)
sec.bottom_margin = Inches(0.6)

st = doc.styles["Normal"]
st.font.name = "Calibri"
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(4)
st.paragraph_format.line_spacing = 1.05
for lvl, size in ((1, 15), (2, 12)):
    h = doc.styles[f"Heading {lvl}"]
    h.font.name = "Calibri"
    h.element.rPr.rFonts.set(qn("w:asciiTheme"), "") if False else None
    h.font.size = Pt(size)
    h.font.bold = True
    h.font.color.rgb = NAVY
    h.paragraph_format.space_before = Pt(10 if lvl == 1 else 6)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True



def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def cell_margins(table, top=50, bottom=50, left=90, right=90):
    tblPr = table._tbl.tblPr
    m = OxmlElement("w:tblCellMar")
    for k, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        e = OxmlElement(f"w:{k}")
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")
        m.append(e)
    tblPr.append(m)


def para(text="", bold_lead=None, size=None, after=None, italic=False, color=None, style=None):
    p = doc.add_paragraph(style=style)
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
        if size: r.font.size = Pt(size)
    r = p.add_run(text)
    r.italic = italic
    if size: r.font.size = Pt(size)
    if color: r.font.color.rgb = color
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def bullet(text, bold_lead=None, size=None, after=2):
    p = para(text, bold_lead, size, after, style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.25)
    return p


def table(headers, rows, widths, size=9.5, rating_col=None, header_fill="1B2A41"):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    cell_margins(t)
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold = True
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        shade(c, header_fill)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for i, val in enumerate(row):
            c = cells[i]
            c.text = ""
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            if isinstance(val, tuple):  # (bold, rest)
                rb = p.add_run(val[0]); rb.bold = True; rb.font.size = Pt(size)
                rr = p.add_run(val[1]); rr.font.size = Pt(size)
            else:
                r = p.add_run(val)
                r.font.size = Pt(size)
            if rating_col is not None and i == rating_col and val in RATING:
                shade(c, RATING[val])
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in p.runs:
                    r.bold = True
                    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            elif ri % 2 == 1:
                shade(c, "F2F4F7")
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    tblPr = t._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW"); tblPr.append(tblW)
    tblW.set(qn("w:w"), str(int(sum(widths) * 1440)))
    tblW.set(qn("w:type"), "dxa")
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


# ---------------- Page 1: Executive summary ----------------
p = doc.add_paragraph()
r = p.add_run("Fernway Software IT Audit (sample)")
r.bold = True; r.font.size = Pt(20); r.font.color.rgb = NAVY
p.paragraph_format.space_after = Pt(0)
p = doc.add_paragraph()
r = p.add_run("Executive Summary  |  December 2026")
r.font.size = Pt(10); r.font.color.rgb = GREY
p.paragraph_format.space_after = Pt(6)

doc.add_heading("Background", level=2)
para("This is an independent sample audit of a fictional company. Fernway Software is preparing for its first formal security assessment. "
     "Fernway runs a remote-first environment of about 180 Windows and macOS endpoints, 20 Windows Server and "
     "Linux servers, a PostgreSQL database tier, and a customer-facing SaaS platform that stores customer data and "
     "generates all company revenue. We scoped the review against NIST CSF 2.0 and tested no controls at this "
     "stage, so ratings reflect inherent risk and rely on the assumptions in Section 2.")

doc.add_heading("Selected audit areas", level=2)
para("We prioritized five areas by likelihood of compromise and impact to the SaaS platform. The common root cause "
     "is the lack of a formal security program. Controls likely exist in some form, but they are not documented, "
     "assigned to owners, or validated, so Fernway cannot yet produce audit evidence.", after=2)
bullet("In a remote-first environment, identity is the primary security boundary, and credential compromise "
       "is the most common initial access vector.", "Identity and access management. ")
bullet("The production databases behind the SaaS platform hold the data customers rely on Fernway to protect.",
       "Customer data protection. ")
bullet("About 200 endpoints and servers, mostly outside a corporate network, with no verified patch baseline.",
       "Endpoint and vulnerability management. ")
bullet("Platform downtime halts all revenue, and recovery capability has not been tested.",
       "Backup, recovery and incident response. ")
bullet("Unreviewed production changes can cause outages or data exposure, and SOC 2 auditors test this early.",
       "Change management. ", after=4)

doc.add_heading("Recommendations and risk ratings", level=2)
table(["Audit area", "Rating", "Recommended control"], [
    ["1. Identity and access management", "High", "Enforce SSO with MFA for all users, with phishing-resistant MFA for privileged accounts."],
    ["2. Customer data protection", "High", "Encrypt customer data at rest (AES-256) and in transit (TLS 1.2+), with keys in a managed key service."],
    ["3. Endpoint and vulnerability management", "High", "Enroll all endpoints and servers in central management with severity-based patching SLAs."],
    ["4. Backup, recovery and incident response", "Medium", "Maintain immutable backups and run quarterly restore tests against a defined recovery time objective."],
    ["5. Change management", "Medium", "Require a peer-reviewed, approved pull request for every production deployment."],
], [2.3, 0.85, 3.75], size=9.5, rating_col=1)

doc.add_heading("Recommended next steps", level=2)
para("We expect Fernway can remediate the three high-risk areas within 90 days and reach SOC 2 Type I readiness "
     "in six to nine months.", after=2)
bullet("Enforce MFA across all accounts, disable stale and terminated-user accounts, and validate backup restores.",
       "First 30 days. ")
bullet("Deploy endpoint management with patching SLAs, publish core security policies, add approval gates to the "
       "CI/CD pipeline, and adopt an incident response plan.", "Days 30 to 90. ")
bullet("Complete SOC 2 readiness for the Security and Availability criteria, followed by Type I and Type II "
       "examinations, and commission a penetration test of the SaaS platform.", "Months 3 to 12. ", after=0)

# ---------------- Page 2+: detail ----------------
h = doc.add_heading("1. Engagement scope and approach", level=1)
h.paragraph_format.page_break_before = True
para("Scope: Fernway's corporate IT environment (workstations, servers, identity and network) and the customer-facing "
     "SaaS platform with its supporting databases. Approach: a preliminary, risk-based review using NIST CSF 2.0 "
     "as the organizing lens and CIS Critical Security Controls v8 (Implementation Groups 1–2) as the practical "
     "control baseline for a company of Fernway's size. Audit areas were selected by asking, for each part of the "
     "environment, how likely a security incident is and how much it would hurt the business, with the SaaS "
     "platform and its customer data as the highest-value asset.")
para("This is not an attestation. The next phase would confirm the assumptions below, collect evidence "
     "(Appendix A), walk through each control with its owner, and test operating effectiveness.")

doc.add_heading("2. Key assumptions", level=1)
para("The scenario is intentionally limited. Where facts were missing, I made the assumptions below. Each one "
     "states what would change if it proves wrong.", after=4)
table(["#", "Assumption", "Why it is reasonable", "If it is wrong"], [
    ["A1", "Fernway is a US-based B2B SaaS company selling to mid-market and enterprise customers.",
     "A customer-facing platform that is the entire revenue engine fits B2B SaaS.",
     "B2C or non-US customers raise privacy obligations (GDPR, CCPA) and favor ISO 27001."],
    ["A2", "Customer data is business PII and confidential records. No health data; card payments go through a third-party processor.",
     "Nothing in the scenario points to a regulated industry.",
     "Health data adds HIPAA/HITRUST; stored card data makes PCI DSS a primary area."],
    ["A3", "The SaaS platform runs in a public cloud (e.g. AWS or Azure); some corporate servers are on-premises or IaaS.",
     "Typical for SaaS; the scenario separates the platform from the corporate network.",
     "A fully on-premises platform adds physical and environmental controls to scope."],
    ["A4", "A central identity provider exists (e.g. Microsoft Entra ID, Okta or Google), but MFA and SSO coverage is unknown.",
     "A 180-person remote workforce needs central sign-in to operate.",
     "No central identity provider makes Area 1 the single most urgent fix."],
    ["A5", "A small IT team, no dedicated security staff, and an in-house development team that deploys platform code.",
     "Common for a company of this size that has never been audited.",
     "A dedicated security team may already have informal controls, lowering likelihood ratings."],
    ["A6", "No written security policies, formal risk assessment or prior penetration test.",
     "Follows from \"never undergone a formal IT audit.\"",
     "Existing documentation would shorten the roadmap."],
    ["A7", "The cloud provider's managed database backups are enabled by default, but restores have never been tested.",
     "Default behavior on major cloud database services.",
     "No backups at all would raise Area 4 to High."],
    ["A8", "The audience for this summary is Fernway's CEO and leadership team.",
     "They commissioned the review and own the decisions.",
     "A technical audience would get more control detail and less business framing."],
], [0.35, 2.3, 2.05, 2.2], size=8.5)

doc.add_heading("3. Audit areas and recommended controls", level=1)
areas = [
    ("Area 1: Identity and access management", [("PR.AA-03", "Users, services, and hardware are authenticated"),
      ("PR.AA-05", "Access permissions, entitlements, and authorizations are defined in a policy, managed, enforced, and reviewed, and incorporate the principles of least privilege and separation of duties")],
     "Fernway is remote-first, so there is no office network to protect; identity is the perimeter. Every employee "
     "reaches email, the SaaS platform's administration and the cloud console with a username and password. "
     "Stolen or reused credentials are the most common way attackers get in, and a company that has never been "
     "audited rarely has a reliable process to remove access when people change roles or leave.",
     ["Accounts without MFA, especially administrators and cloud console users",
      "Former employees and contractors who still have access",
      "Shared or excessive privileged accounts on servers, databases and the platform"],
     ("Single sign-on with MFA",
      "Require single sign-on with multi-factor authentication (MFA) for all workforce and administrator access, "
      "using phishing-resistant MFA (security keys or passkeys) for administrators.",
      "a quarterly review of privileged and platform access, and removal of access within one business day "
      "of termination.")),
    ("Area 2: Customer data protection (SaaS platform and PostgreSQL databases)", [("PR.DS-01", "The confidentiality, integrity, and availability of data-at-rest are protected"),
      ("PR.DS-02", "The confidentiality, integrity, and availability of data-in-transit are protected"),
      ("PR.AA-05", "Access permissions, entitlements, and authorizations are defined in a policy, managed, enforced, and reviewed, and incorporate the principles of least privilege and separation of duties"),
      ("PR.PS-04", "Log records are generated and made available for continuous monitoring")],
     "The SaaS platform stores customer data and is Fernway's entire revenue engine. A breach here means customer "
     "loss, contract and legal exposure, and reputational damage, and it is the first thing customers will ask "
     "about in security reviews.",
     ["Unencrypted data at rest or in transit",
      "Developers or support staff with direct, unlogged access to production databases",
      "Customer data copied into test environments or spreadsheets"],
     ("Encryption of customer data at rest and in transit",
      "Encrypt customer data in the PostgreSQL databases, storage and backups with AES-256, require TLS 1.2 or higher "
      "for all connections to the platform and databases, and hold encryption keys in a managed key service "
      "with access limited to approved administrators.",
      "direct production database access limited to approved roles through a single, logged access path, "
      "and a monthly review of database access logs.")),
    ("Area 3: Endpoint and vulnerability management", [("PR.PS-02", "Software is maintained, replaced, and removed commensurate with risk"),
      ("ID.RA-01", "Vulnerabilities in assets are identified, validated, and recorded")],
     "About 180 workstations across two operating systems work from home networks, and 20 servers run a mix of "
     "Windows Server and Linux, with no documented lifecycle plan for operating system "
     "versions nearing end of support. Unpatched and unmanaged devices are the second most common way in.",
     ["Devices without endpoint protection or disk encryption",
      "Missed patches on internet-facing servers",
      "No inventory, so unknown devices cannot be secured"],
     ("Centrally managed patching",
      "Enroll every workstation and server in central device management (for example Intune for Windows and Jamf "
      "for macOS) and use it to apply patches within set deadlines: critical within 14 days, high within 30.",
      "endpoint detection and response (EDR), disk encryption, and monthly vulnerability scans to confirm patching.")),
    ("Area 4: Backup, recovery and incident response", [("PR.DS-11", "Backups of data are created, protected, maintained, and tested"),
      ("RS.MA-01", "The incident response plan is executed in coordination with relevant third parties once an incident is declared"),
      ("RC.RP-01", "The recovery portion of the incident response plan is executed once initiated from the incident response process")],
     "If the platform is down, Fernway earns nothing, and ransomware is the realistic worst case. Even where backups "
     "exist, an untested backup is an assumption, not a control, and without a written incident response plan the "
     "first hours of an incident are lost to deciding who does what.",
     ["Backups that cannot be restored, or that ransomware can encrypt too",
      "No defined recovery time objective for the platform",
      "No incident response roles, contacts or customer notification process"],
     ("Immutable backups with quarterly restore tests",
      "Keep immutable, off-site backups of the platform and databases, and test a full restore at least every "
      "quarter against a defined recovery time objective.",
      "a written incident response plan, rehearsed in an annual tabletop exercise with leadership.")),
    ("Area 5: Change management for the SaaS platform", [("ID.RA-07", "Changes and exceptions are managed, assessed for risk impact, recorded, and tracked"),
      ("PR.PS-01", "Configuration management practices are established and applied")],
     "Every code or configuration change to the platform can break or expose the revenue engine. Change management "
     "is also one of the first controls a SOC 2 auditor tests, so it needs to produce evidence from day one.",
     ["Developers deploying their own unreviewed changes directly to production",
      "No record of who approved a change or how to roll it back",
      "Emergency changes that bypass all review"],
     ("Peer-reviewed production changes",
      "Every production change goes through a pull request that someone other than the author reviews and approves "
      "before automated deployment, with direct changes to production disabled.",
      "a documented process for emergency changes, with each one reviewed after the fact.")),
]
for title, csf, why, risks, (label, control, support) in areas:
    doc.add_heading(title, level=2)
    para("", "NIST CSF 2.0 subcategories:", size=9, color=GREY, after=1)
    for cid, ctext in csf:
        cp = para(ctext, cid + ": ", size=9, italic=True, color=GREY, after=1)
        cp.paragraph_format.left_indent = Inches(0.25)
    doc.paragraphs[-1].paragraph_format.space_after = Pt(4)
    para(why, "Why this area: ")
    para("", "Key risks:", after=1)
    for r_ in risks:
        bullet(r_)
    para(control, f"Recommended control: {label}. ", after=2)
    para(support, "Supporting steps: ", size=9, color=GREY, after=6)

doc.add_heading("Areas considered but not prioritized", level=2)
bullet("the root cause behind all five areas. Rather than rate it separately, the roadmap builds it in "
       "(policies, a risk assessment, named control owners) as part of SOC 2 readiness.", "Security governance: ")
bullet("important, but it depends on the identity and endpoint tooling in Areas 1 and 3 being in place first.",
       "Logging and monitoring: ")
bullet("relevant for the cloud provider and key SaaS tools; a next-phase review once the core program exists.",
       "Third-party and vendor risk: ")

doc.add_heading("4. Risk ratings", level=1)
para("Method. Likelihood and impact are each rated High, Medium or Low and combined in a 3×3 matrix. "
     "High = High×High, High×Medium or Medium×High. Medium = Medium×Medium, High×Low or Low×High. "
     "Low = all other combinations. Ratings are preliminary inherent risk: they assume controls are unverified "
     "and will be revisited once evidence is tested.", after=2)
bullet("High = likely within 12 months given common threats and no verified controls. Medium = plausible. Low = unlikely.", "Likelihood: ")
bullet("High = customer data exposure, a platform outage, or a contractual or regulatory consequence. "
       "Medium = limited or internal disruption. Low = minor.", "Impact: ", after=6)
table(["Audit area", "Likelihood", "Impact", "Rating", "Rationale"], [
    ["1. Identity and access management", "High", "High", "High",
     "Credential theft is the most common attack path; one compromised admin account reaches everything."],
    ["2. Customer data protection", "Medium", "High", "High",
     "Requires a foothold first, but exposure of customer data threatens the entire revenue base."],
    ["3. Endpoint and vulnerability management", "High", "Medium", "High",
     "180 remote devices and mixed servers make an unpatched entry point likely; a single device is usually contained."],
    ["4. Backup, recovery and incident response", "Low", "High", "Medium",
     "Cloud backups are likely on by default (A7), but an extended outage would stop all revenue."],
    ["5. Change management", "Medium", "Medium", "Medium",
     "A bad change is plausible with no review step; most can be rolled back quickly."],
], [1.95, 0.8, 0.7, 0.85, 2.6], size=9, rating_col=3)

doc.add_heading("5. Looking ahead: growth and AI", level=1)
para("The roadmap starts with SOC 2 because US business customers ask for it in vendor reviews, and the "
     "platform is Fernway's revenue. Controls built for SOC 2 can be mapped once and reused as Fernway grows:", after=4)
table(["If Fernway…", "Then add", "Why"], [
    ["Sells to enterprise customers (likely now)", "SOC 2 Type II (Security and Availability)", "The standard request in US B2B security reviews; shortens sales cycles."],
    ["Expands to Europe or other international markets", "ISO 27001, plus ISO 27701 and GDPR for privacy", "The international expectation; one control set can serve SOC 2 and ISO."],
    ["Builds AI features into the platform", "ISO 42001 or NIST AI RMF", "Governs AI risk, impact and oversight; ISO 42001 sits on top of ISO 27001."],
    ["Takes on health data or stores card data", "HIPAA and HITRUST, or PCI DSS", "Regulated data changes the compliance picture; keep it out of scope where possible."],
], [2.2, 2.2, 2.5], size=9)
para("Fernway's employees are almost certainly using AI tools already. Without a policy, customer data can end up in "
     "public AI services. An AI acceptable-use policy and an approved-tools list are a quick, low-cost first step.",
     "Govern AI use now. ")
para("Continuous control monitoring and automated evidence collection keep SOC 2 and ISO sustainable for a small "
     "team, instead of a scramble before each audit.", "Use AI to run the program. ")
para("AI-generated phishing is more convincing and cheaper to produce, which makes phishing-resistant MFA "
     "(Area 1) more urgent, not less.", "Plan for AI-enabled threats. ")

doc.add_heading("Appendix A: Initial evidence request list", level=1)
para("Requested from Fernway at kickoff to confirm the assumptions and begin testing.", after=4)
table(["Area", "Evidence requested"], [
    ["1. Identity and access", "Full user list from the identity provider; MFA enrollment report; list of administrator and privileged accounts; "
     "HR termination list for the last 90 days (to compare against active accounts); most recent access review, if any"],
    ["2. Customer data", "Data flow diagram for the SaaS platform; encryption settings for databases and storage; list of people with direct "
     "production database access; database access logs for a sample week"],
    ["3. Endpoints and vulnerabilities", "Device inventory with operating system versions; device management and EDR coverage reports; "
     "latest vulnerability scan; patch status of the 20 servers"],
    ["4. Backup and incident response", "Backup configuration and retention settings; evidence of the last restore test; "
     "incident response plan or contact list; any incidents in the last 12 months"],
    ["5. Change management", "Description of the deployment process; repository branch-protection settings; list of production "
     "deployments for the last 90 days (for sampling); emergency change records"],
], [1.7, 5.2], size=9)

doc.save(OUT)
print("saved", OUT)
