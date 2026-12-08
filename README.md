# Sample IT Audit: Fernway Software (fictional)

A preliminary, risk-based IT audit of a fictional B2B SaaS company, written the way I'd deliver it to a leadership team. It shows how I scope an audit with incomplete information, choose where to look, rate risk, and turn findings into a roadmap leaders can act on.

> **Fernway Software is fictional.** This is an independent sample, not a client engagement. No real company data was used.

## The scenario
Fernway is a remote-first B2B SaaS company with about 180 Windows and macOS laptops, 20 Windows Server and Linux servers, a PostgreSQL database tier, and one customer-facing SaaS platform. That platform holds customer data and brings in all of the revenue. Fernway has never had a formal IT audit, and leadership is worried about vulnerabilities and compliance gaps.

## What's inside

| File | What it is |
|---|---|
| [Fernway_IT_Audit_Report.pdf](deliverables/Fernway_IT_Audit_Report.pdf) | The full report: one-page executive summary, scope and approach, 8 documented assumptions, five audit areas with recommended controls, risk ratings, growth and AI considerations, and an evidence request list |
| [Fernway_IT_Audit_Slides.pdf](deliverables/Fernway_IT_Audit_Slides.pdf) | A 5-slide executive briefing with timed speaker notes (in the .pptx) |
| `deliverables/*.docx`, `*.pptx` | Editable versions |
| `build/` | Python scripts that generate the report and slides (python-docx, python-pptx) |

## Approach
- **Framework:** NIST CSF 2.0 as the organizing lens, with CIS Critical Security Controls v8 (IG1–IG2) as the practical baseline for a company this size. The roadmap leads to SOC 2 (Security and Availability), since US business customers ask for it.
- **Assumptions first.** The scenario is deliberately thin, so the report states 8 assumptions. Each says why it's reasonable and what would change if it's wrong.
- **Risk-based scoping.** Start from the highest-value asset (the platform and its customer data) and ask what is most likely to reach it and hurt the business.
- **Rating method:** likelihood × impact on a 3×3 matrix. Ratings are preliminary *inherent* risk, because no controls have been tested yet.

## Findings at a glance

| Audit area | Rating | Recommended control | NIST CSF 2.0 |
|---|---|---|---|
| 1. Identity and access management | High | SSO with MFA for everyone; phishing-resistant MFA for admins | PR.AA-03, PR.AA-05 |
| 2. Customer data protection | High | Encryption at rest and in transit with managed keys; one logged path for production database access | PR.DS-01, PR.DS-02, PR.AA-05, PR.PS-04 |
| 3. Endpoint and vulnerability management | High | Central device management with severity-based patching deadlines | PR.PS-02, ID.RA-01 |
| 4. Backup, recovery and incident response | Medium | Immutable backups with quarterly restore tests; a rehearsed incident response plan | PR.DS-11, RS.MA-01, RC.RP-01 |
| 5. Change management | Medium | A peer-reviewed, approved pull request for every production change | ID.RA-07, PR.PS-01 |

**Bottom line:** the root cause isn't a missing tool. It's the lack of a formal security program, so controls probably exist informally but can't be evidenced. The three high-risk areas can be fixed in about 90 days, with SOC 2 Type I readiness in 6–9 months.

## Skills this demonstrates
IT audit scoping · risk assessment and rating · NIST CSF 2.0 and CIS Controls mapping · SOC 2 readiness planning · control design · evidence (PBC) requests · AI governance (ISO 42001, NIST AI RMF) · executive communication

## Rebuild the documents
```bash
pip install python-docx python-pptx
python build/build_docx.py deliverables/Fernway_IT_Audit_Report.docx
python build/build_pptx.py deliverables/Fernway_IT_Audit_Slides.pptx
```

---
Gary Foster · [garyfosterforward.com](https://garyfosterforward.com) · hello@garyfosterforward.com
