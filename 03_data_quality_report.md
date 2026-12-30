# Data-Quality Report — Beneficiary Satisfaction Survey (synthetic)

Self-directed portfolio example. All 62 records are synthetic; quality
issues were planted deliberately to demonstrate the checks. This is not NGO
employment data.

| Check | Count | Detail | Cleaning action |
|---|---|---|---|
| Exact duplicate household IDs | 2 | HH-1005 ×2, HH-1018 ×2 | Keep first submission, remove later duplicate; log removal. |
| Missing overall satisfaction | 1 | 1 record blank | Exclude from satisfaction denominator; follow up enumerator. |
| Missing governorate | 1 | 1 record blank | Exclude from governorate breakdown; do not guess location. |
| Age outside 18–110 | 2 | ages 150 and 12 | Flag as entry errors; verify against source, set to missing if unconfirmed. |
| Household size > 30 | 1 | hh_size = 45 | Flag outlier; verify, cap only with evidence. |
| Future received_date | 1 | 2027-01-15 | Constraint in XLSForm (<= today) prevents this at entry. |
| Bad household ID format | 1 | HH100 | Regex constraint in XLSForm prevents this at entry. |

## Headline results after cleaning
- Records received: 62; after de-duplication: 60
- Satisfied or very satisfied (4–5): **69.5%** of 59 valid responses
- Know how to submit a complaint: **63.3%** of 60
- Missing values are reported as missing/unknown, never as zero.

## Prevention at entry (in the XLSForm)
Required fields, age 18–110 and household-size constraints, household-ID regex,
received-date ≤ today, consent gate, and skip logic (shortfall reason only when
entitlement was incomplete) stop most of these errors before submission.
