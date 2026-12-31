# GlobalCostCalc Google Sheets & Excel Custom Formulas (2026–2027)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![API: Zero Auth](https://img.shields.io/badge/API-Zero--Auth%20REST-brightgreen.svg)](https://globalcostcalc.com/api-docs/)
[![Rules: 2026–2027 Verified](https://img.shields.io/badge/Rules-2026--2027%20Verified-navy.svg)](https://globalcostcalc.com/)

Free, MIT-licensed **Google Sheets custom functions** ([`Code.gs`](./Code.gs)) and **zero-script Excel `=VALUE(WEBSERVICE(...))` & Google Sheets `=IMPORTDATA(...)` formulas** ([`excel-formulas.md`](./excel-formulas.md)) powered by GlobalCostCalc's deterministic zero-auth REST API (`https://globalcostcalc.com/api/v1/calculate`).

Calculate verified **2026–2027** import duties, CBP FY2027 MPF/HMF, EU €3+€2 customs rules, UK £135 VAT rules, Australia ABF/GST, Japan customs, 6-country freelance taxes, IRS 2027 S-Corp vs. LLC savings, and 4-channel marketplace margins right inside your spreadsheet cells.

---

## 30-Second Setup (Google Sheets Custom Functions)

1. Open any Google Sheet and click **Extensions -> Apps Script**.
2. Delete the placeholder `myFunction() {}` in `Code.gs`.
3. Copy and paste the full contents of [`Code.gs`](./Code.gs) from this repository and click **Save** (`Ctrl+S` / `Cmd+S`).
4. Return to your spreadsheet and type any custom function with full inline autocomplete:

```excel
=LANDED_COST_2027(45, 10, "US", "CN", 120, 5, 25, "FOB")
```

> **Prefer zero scripts?** Use the ready-to-paste Excel `=VALUE(WEBSERVICE(...))` and Google Sheets `=IMPORTDATA(...)` one-liners in [`excel-formulas.md`](./excel-formulas.md) — no Apps Script or macros needed.

---

## Live Custom Functions (`Code.gs`)

All example outputs below are live-verified against `https://globalcostcalc.com/api/v1/calculate`:

| Formula Signature | API Field | Example Call | Verified 2027 Output |
| --- | --- | --- | --- |
| `=LANDED_COST_2027(unitCost, [qty], [dest], [origin], [shipping], [baseDuty], [extraTariff], [incoterm])` | `landedCostPerUnit` | `=LANDED_COST_2027(45, 10, "US", "CN", 120, 5, 25, "FOB")` | `75.76` |
| `=TOTAL_LANDED_COST_2027(unitCost, [qty], [dest], [origin], [shipping], [baseDuty], [extraTariff], [incoterm])` | `totalLandedCost` | `=TOTAL_LANDED_COST_2027(45, 10, "US", "CN", 120, 5, 25, "FOB")` | `757.58` |
| `=IMPORT_DUTY_2027(unitCost, [qty], [dest], [origin], [baseDuty], [extraTariff])` | `dutyTotal` | `=IMPORT_DUTY_2027(45, 10, "US", "CN", 5, 25)` | `135` |
| `=FREELANCE_NET_2027(gross, [expenses], [country], [usState], [taxYear])` | `netTakeHomeAnnual` | `=FREELANCE_NET_2027(150000, 15000, "US", "CA", 2027)` | `90840` |
| `=FREELANCE_TAX_2027(gross, [expenses], [country], [usState], [taxYear])` | `totalTaxesAndSocial` | `=FREELANCE_TAX_2027(150000, 15000, "US", "CA", 2027)` | `44160` |
| `=SCORP_SAVINGS_2027(netProfit, [w2Salary], [state], [scorpOverhead], [taxYear])` | `netSavings` | `=SCORP_SAVINGS_2027(150000, 65000, "TX", 2500, 2027)` | `6299` |
| `=MARKETPLACE_BEST_CHANNEL_2027(sellingPrice, landedCost, [preset])` | `bestChannelId` | `=MARKETPLACE_BEST_CHANNEL_2027(49, 13, "US_MKT")` | `"etsy"` |
| `=MARKETPLACE_BEST_PROFIT_2027(sellingPrice, landedCost, [preset])` | `bestNetProfit` | `=MARKETPLACE_BEST_PROFIT_2027(49, 13, "US_MKT")` | `24.1` |
| `=MARKETPLACE_MARGIN_2027(sellingPrice, landedCost, [channel], [preset])` | `bestNetMarginPct` / `byId.<ch>.netMarginPct` | `=MARKETPLACE_MARGIN_2027(49, 13, "amazon", "US_MKT")` | `34.1` |

---

## Supported Codes & Statutory 2026–2027 Rules

| Calculator | Supported Codes / Presets | Key Verified 2026–2027 Statutory Benchmarks |
| --- | --- | --- |
| **Import Duty & Landed Cost** | `dest`: `US`, `DE`, `FR`, `ES`, `UK` (or `GB`), `JP`, `AU`<br>`incoterm`: `FOB`, `CIF`, `DDP`, `EXW` | US FY2027 CBP MPF ($2.77 informal / 0.3464% formal $34.58–$670.86), 0.125% ocean HMF, USMCA/KORUS MPF exemption, EU €3 flat duty + €2 handling fee, UK £135 waiver + 20% VAT, AU ABF IPC + 10% GST, JP 60% personal / 100% CIF + 10% JCT |
| **Freelance / 1099 Tax** | `country`: `US`, `GB` (or `UK`), `ES`, `FR`, `DE`, `JP`<br>`taxYear`: `2027`, `2026`<br>`usState`: `CA`, `NY` (progressive), `TX`/`FL`/`WA`/`NV`/`TN` (0%), `PA`, `NC`, `CO`, `IL`, `GA`, or blank (5% avg) | 2027 IRS Rev. Proc. 2026-35 ($16,600 std. deduction, $192,300 SSA cap, 20% QBI), UK PA £12,570 taper & Class 4 NIC, Spain Autónomo RDL 46/2026, France URSSAF & ACRE, Germany § 32a EStG (€12,564 Grundfreibetrag), Japan Blue Return |
| **S-Corp vs. LLC** | `state`: `TX`, `FL`, `WA`, `CA`, `NY`, `PA`, `NC`, `CO`, `IL`, `GA`, `AVG`<br>`taxYear`: `2027`, `2026` | 2027 IRS brackets, $192,300 SSA cap, FUTA ($7,000 cap at 0.6%), and Section 199A QBI loss on owner W-2 reasonable salary |
| **Marketplace Margin** | `preset`: `US_MKT`, `DE_MKT`, `ES_MKT`, `FR_MKT`, `JP_MKT` (or short `US`, `DE`, `ES`, `FR`, `JP`)<br>`channel`: `amazon`, `shopify`, `etsy`, `tiktok`, `best` | Jan 15, 2027 Amazon US FBA $5.59 fulfillment benchmark, Shopify DTC fees & CAC, Etsy 6.5% transaction + processing, TikTok Shop referral & affiliate commission |

---

## Caching, Rate Limits & Best Practices

GlobalCostCalc's public REST API is free and requires zero API keys. To keep sheets fast and avoid exhausting Google Apps Script `UrlFetchApp` or public API quotas:

- **6-Hour Script Caching (`CacheService.getScriptCache()`):** `Code.gs` hashes every canonical request URL with SHA-256 and caches valid `HTTP 200` results for **21,600 seconds (6 hours)** — Google Apps Script's maximum cache TTL. Re-opening your workbook or editing unrelated cells returns cached numbers instantly with zero external requests.
- **Canonical Edge Cache Hits:** Query parameters are sorted alphabetically before fetching, maximizing hits against the API's 1-hour public HTTP cache (`Cache-Control: public, max-age=3600`).
- **Blank-Row Short-Circuit:** If a required numeric input (such as `unitCost`, `gross`, `netProfit`, or `sellingPrice`) is blank, the custom function immediately returns `""` without making any HTTP request — safe to drag down empty template rows.
- **Large Multi-Hundred SKU Sheets:** If you model 100+ SKUs offline or want zero external web calls, download our local native-formula CSV/Excel workbooks from [https://globalcostcalc.com/templates/](https://globalcostcalc.com/templates/).

---

## Interactive Calculators & Documentation

- **Import Duty & Landed Cost Calculator:** [https://globalcostcalc.com/](https://globalcostcalc.com/)
- **Free Offline Excel & Google Sheets Templates:** [https://globalcostcalc.com/templates/](https://globalcostcalc.com/templates/)
- **Free Public REST API & OpenAPI 3.1 Docs:** [https://globalcostcalc.com/api-docs/](https://globalcostcalc.com/api-docs/)
- **2027 Global Freelance & 1099 Tax Calculator:** [https://globalcostcalc.com/freelance-tax/](https://globalcostcalc.com/freelance-tax/)
- **2027 S-Corp vs. LLC Tax Savings Calculator:** [https://globalcostcalc.com/scorp-vs-llc/](https://globalcostcalc.com/scorp-vs-llc/)
- **2027 4-Channel Marketplace Fee & Margin Calculator:** [https://globalcostcalc.com/marketplace-fees/](https://globalcostcalc.com/marketplace-fees/)

---

## Contact & License

- Questions or statutory rule reports: `contact@globalcostcalc.com`
- Licensed under the [MIT License](./LICENSE).
