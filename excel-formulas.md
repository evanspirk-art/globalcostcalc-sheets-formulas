# Zero-Script Excel & Google Sheets Formulas (2026–2027)

Copy and paste any formula below straight into **Microsoft Excel** (`=VALUE(WEBSERVICE(...))`) or **Google Sheets** (`=IMPORTDATA(...)`) — **zero Apps Script, zero macros, zero API keys required**.

Powered by the live GlobalCostCalc public REST API (`https://globalcostcalc.com/api/v1/calculate`). Full API reference: [https://globalcostcalc.com/api-docs/](https://globalcostcalc.com/api-docs/).

> **Platform Compatibility Note**
> - **Microsoft Excel (Windows Desktop — Excel 2013/2016/2019/2021/Microsoft 365):** Supports `WEBSERVICE()` natively. Wrap numeric responses in `=VALUE(WEBSERVICE(...))`; leave text responses (such as `bestChannelId`) as plain `=WEBSERVICE(...)`. Click **Enable Content** if Excel prompts to allow external data connections.
> - **Excel for Mac / Excel for the Web:** Microsoft does not support `WEBSERVICE()` on Mac or Web. Use **Data -> From Web (Power Query)** with the exact URLs below, or download our 100% offline zero-API formula templates at [https://globalcostcalc.com/templates/](https://globalcostcalc.com/templates/).
> - **Google Sheets:** Supports `=IMPORTDATA(...)` natively with zero setup. For sheets with 15+ dynamic rows, install [`Code.gs`](./Code.gs) instead to get **6-hour `CacheService` caching** and clean short names like `=LANDED_COST_2027(...)`.

---

## 1. Import Duty & Landed Cost (`tool=duty`)

Interactive calculator: [https://globalcostcalc.com/](https://globalcostcalc.com/)

### Ready-to-Paste Static One-Liners

| Scenario | Field | Verified 2027 Result |
| --- | --- | --- |
| China -> USA landed cost / unit (10 x $45, $120 freight, 5% + 25% Sec. 301) | `landedCostPerUnit` | `75.76` |
| China -> USA total landed cost (10 x $45, $120 freight, 5% + 25% Sec. 301) | `totalLandedCost` | `757.58` |
| China -> USA total customs duty (10 x $45, 5% + 25% Sec. 301) | `dutyTotal` | `135` |
| China -> Germany landed cost / unit (5 x €30, €40 CIF freight, 4.5% duty, 19% EUst) | `landedCostPerUnit` | `39.79` |
| China -> UK landed cost / unit (5 x £40, £35 freight, 4% duty, 20% VAT) | `landedCostPerUnit` | `61.06` |
| China -> Australia landed cost / unit (20 x A$80, A$150 freight, 5% duty, ABF + 10% GST) | `landedCostPerUnit` | `108.8` |

**Excel (`=VALUE(WEBSERVICE(...))`):**

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=US&origin=CN&unitCost=45&qty=10&shipping=120&baseDuty=5&extraTariff=25&incoterm=FOB&format=value&field=landedCostPerUnit"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=US&origin=CN&unitCost=45&qty=10&shipping=120&baseDuty=5&extraTariff=25&incoterm=FOB&format=value&field=totalLandedCost"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=US&origin=CN&unitCost=45&qty=10&shipping=0&baseDuty=5&extraTariff=25&format=value&field=dutyTotal"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=DE&origin=CN&unitCost=30&qty=5&shipping=40&baseDuty=4.5&extraTariff=0&incoterm=CIF&format=value&field=landedCostPerUnit"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=UK&origin=CN&unitCost=40&qty=5&shipping=35&baseDuty=4&extraTariff=0&incoterm=FOB&format=value&field=landedCostPerUnit"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=AU&origin=CN&unitCost=80&qty=20&shipping=150&baseDuty=5&extraTariff=0&incoterm=FOB&format=value&field=landedCostPerUnit"))
```

**Google Sheets (`=IMPORTDATA(...)`):**

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=US&origin=CN&unitCost=45&qty=10&shipping=120&baseDuty=5&extraTariff=25&incoterm=FOB&format=value&field=landedCostPerUnit")
```

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=US&origin=CN&unitCost=45&qty=10&shipping=120&baseDuty=5&extraTariff=25&incoterm=FOB&format=value&field=totalLandedCost")
```

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=US&origin=CN&unitCost=45&qty=10&shipping=0&baseDuty=5&extraTariff=25&format=value&field=dutyTotal")
```

**Google Sheets Full Labeled Breakdown (Single API Call, 2-Column Vertical Table):**

```excel
=TRANSPOSE(IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=duty&dest=US&origin=CN&unitCost=45&qty=10&shipping=120&baseDuty=5&extraTariff=25&format=csv"))
```

### Dynamic Cell-Reference Formula (Multi-SKU Table)

Assume columns `A2` = Unit Cost, `B2` = Qty, `C2` = Dest (`US`), `D2` = Origin (`CN`), `E2` = Shipping, `F2` = Base Duty %, `G2` = Extra Tariff %:

**Excel:**
```excel
=IF(A2="","",VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=duty&unitCost="&A2&"&qty="&B2&"&dest="&ENCODEURL(C2)&"&origin="&ENCODEURL(D2)&"&shipping="&E2&"&baseDuty="&F2&"&extraTariff="&G2&"&format=value&field=landedCostPerUnit")))
```

**Google Sheets:**
```excel
=IF(A2="","",IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=duty&unitCost="&A2&"&qty="&B2&"&dest="&ENCODEURL(C2)&"&origin="&ENCODEURL(D2)&"&shipping="&E2&"&baseDuty="&F2&"&extraTariff="&G2&"&format=value&field=landedCostPerUnit"))
```

---

## 2. Freelance / 1099 / Self-Employed Tax (`tool=freelance`)

Interactive calculator: [https://globalcostcalc.com/freelance-tax/](https://globalcostcalc.com/freelance-tax/)

### Ready-to-Paste Static One-Liners

| Scenario | Field | Verified 2027 Result |
| --- | --- | --- |
| 2027 US California 1099 net take-home ($150k gross, $15k expenses) | `netTakeHomeAnnual` | `90840` |
| 2027 US California 1099 total taxes + social + health | `totalTaxesAndSocial` | `44160` |
| 2027 US Texas (0% state) 1099 net take-home ($150k gross, $15k expenses) | `netTakeHomeAnnual` | `97774` |
| 2027 UK Sole Trader net take-home (£75k gross, £5k expenses) | `netTakeHomeAnnual` | `51911` |
| 2027 Spain Autónomo net take-home (€55k gross, €6k expenses) | `netTakeHomeAnnual` | `35546` |
| 2027 France Micro-Entrepreneur net take-home (€60k gross, €5k expenses) | `netTakeHomeAnnual` | `42275` |
| 2027 Germany Freiberufler net take-home (€85k gross, €8k expenses) | `netTakeHomeAnnual` | `50525` |

**Excel (`=VALUE(WEBSERVICE(...))`):**

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=US&taxYear=2027&gross=150000&expenses=15000&usState=CA&format=value&field=netTakeHomeAnnual"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=US&taxYear=2027&gross=150000&expenses=15000&usState=CA&format=value&field=totalTaxesAndSocial"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=US&taxYear=2027&gross=150000&expenses=15000&usState=TX&extraTaxPct=0&format=value&field=netTakeHomeAnnual"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=GB&taxYear=2027&gross=75000&expenses=5000&format=value&field=netTakeHomeAnnual"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=ES&taxYear=2027&gross=55000&expenses=6000&format=value&field=netTakeHomeAnnual"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=FR&taxYear=2027&gross=60000&expenses=5000&format=value&field=netTakeHomeAnnual"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=DE&taxYear=2027&gross=85000&expenses=8000&format=value&field=netTakeHomeAnnual"))
```

**Google Sheets (`=IMPORTDATA(...)`):**

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=US&taxYear=2027&gross=150000&expenses=15000&usState=CA&format=value&field=netTakeHomeAnnual")
```

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=freelance&country=US&taxYear=2027&gross=150000&expenses=15000&usState=TX&extraTaxPct=0&format=value&field=netTakeHomeAnnual")
```

### Dynamic Cell-Reference Formula

Assume `A2` = Gross Revenue, `B2` = Expenses, `C2` = Country (`US`, `GB`, `ES`, `FR`, `DE`, `JP`), `D2` = US State (`CA`, `NY`, or blank):

**Excel:**
```excel
=IF(A2="","",VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=freelance&taxYear=2027&gross="&A2&"&expenses="&B2&"&country="&ENCODEURL(C2)&"&usState="&ENCODEURL(D2)&"&format=value&field=netTakeHomeAnnual")))
```

**Google Sheets:**
```excel
=IF(A2="","",IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=freelance&taxYear=2027&gross="&A2&"&expenses="&B2&"&country="&ENCODEURL(C2)&"&usState="&ENCODEURL(D2)&"&format=value&field=netTakeHomeAnnual"))
```

---

## 3. S-Corp vs. LLC Tax Savings (`tool=scorp`)

Interactive calculator: [https://globalcostcalc.com/scorp-vs-llc/](https://globalcostcalc.com/scorp-vs-llc/)

### Ready-to-Paste Static One-Liners

| Scenario | Field | Verified 2027 Result |
| --- | --- | --- |
| 2027 S-Corp net annual savings ($150k profit, $65k W-2, TX 0%, $2.5k overhead) | `netSavings` | `6299` |
| 2027 S-Corp net annual savings ($180k profit, $75k W-2, CA progressive, $3k overhead) | `netSavings` | `7279` |
| 2027 S-Corp break-even annual profit ($150k baseline, TX 0%, $2.5k overhead) | `breakEvenProfit` | `64000` |

**Excel (`=VALUE(WEBSERVICE(...))`):**

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=scorp&taxYear=2027&profit=150000&w2Salary=65000&state=TX&scorpOverhead=2500&format=value&field=netSavings"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=scorp&taxYear=2027&profit=180000&w2Salary=75000&state=CA&scorpOverhead=3000&format=value&field=netSavings"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=scorp&taxYear=2027&profit=150000&w2Salary=65000&state=TX&scorpOverhead=2500&format=value&field=breakEvenProfit"))
```

**Google Sheets (`=IMPORTDATA(...)`):**

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=scorp&taxYear=2027&profit=150000&w2Salary=65000&state=TX&scorpOverhead=2500&format=value&field=netSavings")
```

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=scorp&taxYear=2027&profit=180000&w2Salary=75000&state=CA&scorpOverhead=3000&format=value&field=netSavings")
```

### Dynamic Cell-Reference Formula

Assume `A2` = Net Profit, `B2` = Reasonable W-2 Salary, `C2` = State (`TX`, `CA`, `NY`, `PA`, `NC`, `CO`, `IL`, `GA`, `AVG`), `D2` = S-Corp Overhead:

**Excel:**
```excel
=IF(A2="","",VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=scorp&taxYear=2027&profit="&A2&"&w2Salary="&B2&"&state="&ENCODEURL(C2)&"&scorpOverhead="&D2&"&format=value&field=netSavings")))
```

**Google Sheets:**
```excel
=IF(A2="","",IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=scorp&taxYear=2027&profit="&A2&"&w2Salary="&B2&"&state="&ENCODEURL(C2)&"&scorpOverhead="&D2&"&format=value&field=netSavings"))
```

---

## 4. 4-Channel Marketplace Margin (`tool=marketplace`)

Interactive calculator: [https://globalcostcalc.com/marketplace-fees/](https://globalcostcalc.com/marketplace-fees/)

### Ready-to-Paste Static One-Liners

| Scenario ($49 Retail, $13 Landed Cost, US 2027 Preset) | Field | Verified 2027 Result |
| --- | --- | --- |
| Best marketplace channel ID (text — do NOT wrap in `VALUE()`) | `bestChannelId` | `etsy` |
| Best channel unit net profit ($) | `bestNetProfit` | `24.1` |
| Best channel net margin (%) | `bestNetMarginPct` | `49.2` |
| Amazon US FBA unit net profit ($5.59 Jan 2027 FBA fee) | `byId.amazon.netProfit` | `16.69` |
| Amazon US FBA net margin (%) | `byId.amazon.netMarginPct` | `34.1` |
| Shopify DTC unit net profit ($) | `byId.shopify.netProfit` | `18.66` |
| TikTok Shop unit net profit ($) | `byId.tiktok.netProfit` | `21.36` |

**Excel (`=WEBSERVICE(...)` for text, `=VALUE(WEBSERVICE(...))` for numbers):**

```excel
=WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=bestChannelId")
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=bestNetProfit"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=bestNetMarginPct"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=byId.amazon.netProfit"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=byId.amazon.netMarginPct"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=byId.shopify.netProfit"))
```

```excel
=VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=byId.tiktok.netProfit"))
```

**Google Sheets (`=IMPORTDATA(...)`):**

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=bestChannelId")
```

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=bestNetProfit")
```

```excel
=IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&preset=US_MKT&price=49&landedCost=13&format=value&field=byId.amazon.netProfit")
```

### Dynamic Cell-Reference Formula

Assume `A2` = Retail Price, `B2` = Landed Unit Cost, `C2` = Preset (`US_MKT`, `DE_MKT`, `ES_MKT`, `FR_MKT`, `JP_MKT`):

**Excel (Best Profit):**
```excel
=IF(OR(A2="",B2=""),"",VALUE(WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&price="&A2&"&landedCost="&B2&"&preset="&ENCODEURL(C2)&"&format=value&field=bestNetProfit")))
```

**Excel (Best Channel ID — text):**
```excel
=IF(OR(A2="",B2=""),"",WEBSERVICE("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&price="&A2&"&landedCost="&B2&"&preset="&ENCODEURL(C2)&"&format=value&field=bestChannelId"))
```

**Google Sheets (Best Profit):**
```excel
=IF(OR(A2="",B2=""),"",IMPORTDATA("https://globalcostcalc.com/api/v1/calculate?tool=marketplace&price="&A2&"&landedCost="&B2&"&preset="&ENCODEURL(C2)&"&format=value&field=bestNetProfit"))
```

---

## Caching, Quota & Large-Workbook Tips

- **Avoid hammering live endpoints on 100+ rows:** Raw `=WEBSERVICE()` and `=IMPORTDATA()` formulas refresh whenever a workbook recalculates. For larger Google Sheets, use [`Code.gs`](./Code.gs) which caches every unique calculation for **6 hours** via `CacheService.getScriptCache()`.
- **Need 100% offline formulas for 100–5,000 rows?** Download our zero-API local Excel/Sheets formula templates at [https://globalcostcalc.com/templates/](https://globalcostcalc.com/templates/).
- **Inspect every available `field` key:** Omit `&format=value&field=...` from any URL above to receive the full JSON payload (or pass `&format=csv` to pull all flattened columns in one request).
