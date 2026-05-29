# APDC DisCo — Power BI DAX Measures Guide
## Arewa Power Distribution Company | Liquidity & Revenue Risk Dashboard
### CircularEnergies Advisory | Yusuf Zayyad Aliyu, Principal Advisor

---

## 1. DATA MODEL SETUP

### Step 1 — Connect to Excel
- Power BI Desktop → Get Data → Excel Workbook
- Select `APDC_DisCo_Model.xlsx`
- Load **Monthly Data** sheet only as the primary table
- Rename table: `Monthly_Data`

### Step 2 — Column Data Types (set in Power Query)
| Column | Type | Notes |
|---|---|---|
| Month | Text | Keep as-is (Jan-23 format) |
| Year | Text | "23", "24" — use for slicer |
| Month_Num | Text | "Jan", "Feb" etc |
| Billed_Revenue_Nbn | Decimal Number | ₦Billions |
| Collection_Rate_Pct | Decimal Number | 0.72 = 72% |
| Collections_Nbn | Decimal Number | ₦Billions |
| Revenue_Gap_Nbn | Decimal Number | ₦Billions |
| ATC_Loss_Rate_Pct | Decimal Number | 0.42 = 42% |
| Units_Sent_Out_GWh | Decimal Number | GWh |
| Units_Billed_GWh | Decimal Number | GWh |
| Units_Lost_GWh | Decimal Number | GWh |
| NBET_Cost_Nbn | Decimal Number | ₦Billions |
| NBET_Paid_Nbn | Decimal Number | ₦Billions |
| NBET_Payment_Ratio | Decimal Number | 0.65 = 65% |
| NBET_Payables_Nbn | Decimal Number | ₦Billions (running balance) |
| Opex_Nbn | Decimal Number | ₦Billions |
| Capex_Nbn | Decimal Number | ₦Billions |
| Cash_Open_Nbn | Decimal Number | ₦Billions |
| Cash_Close_Nbn | Decimal Number | ₦Billions |
| Current_Liab_Nbn | Decimal Number | ₦Billions |
| Current_Ratio | Decimal Number | e.g. 1.24 |
| Days_Payable_NBET | Whole Number | Days |
| FX_Rate_NGN_USD | Decimal Number | ₦/$ |
| Cust_Residential_K | Decimal Number | Thousands |
| Cust_Commercial_K | Decimal Number | Thousands |
| Cust_Industrial_K | Decimal Number | Thousands |
| Avg_Tariff_Res_kWh | Decimal Number | ₦/kWh |
| Avg_Tariff_Com_kWh | Decimal Number | ₦/kWh |

### Step 3 — Create a Date/Month Sort Column (Power Query)
```m
// Add a MonthSort column for correct chronological ordering
= Table.AddColumn(Source, "MonthSort", each
    let
        parts = Text.Split([Month], "-"),
        monthNames = {"Jan"=1,"Feb"=2,"Mar"=3,"Apr"=4,"May"=5,"Jun"=6,
                      "Jul"=7,"Aug"=8,"Sep"=9,"Oct"=10,"Nov"=11,"Dec"=12},
        yr = Number.FromText(parts{1}) + 2000,
        mo = Record.Field(monthNames, parts{0})
    in yr * 100 + mo,
    type number)
```

### Step 4 — Also load Stress Scenarios sheet
- Rename to `Stress_Data`
- Keep all 10 columns as-is
- Create a relationship: `Monthly_Data[Month]` → `Stress_Data[Month]` (many-to-many, OK for slicing)

---

## 2. CORE DAX MEASURES — REVENUE & BILLING

Paste each measure into Power BI via **Modeling → New Measure**.

```dax
// Total billed revenue (₦Bn) — selected period
Total Billed Revenue =
SUM(Monthly_Data[Billed_Revenue_Nbn])

// Total collections (₦Bn)
Total Collections =
SUM(Monthly_Data[Collections_Nbn])

// Overall collection efficiency rate
Collection Efficiency =
DIVIDE(
    SUM(Monthly_Data[Collections_Nbn]),
    SUM(Monthly_Data[Billed_Revenue_Nbn]),
    0
)

// Revenue gap (uncollected billed revenue)
Revenue Gap =
SUM(Monthly_Data[Revenue_Gap_Nbn])

// Revenue gap as % of billed
Revenue Gap Rate =
DIVIDE([Revenue Gap], [Total Billed Revenue], 0)

// Latest month collection rate (for KPI card)
Latest Collection Rate =
CALCULATE(
    AVERAGE(Monthly_Data[Collection_Rate_Pct]),
    TOPN(1,
        ALL(Monthly_Data[Month]),
        Monthly_Data[MonthSort], DESC)
)

// 3-month rolling average collection rate
Rolling 3M Collection Rate =
VAR LastMonth = MAX(Monthly_Data[MonthSort])
VAR Window3 = FILTER(
    ALL(Monthly_Data),
    Monthly_Data[MonthSort] >= LastMonth - 2 &&
    Monthly_Data[MonthSort] <= LastMonth
)
RETURN AVERAGEX(Window3, Monthly_Data[Collection_Rate_Pct])

// 6-month rolling average collection rate
Rolling 6M Collection Rate =
VAR LastMonth = MAX(Monthly_Data[MonthSort])
VAR Window6 = FILTER(
    ALL(Monthly_Data),
    Monthly_Data[MonthSort] >= LastMonth - 5 &&
    Monthly_Data[MonthSort] <= LastMonth
)
RETURN AVERAGEX(Window6, Monthly_Data[Collection_Rate_Pct])

// YoY collection rate change
Collection Rate YoY Change =
VAR CurrentYear =
    CALCULATE(
        AVERAGE(Monthly_Data[Collection_Rate_Pct]),
        FILTER(ALL(Monthly_Data), Monthly_Data[Year] = "24")
    )
VAR PriorYear =
    CALCULATE(
        AVERAGE(Monthly_Data[Collection_Rate_Pct]),
        FILTER(ALL(Monthly_Data), Monthly_Data[Year] = "23")
    )
RETURN CurrentYear - PriorYear

// Collection rate status label (for KPI card colour)
Collection Rate Status =
VAR Rate = [Latest Collection Rate]
RETURN
SWITCH(
    TRUE(),
    Rate >= 0.80, "ON TARGET",
    Rate >= 0.70, "WATCH",
    "CRITICAL"
)

// Monthly revenue per customer (₦M/customer)
Revenue Per Customer =
DIVIDE(
    SUM(Monthly_Data[Billed_Revenue_Nbn]) * 1000,  -- convert to ₦M
    SUM(Monthly_Data[Cust_Residential_K]) +
    SUM(Monthly_Data[Cust_Commercial_K]) +
    SUM(Monthly_Data[Cust_Industrial_K]),
    0
)
```

---

## 3. AT&C LOSS MEASURES

```dax
// Average AT&C loss rate — selected period
Avg ATC Loss Rate =
AVERAGE(Monthly_Data[ATC_Loss_Rate_Pct])

// Latest month AT&C loss
Latest ATC Loss =
CALCULATE(
    AVERAGE(Monthly_Data[ATC_Loss_Rate_Pct]),
    TOPN(1, ALL(Monthly_Data[Month]), Monthly_Data[MonthSort], DESC)
)

// AT&C loss vs NERC target (30%)
ATC Loss vs Target =
[Latest ATC Loss] - 0.30

// AT&C loss status label
ATC Loss Status =
VAR Loss = [Latest ATC Loss]
RETURN
SWITCH(
    TRUE(),
    Loss <= 0.30, "✓ NERC Target Met",
    Loss <= 0.40, "⚠ Above Target",
    "✗ Regulatory Risk"
)

// Total units lost (GWh) — selected period
Total Units Lost GWh =
SUM(Monthly_Data[Units_Lost_GWh])

// Technical vs commercial loss split (estimated)
Technical Loss GWh =
SUM(Monthly_Data[Units_Lost_GWh]) * 0.43  -- 43% technical

Commercial Loss GWh =
SUM(Monthly_Data[Units_Lost_GWh]) * 0.57  -- 57% commercial (metering gap)

// Loss value (₦Bn equivalent)
Loss Value Nbn =
[Total Units Lost GWh] *
AVERAGE(Monthly_Data[Avg_Tariff_Res_kWh]) / 1000

// YoY AT&C improvement
ATC Loss YoY Change =
VAR Curr =
    CALCULATE(AVERAGE(Monthly_Data[ATC_Loss_Rate_Pct]),
              FILTER(ALL(Monthly_Data), Monthly_Data[Year]="24"))
VAR Prior =
    CALCULATE(AVERAGE(Monthly_Data[ATC_Loss_Rate_Pct]),
              FILTER(ALL(Monthly_Data), Monthly_Data[Year]="23"))
RETURN Curr - Prior  -- negative = improving
```

---

## 4. LIQUIDITY MEASURES

```dax
// Latest cash balance (₦Bn)
Latest Cash Balance =
CALCULATE(
    SUM(Monthly_Data[Cash_Close_Nbn]),
    TOPN(1, ALL(Monthly_Data[Month]), Monthly_Data[MonthSort], DESC)
)

// Average current ratio — selected period
Avg Current Ratio =
AVERAGE(Monthly_Data[Current_Ratio])

// Latest current ratio
Latest Current Ratio =
CALCULATE(
    AVERAGE(Monthly_Data[Current_Ratio]),
    TOPN(1, ALL(Monthly_Data[Month]), Monthly_Data[MonthSort], DESC)
)

// Liquidity status label
Liquidity Status =
VAR Ratio = [Latest Current Ratio]
RETURN
SWITCH(
    TRUE(),
    Ratio >= 1.20, "✓ ADEQUATE",
    Ratio >= 0.80, "⚠ TIGHT",
    "✗ CRITICAL"
)

// Months of cash cover (cash / monthly NBET + opex)
Cash Cover Months =
VAR AvgMonthlyBurn =
    DIVIDE(
        SUM(Monthly_Data[NBET_Paid_Nbn]) + SUM(Monthly_Data[Opex_Nbn]),
        COUNTROWS(Monthly_Data),
        1
    )
RETURN DIVIDE([Latest Cash Balance], AvgMonthlyBurn, 0)

// Net operating cash flow (₦Bn)
Net Operating Cash Flow =
SUM(Monthly_Data[Collections_Nbn]) -
SUM(Monthly_Data[NBET_Paid_Nbn]) -
SUM(Monthly_Data[Opex_Nbn])

// Free cash flow (after capex)
Free Cash Flow =
[Net Operating Cash Flow] - SUM(Monthly_Data[Capex_Nbn])

// Cumulative free cash flow
Cumulative FCF =
CALCULATE(
    [Free Cash Flow],
    FILTER(
        ALL(Monthly_Data),
        Monthly_Data[MonthSort] <= MAX(Monthly_Data[MonthSort])
    )
)

// Cash flow coverage ratio (collections / total obligations)
Cash Flow Coverage =
DIVIDE(
    SUM(Monthly_Data[Collections_Nbn]),
    SUM(Monthly_Data[NBET_Paid_Nbn]) +
    SUM(Monthly_Data[Opex_Nbn]) +
    SUM(Monthly_Data[Capex_Nbn]),
    0
)

// Months count where current ratio < 0.8 (stress months)
Stress Month Count =
CALCULATE(
    COUNTROWS(Monthly_Data),
    Monthly_Data[Current_Ratio] < 0.80
)
```

---

## 5. NBET PAYABLES MEASURES

```dax
// Latest NBET payables balance (₦Bn)
Latest NBET Payables =
CALCULATE(
    SUM(Monthly_Data[NBET_Payables_Nbn]),
    TOPN(1, ALL(Monthly_Data[Month]), Monthly_Data[MonthSort], DESC)
)

// Total NBET cost vs total paid gap
NBET Payment Gap =
SUM(Monthly_Data[NBET_Cost_Nbn]) - SUM(Monthly_Data[NBET_Paid_Nbn])

// Average NBET payment ratio
Avg NBET Payment Ratio =
DIVIDE(
    SUM(Monthly_Data[NBET_Paid_Nbn]),
    SUM(Monthly_Data[NBET_Cost_Nbn]),
    0
)

// Latest days payable to NBET
Latest Days Payable NBET =
CALCULATE(
    AVERAGE(Monthly_Data[Days_Payable_NBET]),
    TOPN(1, ALL(Monthly_Data[Month]), Monthly_Data[MonthSort], DESC)
)

// NBET payables status
NBET Payables Status =
VAR DPO = [Latest Days Payable NBET]
RETURN
SWITCH(
    TRUE(),
    DPO <= 90, "✓ CURRENT",
    DPO <= 180, "⚠ WATCH",
    "✗ OVERDUE"
)

// NBET cost as % of billed revenue (key affordability ratio)
NBET Cost Ratio =
DIVIDE(
    SUM(Monthly_Data[NBET_Cost_Nbn]),
    SUM(Monthly_Data[Billed_Revenue_Nbn]),
    0
)

// Implied NBET subsidy / shortfall per month
Monthly NBET Shortfall =
DIVIDE(
    [NBET Payment Gap],
    COUNTROWS(Monthly_Data),
    0
)
```

---

## 6. FX RISK MEASURES

```dax
// Average FX rate — selected period
Avg FX Rate =
AVERAGE(Monthly_Data[FX_Rate_NGN_USD])

// Latest FX rate
Latest FX Rate =
CALCULATE(
    AVERAGE(Monthly_Data[FX_Rate_NGN_USD]),
    TOPN(1, ALL(Monthly_Data[Month]), Monthly_Data[MonthSort], DESC)
)

// FX depreciation vs period start
FX Depreciation Rate =
VAR StartRate =
    CALCULATE(
        AVERAGE(Monthly_Data[FX_Rate_NGN_USD]),
        TOPN(1, ALL(Monthly_Data[Month]), Monthly_Data[MonthSort], ASC)
    )
VAR EndRate = [Latest FX Rate]
RETURN DIVIDE(EndRate - StartRate, StartRate, 0)

// USD equivalent of NBET cost (at latest FX rate)
NBET Cost USD Equivalent =
DIVIDE(
    SUM(Monthly_Data[NBET_Cost_Nbn]) * 1000,  -- ₦M
    [Latest FX Rate],
    0
)  -- Result in $M

// FX impact on NBET cost (additional cost from depreciation)
FX Impact on NBET =
VAR BaseFX = 460  -- Jan 2023 baseline rate
RETURN
SUM(Monthly_Data[NBET_Cost_Nbn]) -
SUMX(Monthly_Data,
     Monthly_Data[NBET_Cost_Nbn] * (BaseFX / Monthly_Data[FX_Rate_NGN_USD]))
```

---

## 7. STRESS SCENARIO MEASURES (from Stress_Data table)

```dax
// Base case collections from stress table
Base Collections =
CALCULATE(
    SUM(Stress_Data[Collections]),
    Stress_Data[Scenario] = "Base Case"
)

// Scenario A collections
ScenA Collections =
CALCULATE(
    SUM(Stress_Data[Collections]),
    Stress_Data[Scenario] = "Scen A: Rev Shock"
)

// Combined stress (worst case) collections
ScenD Collections =
CALCULATE(
    SUM(Stress_Data[Collections]),
    Stress_Data[Scenario] = "Scen D: Combined"
)

// Stress impact — revenue shortfall vs base
Stress Revenue Shortfall =
[Base Collections] - [ScenD Collections]

// Stress liquidity months below critical
Stress Critical Months =
CALCULATE(
    COUNTROWS(Stress_Data),
    Stress_Data[Scenario] = "Scen D: Combined",
    Stress_Data[Liquidity_Flag] = "CRITICAL"
)

// Scenario comparison — current ratio by scenario
Scenario Current Ratio =
SWITCH(
    SELECTEDVALUE(Stress_Data[Scenario]),
    "Base Case",            CALCULATE(AVERAGE(Stress_Data[Current_Ratio]), Stress_Data[Scenario]="Base Case"),
    "Scen A: Rev Shock",    CALCULATE(AVERAGE(Stress_Data[Current_Ratio]), Stress_Data[Scenario]="Scen A: Rev Shock"),
    "Scen B: FX Shock",     CALCULATE(AVERAGE(Stress_Data[Current_Ratio]), Stress_Data[Scenario]="Scen B: FX Shock"),
    "Scen C: NBET Cost+",   CALCULATE(AVERAGE(Stress_Data[Current_Ratio]), Stress_Data[Scenario]="Scen C: NBET Cost+"),
    "Scen D: Combined",     CALCULATE(AVERAGE(Stress_Data[Current_Ratio]), Stress_Data[Scenario]="Scen D: Combined")
)
```

---

## 8. NERC COMPLIANCE MEASURES

```dax
// AT&C compliance flag (NERC 30% target)
NERC ATC Compliance =
IF([Latest ATC Loss] <= 0.30, "COMPLIANT", "NON-COMPLIANT")

// Collection efficiency compliance flag (NERC 80% target)
NERC Collection Compliance =
IF([Latest Collection Rate] >= 0.80, "COMPLIANT", "NON-COMPLIANT")

// Overall NERC compliance score (0–100)
NERC Compliance Score =
VAR ATC_Score =
    IF([Latest ATC Loss] <= 0.30, 25,
    IF([Latest ATC Loss] <= 0.40, 15, 5))
VAR Coll_Score =
    IF([Latest Collection Rate] >= 0.80, 25,
    IF([Latest Collection Rate] >= 0.70, 15, 5))
VAR DPO_Score =
    IF([Latest Days Payable NBET] <= 90, 25,
    IF([Latest Days Payable NBET] <= 180, 15, 5))
VAR Liq_Score =
    IF([Latest Current Ratio] >= 1.20, 25,
    IF([Latest Current Ratio] >= 0.80, 15, 5))
RETURN ATC_Score + Coll_Score + DPO_Score + Liq_Score

// NERC score band
NERC Score Band =
VAR Score = [NERC Compliance Score]
RETURN
SWITCH(
    TRUE(),
    Score >= 80, "GREEN — Strong performer",
    Score >= 60, "AMBER — Improvement required",
    "RED — Regulatory intervention risk"
)

// Months in breach of collection target
Collection Breach Months =
CALCULATE(
    COUNTROWS(Monthly_Data),
    Monthly_Data[Collection_Rate_Pct] < 0.80
)

// Months in breach of AT&C target
ATC Breach Months =
CALCULATE(
    COUNTROWS(Monthly_Data),
    Monthly_Data[ATC_Loss_Rate_Pct] > 0.30
)
```

---

## 9. DASHBOARD PAGES & VISUALS

### Page 1 — Liquidity Overview
| Visual | Type | Fields / Measures |
|---|---|---|
| Cash balance trend | Area chart | Month, Cash_Close_Nbn |
| Current ratio | Line + ref line (1.2) | Month, Current_Ratio |
| Latest cash | Card | Latest Cash Balance |
| Current ratio card | Card | Latest Current Ratio, Liquidity Status |
| Cash cover months | Card | Cash Cover Months |
| NBET payables trend | Area chart | Month, NBET_Payables_Nbn |
| FCF waterfall | Waterfall | Collections, NBET_Paid, Opex, Capex |

**Conditional formatting on current ratio card:**
- Green if ≥ 1.20 | Amber if 0.80–1.19 | Red if < 0.80

### Page 2 — Revenue Risk
| Visual | Type | Fields / Measures |
|---|---|---|
| Billed vs collected | Clustered bar | Month, Billed_Revenue_Nbn, Collections_Nbn |
| Collection rate trend | Line + target line | Month, Collection_Rate_Pct |
| Revenue gap | Area chart | Month, Revenue_Gap_Nbn |
| AT&C loss trend | Line + NERC 30% target | Month, ATC_Loss_Rate_Pct |
| Units sent vs billed | Combo chart | Month, Units_Sent_Out_GWh, Units_Billed_GWh |
| Customer growth | Line | Month, Cust_Residential_K, Cust_Commercial_K |

### Page 3 — Stress Scenarios
| Visual | Type | Fields / Measures |
|---|---|---|
| Scenario comparison | Clustered bar | Scenario, Collections, Cash_Close |
| Stress current ratio | Line chart | Month, Current_Ratio by Scenario |
| Liquidity flag by scenario | Matrix | Month × Scenario × Liquidity_Flag |
| Stress cash flow gap | Card | Stress Revenue Shortfall |

**Slicer:** Scenario name

### Page 4 — NERC Compliance
| Visual | Type | Fields / Measures |
|---|---|---|
| NERC score gauge | Gauge | NERC Compliance Score (0–100) |
| KPI compliance table | Table | All 8 NERC KPIs, target, actual, status |
| AT&C loss trend | Line + 30% target | Month, ATC_Loss_Rate_Pct |
| Days payable NBET | Line + 180-day trigger | Month, Days_Payable_NBET |
| Breach month tracker | Card | Collection Breach Months, ATC Breach Months |

---

## 10. SLICERS TO ADD
- Year slicer (2023 / 2024)
- Month slicer (range)
- Scenario slicer (for Page 3)

---

## 11. THEME COLOURS (paste into Power BI theme JSON)
```json
{
  "name": "APDC DisCo Risk Dashboard",
  "dataColors": [
    "#0D1B2A", "#1D4ED8", "#0F766E", "#D97706",
    "#DC2626", "#059669", "#7C3AED", "#6B7280"
  ],
  "background": "#FFFFFF",
  "foreground": "#0D1B2A",
  "tableAccent": "#1D4ED8",
  "good": "#059669",
  "neutral": "#D97706",
  "bad": "#DC2626"
}
```

---

## 12. INTERVIEW TALKING POINTS

1. **AT&C loss as the central DisCo risk metric** — AT&C (Aggregate Technical & Commercial) loss combines technical distribution losses with commercial losses (meter bypass, estimated billing, unmetered customers). At 42%, APDC is representative of North DisCo performance. NERC's 30% target requires both infrastructure investment and metering reform simultaneously.

2. **Collection efficiency vs billing** — Most Nigerian DisCos overbill relative to actual capacity to supply. The real revenue at risk is the gap between billed and collected, which compounds NBET payables. DAX measures separating these two numbers are essential for DFI lenders assessing cash flow coverage.

3. **NBET payables as a systemic risk** — NBET payables represent the largest single liquidity risk for DisCos. Under the PSRP (Payment Security for Regulatory Protection), CBN mandates DisCos to fund collection accounts. The days-payable-to-NBET measure tracks how close a DisCo is to triggering regulatory sanctions.

4. **FX transmission risk** — NBET settles bulk power in USD (at official CBN rate). When NGN depreciates, NBET naira cost rises even without any change in USD tariff. The FX Impact on NBET measure isolates this pass-through effect, which is invisible in simple naira revenue analysis.

5. **NERC compliance score** — NERC enforces service compacts with quarterly reviews. DisCos scoring below thresholds face tariff withholding, licence review, or CBN intervention. A composite NERC score in the dashboard immediately tells a DFI credit officer whether the DisCo is at regulatory risk.
