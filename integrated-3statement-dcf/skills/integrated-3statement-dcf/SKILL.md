---
name: integrated-3statement-dcf
description: Use this skill when the user wants a full integrated financial model — a 5-year three-statement forecast (Income Statement, Balance Sheet, Cash Flow) WITH a three-scenario architecture (Base/Best/Worst toggle) AND a DCF/WACC/Valuation layer (football field across methods, per-share value with sensitivity). Triggers on requests like "build an integrated model with scenarios and DCF", "full 3-statement plus valuation", "Base/Best/Worst model with per-share value", "CFA-style integrated model", or when the user attaches an assignment that requires all three layers in one workbook. Do NOT use for standalone DCFs (use dcf-model), standalone 3-statement (use 3-statement-model), or LBO modeling (use lbo-model). The defining marker for this skill is the combined workflow — integrated statements + scenario switch + DCF layer in one workbook.
---

# Integrated 3-Statement + Scenarios + DCF Model

## What this skill produces

A single Excel workbook with the following sheet architecture, in this order:

1. **Cover** — title, table of contents, color convention legend
2. **Summary** — side-by-side Base/Best/Worst outputs (Net Revenue, EBITDA, Net Income, margins, growth)
3. **Assumptions** — every hardcoded input. Single source of truth.
4. **Scenarios** — switch cell (1=Base, 2=Best, 3=Worst) that drives price/volume/inflation across the model
5. **Revenue** — volume × price build with any capacity ceiling, freight build
6. **Costs** — per-unit and dollar build of variable + fixed costs, SG&A
7. **Depreciation** — existing assets straight-line, new capex half-year convention, full PP&E rollforward
8. **WorkingCapital** — day-based driver schedule (AR on revenue, AP/inventory on cost of sales)
9. **IncomeTax** — current vs. deferred tax split, DTL rollforward
10. **Debt** — cash, term debt, revolver. FCF sweep into revolver. Interest on beginning balances.
11. **Equity** — common shares + retained earnings rollforward, dividend payout
12. **Model** — integrated IS + CF + BS with balance check row (must equal $0.00 every period)
13. **WACC** — CAPM cost of equity, after-tax cost of debt, **both current and target capital structure** (target is used in DCF formula)
14. **DCF** — unlevered FCF build, mid-year discounting, Gordon-growth (primary) + exit-multiple (cross-check) terminal value, WACC × g sensitivity grid
15. **Valuation** — football field across DCF Gordon, DCF exit-multiple, trading EV/EBITDA, trading P/E methods. Per-share Base/Best/Worst comparison.

Output: a single `.xlsx` file. Companion writeup (`.docx`) is optional and produced only when the user asks for it.

## When to invoke

Trigger this skill when ALL THREE of these are present in the request (explicitly or implicitly):

1. Multi-year forecast with linked Income Statement + Balance Sheet + Cash Flow
2. Scenario architecture (Base/Best/Worst or similar) driven by a switch cell
3. A valuation layer (DCF, multiples, or both)

If only one or two of these are present, defer to the more specific skill (`3-statement-model`, `dcf-model`, `comps-analysis`).

## Color conventions (apply throughout)

- **Blue font** = hardcoded inputs (assumptions, historical figures)
- **Black font** = formulas computed within the same sheet
- **Green font** = cross-sheet links (formula references another sheet)
- **Yellow fill** = key assumption cell the user is expected to toggle (scenario switch, target WACC, terminal growth)
- **Red font** = warning or check cell (balance check, error flags)

These conventions must be applied consistently. The Cover sheet must include a legend explaining them.

## Methodology — the build sequence

Build in this order. Earlier sheets must be complete before later sheets can reference them.

### Phase 1 — Inputs and architecture

1. Create the **Assumptions** sheet first. Every hardcoded number lives here. No magic numbers anywhere else in the workbook.
2. Create the **Scenarios** sheet with the switch cell (typically `Scenarios!D6`) and INDEX/CHOOSE formulas that select price/volume/inflation paths by scenario number.
3. All downstream sheets pull from Scenarios for scenario-sensitive figures and from Assumptions for everything else.

### Phase 2 — Operational sheets

Build in this order, each sheet feeding the next:

4. **Revenue** — volume schedule (with capacity cap if applicable) × price schedule. Add freight or other revenue lines if relevant.
5. **Costs** — variable costs per unit × volume; fixed costs with inflation; SG&A.
6. **Depreciation** — separate schedule for existing assets (straight-line on opening NBV over remaining life) and new capex (half-year convention in year of acquisition).
7. **WorkingCapital** — express AR/inventory/AP as days outstanding. Multiply by revenue (for AR) or cost of sales (for inventory and AP) divided by 365 to get balance sheet figures. Change in WC feeds the Cash Flow.
8. **IncomeTax** — current tax on book pre-tax income adjusted for permanent differences; deferred tax on temporary differences (typically depreciation timing). Roll the DTL forward.

### Phase 3 — Financing sheets

9. **Debt** — start with opening cash + term debt + revolver. Term debt amortizes per the contractual schedule (build the schedule from Assumptions). Revolver is plug: positive FCF after mandatory amortization pays down revolver; negative draws. Interest on **beginning-of-period** balances.
10. **Equity** — common shares (usually flat unless buybacks/issuance), retained earnings = prior RE + Net Income − Dividends.

### Phase 4 — Integration

11. **Model** — three-section sheet:
    - **Income Statement** (rows ~10–35): revenue from Revenue sheet → cost of sales from Costs → gross profit → SG&A → EBITDA → D&A → EBIT → interest from Debt → pre-tax income → tax from IncomeTax → Net Income
    - **Cash Flow** (rows ~40–75): NI + D&A − ΔWC − Capex + ΔDebt − Dividends = ΔCash
    - **Balance Sheet** (rows ~80–110): Cash from Debt sheet, AR/Inv/AP from WC sheet, PP&E from Depreciation, Debt from Debt sheet, Equity from Equity sheet
    - **Balance check** (final row): Total Assets − Total Liab − Total Equity. Must equal $0.00 every period. If non-zero, the model is broken — stop and find the error before proceeding.

### Phase 5 — Valuation layer

12. **WACC**:
    - Cost of equity via CAPM: Rf + β × ERP + size premium (+ country risk if applicable)
    - After-tax cost of debt: pre-tax Kd × (1 − tax rate)
    - **Build both current capital structure AND target capital structure** sections side by side
    - The target weights row feeds the DCF formula, not current weights — this is critical for any company with material deleveraging in the forecast
    - Yellow-highlight the target WACC cell (it's the key assumption for the entire DCF)

13. **DCF**:
    - Unlevered FCF = EBIT × (1 − tax) + D&A − Capex − ΔWC
    - Discount with **mid-year convention**: discount factor = 1 / (1 + WACC)^(year − 0.5)
    - Terminal value — build BOTH methods:
      - Gordon-growth: TV = FCF_terminal × (1 + g) / (WACC − g)
      - Exit-multiple: TV = terminal-year EBITDA × exit multiple
    - PV of TV uses end-of-final-year discount factor
    - Show implied exit multiple from Gordon TV as a consistency check — flag if it diverges materially from the exit-multiple assumption (this is a sensitivity finding, not an error)
    - Build a WACC × g sensitivity grid (5 × 5 minimum, with the central case in the middle)

14. **Valuation**:
    - Football field with per-share ranges for: DCF Gordon (from sensitivity grid), DCF Exit Multiple, Trading EV/EBITDA, Trading P/E
    - Anchor row showing current market price
    - Base/Best/Worst per-share comparison row (toggle the Scenarios switch to recompute each)
    - Brief recommendation framing block — central value, range, key sensitivity

## Critical conventions

- **One assumption, one cell.** Never duplicate a number across sheets. If you find yourself typing the same number twice, the second instance must reference the first.
- **Target capital structure for WACC, not current.** Current weights reflect the snapshot leverage; target weights reflect where the company is going. For any model with mandatory amortization or deleveraging, current weights understate the discount rate.
- **Mid-year discounting for DCF.** Cash flows arrive throughout the year, not at year-end.
- **Balance sheet must tie to $0.00.** Not "close to zero." Exactly zero. If it doesn't, stop and find the broken link before continuing.
- **Interest on beginning balances.** Not average, not ending. This avoids circularity.
- **Cash is the plug only via the revolver.** Term debt has a contractual schedule; revolver absorbs the residual cash need.

## Output checklist

Before declaring the model complete, verify:

- [ ] Balance sheet ties to $0.00 in every forecast period
- [ ] Scenario switch (Scenarios!D6) actually changes downstream figures when toggled 1 → 2 → 3
- [ ] No formula errors (use a recalc pass to confirm zero #REF!, #DIV/0!, #VALUE! errors)
- [ ] Color conventions applied consistently
- [ ] DCF per-share value sits within a defensible range vs. multiples cross-checks (flag if it's an outlier — usually means a WACC or terminal growth misspec)
- [ ] WACC sheet shows both current and target capital structure, with target feeding the DCF
- [ ] Cover sheet TOC lists all sheets in correct order with color legend

## Helper scripts available

When running in an environment with the standard Anthropic xlsx skill loaded, use:

- `/mnt/skills/public/xlsx/scripts/recalc.py <path>` — recalculates the workbook and reports formula error count. Run after each major build phase. Target: 0 errors.

## What this skill does NOT do

- LBO modeling (use `lbo-model`)
- Comps tables as standalone analysis (use `comps-analysis`)
- Earnings update / quarterly refresh (use `model-update`)
- Standalone DCF without operational forecast (use `dcf-model`)
- Investment memo / writeup (a companion writeup can be produced via `docx` skill if user requests, but it's not part of this skill's core deliverable)

## Notes on adaptation

This methodology was derived from a CFA Practical Skills Module assignment (Blu Containers Co. — industrial packaging, $250MM revenue, cyclical earnings, $200MM debt amortizing). The architecture generalizes well to any single-product manufacturing or distribution business with:

- Volume × price revenue dynamics
- Material fixed-cost base
- Term-debt-financed capital structure with deleveraging path
- Cyclical or commodity-exposed earnings (where scenario architecture earns its keep)

For SaaS / subscription businesses, the Revenue sheet should be replaced with an ARR / cohort build (consider `unit-economics` skill instead). For multi-segment businesses, build one Revenue and one Costs sheet per segment, then consolidate in Model.
