# Integrated 3-Statement + DCF Plugin

A Claude plugin that captures a full integrated financial modeling methodology — 5-year three-statement forecast, three-scenario architecture (Base/Best/Worst), and DCF/WACC/Valuation layer — in a single workbook.

Derived from the CFA Practical Skills Module: Financial Modeling (Blu Containers Co. case).

## What it does

When invoked, Claude will build a 15-sheet Excel workbook with:

- Integrated Income Statement + Balance Sheet + Cash Flow with $0.00 balance check
- Scenario switch cell that toggles Base / Best / Worst across the entire forecast
- WACC build using **target** capital structure (not current — important for any deleveraging story)
- DCF with mid-year discounting, Gordon-growth + exit-multiple terminal value, WACC × g sensitivity grid
- Football field valuation with per-share ranges across DCF, exit multiple, trading EV/EBITDA, and trading P/E methods

## When Claude will use it

Trigger phrases: "build an integrated model with scenarios and DCF", "full 3-statement plus valuation", "Base/Best/Worst model with per-share value", "CFA-style integrated model".

The skill is intentionally scoped to the *combined* workflow. For standalone components, Claude will use the more specific skills (`3-statement-model`, `dcf-model`, `comps-analysis`).

## Install

### Cowork
Settings → Plugins → Add plugin → Upload zip → select the zipped folder.

### Claude Code
```bash
# If you've published to your own GitHub repo:
claude plugin marketplace add <your-org>/<your-repo>
claude plugin install integrated-3statement-dcf@<marketplace-name>

# Or for local development:
claude plugin install /path/to/this/folder
```

## Customize

The defaults in `skills/integrated-3statement-dcf/SKILL.md` reflect the Blu Containers methodology. Edit it to match your firm's conventions:

- Sheet ordering and naming
- Color conventions (the default is blue/black/green/yellow/red)
- WACC build (size premium, country risk, your firm's ERP)
- Default terminal growth rate and exit multiple ranges
- Whether to include the companion writeup as a default output

## License

Reuse and modify freely. Provided as a methodology reference.
