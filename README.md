# AI Dividend Model

An open scenario model asking one question: **if AI reshapes the economy, does the typical American need a Citizen AI Fund, and what would it do for them?**

It compares four AI growth scenarios (status quo, mainstream, optimistic, transformative) with and without two policies that have real-world precedent:

- **A Citizen AI Fund on the Alaska model.** The fund receives a share of new capital income and pays out a fixed 5% of its value each year, equally to every person, like Alaska's Permanent Fund. A *windfall pass-through* also pays out part of any income that shifts from workers to capital, so it costs nothing unless that shift happens.
- **A company-level CEO pay-ratio tax.** It is sized like the federal Tax Excessive CEO Pay Act and modeled on Portland's surtax. Its revenue goes into the fund.

All results are in constant 2025 dollars. **This is an illustrative model, not a forecast.** Every assumption can be changed.

## What's here

| File | What it is |
|---|---|
| `index.html` | The interactive explorer (current version): sliders, live policy test, charts |
| `v1.html` | The original explorer, kept as a stepping stone |
| `AI_Dividend_Model_v2.xlsx` | The full model as live Excel formulas, with a Policy Test tab and a Sources & calibration tab |
| `SnapshotMacro_v4.bas` | Excel macro that writes a Word report of any scenario |
| `Scenario_Snapshot_Template.docx` | The Word template the macro fills in |

**Live explorer:** enable GitHub Pages (Settings › Pages › Deploy from branch › main › /root) and open `https://stuartcooley.github.io/AI-Dividend-Model/`.

### Using the Save Snapshot button in Excel

1. Download the workbook, the `.bas` file and the `.docx` template into one folder.
2. Open the workbook. Choose **File › Save As › Excel Macro-Enabled Workbook (.xlsm)**, saving it in the same folder.
3. Press **Alt+F11**, then **File › Import File…** and pick `SnapshotMacro_v4.bas`.
4. Press **Alt+F8** and run **AddSnapshotButton**.
5. Click **Save Snapshot** on the Dashboard. A filled Word report and a log row are saved next to the workbook.

If Windows blocks macros in downloaded files: right-click the file › **Properties** › tick **Unblock**.

## How the defaults are calibrated

| Assumption | Default | Basis |
|---|---|---|
| AI growth boost | 0.1 / 1.5 / 2.5 points a year | Acemoglu (2025); Penn Wharton Budget Model (2025); Goldman Sachs; transformative case is illustrative |
| Labor share paths | Yale Budget Lab 2030 scenarios | Extended to 2050 |
| Income spread today | log-sd 1.05 | World Inequality Database, US 2021 mean vs median pretax income |
| Wealth spread today | log-sd 1.87 | WID: top 10% hold 72% of US net wealth |
| Income spread per point of labor share lost | 0.036 (range 0.004–0.07) | Regression, US 1980–2019 (WID on Penn World Table 10.0) |
| Wealth spread per point lost | 0.020 | Five-country panel (weak) |
| Fund payout | 5% of fund value | Alaska statute AS 37.13.140(b) |
| Fund share of new capital income | 25% | Alaska constitution: at least 25% of mineral royalties go to the fund |
| Pay-ratio tax revenue | about $15B a year | Tax Excessive CEO Pay Act estimate ($150B over 10 years) |
| Work response | 0.65 hours/week less per $1,000/month | Midpoint of the Alaska dividend (no employment effect; Jones & Marinescu 2022) and the OpenResearch cash study (1.3–1.4 hours) |

The workbook's **Sources & calibration** tab lists every default with low and high values and the regression results.

## Sources

- Acemoglu, D. (2025). The Simple Macroeconomics of AI. *Economic Policy*. https://nber.org/papers/w32487
- Penn Wharton Budget Model (2025). The Projected Impact of Generative AI on Future Productivity Growth. https://budgetmodel.wharton.upenn.edu/issues/2025/9/8/projected-impact-of-generative-ai-on-future-productivity-growth
- Yale Budget Lab. How potential AI futures would play out under the current tax system. https://budgetlab.yale.edu/research/how-potential-ai-futures-would-play-out-current-tax-system
- World Inequality Database and Penn World Table 10.0, via Our World in Data. https://github.com/owid/owid-datasets
- Alaska Permanent Fund Corporation, fund structure and POMV draw. https://apfc.org/fund-structure/
- Jones, D. & Marinescu, I. (2022). The Labor Market Impacts of Universal and Permanent Cash Transfers. *AEJ: Economic Policy*. https://www.aeaweb.org/doi/10.1257/pol.20190299
- Vivalt, E. et al. (2024). The Employment Effects of a Guaranteed Income (OpenResearch). NBER w32719. https://www.nber.org/papers/w32719
- Tax Excessive CEO Pay Act summary. https://www.sanders.senate.gov/wp-content/uploads/TaxExcessiveCEOPayActSummary-2025-1.pdf
- City of Portland pay-ratio surtax. https://www.portland.gov/policies/licensing-and-income-taxes/fees/lic-502-pay-ratio-surtax
- Starting values: BEA personal income per capita (2025); Federal Reserve Z.1 household net worth (Q4 2025); HHS 2026 poverty guidelines.

## License

MIT. See `LICENSE`. Data from the sources above remain under their own terms.

*Built by Stuart Cooley with Claude (Anthropic).*
