# Investor and Lender Decks: Six Industries

Six financing presentations, one per industry, each backed by its own Excel model with base, downside and upside cases. Three are **investor pitch decks** (a Series B equity raise) and three are **lender credit decks** (a senior secured term loan). Every number on every slide comes from the model, and a check script confirms the Excel formulas give the same results as the Python engine in all scenarios.

> **All six companies are fictional.** Names, figures and terms are invented for this case study, so no deck can be mistaken for a real company's.

## Downloads

| Industry | Company | Deck | Files |
|---|---|---|---|
| Food & Beverage | Saffron Lane Kitchens | Investor | [⬇ PowerPoint](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/fnb-saffron-lane.pptx) · [⬇ PDF](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/fnb-saffron-lane.pdf) · [⬇ Excel model](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/models/fnb-saffron-lane.xlsx) |
| Hospitality | Coral Dune Hotels | Investor | [⬇ PowerPoint](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/hospitality-coral-dune.pptx) · [⬇ PDF](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/hospitality-coral-dune.pdf) · [⬇ Excel model](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/models/hospitality-coral-dune.xlsx) |
| Healthcare | Medora Health | Investor | [⬇ PowerPoint](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/healthcare-medora.pptx) · [⬇ PDF](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/healthcare-medora.pdf) · [⬇ Excel model](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/models/healthcare-medora.xlsx) |
| Manufacturing | Arkwell Packaging Industries | Lender | [⬇ PowerPoint](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/manufacturing-arkwell.pptx) · [⬇ PDF](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/manufacturing-arkwell.pdf) · [⬇ Excel model](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/models/manufacturing-arkwell.xlsx) |
| Construction | Baylane Contracting | Lender | [⬇ PowerPoint](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/construction-baylane.pptx) · [⬇ PDF](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/construction-baylane.pdf) · [⬇ Excel model](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/models/construction-baylane.xlsx) |
| Oil & Gas | Northgate Energy Services | Lender | [⬇ PowerPoint](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/oil-gas-northgate.pptx) · [⬇ PDF](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/decks/oil-gas-northgate.pdf) · [⬇ Excel model](https://github.com/MuhammedAnshajK/investor-lender-decks/raw/main/models/oil-gas-northgate.xlsx) |

## Investor decks (equity raise)

What an equity investor asks: how fast does it grow, what does a new unit earn, and what multiple do I get back?

| Industry | Company | Raise | Revenue FY26E → FY31 | FY31 EBITDA | Base MOIC / IRR | Downside MOIC |
|---|---|---|---|---|---|---|
| Food & Beverage | Saffron Lane Kitchens (UAE) | $15m for 17.6% | $47m → $128m | $20.7m | 3.3x / 27% | 2.1x |
| Hospitality | Coral Dune Hotels (Oman and UAE) | $45m for 34.6% | $39m → $79m | $26.4m | 2.2x / 17% | 1.1x |
| Healthcare | Medora Health (India) | $12m for 13.8% | $19m → $66m | $21.3m | 3.9x / 31% | 2.5x |

Each investor deck covers: investment highlights, company snapshot, three-year track record, unit economics and payback per outlet / key / clinic, the rollout plan, the five-year forecast, three scenarios, the offer (pre-money, post-money, stake and use of funds), returns with a money-multiple sensitivity grid (exit multiple vs FY2031 EBITDA), and risks with mitigants.

## Lender decks (term loan)

What a lender asks: can cash flow pay the debt, how fast does leverage fall, what happens in a bad year, and what is the security?

| Industry | Company | Facility | Lowest DSCR (base) | Lowest DSCR (downside) | Peak net debt / EBITDA | Collateral cover |
|---|---|---|---|---|---|---|
| Manufacturing | Arkwell Packaging Industries (India) | $30m, 7 years | 1.58x | 1.21x (covenant 1.20x) | 1.4x | 1.6x |
| Construction | Baylane Contracting (Saudi Arabia) | $30m, 5 years | 1.41x | 1.15x (covenant 1.10x) | 0.8x | 1.3x |
| Oil & Gas | Northgate Energy Services (UAE and Oman) | $55m, 6 years | 1.47x | 1.15x (covenant 1.10x) | 1.8x | 1.9x |

Each lender deck covers: credit highlights, business overview, track record, indicative term sheet with sources and uses, what the loan funds, the forecast, CFADS vs debt service with yearly DSCR, the deleveraging path against the covenant, a downside stress test with covenant pass / fail, the collateral package and loan to value, and risks with mitigants.

## How the models work

Each workbook has the same structure, so a reader who knows one knows all six:

1. **Assumptions:** a scenario switch in cell C4 (1 Base, 2 Downside, 3 Upside). Drivers are entered for each case and a "live" row picks the selected one. Inputs are blue on yellow.
2. **Model:** revenue built from operating drivers (units x utilisation x price, plus a second segment as a % of the first), variable and fixed costs, EBITDA, D&A from a PP&E roll-forward, interest, tax, working capital from receivable, inventory and payable days, and a cash flow down to closing cash.
3. **Debt:** existing debt and the new facility (drawdown, amortisation, interest), CFADS, DSCR, net debt / EBITDA, interest cover, covenant tests and headroom, and for lenders the collateral value (net PP&E plus receivables at a 50% advance rate) and loan to value.
4. **Returns** (investor models): entry valuation, stake, exit at an EV / EBITDA multiple, money multiple and IRR, and a live 5 x 5 sensitivity grid.
5. **Sources & Uses**, **Scenarios** (all three cases side by side) and **Checks** (sources equal uses, cash never negative, PP&E positive).

Revenue drivers by industry:

| Industry | Units | Utilisation | Price |
|---|---|---|---|
| F&B | Outlets | Average outlet maturity | Mature sales per outlet |
| Hospitality | Keys | Occupancy | Average daily rate |
| Healthcare | Clinics | Capacity utilisation | Revenue per visit |
| Manufacturing | Production lines | Line utilisation | Price per tonne |
| Construction | Opening order book | Burn rate | n/a |
| Oil & Gas | Rigs | Rig utilisation | Day rate |

Definitions: **CFADS** = EBITDA less tax paid, working capital increase and maintenance capex (growth capex is funded by the raise). **DSCR** = CFADS / (interest + scheduled principal). **MOIC** = investor proceeds at exit / amount invested; **IRR** over the five years FY2027-FY2031.

## Deck gallery

### Food & Beverage: Saffron Lane Kitchens
Fast-casual Levantine and Indian dining across the UAE.

![Saffron Lane Kitchens deck](images/fnb-saffron-lane.png)

### Hospitality: Coral Dune Hotels
Upscale boutique resorts on the Arabian coast.

![Coral Dune Hotels deck](images/hospitality-coral-dune.png)

### Healthcare: Medora Health
Neighbourhood multi-specialty clinics with in-house diagnostics.

![Medora Health deck](images/healthcare-medora.png)

### Manufacturing: Arkwell Packaging Industries
Flexible packaging films and labels for FMCG brands.

![Arkwell Packaging Industries deck](images/manufacturing-arkwell.png)

### Construction: Baylane Contracting
Civil works and infrastructure contractor.

![Baylane Contracting deck](images/construction-baylane.png)

### Oil & Gas: Northgate Energy Services
Onshore drilling and well services.

![Northgate Energy Services deck](images/oil-gas-northgate.png)

## Rebuild from source

```
pip install -r requirements.txt
npm install
./make.sh
```

- `companies.py`: the six companies' assumptions and slide text
- `engine.py`: the calculation engine (Python)
- `build_models.py`: writes the Excel models with live formulas
- `build_decks.js`: writes the PowerPoint decks with native, editable charts (pptxgenjs)
- `verify.py`: recalculates the workbooks and checks every key figure against the engine
- `make_images.py`: the contact sheets above

## Tools

Excel, PowerPoint, Python (openpyxl), JavaScript (pptxgenjs), LibreOffice

*This is a learning project. The companies are fictional and nothing here is investment or lending advice.*
