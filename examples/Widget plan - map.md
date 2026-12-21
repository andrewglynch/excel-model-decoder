# Workbook map: Widget plan.xlsx

8 tabs (1 hidden), 119 formulas, 9 typed numbers/dates, 1 named ranges, 0 pivot tables, 0 charts, 0 Excel tables. Macros: no.

## Tabs in flow order

| Step | Tab | Role (inferred) | Title / what it looks like | Reads from | Feeds | Formulas | Inputs |
|---|---|---|---|---|---|---|---|
| 1 | Cover | standalone | Widget Co five year plan | - | - | 0 | 0 |
| 1 | INPUTS > | divider | Inputs section | - | - | 0 | 0 |
| 1 | Inputs | input | Assumptions | - | Calc | 0 | 6 |
| 1 | Lookups (hidden) | input | Scenario | - | Calc | 0 | 3 |
| 1 | WORKINGS > | divider | Workings section | - | - | 0 | 0 |
| 1 | OUTPUTS > | divider | Outputs section | - | - | 0 | 0 |
| 2 | Calc | calculation | Monthly workings | columns: Month, Apr 2027, May 2027, Jun 2027, Jul 2027, Aug 2027, ..., Total | Inputs, Lookups | Summary | 114 | 0 |
| 3 | Summary | output | Year one summary | Calc | - | 5 | 0 |

## Row labels by tab (what each tab is about)

- **Inputs**: Opening customers; Price per customer; Staff cost per head; Headcount; Tax rate
- **Lookups**: Base; Upside; Downside
- **Calc**: Month; Growth rate; Customers; Revenue; Staff costs; Other costs; Profit before tax; Tax; Profit after tax
- **Summary**: Revenue; Total costs; Profit after tax; Closing customers; Margin

## Flow diagram (Mermaid)

```mermaid
flowchart LR
    T0["Cover"]
    T1["INPUTS >"]
    T2["Inputs"]
    T3["Lookups (hidden)"]
    T4["WORKINGS >"]
    T6["OUTPUTS >"]
    T5["Calc"]
    T7["Summary"]
    T2 -->|50| T5
    T3 -->|12| T5
    T5 -->|3| T7
    classDef input fill:#DAE9F8,stroke:#595959,color:#000
    classDef source_calculation fill:#F7C7AC,stroke:#595959,color:#000
    classDef calculation fill:#F7C7AC,stroke:#595959,color:#000
    classDef output fill:#C1F0C8,stroke:#595959,color:#000
    classDef standalone fill:#FFFFFF,stroke:#595959,color:#000
    classDef divider fill:#A02B93,stroke:#595959,color:#000
    classDef checks fill:#000000,stroke:#595959,color:#fff
    class T0 standalone
    class T1 divider
    class T2 input
    class T3 input
    class T4 divider
    class T5 calculation
    class T6 divider
    class T7 output
    style T3 stroke-dasharray: 5 5
```

## Key inputs (typed values that drive formulas, most widely used first)

| Cell | Label | Value | Formulas using it | Other tabs using it |
|---|---|---|---|---|
| Inputs!C4 | Scenario | Base | 12 | Calc |
| Inputs!C7 | Price per customer | 45 | 12 | Calc |
| Inputs!C8 | Staff cost per head | 52,000 | 12 | Calc |
| Inputs!C9 | Headcount | 14 | 12 | Calc |
| Inputs!C10 | Tax rate | 25% | 12 | Calc |
| Inputs!C6 | Opening customers | 1,200 | 1 | Calc |
| Inputs!C11 | Start date | 30 Apr 2027 | 1 | Calc |
| Lookups!C3 | Base / Growth | 3% | 12 | Calc |
| Lookups!C4 | Upside / Growth | 5% | 12 | Calc |
| Lookups!C5 | Downside / Growth | 1% | 12 | Calc |

## Switches and dropdowns (scenario selectors)

| Cells | Label | Current | Options | Formulas using it |
|---|---|---|---|---|
| Inputs!C4 | Scenario | Base | "Base,Upside,Downside" | 12 |

## Results handed between tabs (outputs picked up elsewhere)

| Cell | Label | Value | Read by |
|---|---|---|---|
| Calc!O12 | Profit after tax / Total | -28,363.02 | Summary |
| Calc!O7 | Revenue / Total | 766,869.60 | Summary |
| Calc!O8 | Staff costs / Total | 728,000 | Summary |
| Calc!O9 | Other costs / Total | 76,686.96 | Summary |

## End results (formulas on the final tabs, one line per row)

| Cells | Label | Last value | Looks like a headline |
|---|---|---|---|
| Summary!C5 | Revenue (Year 1) | 766,869.60 | yes |
| Summary!C6 | Total costs (Year 1) | 804,686.96 | yes |
| Summary!C7 | Profit after tax (Year 1) | -28,363.02 | yes |
| Summary!C8 | Closing customers (Year 1) | 1,661.08 | yes |
| Summary!C9 | Margin (Year 1) | -3.7% | yes |

## Named ranges

| Name | Refers to | Times used |
|---|---|---|
| TaxRate | Inputs!$C$10 | 12 |

## Things to watch

- **Hidden tabs**: Lookups (hidden). Unhide to see everything the model uses.
- **INDIRECT / OFFSET**: Summary: INDIRECT x1. These build references on the fly, so the map and trace can't see what they point at.
- **Formulas out of step with their neighbours**: Calc: 1. Run the repaint to see them highlighted in dark red.
- **Numbers typed inside formulas**: Calc: 24. Assumptions hidden in formulas are easy to miss when inputs change.

_Roles, labels and headline results are inferred automatically. Check them against the workbook._