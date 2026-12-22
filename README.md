# retail-pricing-markdown-excel-analysis
Excel-based retail pricing and markdown analysis evaluating discount depth vs. unit volume across SKUs
# Retail Pricing & Markdown Analytics (Excel)

A Buying & Merchandising pricing analysis built in **Microsoft Excel** to evaluate whether price reductions (markdowns) genuinely drive unit volume or create unprofitable markdown drag.

## 1. Business Question
When reviewing SKU performance each month, a retail team must decide:
- Keep selling at full price?
- Apply a markdown to clear stock / drive demand?
- Stop discounting SKUs that do not respond to price cuts?

## 2. Excel Workflow (`retail_price_analysis.xlsx`)
- **`retail_price` (Raw & Helper Columns):** Cleaned dataset with `Realized_Price/Unit` and `Net_After_Freight` (`total_price - freight_price`).
- **`pivot table` (SKU Summary Pivot):** Aggregated `qty`, `total_price`, `freight_price`, `Net_After_Freight`, plus `Max` and `Min` `unit_price` per SKU.
- **`SKU_Summary` (Plain-Value Classification):**
  - `Discount_Pct`: `=(G2-H2)/G2` (proxy for markdown depth from Max to Min price)
  - `Vol_Flag`: `=IF(C2>=MEDIAN($C$2:$C$53),"High","Low")` (catalog median benchmark to avoid skew from outliers)
  - `Pricing_Bucket`: Categorizes SKUs into `Discount-Driven Volume`, `Markdown Drag`, `Test Markdown`, and `Hold / Core`.

## 3. Visuals

### Markdown Depth vs. Units Sold
<img width="960" height="540" alt="Scatter Chart (markdown_vs_volume png)" src="https://github.com/user-attachments/assets/f05d8d43-a319-41de-a5f1-f9af523b5b9a" />


### SKU Summary & Pricing Buckets
<img width="960" height="540" alt="SKU_Summary" src="https://github.com/user-attachments/assets/b791bdfa-4e5f-4ee5-afd6-5b683254e39c" />


## 4. Key Takeaways
- **Discount-Driven Volume:** SKUs such as `bed2` (18% drop, 487 units), `computers4` (28% drop, 341 units), and `furniture2` (32% drop, 527 units) show strong volume at discounted prices.
- **Markdown Drag:** SKUs such as `computers1` (40% drop), `computers5` (54% drop), `consoles1` (45% drop), and `cool3` (55% drop) experienced deep price reductions while remaining below the catalog median volume.
- **Overall Pattern:** Most SKUs cluster between `0%` and `35%` discount with volume under `200` units, showing that deep discounts alone do not automatically lift demand.

## 5. Data Limitations (Honest Note)
This public dataset does not include `unit_cost` or `opening_stock`. Because true gross margin and sell-through rate cannot be calculated directly:
- `Max` vs. `Min` unit price serves as a **markdown proxy**.
- `Net_After_Freight` serves as a **shipping-adjusted revenue proxy**.

## 6. Tools Used
- **Microsoft Excel** (PivotTables, Nested `IF`/`AND`, `MEDIAN`, Scatter Chart)
- **Dataset:** Kaggle — *Retail Price Optimization* (`retail_price.csv`)
