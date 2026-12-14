# E-Commerce Order & Customer Analytics Dashboard (Excel)

An end-to-end Excel analytics project: raw e-commerce order data is loaded with Power Query, cleaned, summarised with PivotTables and PivotCharts, filtered with slicers, presented on an interactive dashboard, and extended with a VBA "Remove Duplicates" button and a Gemini AI chatbot that answers questions about the data.

**File:** `Project.xlsm` (macro-enabled workbook) | **Platform:** Excel for Windows (Microsoft 365 recommended)

---

## 1. Project at a glance

| Item | Detail |
|---|---|
| Source data | `global_ecommerce_sales_raw.xlsx` (845 rows, 15 columns) |
| Cleaned data | 800 unique orders, 17 columns (15 original + `Order_Year`, `Order_Month`) |
| Period covered | 3 Jan 2023 to 31 Dec 2025 (6 orders have no date) |
| Coverage | 5 regions, 21 countries, 4 product categories, 40 products, 4 customer segments, 5 payment methods |
| Total sales | **$200,718.31** (currency not stated in the source; shown as $) |
| Total profit | **$65,552.27** (margin 32.7%) |
| Orders / units | **800** orders, **2,763** units |
| Tools used | Power Query, Excel Tables, PivotTables, PivotCharts, Slicers, Map chart, Formulas, VBA, Gemini API |

---

## 2. Workbook structure

| Sheet | Purpose |
|---|---|
| **Raw_Data** | Original data loaded through Power Query (845 rows). Kept untouched as the reference copy. |
| **Pivots** | 8 PivotTables, 6 PivotCharts, a map chart, and a copy of the four slicers. This is the calculation layer. |
| **Dashboard** | The presentation layer: slicers, KPI cards, charts, statistics table and an "Ask AI Assistant" button. |
| **Cleaned_Data** | The cleaned table `CleanedData` (800 rows). It is the source for every pivot. Columns AA:AE hold scratch validation formulas used during cleaning. |
| **Control** | Holds the **Remove Duplicates** macro button, plus a scratch cell (A12) used to calculate the average shipping cost. |
| **AI_Chatbot** | Chat screen: API key, model, question box, answer box, and the Ask Gemini / Clear / Back to Dashboard buttons. |
| **Chat_Log** | Automatic history of every question and answer (time, question, answer). |

---

## 3. Dataset description

| Column | Type | Description |
|---|---|---|
| Order_ID | Text | Unique order number (e.g. ORD-10325) |
| Order_Date | Date | Date of the order |
| Customer_Name | Text | Customer name |
| Customer_Segment | Text | Consumer, Corporate, Home Office |
| Country | Text | Customer country (21 countries) |
| Region | Text | Europe, Asia Pacific, North America, South America, Middle East & Africa |
| Product_Category | Text | Furniture, Technology, Clothing & Accessories, Office Supplies |
| Product_Name | Text | 40 products |
| Quantity | Integer | Units ordered |
| Unit_Price | Number | Price per unit |
| Discount_Percent | Integer | Discount in percent (0 to 30, steps of 5) |
| Total_Sales | Number | Order value after discount |
| Shipping_Cost | Number | Shipping cost of the order |
| Profit | Number | Profit of the order |
| Payment_Method | Text | Credit Card, PayPal, Bank Transfer, Cash on Delivery |
| **Order_Year** *(added)* | Number/Text | Year of the order, or `Unknown` if the date is missing |
| **Order_Month** *(added)* | Date | First day of the order's month; blank if the date is missing |

**Business rule found in the data:** `Total_Sales = Quantity × Unit_Price × (1 − Discount_Percent / 100)`. It holds for all 800 cleaned rows (0 mismatches).

---

## 4. Workflow

### Step 1: Load the data (Power Query)
Two queries (`Raw_Data` and `Raw_Data (2)`) read the `Raw_Data` sheet of `global_ecommerce_sales_raw.xlsx`, promote the headers, and set column types (text, date, whole number, decimal). One query feeds the `Raw_Data` table and the other feeds the `CleanedData` table, which was then cleaned in place.

### Step 2: Clean the data
Cleaning was done on `Cleaned_Data`, so `Raw_Data` stays as evidence. The counts below are after duplicates were removed.

| Issue | Rows affected | Treatment |
|---|---|---|
| Exact duplicate rows | 45 (845 to 800) | Removed with the `RemoveDuplicateRows` macro. Every Order_ID is now unique. |
| Blank `Region` | 8 | Filled from the Country to Region mapping (each country maps to one region). |
| Blank `Product_Category` | 8 | Filled from the Product_Name to Category mapping. |
| Blank `Unit_Price` | 8 | Back-calculated from Total_Sales, Quantity and Discount. |
| Blank `Discount_Percent` | 8 | Derived from Unit_Price and Total_Sales, rounded to the nearest 5%. |
| Blank `Total_Sales` | 6 | Recalculated with the business rule above. |
| Blank `Shipping_Cost` | 10 | Filled with the overall average shipping cost (12.76). |
| Blank `Profit` | 10 | Estimated as Total_Sales × the average margin at the same discount level (about 28% to 39%). |
| Blank `Customer_Name` | 14 | Set to `Unknown`. |
| Blank `Customer_Segment` | 8 | Set to `Unknown`. |
| Blank `Country` | 8 | Set to `Unknown`. |
| Blank `Payment_Method` | 10 | Set to `Unknown`. |
| Blank `Order_Date` | 6 | Kept as blank (cannot be recovered). `Order_Year` shows `Unknown`; the rows stay in all totals but not in the monthly trend. |
| New columns | all rows | `Order_Year` and `Order_Month` added for filtering and the trend chart. |

Result: 0 blank cells in every column except `Order_Date` and `Order_Month` (6 each).

The duplicate-removal step reported **45 duplicate values found and removed, 800 unique values remain**:

![Duplicate removal result: 45 duplicates removed, 800 unique rows remain](screenshots/remove_duplicate_ss.jpg)

*Excel confirmation message after removing duplicates from `Cleaned_Data`.*

### Step 3: Summarise with PivotTables
All pivots share one pivot cache built on the `CleanedData` table, so a single slicer can control all of them.

| PivotTable | Location (Pivots sheet) | Rows | Values |
|---|---|---|---|
| pvRegion | A1:B7 | Region | Total Sales (sum) |
| pvCategory | A19:B24 | Product_Category | Total Profit (sum) |
| pvSegment | A36:B41 | Customer_Segment | Total Sales (sum) |
| pvPayment | A53:B59 | Payment_Method | Orders (count of Order_ID) |
| pvMonthly | A70:B108 | Order_Month | Total Sales (sum) |
| pvTopProducts | A112:B123 | Product_Name (Top 10 filter) | Total Sales (sum) |
| pvKPI | A130:D131 | none | Total Sales, Total Profit, Orders, Unit Sold |
| PivotTable10 | A135:B157 | Country | Total Sales (sum); feeds the map chart |

### Step 4: Visualise with charts

| Chart | Type | Source |
|---|---|---|
| Sales by Region | Horizontal bar | pvRegion |
| Profit by Category | Column | pvCategory |
| Sales by Customer Segment | Doughnut | pvSegment |
| Orders by Payment Method | Horizontal bar | pvPayment |
| Monthly Sales Trend | Line | pvMonthly |
| Top 10 Products by Sales | Horizontal bar | pvTopProducts |
| Sales map (titled "Sales by Region") | Filled map | Country totals (linked cells Pivots!D135:E156) |

The Pivots sheet holds the original charts and the Dashboard holds a second set of the same charts.

### Step 5: Add slicers
Four slicers, each connected to **all eight** PivotTables:
`Order_Year`, `Region`, `Product_Category`, `Customer_Segment`.
One set sits on the Pivots sheet and a second set (2 columns each) on the Dashboard. Both sets control the same pivots, so they stay in sync.

### Step 6: Build the dashboard
- **Title:** E-Commerce Order & Customer Analytics.
- **Slicers** across the top (rows 5 to 8).
- **KPI cards** (B9:L10), linked to `pvKPI` with `GETPIVOTDATA`, so they follow the slicers: Total Sales, Total Profit, Profit Margin (`=Profit/Sales`), Orders, Average Order Value (`=Sales/Orders`), Units Sold.
- **Charts:** monthly trend, segment doughnut, region, category, payment method, Top 10 products, and the country map.
- **Statistics table** (rows 58 and 59), calculated on all 800 orders:

| Statistic | Value |
|---|---|
| Mean | 250.90 |
| Median | 114.65 |
| Mode (rounded to nearest 10) | 30 |
| Standard deviation | 400.32 |
| Variance | 160,255.15 |

  This table is **not** connected to slicers. The mean is more than double the median because a few very large orders pull the average up.
- **Ask AI Assistant** button (L58 area) that jumps to the chatbot sheet.

**Dashboard: slicers, KPI cards, monthly sales trend and customer segment doughnut**

![Dashboard top section with slicers, KPI cards, monthly sales trend and segment doughnut](screenshots/dashboard_1.png)

**Dashboard: sales by region, profit by category, orders by payment method, top 10 products and sales map**

![Dashboard middle section with region, category, payment method, top 10 products and map charts](screenshots/dashboard_2.png)

**Dashboard: top 10 products, sales map, statistics table and the Ask AI Assistant button**

![Dashboard bottom section with statistics table and Ask AI Assistant button](screenshots/dashboard_3.png)

### Step 7: Automation with VBA
| Procedure | Module | What it does |
|---|---|---|
| `RemoveDuplicateRows` | Module1 | Finds rows identical in every column of `Cleaned_Data`, asks for confirmation, deletes them bottom-up, and reports rows before, after and removed. Run from the button on the **Control** sheet. |
| `SetupChatbot` | Gemini_Chatbot_Module | Creates the AI_Chatbot and Chat_Log sheets and the buttons (run once). |
| `AskGemini` | Gemini_Chatbot_Module | Reads the key, model and question; builds a data summary; calls the Gemini API; shows the answer; logs it. |
| `ClearChat` | Gemini_Chatbot_Module | Clears the question and answer cells. |
| `GoToChatbot` / `GoToDashboard` | Gemini_Chatbot_Module | Navigation buttons between the Dashboard and the chatbot. |
| Helper functions | Gemini_Chatbot_Module | `BuildContext`, `DimText`, `Acc`, `FindCol`, `ToNum`, `LogChat`, `GetOrCreateSheet`, `MakeButton`, `JsonEscape`, `GetJsonString`. |

### Step 8: AI chatbot (Gemini)
`AskGemini` sends Google's Gemini API a **summary** of `Cleaned_Data` and the question typed in `AI_Chatbot!B6`. The summary has overall totals, order sales statistics, and breakdowns by region, category, segment, payment method, year, month, top 10 countries and top 10 products. The prompt tells Gemini to answer only from that data in plain text, in 150 words or fewer. The model name is set in `AI_Chatbot!B4` (currently `gemini-3.5-flash-lite`), and the key goes in `B3`. Every exchange is saved in `Chat_Log`.

![AI Sales Assistant sheet answering "Who are the top 3 countries by sales?"](screenshots/gemini_ai_chatbot.png)

*The AI_Chatbot sheet answering a sample question. The API key cell is hidden in this image; see the security note in section 8.*

Questions to try: *Which region has the highest total sales? Which month had the highest sales? Compare 2024 and 2025. Which category has the lowest profit margin?*

---

## 5. Key findings

| Area | Finding |
|---|---|
| Regions | Europe leads with $57,702, then Asia Pacific $57,400 and North America $51,559. South America ($17,756) and Middle East & Africa ($16,301) are far behind. |
| Countries | Top 5: Mexico $19,872, United States $18,604, Italy $15,472, Japan $14,542, Canada $12,811. |
| Categories | Furniture is the biggest by sales ($107,312) and profit ($33,260). Office Supplies is the weakest: $7,095 sales, $1,251 profit, and the lowest margin (17.6% against 31% to 38% elsewhere). |
| Segments | Consumer $102,409, Corporate $59,816, Home Office $36,888. |
| Payments | Credit Card is used most (312 orders), then PayPal (239), Bank Transfer (120) and Cash on Delivery (119). |
| Products | Top 3: Corner L-Shaped Desk $22,996, Standing Desk Converter $20,968, Ergonomic Office Chair $17,662. |
| Years | 2023: $71,747 (278 orders), 2024: $51,575 (237), 2025: $74,366 (279). 2024 was clearly the weakest year. |
| Months | Best month Feb 2023 ($9,221); weakest Feb 2024 ($1,579). |
| Order values | Average order $250.90 against a median of $114.65, so sales are skewed by a few very large orders. |

---

## 6. How to use the workbook

1. Open `Project.xlsm` in Excel for Windows and click **Enable Content** so the macros work.
2. Go to the **Dashboard** sheet.
3. Click values in the slicers (hold **Ctrl** to pick several) and watch the KPI cards, charts and Top 10 chart update. Use the funnel icon with the red cross to clear a slicer.
4. Click **Ask AI Assistant** to open the chatbot. Paste a Gemini API key into `AI_Chatbot!B3` (free keys come from aistudio.google.com/apikey), choose or type a question in `B6`, and click **Ask Gemini**.
5. To remove duplicates from fresh data, go to the **Control** sheet and click the **Remove Duplicates** button.

**Requirements**
- Windows Excel with macros enabled (the chatbot uses `MSXML2.ServerXMLHTTP` and does not run on Mac).
- Excel 2019 or Microsoft 365 for the map chart and slicers.
- An internet connection and a Gemini API key for the chatbot.

---

## 7. Known limitations and notes

- **Estimated values.** Ten Shipping_Cost values and ten Profit values are estimates. Profit and margin totals are therefore approximate.
- **Missing dates.** Six orders (about $3,031 of sales) have no date. They are counted in every total except the monthly trend, so the trend adds up to about $197,688.
- **Garbled names.** Eleven customer names still show broken characters (for example `MÃ¼ller` instead of `Müller`). This does not affect any total, but it would show up if names were put on a chart or list. Fix with Find & Replace on `Ã¼`, `Ã¶`, `Ã¤`, `Ã©` and similar pairs.
- **Do not use Refresh All carelessly.** `Raw_Data` and `CleanedData` are Power Query tables that read from a local file path (`...\Downloads\global_ecommerce_sales_raw.xlsx`). Refreshing the `CleanedData` query can reload the uncleaned 845 rows over your cleaned data. Avoid Refresh All, or unlink the table first (Table Design, Unlink). The query will also fail if the source file is moved.
- **Statistics table.** The mean, median, mode, standard deviation and variance cells do not respond to slicers.
- **Map chart title.** The map is titled "Sales by Region" but plots sales by **country**. Consider renaming it "Sales by Country".
- **Chatbot scope.** It sees summary tables only, so it cannot answer questions about a single order or customer, and it ignores slicer selections.
- **Chatbot model name.** Gemini retires model names from time to time. If you see a 404 "model not found" error (as happened once with `gemini-2.5-flash`), change the model name in `AI_Chatbot!B4`.
- **Scratch cells.** `Cleaned_Data!AA1:AE20` and `Control!A12` contain leftover validation formulas. They can be deleted once you no longer need them.

---

## 8. Security note

The Gemini API key is stored as plain text in `AI_Chatbot!B3`. Anyone who opens the file can read it and use your quota.

- **Clear `B3` before you share, email or submit the workbook.**
- If a key has ever been saved in a file or screenshot you shared, delete it at aistudio.google.com/apikey and create a new one.
- Each question sends a **summary of the sales data** to Google's servers. Use the chatbot only with practice or non-confidential data.

---

## 9. Possible improvements

- Make the statistics table follow the slicers (for example with Power Pivot measures for median and mode).
- Fix the remaining garbled customer names with a Power Query step or a small macro.
- Move all cleaning steps into Power Query so refreshing is safe and repeatable.
- Add a "Summarise Dashboard" button that sends a fixed prompt to Gemini.
- Add a customer-level analysis (repeat customers, top customers) once names are fully cleaned.
- Store the API key outside the sheet, for example in an environment variable or an input box at run time.

---

## 10. Author and credits

Built in Microsoft Excel (Power Query, PivotTables, Slicers, VBA) with the Gemini API for the chatbot.
Author: Surajit Patra | Date: 13.12.2026
