# Amazon India Management Dashboard (Python, Upload-Driven)

There is **no hardcoded data or database**. The app starts empty. You upload any order file (`.xlsx` or `.csv`) in the browser, and Python parses and analyzes it on the fly.

## Option A — Pure Python server (recommended, nothing to install)
```powershell
python dashboard_server.py        # or double-click run_dashboard.bat
```
This opens http://127.0.0.1:8500. It uses only the Python standard library.

- **Upload**: drag and drop, or browse for `.xlsx`/`.csv`. Multi-sheet Excel files are supported.
- **Column Mapping**: columns are detected automatically and can be remapped if your file uses different names.
- **Filters**: Year, Category, Order Status (including Delivered + Shipped only), State, Fulfillment, Payment.
- **Tabs**:
  1. Overall Sales & Profit: KPIs plus a monthly/quarterly/yearly trend
  2. Category & Product: category sales, profit and units, plus Top 10 / Bottom 10 products
  3. Order Status & Revenue Loss: delivered, shipped, returned and cancelled orders, return and cancel rates, category-wise losses
  4. Payment, Fulfillment & Geography: sales and profit by payment method and fulfillment, state-wise sales, profit and orders
  5. Data Explorer: search orders
- **Export**: download the filtered orders as CSV. Toggle between ₹ Cr/Lakh and exact amounts. Dark mode is available.

## Option B — Streamlit version (`app.py`)
```powershell
run_streamlit.bat   # installs streamlit, pandas, plotly, openpyxl, then runs the app
```
This version adds Plotly charts, an India state map and an Excel summary export. It needs internet access for the first install.

## Expected columns (auto-detected)
`Order_ID, Order_Date, Category, Product, Quantity, Total_Sales_INR, Profit_INR, Payment_Method, Fulfillment, Order_Status, Ship_State` (optional: `Unit_Price_INR`, `Discount_Pct`)
