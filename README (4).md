# ☕ Coffee Orders Sales Dashboard — Excel Project

An interactive Excel sales dashboard built from raw coffee order data. It tracks total revenue, top customers, and country-level sales performance across four coffee types, three roast levels, and multiple bag sizes.

---

## File Structure

The workbook contains **7 sheets**:

| Sheet | Description |
|-------|-------------|
| `orders` | Raw transaction data — the primary data source |
| `customers` | Customer reference table (name, email, country, loyalty card) |
| `products` | Product catalog with pricing and profit per unit |
| `Total Sales` | Aggregated sales over time, broken down by coffee type |
| `CountryBarChart` | Sales totals grouped by country |
| `Top5Customers` | Top 5 customers ranked by total spend |
| `Dashboard` | Final interactive dashboard with charts and slicers |

---

## Data Model

### `orders` sheet — columns
| Column | Description |
|--------|-------------|
| Order ID | Unique order identifier |
| Order Date | Date of transaction (stored as Excel serial number) |
| Customer ID | Foreign key → `customers` table |
| Product ID | Foreign key → `products` table (format: `[Type]-[Roast]-[Size]`) |
| Quantity | Units ordered |
| Customer Name | Pulled via lookup |
| Email | Pulled via lookup |
| Country | Pulled via lookup |
| Coffee Type | Short code (Ara, Exc, Lib, Rob) → expanded via lookup |
| Roast Type | Short code (L, M, D) → expanded via lookup |
| Size | Bag size in kg (0.2, 0.5, 1, 2.5) |
| Unit Price | Pulled from products table |
| Sales | Calculated: `Quantity × Unit Price` |
| Coffee Type Name | Full name (Arabica, Excelsa, Liberica, Robasta) |
| Roast Type Name | Full name (Light, Medium, Dark) |
| Loyalty Card | Yes / No, pulled from customers table |

### Product ID Convention
Product IDs follow the pattern `[CoffeeType]-[RoastType]-[SizeKg]`
Example: `A-L-2.5` = Arabica, Light roast, 2.5 kg bag

---

## Excel Functions Used

### XLOOKUP
Used to pull customer and product data into the `orders` sheet, replacing older VLOOKUP logic.

```excel
=XLOOKUP(C2, customers!$A$1:$A$1001, customers!$B$1:$B$1001,,0)
```
- Looks up `Customer ID` in the customers table and returns the matching field
- Used for: Customer Name, Email, Country, Loyalty Card
- Used for: Unit Price pulled from the products table via Product ID

### INDEX / MATCH
Used as an alternative lookup for retrieving specific product attributes.

```excel
=INDEX(products!$A$1:$G$49, MATCH(orders!D2, products!$A$1:$A$49, 0), MATCH(orders!I2, products!$A$1:$G$1, 0))
```
- `MATCH` locates the row and column position
- `INDEX` returns the value at that intersection
- Applied to pull Unit Price and other product fields

### IF
Used to handle missing or blank email values gracefully.

```excel
=IF(XLOOKUP(...)="","", XLOOKUP(...))
```
- Avoids displaying blank cells or errors when email is not available

### Sales Calculation
Simple multiplication formula applied across all rows:

```excel
=Quantity * Unit Price
```
i.e., `=E2 * L2`

---

## Power Query (Get & Transform)

Power Query was used to clean and prepare data before analysis.

### Steps Applied

1. **Changed Data Types**
   - `Order Date` converted from Excel serial number to proper custom format (dd/mmm/yyyy)
   - `Sales`, `Unit Price`, `Profit` columns set to `Decimal Number`

2. **Removed Duplicates**
   - Checked for and removed any duplicate Order IDs

3. **Replaced Values**
   - Short codes expanded to full names where needed:
     - `Rob` → `Robasta`
     - `Exc` → `Excelsa`
     - `Lib` → `Liberica`
     - `Ara` → `Arabica`
     - `L` → `Light`, `M` → `Medium`, `D` → `Dark`

4. **Filtered Rows**
   - Blank or null rows removed from the bottom of tables

5. **Renamed Columns**
   - Standardized column headers for consistency across sheets

---

## Dashboard Features

The `Dashboard` sheet provides an interactive summary including:

- **Total Sales Over Time** — Line chart showing revenue trends by coffee type (Arabica, Excelsa, Liberica, Robasta)
- **Sales by Country** — Bar chart comparing United States, Ireland, and United Kingdom
- **Top 5 Customers** — Bar chart of highest-spending customers
- **Slicers** for filtering by:
  - Roast Type (Dark / Light / Medium)
  - Size (0.2 kg / 0.5 kg / 1 kg / 2.5 kg)
  - Loyalty Card (Yes / No)
- All charts are connected to slicers via **PivotTable** relationships

---

## Pivot Tables Used

| Pivot Table | Source | Purpose |
|-------------|--------|---------|
| `Total Sales` | `orders` | Monthly sales aggregated by coffee type |
| `CountryBarChart` | `orders` | Total sales grouped by country |
| `Top5Customers` | `orders` | Top customers by total spend (Top 5 filter applied) |

---

## How to Use

1. Open the `.xlsx` file in **Microsoft Excel** (2016 or later recommended for XLOOKUP support)
2. Navigate to the **Dashboard** sheet
3. Use the **slicers** on the right to filter by Roast Type, Size, or Loyalty Card
4. All charts update dynamically based on your selections

---

## Requirements

- Microsoft Excel 2016+ (for XLOOKUP and modern PivotTable slicers)
- Excel 365 recommended for full compatibility

---

## Data Source

Raw data Files are derived from Mo chen Channel on youtube


## Author - Mohamed Salah 
   This project is part of my portfolio, showcasing the Excel skills essential for data analyst roles. If you have any questions, feedback, or would like     to collaborate, feel free to get in touch!

