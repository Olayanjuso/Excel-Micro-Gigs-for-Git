# 🛒 E-Commerce Inventory & Pricing Markup Automation Pipeline

![Excel](https://img.shields.io/badge/Excel-Power_Query-217346?style=flat&logo=microsoft-excel&logoColor=white)
![ETL](https://img.shields.io/badge/ETL-Power_Query_M-blue?style=flat)
![Shopify](https://img.shields.io/badge/Ready_For-Shopify_%7C_WooCommerce-96bf48?style=flat)


An end-to-end **Excel Power Query ETL pipeline** that ingests raw wholesale dropshipping feeds (`1,000+` SKUs), filters out zero-inventory items, applies tiered retail markups with `.99` psychological charm pricing, and outputs a schema-validated `.csv` ready for direct upload into **Shopify** or **WooCommerce**.

🎥 **[Watch the 2-Minute Video Walkthrough on YouTube](https://youtu.be/QwWMuN45zA0)**

---

## 📌 1. Client Requirements & Business Specifications

### The Client Brief
A fast-growing e-commerce store owner receives weekly wholesale catalog feeds containing unformatted product titles, mixed stock statuses (`"OUT OF STOCK"` vs. numeric counts), and wholesale cost prices. Uploading the raw feed directly causes overselling, zero-margin listings, and storefront CSV schema errors.

![Client Brief](Images/01-client_brief.png)

### Tiered Markup & Psychological `.99` Pricing Rules
Every valid in-stock SKU must pass through a 4-tier wholesale margin engine, strip cents down to whole dollars (`RoundingMode.Down`), and append `.99` consumer charm pricing.

![Tiered Margin Calculation Rules](Images/1.1-margin%20calc.png)

### Target Storefront Schema Mapping
The output table must match the exact 5-column storefront import specification (`Handle`, `Title`, `Variant Price`, `Variant SKU`, `Track Inventory`), with lowercase `prod-` URL handles and literal lowercase `true` inventory tracking flags.

![Target Column Header Mapping](Images/1.2-target_column_header.png)

---

## ⚙️ 2. Automated ETL Pipeline & Visual Walkthrough

### Step 1: Raw Wholesale Vendor Feed (`Messy_Vendor_Stock_Feed_1000`)
Unprocessed 1,000-row vendor feed showing leading whitespace in titles, `"OUT OF STOCK"` text strings, zero-inventory rows, and raw wholesale costs.

![Raw Vendor Data](Images/02-raw_data.png)

### Step 2: Power Query Transformation Engine (M Language)
Fully automated Power Query workflow that trims text, converts `"OUT OF STOCK"` to `0`, filters out zero-stock SKUs, computes tiered `.99` retail prices, generates `prod-` handles, and locks the 5-column schema.

![Power Query Cleaning Steps](Images/03-power_query_cleaning.png)

### Step 3: Cleaned Storefront Output Table (`Final_Store_Upload`)
Refreshed Excel output tab showing clean `prod-vn-sku-*` handles, trimmed titles, `.99` retail prices, and out-of-stock rows completely removed.

![Cleaned Data for Upload](Images/04-cleaned_data_for_upload.png)

### Step 4: Upload-Ready UTF-8 CSV (`Final_Store_Upload.csv`)
Verified raw `.csv` file inspected in Notepad, confirming exact comma delimiters, `.99` pricing, and literal lowercase `true` values ready for instant Shopify/WooCommerce import.

![Final Store Upload CSV](Images/05-final_store_upload.png)

---

## 💻 3. Power Query M Script

```powerquery
let
    Source = Excel.CurrentWorkbook(){[Name="Stock_Feed"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Vendor_SKU", type text}, {"Item_Title_Raw", type text}, {"Stock_Count_Raw", type any}, {"Wholesale_Cost", type number}}),
    #"Trimmed Text" = Table.TransformColumns(#"Changed Type",{{"Vendor_SKU", Text.Trim, type text}, {"Item_Title_Raw", Text.Trim, type text}}),
    #"Replaced Value" = Table.ReplaceValue(#"Trimmed Text","OUT OF STOCK",0,Replacer.ReplaceValue,{"Stock_Count_Raw"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Replaced Value",{{"Stock_Count_Raw", Int64.Type}}),
    #"Filtered Rows" = Table.SelectRows(#"Changed Type1", each [Stock_Count_Raw] > 0),
    #"Added Retail Price" = Table.AddColumn(#"Filtered Rows", "Variant Price", each 
        if [Wholesale_Cost] <= 10 then Number.Round([Wholesale_Cost] * 2, 0, RoundingMode.Down) + 0.99
        else if [Wholesale_Cost] <= 50 then Number.Round([Wholesale_Cost] * 1.5, 0, RoundingMode.Down) + 0.99
        else if [Wholesale_Cost] <= 200 then Number.Round([Wholesale_Cost] * 1.3, 0, RoundingMode.Down) + 0.99
        else Number.Round([Wholesale_Cost] * 1.2, 0, RoundingMode.Down) + 0.99, Currency.Type),
    #"Added Handle" = Table.AddColumn(#"Added Retail Price", "Handle", each "prod-" & Text.Lower([Vendor_SKU]), type text),
    #"Added Track Inventory" = Table.AddColumn(#"Added Handle", "Track Inventory", each "true", type text),
    #"Renamed Columns" = Table.RenameColumns(#"Added Track Inventory",{{"Item_Title_Raw", "Title"}, {"Vendor_SKU", "Variant SKU"}}),
    #"Final Schema" = Table.SelectColumns(#"Renamed Columns",{"Handle", "Title", "Variant Price", "Variant SKU", "Track Inventory"})
in
    #"Final Schema"
```




