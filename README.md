# Assignment 1: Data Exploration Using Excel

## Project Overview

This project focuses on exploring a product dataset using Microsoft Excel. It demonstrates the application of essential Excel functions to calculate summary statistics, perform conditional analysis, categorize product prices, and extract information from text fields.

The objective is to examine product-related data, perform formula-based calculations, and derive meaningful insights from the dataset.

## Objectives

- Calculate the total and average product prices.
- Count the number of products.
- Identify the minimum and maximum product prices.
- Categorize products based on their prices.
- Calculate the total price of products in the Electronics category.
- Count products with prices below $100.
- Extract information from Product IDs using text functions.

## Dataset Description

The dataset contains product-related information, including:

- Product ID
- Product Name
- Brand Name
- Price
- Quantity
- Category

Additional columns are created using Excel logical and text functions to categorize prices and extract specific information from Product IDs.

## Excel Functions Used

| Function | Purpose |
|---|---|
| `SUM` | Calculates the total of product prices |
| `COUNTA` | Counts the number of product names |
| `AVERAGE` | Calculates the average product price |
| `MIN` | Finds the minimum product price |
| `MAX` | Finds the maximum product price |
| `IF` | Categorizes products based on price |
| `SUMIF` | Calculates the total price for Electronics products |
| `COUNTIF` | Counts products priced below $100 |
| `LEFT` | Extracts the first two characters of Product ID |
| `RIGHT` | Extracts the last two characters of Product ID |
| `MID` | Extracts the month from Product ID |

## Key Results

| Analysis | Result |
|---|---:|
| Total Product Price | $10,100 |
| Number of Products | 34 |
| Average Product Price | $297.06 |
| Minimum Product Price | $30 |
| Maximum Product Price | $1,000 |
| Total Price – Electronics | $8,050 |
| Products Priced Below $100 | 11 |

## Formulas Practised

### 1. Total Product Price

Calculates the sum of all product prices.

```excel
=SUM(D2:D35)
```

### 2. Number of Products

Counts the non-empty product names.

```excel
=COUNTA(B2:B35)
```

### 3. Average Product Price

Calculates the average price of all products.

```excel
=AVERAGE(D2:D35)
```

### 4. Minimum Price

Identifies the lowest product price.

```excel
=MIN(D2:D35)
```

### 5. Maximum Price

Identifies the highest product price.

```excel
=MAX(D2:D35)
```

### 6. Price Range Classification

Categorizes products as High Price or Standard Price based on a $500 threshold.

```excel
=IF(D2>=500,"High Price","Standard Price")
```

### 7. Total Price for Electronics

Calculates the total price of products belonging to the Electronics category.

```excel
=SUMIF(F2:F35,"Electronics",D2:D35)
```

### 8. Count of Products Below $100

Counts products with a price less than $100.

```excel
=COUNTIF(D2:D35,"<100")
```

### 9. Extract Day

Extracts the first two characters from the Product ID.

```excel
=LEFT(A2,2)
```

### 10. Extract Country Code

Extracts the last two characters from the Product ID.

```excel
=RIGHT(A2,2)
```

### 11. Extract Month

Extracts the month from the fourth to sixth characters of the Product ID.

```excel
=MID(A2,4,3)
```

## Key Observations

- The dataset contains 34 product records.
- The average product price is $297.06.
- The highest product price is $1,000, while the lowest is $30.
- Electronics products have a combined price total of $8,050.
- 11 products have prices below $100.

## Tools & Technologies

- **Microsoft Excel** – Formula-based calculations and data exploration.
- **GitHub** – Project documentation and version control.

## Project Structure

```text
excel-data-exploration-analysis/
│
├── excel-data-exploration-analysis.xlsx
│
└── README.md
```

## Scope of Analysis

This project focuses on fundamental data exploration using Excel formulas, including descriptive calculations, conditional analysis, and text extraction.

Data cleaning, advanced statistical analysis, and data visualization are not included in the current scope.

---

**Assignment:** 1 – Data Exploration  
**Category:** Data Analytics  
**Tool:** Microsoft Excel  
**Status:** Completed
