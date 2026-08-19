# 📊 Excel Product Dataset Analysis

## 📌 Project Overview

This project analyzes a product dataset using Microsoft Excel.
The assignment focuses on applying Excel functions to calculate, categorize, count, and extract information from the dataset.

## 🎯 Objectives

- Calculate total, average, minimum, and maximum product prices.
- Categorize products based on their price.
- Calculate the total price of products in the Electronics category.
- Count products priced below $100.
- Extract information from Product IDs using text functions.

## 🛠️ Tools Used

- Microsoft Excel
- Excel Functions
- GitHub

## 🧮 Excel Functions Used

Function| Purpose
"SUM"| Calculate total price
"COUNT"| Count products
"AVERAGE"| Calculate average price
"MIN"| Find minimum price
"MAX"| Find maximum price
"IF"| Categorize products by price
"SUMIF"| Calculate Electronics category total
"COUNTIF"| Count products below $100
"LEFT"| Extract first 2 characters
"RIGHT"| Extract last 2 characters
"MID"| Extract characters from Product ID

## 📝 Assignment Solutions

1. Total Price

=SUM(Price_Range)

2. Number of Products

=COUNT(Price_Range)

3. Average Price

=AVERAGE(Price_Range)

4. Minimum Price

=MIN(Price_Range)

5. Maximum Price

=MAX(Price_Range)

6. Price Range Using IF

Create a new column called Price Range.

=IF(Price>=500,"High Price","Standard Price")

7. Total Price of Electronics Products

Using the "SUMIF" function:

=SUMIF(Category_Range,"Electronics",Price_Range)

Explanation:

- "Category_Range" → column containing product categories
- ""Electronics"" → category to match
- "Price_Range" → column containing product prices

8. Count Products Below $100

=COUNTIF(Price_Range,"<100")

9. Extract Day

Extract the first 2 characters from the Product ID:

=LEFT(Product_ID,2)

10. Extract Country Code

Extract the last 2 characters from the Product ID:

=RIGHT(Product_ID,2)

11. Extract Month

Extract the 4th to 6th characters from the Product ID:

=MID(Product_ID,4,3)

## ✅ Assignment Checklist

- [ ] Calculate total price
- [ ] Calculate product count
- [ ] Calculate average price
- [ ] Find minimum price
- [ ] Find maximum price
- [ ] Create Price Range column
- [ ] Calculate Electronics total using "SUMIF"
- [ ] Count products below $100 using "COUNTIF"
- [ ] Extract Day using "LEFT"
- [ ] Extract Country Code using "RIGHT"
- [ ] Extract Month using "MID"

## 📈 Conclusion

This assignment demonstrates the practical use of Excel functions for data analysis, conditional calculations, counting, and text extraction using a product dataset.
