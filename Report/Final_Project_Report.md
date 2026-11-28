# Statistical Analysis of Superstore Sales, Profitability, and Customer Patterns Using R

**Course:** Statistics Essentials for AI & Data Science using R  
**Dataset:** Superstore Dataset (`Orders` & `Returns` sheets)  
**Tools Employed:** R, RStudio, `readxl`, `dplyr`, `ggplot2`, `lubridate`, `scales`  
**Level:** Undergraduate / Graduate Applied Statistics Project  

---

## 1. Introduction
Modern retail and e-commerce enterprises generate voluminous transactional records across multiple regional geographies, product segments, and consumer categories. In business analytics and data science, raw figures alone do not convey meaningful intelligence without the rigorous application of statistical principles.

This project investigates the transactional performance of a global retail superstore across 2019 and 2020. Rather than simply summarizing aggregates, this analysis employs foundational statistical concepts—including measures of central tendency, dispersion, probability distribution skewness, bivariate correlation, and ordinary least squares (OLS) regression—to uncover the structural drivers of revenue, profitability, and operational risks.

---

## 2. Problem Statement and Objectives
### Problem Statement
A common pitfall in retail operations is chasing gross revenue (sales volume) under the erroneous assumption that higher sales automatically translate to proportional profitability. Retail chains face asymmetrical margins, loss-making categories, geographic discrepancies, and transactional anomalies that erode net bottom-line performance.

### Project Objectives
1. **Data Ingestion and Integrity Auditing:** Clean, validate, and verify the structural consistency of the transactional orders and return logs.
2. **Descriptive Statistical Profiling:** Calculate and interpret parametric and non-parametric summary statistics (mean, median, variance, standard deviation, range, IQR) for core continuous metrics (`Sales`, `Profit`, `Quantity`).
3. **Distributional and Skewness Assessment:** Evaluate whether sales and profit adhere to normal distributions or exhibit positive/negative skewness caused by extreme commercial transactions.
4. **Grouped Comparative Analysis:** Statistically compare revenue, profit margin, and order quantity across Product Categories, Geographic Regions, and Customer Segments.
5. **Temporal Trend Analysis:** Examine monthly seasonal variations across 2019 and 2020 to detect cyclical purchasing patterns.
6. **Correlation & Regression Modeling:** Quantify the linear dependence between sales and profit using Pearson's correlation coefficient (\(r\)) and estimate expected profit increments via simple linear regression.
7. **Relational Data Integrity Audit:** Empirically evaluate whether the `Returns` worksheet can be matched to the `Orders` worksheet.

---

## 3. Dataset Description
The analysis utilizes an Excel workbook comprising two primary worksheets:
- **Orders Worksheet:** Contains 5,899 transactional line-item records across 19 feature attributes spanning January 2, 2019 to December 30, 2020.
  - *Identifies:* `Row_ID`, `Order ID`, `Customer ID`, `Product ID`
  - *Dates:* `Order Date`, `Ship Date`
  - *Categorical Dimensions:* `Ship Mode`, `Segment`, `Country`, `City`, `State`, `Region`, `Category`, `Sub-Category`, `Product Name`
  - *Continuous Numerical Metrics:* `Sales`, `Quantity`, `Profit`
- **Returns Worksheet:** Contains 800 rows across 2 columns (`Returned`, `Order ID`), with 296 unique Order IDs.

---

## 4. Tools and Packages Used
The statistical computational pipeline was constructed using **R (version 4.6.2)** within the **RStudio** integrated development environment. The following specialized packages were employed:
- `readxl`: High-performance extraction of tabular data from multi-sheet Excel workbooks.
- `dplyr`: Execution of relational data manipulations, mutations, and grouped aggregation pipelines.
- `ggplot2`: Construction of publication-quality statistical visualizations following the Grammar of Graphics.
- `lubridate`: Robust parsing and manipulation of ISO date-time structures.
- `scales`: Contextual scaling, currency formatting, and percentage formatting for chart axes.

---

## 5. Data Importing and Cleaning
### Initial Anomalies & Rectifications
1. **Header Normalization:** The first column in the raw Orders sheet had an abnormal corrupted header (`Row ID+O6G3A1:R6`). This was programmatically standardized to `Row_ID`.
2. **Type Casting:** `Order Date` and `Ship Date` were coerced into native `Date` format; `Sales`, `Profit`, and `Quantity` were explicitly cast as double-precision floating-point numbers.
3. **Missing Value Audit:** An automated check using `colSums(is.na(orders))` revealed **0 missing cells** across all 19 attributes.
4. **Deduplication Check:** A check for identical duplicate rows returned **0 duplicate records** in `Orders`. In `Returns`, 504 redundant repeated status rows were noted.
5. **Feature Engineering:** Derived variables `Order_Year`, `Order_Month`, and `Year_Month` were engineered to support time-series decomposition.

---

## 6. Descriptive Statistical Analysis

| Metric | Sales (USD) | Profit (USD) | Quantity |
| :--- | :--- | :--- | :--- |
| **Mean** | $227.57 | $29.71 | 3.78 |
| **Median** | $53.42 | $8.50 | 3.00 |
| **Standard Deviation (SD)** | $622.99 | $259.63 | 2.21 |
| **Variance** | 388,111.41 | 67,409.22 | 4.90 |
| **Minimum** | $0.44 | -$6,599.98 | 1.00 |
| **Maximum** | $17,499.95 | $8,399.98 | 14.00 |
| **Range** | $17,499.51 | $14,999.95 | 13.00 |
| **Interquartile Range (IQR)** | $188.57 | $26.82 | 3.00 |

### Statistical Interpretations:
1. **Severe Positive Skewness:** For `Sales`, the arithmetic mean ($227.57) exceeds the median ($53.42) by more than 400%. This enormous positive skew demonstrates that the typical retail transaction is relatively modest (~$53), but a small right-tail subset of massive commercial orders inflates the mean.
2. **Profit Volatility and Extreme Losses:** While the median profit is a modest $8.50, the standard deviation is a massive $259.63. Crucially, the minimum profit is -$6,599.98, showing that certain individual transactions incur catastrophic losses.
3. **Quantity Homogeneity:** Unlike sales and profit, order quantity is tightly clustered between 1 and 5 items, with an average of 3.78 units and a median of 3.00 units.

---

## 7. Category, Region, and Segment Analysis

### 1. Product Category Performance
| Category | Total Sales (USD) | Total Profit (USD) | Units Sold | Profit Margin (%) |
| :--- | :--- | :--- | :--- | :--- |
| **Technology** | $498,095.42 | $90,458.12 | 4,061 | **18.16%** |
| **Office Supplies** | $430,037.23 | $74,797.71 | 13,622 | **17.39%** |
| **Furniture** | $414,289.44 | $9,977.87 | 4,630 | **2.41%** |

*Insight:* Although `Furniture` represents almost a third of total sales revenue ($414K), its profit conversion is abysmal (2.41% profit margin). Conversely, `Technology` and `Office Supplies` generate healthy margins exceeding 17%.

### 2. Geographic Regional Performance
| Region | Total Sales (USD) | Total Profit (USD) | Profit Margin (%) |
| :--- | :--- | :--- | :--- |
| **West** | $437,609.11 | $67,860.94 | **15.51%** |
| **East** | $393,768.79 | $53,372.49 | **13.55%** |
| **Central** | $294,528.32 | $27,450.48 | **9.32%** |
| **South** | $216,515.87 | $26,552.33 | **12.26%** |

*Insight:* The `West` region leads the business in both top-line revenue ($437.6K) and overall profitability ($67.9K). The `Central` region lags significantly in profit margin (9.32%), driven by severe discounting in furniture sub-categories.

### 3. Customer Segment Share
| Segment | Total Sales (USD) | Total Profit (USD) | Sales Share (%) |
| :--- | :--- | :--- | :--- |
| **Consumer** | $628,768.99 | $81,339.46 | **46.84%** |
| **Corporate** | $448,953.94 | $57,778.01 | **33.44%** |
| **Home Office** | $264,699.16 | $36,118.27 | **19.72%** |

*Insight:* Individual retail consumers account for almost half of all transactions and revenue, followed by the corporate accounts. Profit margins remain consistent across all three segments (~12.8% to 13.6%).

---

## 8. Graphical Visualization and Interpretations

1. **Total Sales by Product Category (Bar Chart - `01_sales_by_category.png`):** Demonstrates that Technology is the primary sales contributor, closely followed by Office Supplies and Furniture.
2. **Sales Share by Customer Segment (Donut Chart - `02_sales_by_segment.png`):** Clearly depicts the 46.8% market share held by the Consumer segment.
3. **Monthly Sales Trend (Line Chart - `03_monthly_sales_trend.png`):** Highlights dramatic seasonal cyclicality. Sales hit marked troughs during January-February and experience exponential peaks during September, November, and December (holiday shopping surges).
4. **Distribution of Sales (Histogram - `04_sales_histogram.png`):** Features the distinct right-tail skewness of retail purchases, with the red dashed mean line positioned noticeably to the right of the solid green median line.
5. **Profit Distribution Across Categories (Box Plot - `05_profit_boxplot.png`):** Illustrates the concentration of the Interquartile Range (IQR) near zero, with long negative outlier tails in the Furniture category representing deeply discounted, loss-making orders.
6. **Sales vs. Profit Relationship (Scatter Plot - `06_sales_vs_profit.png`):** Displays a positive linear trend, accompanied by wide heteroscedastic dispersion at higher sales values.
7. **Profit by Region and Category (Dodged Bar Chart - `07_profit_by_region_category.png`):** Reveals that Furniture in the Central region produces negligible or negative profit, explaining the regional margin deficit.

---

## 9. Correlation Analysis
Pearson's product-moment correlation coefficient (\(r\)) measures the linear association between continuous metrics:

| Variable | Sales | Profit | Quantity |
| :--- | :--- | :--- | :--- |
| **Sales** | 1.0000 | **0.5858** | 0.1915 |
| **Profit** | **0.5858** | 1.0000 | 0.0748 |
| **Quantity** | 0.1915 | 0.0748 | 1.0000 |

### Statistical Interpretations:
- **Sales and Profit (\(r = 0.5858\)):** Exhibits a moderate to strong positive linear correlation. While higher sales volume generally drives increased profits, the correlation is not 1.0 because substantial negative profit transactions suppress the relationship.
- **Sales and Quantity (\(r = 0.1915\)):** Demonstrates a weak positive association. Bulk orders with high item quantities do not necessarily equate to expensive high-ticket sales.
- **Profit and Quantity (\(r = 0.0748\)):** Essentially negligible correlation (\(r \approx 0\)). Selling larger unit quantities provides no statistical guarantee of higher profitability.

---

## 10. Simple Linear Regression Model
To model the functional dependency of Profit on Sales, an Ordinary Least Squares (OLS) bivariate regression was estimated:

$$\text{Profit}_i = \beta_0 + \beta_1 \cdot \text{Sales}_i + \epsilon_i$$

### Regression Results:
- **Intercept (\(\hat{\beta}_0\)):** -$25.86 (\(t = -8.86\), \(p < 0.001\))
- **Slope (\(\hat{\beta}_1\)):** +0.2442 (\(t = 55.51\), \(p < 0.001\))
- **Coefficient of Determination (\(R^2\)):** 0.3432 (\(\text{Adjusted } R^2 = 0.3431\))
- **Model F-statistic:** 3,081 on 1 and 5,897 DF (\(p < 2.2 \times 10^{-16}\))

### Interpretation:
1. For every additional **$100 in Sales**, the model expects an average **Profit increase of $24.42**.
2. The negative intercept (-$25.86) reflects baseline overhead/transaction costs before sales volume covers operational expenses.
3. The \(R^2\) of 0.3432 signifies that approximately **34.32% of the total variance in Profit** is explained by Sales alone. The remaining ~65.7% of variation is governed by discounting, shipping costs, and sub-category cost structures.

---

## 11. Critical Data-Quality Audit: The Returns Worksheet
A critical analytical finding in this investigation concerns the `Returns` worksheet:
- Unique Order IDs in `Orders`: **3,002** (dates: 2019–2020)
- Unique Order IDs in `Returns`: **296** (dates: 2015)
- **Intersecting Order IDs:** **0 matching IDs**

### Methodological Limitation:
Calculating a return rate by taking \(\frac{296}{3002} = 9.86\%\) is **statistically invalid and misleading**, as the returns data belongs to an entirely disjoint historical timeframe (2015) rather than the 2019–2020 transactional cohort. This project documents this mismatch as an empirical data-quality audit finding.

---

## 12. Strategic Business Recommendations
1. **Re-evaluate Furniture Pricing & Freight:** Furniture's 2.41% profit margin indicates severe structural inefficiency. The company should audit shipping subsidies, bulk freight, and supplier agreements for heavy tables and chairs.
2. **Capitalize on Technology & Office Supplies:** With ~18% margins, targeted promotional campaigns should prioritize corporate technology bundles and recurring office supply subscriptions.
3. **Regional Intervention in the Central Region:** Address profitability leaks in Central operations through stricter discount caps and regional logistics optimization.
4. **Prepare for Q4 Seasonal Volatility:** Retail demand peaks heavily in September, November, and December. Inventory staging and temporary logistics capacity must be coordinated well ahead of August.

---

## 13. Conclusion
This project successfully applied rigorous statistical methodologies in R to evaluate retail performance. Through exploratory data analysis, parametric and non-parametric descriptive statistics, grouped comparative analytics, and linear modeling, critical business insights were uncovered that standard reporting would obscure. The analysis underscored that sales volume must never be treated as an uncritical proxy for profit, and demonstrated the essential role of statistical integrity auditing in real-world data science.

---

## 14. References
1. Wickham, H., & Grolemund, G. (2017). *R for Data Science: Import, Tidy, Transform, Visualize, and Model Data*. O'Reilly Media.
2. Grolemund, G. (2014). *Hands-On Programming with R*. O'Reilly Media.
3. R Core Team (2026). *R: A Language and Environment for Statistical Computing*. R Foundation for Statistical Computing, Vienna, Austria.
4. Posit Software, PBC. (2026). *RStudio: Integrated Development Environment for R*. Boston, MA.
