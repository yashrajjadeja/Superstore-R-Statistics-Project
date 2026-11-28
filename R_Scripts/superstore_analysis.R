# Statistical Analysis of Superstore Dataset
# Tool: R (RGui / R 4.6.2)

# 1. Load Required Libraries
library(readxl)
library(dplyr)
library(ggplot2)
library(lubridate)
library(scales)

# Ensure working directory is at project root
if (!file.exists("Data/Superstore Dataset.xlsx") && file.exists("../Data/Superstore Dataset.xlsx")) {
  setwd("..")
}

# Ensure output folders exist
if (!dir.exists("Graphs")) dir.create("Graphs")
if (!dir.exists("Report")) dir.create("Report")

# 2. Import Data
orders  <- read_excel("Data/Superstore Dataset.xlsx", sheet = "Orders")
returns <- read_excel("Data/Superstore Dataset.xlsx", sheet = "Returns")

# 3. Clean & Preprocess Data
names(orders)[1]  <- "Row_ID"
orders$Order_Date <- as.Date(orders$`Order Date`)
orders$Ship_Date  <- as.Date(orders$`Ship Date`)
orders$Sales      <- as.numeric(orders$Sales)
orders$Profit     <- as.numeric(orders$Profit)
orders$Quantity   <- as.numeric(orders$Quantity)
orders$Year_Month <- floor_date(orders$Order_Date, unit = "month")

# 4. Descriptive Statistics
calc_stats <- function(x) {
  c(
    Mean     = round(mean(x, na.rm = TRUE), 2),
    Median   = round(median(x, na.rm = TRUE), 2),
    Std_Dev  = round(sd(x, na.rm = TRUE), 2),
    Variance = round(var(x, na.rm = TRUE), 2),
    Min      = round(min(x, na.rm = TRUE), 2),
    Max      = round(max(x, na.rm = TRUE), 2),
    Range    = round(diff(range(x, na.rm = TRUE)), 2),
    IQR      = round(IQR(x, na.rm = TRUE), 2)
  )
}

stats_summary <- data.frame(
  Metric   = c("Mean", "Median", "Std_Dev", "Variance", "Min", "Max", "Range", "IQR"),
  Sales    = calc_stats(orders$Sales),
  Profit   = calc_stats(orders$Profit),
  Quantity = calc_stats(orders$Quantity),
  row.names = NULL
)
print(stats_summary)
write.csv(stats_summary, "Report/descriptive_statistics.csv", row.names = FALSE)

# 5. Grouped Summaries
# Category Summary
category_summary <- orders %>%
  group_by(Category) %>%
  summarise(
    Total_Sales   = round(sum(Sales, na.rm = TRUE), 2),
    Total_Profit  = round(sum(Profit, na.rm = TRUE), 2),
    Total_Units   = sum(Quantity, na.rm = TRUE),
    Profit_Margin = round((Total_Profit / Total_Sales) * 100, 2)
  )
print(category_summary)
write.csv(category_summary, "Report/category_summary.csv", row.names = FALSE)

# Region Summary
region_summary <- orders %>%
  group_by(Region) %>%
  summarise(
    Total_Sales   = round(sum(Sales, na.rm = TRUE), 2),
    Total_Profit  = round(sum(Profit, na.rm = TRUE), 2),
    Profit_Margin = round((Total_Profit / Total_Sales) * 100, 2)
  )
print(region_summary)
write.csv(region_summary, "Report/region_summary.csv", row.names = FALSE)

# Segment Summary
segment_summary <- orders %>%
  group_by(Segment) %>%
  summarise(
    Total_Sales  = round(sum(Sales, na.rm = TRUE), 2),
    Total_Profit = round(sum(Profit, na.rm = TRUE), 2)
  ) %>%
  mutate(
    Sales_Share_Pct = round((Total_Sales / sum(Total_Sales)) * 100, 1)
  )
print(segment_summary)
write.csv(segment_summary, "Report/segment_summary.csv", row.names = FALSE)

# 6. Visualizations (Graphs)

# Graph 1: Sales by Category
p1 <- ggplot(category_summary, aes(x = reorder(Category, -Total_Sales), y = Total_Sales, fill = Category)) +
  geom_col(width = 0.6) +
  geom_text(aes(label = dollar(Total_Sales)), vjust = -0.5, size = 4, fontface = "bold") +
  scale_y_continuous(labels = dollar_format()) +
  scale_fill_manual(values = c("Technology" = "#2ca02c", "Furniture" = "#1f77b4", "Office Supplies" = "#ff7f0e")) +
  labs(
    title = "Total Sales by Product Category",
    x = "Product Category",
    y = "Total Sales ($)"
  ) +
  theme_minimal() +
  theme(legend.position = "none")
if (interactive()) print(p1)
ggsave("Graphs/01_sales_by_category.png", p1, width = 8, height = 5, dpi = 300)

# Graph 2: Sales Share by Customer Segment
p2 <- ggplot(segment_summary, aes(x = "", y = Total_Sales, fill = Segment)) +
  geom_col(width = 1, color = "white", linewidth = 1) +
  coord_polar(theta = "y") +
  geom_text(aes(label = paste0(Segment, "\n", Sales_Share_Pct, "%\n(", dollar(Total_Sales), ")")),
            position = position_stack(vjust = 0.5), size = 4, fontface = "bold", color = "white") +
  scale_fill_manual(values = c("Consumer" = "#1f77b4", "Corporate" = "#ff7f0e", "Home Office" = "#2ca02c")) +
  labs(title = "Sales Share by Customer Segment", x = NULL, y = NULL) +
  theme_void() +
  theme(plot.title = element_text(face = "bold", hjust = 0.5), legend.position = "bottom")
if (interactive()) print(p2)
ggsave("Graphs/02_sales_by_segment.png", p2, width = 7, height = 6, dpi = 300)

# Graph 3: Monthly Sales Trend
monthly_trend <- orders %>%
  group_by(Year_Month) %>%
  summarise(Monthly_Sales = sum(Sales, na.rm = TRUE))

p3 <- ggplot(monthly_trend, aes(x = Year_Month, y = Monthly_Sales)) +
  geom_line(color = "#1f77b4", linewidth = 1.2) +
  geom_point(color = "#d62728", size = 2.5) +
  scale_x_date(date_labels = "%b %Y", date_breaks = "2 months") +
  scale_y_continuous(labels = dollar_format()) +
  labs(
    title = "Monthly Sales Trend (2019 - 2020)",
    x = "Month & Year",
    y = "Monthly Sales ($)"
  ) +
  theme_minimal() +
  theme(axis.text.x = element_text(angle = 45, hjust = 1))
if (interactive()) print(p3)
ggsave("Graphs/03_monthly_sales_trend.png", p3, width = 9, height = 5, dpi = 300)

# Graph 4: Distribution of Sales Values
p4 <- ggplot(orders, aes(x = Sales)) +
  geom_histogram(bins = 30, fill = "#3182bd", color = "white", alpha = 0.85) +
  scale_x_continuous(labels = dollar_format(), limits = c(0, quantile(orders$Sales, 0.98, na.rm = TRUE))) +
  labs(
    title = "Distribution of Sales Values",
    x = "Sales ($)",
    y = "Count"
  ) +
  theme_minimal()
if (interactive()) print(p4)
ggsave("Graphs/04_sales_histogram.png", p4, width = 8, height = 5, dpi = 300)

# Graph 5: Profit Distribution & Outliers
p5 <- ggplot(orders, aes(y = Profit, x = "")) +
  geom_boxplot(fill = "#9ecae1", color = "#08519c", outlier.color = "#de2d26", outlier.alpha = 0.5) +
  scale_y_continuous(labels = dollar_format()) +
  labs(
    title = "Distribution of Profit and Outliers",
    x = "",
    y = "Profit ($)"
  ) +
  theme_minimal()
if (interactive()) print(p5)
ggsave("Graphs/05_profit_boxplot.png", p5, width = 7, height = 5, dpi = 300)

# Graph 6: Sales vs. Profit
p6 <- ggplot(orders, aes(x = Sales, y = Profit)) +
  geom_point(alpha = 0.35, color = "#2b5c8f") +
  geom_smooth(method = "lm", color = "#e41a1c", fill = "#fbb4ae", se = TRUE) +
  scale_x_continuous(labels = dollar_format()) +
  scale_y_continuous(labels = dollar_format()) +
  labs(
    title = "Scatter Plot: Sales vs. Profit",
    x = "Sales ($)",
    y = "Profit ($)"
  ) +
  theme_minimal()
if (interactive()) print(p6)
ggsave("Graphs/06_sales_vs_profit.png", p6, width = 8, height = 5, dpi = 300)

# Graph 7: Profit by Region and Category
profit_region_cat <- orders %>%
  group_by(Region, Category) %>%
  summarise(Total_Profit = sum(Profit, na.rm = TRUE), .groups = "drop")

p7 <- ggplot(profit_region_cat, aes(x = Region, y = Total_Profit, fill = Category)) +
  geom_col(position = "dodge", width = 0.7) +
  scale_y_continuous(labels = dollar_format()) +
  scale_fill_manual(values = c("Furniture" = "#2b5c8f", "Office Supplies" = "#d95f02", "Technology" = "#2ca02c")) +
  labs(
    title = "Total Profit by Region and Category",
    x = "Region",
    y = "Total Profit ($)"
  ) +
  theme_minimal() +
  theme(legend.position = "top")
if (interactive()) print(p7)
ggsave("Graphs/07_profit_by_region_category.png", p7, width = 8, height = 5, dpi = 300)

# 7. Pearson Correlation Analysis
cor_matrix <- round(cor(orders[, c("Sales", "Profit", "Quantity")], use = "complete.obs"), 4)
print(cor_matrix)
write.csv(cor_matrix, "Report/correlation_matrix.csv")

# 8. Simple Linear Regression (Profit ~ Sales)
model <- lm(Profit ~ Sales, data = orders)
print(summary(model))

reg_results <- data.frame(
  Parameter = c("Intercept (Beta 0)", "Slope for Sales (Beta 1)", "R-squared", "p-value"),
  Value     = c(
    round(coef(model)[1], 4),
    round(coef(model)[2], 4),
    round(summary(model)$r.squared, 4),
    format.pval(summary(model)$coefficients[2, 4], digits = 4)
  )
)
write.csv(reg_results, "Report/regression_results.csv", row.names = FALSE)
