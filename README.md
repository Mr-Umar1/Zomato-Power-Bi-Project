# Zomato-Power-Bi-Project
🍔 End-to-end Zomato Food Delivery Operations Analytics dashboard built in Power BI &amp; Excel. Features Power Query data cleaning, Star Schema modeling, 20+ DAX measures, and a 4-page interactive dashboard analyzing 1,200+ orders across 8 Indian metro cities.
# 🍔 Zomato Food Delivery Operations Analytics (Power BI)

An end-to-end Business Intelligence dashboard built with Microsoft Power BI Desktop and Excel to analyze Zomato's food delivery operations across 8 major Indian metropolitan cities for the period January 2025 to December 2025.

This project demonstrates the complete data analytics workflow:
🧹 Data Cleaning (Power Query) -> 🗂️ Star Schema Data Modeling -> ⚙️ Calculated Columns & DAX Measures -> 📊 4-Page Interactive Dashboard Design -> 💡 Actionable Business Insights.

------------------------------------------------------------------------
📌 PROJECT OVERVIEW
------------------------------------------------------------------------
Role              : Junior Data Analyst / Power BI Developer
Industry          : Food Delivery & E-commerce
Tools Used        : Microsoft Power BI Desktop, Microsoft Excel
Difficulty Level  : Advanced
Dataset Size      : 1,208 Raw Records (1,200 Unique after cleaning)
Time Period       : January 2025 - December 2025
Cities Covered    : Mumbai, Delhi, Bengaluru, Pune, Hyderabad, Chennai, Kolkata, Ahmedabad

------------------------------------------------------------------------
🎯 BUSINESS OBJECTIVE
------------------------------------------------------------------------
Management wants to evaluate overall business performance across 8 Indian metro cities to support data-driven decisions. Key focus areas include:
- Overall revenue, order volume, and growth trends.
- Restaurant sales performance and top-performing food categories.
- Delivery efficiency, partner performance, and delayed deliveries.
- Customer satisfaction (ratings), repeat order behavior, and order cancellations.

------------------------------------------------------------------------
📂 DATASET OVERVIEW (Zomato_Food_Delivery_Orders.xlsx)
------------------------------------------------------------------------
The companion Excel workbook contains three sheets: Zomato_Orders (raw data), Summary_Overview (live Excel KPIs & charts), and Data_Dictionary.

Columns:
- Order_ID         : Text     | Unique Zomato order identifier (8 duplicates for cleaning).
- Order_Date       : Date     | Order placement date (Jan 2025 - Dec 2025).
- Customer_ID      : Text     | Unique customer ID (CUST-1001 to CUST-1450; 5 blanks).
- Restaurant_Name  : Text     | Partner restaurant name across 8 metro cities.
- Food_Category    : Text     | Cuisine category (Biryani, North Indian, Pizza, South Indian, etc.).
- City             : Text     | Delivery city (6 lowercase entries for standardization).
- Order_Amount     : Currency | Total order value in INR.
- Delivery_Partner : Text     | Delivery executive name (35 unique partners).
- Order_Status     : Text     | Delivered / Cancelled / Pending.
- Order_Time       : Time     | Order placement time (HH:MM).
- Delivery_Time    : Time     | Delivery completion time (blank for Cancelled/Pending).
- Distance_KM      : Decimal  | Delivery distance between restaurant and customer (KM).
- Rating           : Integer  | Customer rating 1-5 (blank for Cancelled/Pending).
- Payment_Mode     : Text     | UPI / Cash / Card / Wallet.

------------------------------------------------------------------------
🧹 STEP 1: DATA CLEANING (POWER QUERY)
------------------------------------------------------------------------
- Imported the Zomato_Orders sheet into Power BI Power Query Editor.
- Removed 8 duplicate Order_ID records (1,208 -> 1,200 unique orders).
- Handled 5 blank Customer_ID values (replaced with 'Guest' / filtered appropriately).
- Standardized the City column using 'Capitalize Each Word' to fix 6 lowercase entries.
- Assigned correct data types: Order_Date (Date), Order_Time & Delivery_Time (Time), Order_Amount (Currency/Decimal), Distance_KM (Decimal), Rating (Whole Number).
- Validated that Order_Amount and Distance_KM contain no zero or negative values.
- Verified customer ratings are strictly between 1 and 5.
- Confirmed Cancelled and Pending orders have blank Delivery_Time and Rating values so averages remain accurate.

------------------------------------------------------------------------
🗂️ STEP 2: DATA MODELING (STAR SCHEMA)
------------------------------------------------------------------------
Structured the Power BI Model View using a clean Star Schema with one-to-many (1:*) single-direction relationships:

- Fact_Orders          (Fact)      : Cleaned transactional data and foreign keys.
- Dim_Date             (Dimension) : Dedicated Date table created via CALENDARAUTO() / CALENDAR().
- Dim_Customer         (Dimension) : Distinct list of Customer_ID values.
- Dim_Restaurant       (Dimension) : Distinct Restaurant_Name and primary category.
- Dim_City             (Dimension) : Distinct Indian metro city names.
- Dim_Delivery_Partner (Dimension) : Distinct Delivery_Partner names.

------------------------------------------------------------------------
⚙️ STEP 3: CALCULATED COLUMNS & CORE DAX MEASURES
------------------------------------------------------------------------
Calculated Columns:
- Delivery Duration (Mins) : IF(Order_Status = "Delivered", DATEDIFF(Order_Time, Delivery_Time, MINUTE), BLANK())
- Order Value Category     : Below Rs. 300 (Low) | Rs. 300-700 (Medium) | Rs. 701-1,200 (High) | Above Rs. 1,200 (Premium)
- Delivery Distance Cat.   : Below 3 KM (Short) | 3-7 KM (Medium) | Above 7 KM (Long)
- Order Time Category      : 7 AM-11 AM (Breakfast) | 11 AM-4 PM (Lunch) | 4 PM-7 PM (Evening) | 7 PM-11 PM (Dinner)
- Delivery Performance     : Below 25 Mins (Fast) | 25-40 Mins (Normal) | Above 40 Mins (Delayed)

Core 20 DAX Measures:
1.  Total Orders              = COUNTROWS(Fact_Orders)
2.  Total Revenue             = SUM(Fact_Orders[Order_Amount])
3.  Delivered Orders          = CALCULATE([Total Orders], Fact_Orders[Order_Status] = "Delivered")
4.  Cancelled Orders          = CALCULATE([Total Orders], Fact_Orders[Order_Status] = "Cancelled")
5.  Pending Orders            = CALCULATE([Total Orders], Fact_Orders[Order_Status] = "Pending")
6.  Total Customers           = DISTINCTCOUNT(Fact_Orders[Customer_ID])
7.  Total Restaurants         = DISTINCTCOUNT(Fact_Orders[Restaurant_Name])
8.  Average Order Value       = DIVIDE([Total Revenue], [Total Orders], 0)
9.  Average Rating            = AVERAGE(Fact_Orders[Rating])
10. Cancellation Rate         = DIVIDE([Cancelled Orders], [Total Orders], 0)
11. Delivery Success Rate     = DIVIDE([Delivered Orders], [Total Orders], 0)
12. Average Delivery Time     = AVERAGE(Fact_Orders[Delivery_Duration])
13. Maximum Order Amount      = MAX(Fact_Orders[Order_Amount])
14. Minimum Order Amount      = MIN(Fact_Orders[Order_Amount])
15. Total Delivery Distance   = SUM(Fact_Orders[Distance_KM])
16. Average Delivery Distance = AVERAGE(Fact_Orders[Distance_KM])
17. High Value Orders         = CALCULATE([Total Orders], Fact_Orders[Order_Amount] > 700)
18. Active Delivery Partners  = DISTINCTCOUNT(Fact_Orders[Delivery_Partner])
19. High Rated Orders         = CALCULATE([Total Orders], Fact_Orders[Rating] >= 4)
20. Delayed Deliveries        = CALCULATE([Delivered Orders], Fact_Orders[Delivery_Performance] = "Delayed")

Advanced DAX Challenges Implemented:
- Month-over-Month (MoM) Revenue Growth, Previous Month Revenue, YTD Revenue, Running Total of Monthly Revenue, Top 5 Restaurants using RANKX, Repeat Customer %, Revenue Contribution % by City, Average Delivery Time by Partner, and Cancellation Rate by Restaurant.

------------------------------------------------------------------------
📊 STEP 4: 4-PAGE INTERACTIVE DASHBOARD DESIGN
------------------------------------------------------------------------
Page 01 - Executive Overview
  KPI Cards (Total Orders, Total Revenue, Average Order Value, Average Rating), Monthly Revenue Trend (Line Chart), Order Status Breakdown (Donut Chart), City-wise Orders (Bar Chart), and Food Category Sales (Column Chart).

Page 02 - Restaurant Performance
  Top 10 Restaurants by Revenue, Restaurant-wise Orders, Category-wise Revenue, Average Restaurant Order Value, Restaurant Rating Comparison, and RANKX Performance Ranking Table.

Page 03 - Delivery Operations
  Average Delivery Time, Delayed Deliveries, Delivery Partner Performance, City-wise Delivery Time, Distance vs Delivery Duration (Scatter Plot), Delivery Performance Category, and Hour-wise Order Volume.

Page 04 - Customer & Order Analysis
  Total vs Repeat Customers, Average Rating, Cancellation Rate, Payment Mode Analysis (UPI/Card/Cash/Wallet), Order Value Category Breakdown, Customer Rating Distribution, and Order Details Table.

Additional Features:
  Interactive Slicers (Date, City, Restaurant, Food Category, Payment Mode, Delivery Partner), Page Navigation Buttons, Bookmarks, Dynamic Chart Titles, Conditional Formatting, Drill-through Pages (Restaurant & Customer), Decomposition Tree, and Key Influencers Visual.

------------------------------------------------------------------------
🔍 KEY BUSINESS QUESTIONS ANSWERED
------------------------------------------------------------------------
1. Which city generates the highest revenue and which receives the maximum orders?
2. Which food category generates the highest sales?
3. Which delivery partner has the lowest average delivery time?
4. What percentage of orders are cancelled, and which restaurants have ratings below 3?
5. Which time slot receives the maximum orders and which payment mode is most popular?
6. Does delivery distance affect delivery time, and which city needs performance improvement?
7. What percentage of customers place repeat orders, and what are your key recommendations to management?

------------------------------------------------------------------------
📁 REPOSITORY STRUCTURE
------------------------------------------------------------------------
- Zomato_Food_Delivery_Operations_Analytics.pbix   (Completed Power BI Dashboard)
- Zomato_Food_Delivery_Orders.xlsx                 (Cleaned Dataset & Dictionary)
- screenshots/                                     (Dashboard Page Screenshots)
- Business_Insights_Presentation.pdf               (Minimum 10 Business Insights)
- README.md                                        (Project Documentation)

------------------------------------------------------------------------
🚀 HOW TO USE
------------------------------------------------------------------------
1. Clone or download this repository.
2. Open Zomato_Food_Delivery_Operations_Analytics.pbix in Microsoft Power BI Desktop.
3. Update the Excel data source path in Transform Data -> Data source settings to your local Zomato_Food_Delivery_Orders.xlsx file.
4. Click Refresh to load the data and explore the dashboard.

------------------------------------------------------------------------
👤 AUTHOR
------------------------------------------------------------------------
Name     : [Shaikh Umar Shaikh Rafique]
LinkedIn : [www.linkedin.com/in/shaikh-umar-rafique-859810400]
```[Jalgaon]
