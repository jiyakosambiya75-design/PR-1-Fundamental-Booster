
# 🚀 PR-1 Fundamental Booster

### 📊 Excel Fundamentals | Formula Practice | Data Analysis

## 🌟 Welcome to PR-1 Fundamental Booster!

Welcome to **PR-1 Fundamental Booster**, an Excel-based learning project designed to improve spreadsheet knowledge, logical thinking, formula writing, data handling, and analytical skills.

This workbook provides practical exercises using three different datasets:

- 🎓 **Student_data** – Student marks, grades, averages, and text operations.
- 🛒 **Sales_data** – Sales calculations, discounts, lookups, and summaries.
- 🧑‍💼 **Employee_data** – Employee salaries, departments, joining dates, and lookups.

The main purpose of this project is to understand how Excel formulas work in real-world situations.

Whether you are a beginner or an intermediate Excel learner, this workbook provides opportunities to practise important Excel functions.

---

## 📌 Table of Contents

1. 🌟 Project Overview
2. 🎯 Project Objectives
3. 📁 Project Structure
4. 📊 Workbook Information
5. 🎓 Student Data Worksheet
6. 🛒 Sales Data Worksheet
7. 🧑‍💼 Employee Data Worksheet
8. 🧮 Excel Functions Used
9. 🧠 Formula Explanations
10. 🔍 Lookup Functions
11. 📅 Date Functions
12. 🔤 Text Functions
13. 📈 Data Analysis
14. 🛠️ How to Use This Workbook
15. 💡 Practical Learning Examples
16. ⚙️ Excel Compatibility
17. ⚠️ Common Excel Errors
18. 🧪 Practice Exercises
19. 🎓 Learning Outcomes
20. 🚀 Future Improvements
21. 🏁 Conclusion

---

# 🌟 1. Project Overview

**Project Name:** PR-1 Fundamental Booster

**File Name:** PR-1_Fundamental_Booster.xsl.xlsx

**Project Type:** Microsoft Excel Practice Project

**Category:** Data Analysis and Spreadsheet Fundamentals

**Number of Worksheets:** 3

This workbook focuses on developing practical Excel skills through structured datasets and formula-based exercises.

### 📚 Main Areas Covered

- Basic mathematical calculations.
- Conditional calculations.
- Logical functions.
- Text manipulation.
- Lookup and reference functions.
- Date calculations.
- Salary analysis.
- Sales analysis.
- Student performance analysis.
- Dynamic Excel formulas.

---

# 🎯 2. Project Objectives

The main objectives of this project are:

- Understand Microsoft Excel fundamentals.
- Learn how formulas are structured.
- Practise mathematical functions.
- Understand logical conditions.
- Work with multiple datasets.
- Perform calculations automatically.
- Retrieve information using lookup functions.
- Analyse student performance.
- Calculate sales discounts.
- Analyse employee salaries.
- Work with dates.
- Manipulate text values.
- Understand relative references.
- Understand absolute references.
- Build confidence in Excel.
- Improve problem-solving skills.

### 💡 Why This Project?

Excel is widely used in:

- 🏢 Business operations.
- 🏦 Banking and finance.
- 📊 Data analytics.
- 🛒 Sales management.
- 🎓 Education.
- 🧑‍💼 Human resource management.
- 📦 Inventory management.
- 📈 Reporting and dashboards.

Learning Excel functions helps automate repetitive tasks and improves productivity.

---

# 📁 3. Project Structure

```text
PR-1-Fundamental-Booster/
│
├── PR-1_Fundamental_Booster.xsl.xlsx
│
├── README.md
│
├── Student_data
│   ├── Student Information
│   ├── Subject Marks
│   ├── Total Marks
│   ├── Average Marks
│   ├── Grade Calculation
│   └── Text Functions
│
├── Sales_data
│   ├── Sales Information
│   ├── Discount Calculation
│   ├── Sales Lookup
│   ├── Regional Sales
│   └── Product Analysis
│
└── Employee_data
    ├── Employee Information
    ├── Salary Calculation
    ├── Department Analysis
    ├── Joining Date
    └── Employee Lookup
```

---

# 📊 4. Workbook Information

| Details | Description |
|---|---|
| Project | PR-1 Fundamental Booster |
| Software | Microsoft Excel |
| File Format | XLSX |
| Worksheets | 3 |
| Student Records | 20 |
| Sales Records | 20 |
| Employee Records | 20 |
| Main Data Records | 60 |
| Documentation | README.md |
| Purpose | Excel Learning |

### 📌 Workbook Worksheets

| Worksheet | Main Purpose |
|---|---|
| Student_data | Student performance analysis |
| Sales_data | Sales calculations and analysis |
| Employee_data | Employee and salary analysis |

---

# 🎓 5. Student Data Worksheet

## 📌 Overview

The Student_data worksheet contains student information and subject marks.

It demonstrates how Excel can calculate totals, averages, grades, and other student-related information.

### 📋 Main Columns

| Column | Description |
|---|---|
| Student ID | Unique student identifier |
| Name | Student full name |
| Math | Mathematics marks |
| Science | Science marks |
| English | English marks |
| Enrollment Date | Student enrollment date |
| Total | Total marks |
| Average | Average marks |
| Grade | Grade based on average |
| Math & Science Check | Logical condition |
| First Name | Extracted first name |
| Uppercase Name | Name in uppercase |
| Lowercase Name | Name in lowercase |

## 🧮 Functions Used in Student_data

### 1. SUM()

Adds multiple numerical values.

Example:

```excel
=SUM(C2,D2,E2)
```

Purpose:
- Adds Math marks.
- Adds Science marks.
- Adds English marks.
- Returns total marks.

### 2. Average Calculation

Calculates average marks.

```excel
=G2/3
```

Purpose:
- Takes total marks.
- Divides by three subjects.
- Calculates average marks.

### 3. IF()

Checks a condition and returns a result.

```excel
=IF(H2>=60,"Pass","Fail")
```

Purpose:
- Checks average marks.
- Returns Pass or Fail.

### 4. Nested IF()

Assigns grades based on average marks.

```excel
=IF(H2>=90,"A+",IF(H2>=80,"A",IF(H2>=70,"B",IF(H2>=60,"C",IF(H2>=45,"D","Fail")))))
```

### 🎯 Grade Conditions

| Average Marks | Grade |
|---|---|
| 90 or above | A+ |
| 80–89.99 | A |
| 70–79.99 | B |
| 60–69.99 | C |
| 45–59.99 | D |
| Below 45 | Fail |

### 5. AND()

Checks whether multiple conditions are TRUE.

```excel
=IF(AND(C2>80,D2>80),"Yes","No")
```

Purpose:
- Checks Math marks.
- Checks Science marks.
- Both conditions must be TRUE.

### 6. LEFT()

Extracts characters from the beginning of text.

```excel
=LEFT(B2,FIND(" ",B2)-1)
```

Purpose:
- Extracts the first name.
- Uses the first space as a separator.

### 7. FIND()

Finds the position of a character or text.

```excel
=FIND(" ",B2)
```

Purpose:
- Finds the first space in a name.
- Helps extract the first name.

### 8. UPPER()

Converts text into uppercase.

```excel
=UPPER(B2)
```

### 9. LOWER()

Converts text into lowercase.

```excel
=LOWER(B2)
```

### 10. COUNTIFS()

Counts records that satisfy multiple conditions.

```excel
=COUNTIFS(C2:C21,">80",D2:D21,">80")
```

### 11. AVERAGEIF()

Calculates the average based on a condition.

```excel
=AVERAGEIF(H2:H21,">60")
```

### 12. FILTER()

Returns records that satisfy a condition.

```excel
=FILTER(A2:M21,H2:H21>60,"No Records")
```

### 🧪 Student Data Practice

- Calculate total marks.
- Calculate average marks.
- Assign grades.
- Identify students with high marks.
- Check Math and Science conditions.
- Extract first names.
- Convert names into uppercase.
- Convert names into lowercase.
- Count students using multiple conditions.
- Calculate conditional averages.
- Filter students based on marks.

---

# 🛒 6. Sales Data Worksheet

## 📌 Overview

The Sales_data worksheet contains sales information for different products, regions, and salespersons.

It demonstrates how Excel can be used for sales calculations, discounts, lookups, and data analysis.

### 📋 Main Columns

| Column | Description |
|---|---|
| Sales ID | Unique sales identifier |
| Product | Product name |
| Region | Sales region |
| Salesperson | Salesperson name |
| Amount | Sales amount |
| Date | Sales date |
| Discount | Calculated discount |
| Discount Eligibility | Eligibility result |

## 🧮 Functions Used in Sales_data

### 1. Nested IF() — Discount Calculation

```excel
=IF(E2>30000,E2*20%,IF(E2>20000,E2*10%,E2*5%))
```

### 🎯 Discount Rules

| Sales Amount | Discount |
|---|---|
| Above 30,000 | 20% |
| Above 20,000 | 10% |
| 20,000 or below | 5% |

### 2. OR()

Checks whether at least one condition is TRUE.

```excel
=IF(OR(E2>20000,B2="Laptop"),"Eligible","Not Eligible")
```

Purpose:
- Checks sales amount.
- Checks product name.
- Returns eligibility.

### 3. VLOOKUP()

Searches for a value vertically.

Product lookup:

```excel
=VLOOKUP(J3,$A$2:$F$21,2,0)
```

Sales amount lookup:

```excel
=VLOOKUP(J3,$A$2:$F$21,5,0)
```

Purpose:
- Searches Sales ID.
- Returns product.
- Returns sales amount.

### 4. SUMIFS()

Calculates totals using multiple criteria.

```excel
=SUMIFS($E$2:$E$21,$C$2:$C$21,A25,$B$2:$B$21,B25)
```

Purpose:
- Calculates total sales.
- Checks region.
- Checks product.
- Returns matching sales total.

### 5. XLOOKUP()

Searches for a value and returns corresponding information.

```excel
=XLOOKUP(A32,D2:D21,E2:E21,"Not Found")
```

Purpose:
- Searches salesperson.
- Returns sales amount.
- Displays Not Found if there is no match.

### 6. XMATCH()

Finds the relative position of a value.

```excel
=XMATCH(A36,$B$2:$B$21)
```

Purpose:
- Searches for a product.
- Returns its position in the selected range.

### 7. OFFSET()

Returns a reference shifted from a starting reference.

```excel
=SUM(OFFSET(E1,1,0,3,1))
```

Example for the next five sales amounts:

```excel
=SUM(OFFSET(E1,4,0,5,1))
```

Purpose:
- Creates a dynamic reference.
- Selects a range.
- Calculates its total using SUM.

### 8. INDIRECT()

Converts text into a cell reference.

```excel
=INDIRECT("A1")
```

Purpose:
- Creates dynamic references.
- Helps build flexible formulas.

### 📅 Date-Based Sales Analysis

The worksheet also includes an exercise area for finding sales information using:

- Sales ID.
- Sales date.
- Month.
- Total sales.

### 🧪 Sales Data Practice

- Calculate discounts.
- Check discount eligibility.
- Retrieve product information.
- Retrieve sales amounts.
- Calculate regional sales.
- Calculate product-wise sales.
- Search salesperson records.
- Find product positions.
- Calculate dynamic range totals.
- Practise dynamic references.
- Explore date-based sales calculations.

---

# 🧑‍💼 7. Employee Data Worksheet

## 📌 Overview

The Employee_data worksheet contains employee details, departments, salaries, and joining dates.

It demonstrates how Excel can help manage employee information and perform basic HR-related analysis.

### 📋 Main Columns

| Column | Description |
|---|---|
| Employee ID | Unique employee identifier |
| Name | Employee name |
| Department | Employee department |
| Salary | Employee salary |
| Joining Date | Employee joining date |
| Salary Category | Salary classification |
| Finance & Salary Check | Logical condition |
| Days Since Joining | Date calculation |
| Round Salary | Nearest thousand |
| Ceiling Salary | Rounded upward |
| Floor Salary | Rounded downward |

## 🧮 Functions Used in Employee_data

### 1. Nested IF() — Salary Category

```excel
=IF(D2>90000,"High",IF(D2>50000,"Medium","low"))
```

### 🎯 Salary Conditions

| Salary | Category |
|---|---|
| Above 90,000 | High |
| Above 50,000 | Medium |
| 50,000 or below | low |

### 2. AND() — Department and Salary

```excel
=IF(AND(C2="Finance",D2>50000),"Eligible","Not Eligible")
```

Purpose:
- Checks department.
- Checks salary.
- Returns eligibility.

### 3. TODAY() — Days Since Joining

```excel
=IF(E2>TODAY(),"Not Joined",TODAY()-E2)
```

Purpose:
- Checks joining date.
- Identifies future joining dates.
- Calculates elapsed days.

### 4. ROUND()

Rounds a salary to the nearest thousand.

```excel
=ROUND(D2,-3)
```

### 5. CEILING()

Rounds salary upward to a multiple of 1,000.

```excel
=CEILING(D2,1000)
```

### 6. FLOOR()

Rounds salary downward to a multiple of 1,000.

```excel
=FLOOR(D2,1000)
```

### 7. INDEX()

Returns a value from a selected range.

```excel
=INDEX(B2:B21,5)
```

### 8. MATCH()

Finds the position of a value.

```excel
=MATCH(M2,A2:A21,0)
```

### 9. INDEX + MATCH

Retrieves employee information using Employee ID.

```excel
=INDEX(B2:B21,MATCH(M2,A2:A21,0))
```

Department lookup:

```excel
=INDEX(C2:C21,MATCH(M2,A2:A21,0))
```

Salary lookup:

```excel
=INDEX(D2:D21,MATCH(M2,A2:A21,0))
```

Joining date lookup:

```excel
=INDEX(E2:E21,MATCH(M2,A2:A21,0))
```

### 10. XLOOKUP()

Department lookup:

```excel
=XLOOKUP(A26,A2:A21,C2:C21,"Not Found")
```

Salary lookup:

```excel
=XLOOKUP(A26,A2:A21,D2:D21,"Not Found")
```

### 🧪 Employee Data Practice

- Calculate salary categories.
- Identify high-salary employees.
- Identify Finance employees.
- Check department conditions.
- Calculate days since joining.
- Identify future joining dates.
- Round salaries.
- Round salaries upward.
- Round salaries downward.
- Retrieve employee names.
- Retrieve departments.
- Retrieve salaries.
- Retrieve joining dates.
- Practise INDEX and MATCH.
- Practise XLOOKUP.

---

# 🧠 8. Excel Functions Used

| Function | Purpose |
|---|---|
| SUM | Adds numerical values |
| IF | Checks conditions |
| AND | Checks multiple conditions |
| OR | Checks alternative conditions |
| LEFT | Extracts left-side characters |
| FIND | Finds text position |
| UPPER | Converts text to uppercase |
| LOWER | Converts text to lowercase |
| COUNTIFS | Counts using multiple criteria |
| AVERAGEIF | Calculates conditional average |
| FILTER | Filters matching records |
| VLOOKUP | Vertical lookup |
| XLOOKUP | Flexible lookup |
| XMATCH | Finds relative position |
| SUMIFS | Conditional sum |
| OFFSET | Returns shifted reference |
| INDIRECT | Creates reference from text |
| TODAY | Returns current date |
| ROUND | Rounds numbers |
| CEILING | Rounds upward |
| FLOOR | Rounds downward |
| INDEX | Returns a value from a range |
| MATCH | Finds matching position |

---

# 🔍 9. Lookup Functions

Lookup functions are important for retrieving information from large datasets.

### 📌 VLOOKUP

- Searches vertically.
- Uses the first column of the selected table.
- Returns information from another column.
- Supports exact matching.

### 📌 XLOOKUP

- Searches a lookup array.
- Returns a matching value from another array.
- Supports a custom not-found result.
- Offers more flexibility than VLOOKUP.

### 📌 INDEX

- Returns information from a selected range.
- Uses a row position.

### 📌 MATCH

- Finds the position of a value.
- Can be combined with INDEX.

### 📌 XMATCH

- Finds the relative position of a matching item.
- Useful for dynamic lookup operations.

---

# 📅 10. Date Functions

The workbook uses date information in student enrollment, sales, and employee joining records.

### TODAY()

Returns the current date.

```excel
=TODAY()
```

### Date Difference

```excel
=TODAY()-E2
```

This calculates the difference between today's date and a previous joining date.

### Important Notes

- Excel stores dates as serial values.
- Date formatting controls how dates appear.
- TODAY() updates automatically.
- Future dates should be handled separately when calculating elapsed days.

---

# 🔤 11. Text Functions

Text functions help clean, extract, and transform text.

### LEFT()

Extracts characters from the left side.

```excel
=LEFT(B2,5)
```

### FIND()

Returns the position of text.

```excel
=FIND(" ",B2)
```

### UPPER()

```excel
=UPPER(B2)
```

### LOWER()

```excel
=LOWER(B2)
```

These functions are useful when working with names, labels, and text-based datasets.

---

# 📈 12. Data Analysis

This workbook introduces practical data analysis through three datasets.

### 🎓 Student Analysis

- Total marks.
- Average marks.
- Grade distribution.
- Subject performance.
- Conditional checks.

### 🛒 Sales Analysis

- Sales totals.
- Discount calculations.
- Product-based lookup.
- Region-based analysis.
- Salesperson lookup.

### 🧑‍💼 Employee Analysis

- Salary classification.
- Department conditions.
- Joining-date calculations.
- Salary rounding.
- Employee information retrieval.

---

# 🛠️ 13. How to Use This Workbook

Follow these steps:

1. Open Microsoft Excel.
2. Locate the workbook file.
3. Open PR-1_Fundamental_Booster.xsl.xlsx.
4. Review the available worksheets.
5. Start with Student_data.
6. Understand the column headings.
7. Select a formula cell.
8. Inspect the formula bar.
9. Understand the formula arguments.
10. Change an input value in a practice area.
11. Observe the calculated result.
12. Move to Sales_data.
13. Practise lookup functions.
14. Explore discount calculations.
15. Move to Employee_data.
16. Practise salary formulas.
17. Explore date calculations.
18. Test different values.
19. Compare your results.
20. Save your practice copy.

---

# 💡 14. Practical Learning Examples

### Example 1: Student Marks

Suppose a student obtains:

- Math = 85
- Science = 90
- English = 80

Total:

```excel
=SUM(85,90,80)
```

Result: 255

Average:

```excel
=255/3
```

Result: 85

### Example 2: Sales Discount

Suppose sales amount is 35,000.

Discount rate = 20%.

```excel
=35000*20%
```

Result: 7,000

### Example 3: Employee Salary

Suppose employee salary is 95,500.

Rounded salary:

```excel
=ROUND(95500,-3)
```

Result: 96,000

Rounded upward:

```excel
=CEILING(95500,1000)
```

Result: 96,000

Rounded downward:

```excel
=FLOOR(95500,1000)
```

Result: 95,000

---

# ⚙️ 15. Excel Compatibility

This workbook contains both commonly available Excel functions and modern functions.

### Modern Functions

- XLOOKUP
- XMATCH
- FILTER

Use a recent version of Microsoft Excel for the best compatibility.

Some older spreadsheet applications may not support all modern functions.

### Recommendations

- Use Microsoft Excel 2021 or Microsoft 365 where possible.
- Check formula separators.
- Ensure dates are stored correctly.
- Keep dynamic-array output areas clear.
- Enable automatic calculation when needed.

---

# ⚠️ 16. Common Excel Errors

| Error | Meaning |
|---|---|
| #N/A | Value not found |
| #VALUE! | Incorrect value type |
| #REF! | Invalid reference |
| #NAME? | Unrecognized function or name |
| #DIV/0! | Division by zero |
| #SPILL! | Dynamic result area is blocked |
| #NUM! | Invalid numerical calculation |

### 🔧 Troubleshooting Tips

- Check formula spelling.
- Check parentheses.
- Check cell references.
- Check quotation marks.
- Verify lookup values.
- Check date formats.
- Confirm Excel version.
- Ensure calculation settings are correct.

---


- 🛒 Sales performance reports.
- 🧑‍💼 Employee salary dashboards.
- 📅 Monthly sales analysis.
- 📍 Region-wise sales reports.
- 🎯 KPI calculations.
- 🔍 Advanced lookup exercises.
- 🧮 Additional formula challenges.
- 📋 PivotTables and PivotCharts.
- ⚡ Power Query practice.
- 🎨 Improved worksheet formatting.

---

# 🏁 17. Conclusion

**PR-1 Fundamental Booster** is a practical Excel learning project that introduces important spreadsheet functions through student, sales, and employee datasets.

The project helps learners understand how formulas can be used to calculate values, apply conditions, retrieve information, manipulate text, and analyse data.

By practising the exercises in all three worksheets, learners can develop a stronger foundation in Microsoft Excel.

Keep practising, keep exploring, and keep improving! 💚

---

## 🌟 Thank You!

### 📊 Learn Excel | Practise Formulas | Analyse Data | Grow Your Skills

**Happy Learning! 🚀**
