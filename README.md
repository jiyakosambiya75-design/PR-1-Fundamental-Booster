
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

# 🧪 17. Extended Practice Exercises

## 🎓 Student Data — 100 Practice Ideas

1. Calculate total marks.
2. Calculate average marks.
3. Identify the highest average.
4. Identify the lowest average.
5. Assign grades.
6. Test the A+ condition.
7. Test the A condition.
8. Test the B condition.
9. Test the C condition.
10. Test the D condition.
11. Test the Fail condition.
12. Change Math marks.
13. Change Science marks.
14. Change English marks.
15. Compare total marks.
16. Compare average marks.
17. Extract first names.
18. Convert names to uppercase.
19. Convert names to lowercase.
20. Find the first space in a name.
21. Use AND for two subjects.
22. Test both subjects above 80.
23. Test only Math above 80.
24. Test only Science above 80.
25. Test neither subject above 80.
26. Count students meeting a condition.
27. Count students meeting two conditions.
28. Use COUNTIFS.
29. Use AVERAGEIF.
30. Use FILTER.
31. Filter students with averages above 60.
32. Filter students with averages above 80.
33. Filter students by grade.
34. Compare student grades.
35. Review enrollment dates.
36. Apply date formatting.
37. Sort students by marks.
38. Filter students by subject marks.
39. Check formula references.
40. Inspect SUM formulas.
41. Inspect nested IF formulas.
42. Understand logical conditions.
43. Change one input at a time.
44. Compare formula results manually.
45. Test an average of 90.
46. Test an average of 80.
47. Test an average of 70.
48. Test an average of 60.
49. Test an average of 45.
50. Test an average below 45.
51. Explain nested IF.
52. Explain SUM.
53. Explain AND.
54. Explain LEFT.
55. Explain FIND.
56. Explain UPPER.
57. Explain LOWER.
58. Identify source columns.
59. Identify output columns.
60. Inspect student IDs.
61. Compare names.
62. Explore text extraction.
63. Test names with spaces.
64. Review average calculations.
65. Review total calculations.
66. Check grade boundaries.
67. Copy a formula down.
68. Understand relative references.
69. Understand absolute references.
70. Identify incorrect formulas.
71. Correct formula spelling.
72. Check missing values.
73. Review number formats.
74. Review date formats.
75. Practise conditional calculations.
76. Use different sample marks.
77. Compare two student records.
78. Find records matching conditions.
79. Explain the FILTER function.
80. Explain COUNTIFS.
81. Explain AVERAGEIF.
82. Test multiple criteria.
83. Review dynamic array results.
84. Identify blocked spill ranges.
85. Clear a practice output area.
86. Recalculate the worksheet.
87. Check logical TRUE results.
88. Check logical FALSE results.
89. Explain formula arguments.
90. Review function syntax.
91. Create a practice grade formula.
92. Create a practice total formula.
93. Create a practice average formula.
94. Test boundary values.
95. Review the student dataset.
96. Explain the worksheet structure.
97. Identify all formula columns.
98. Compare original and transformed names.
99. Summarize student performance.
100. Complete the student worksheet.

## 🛒 Sales Data — 100 Practice Ideas

101. Calculate sales discounts.
102. Test a 20% discount.
103. Test a 10% discount.
104. Test a 5% discount.
105. Test sales above 30,000.
106. Test sales equal to 30,000.
107. Test sales below 30,000.
108. Test sales above 20,000.
109. Test sales equal to 20,000.
110. Test sales below 20,000.
111. Explain nested IF.
112. Use OR.
113. Check Laptop eligibility.
114. Check sales amount eligibility.
115. Test both OR conditions.
116. Test only one OR condition.
117. Test neither OR condition.
118. Use VLOOKUP.
119. Retrieve product names.
120. Retrieve sales amounts.
121. Search using Sales ID.
122. Test a valid Sales ID.
123. Test an invalid Sales ID.
124. Understand exact matching.
125. Identify the lookup range.
126. Identify the return column.
127. Use SUMIFS.
128. Calculate regional sales.
129. Calculate product sales.
130. Calculate South region sales.
131. Calculate East region sales.
132. Calculate West region sales.
133. Calculate North region sales.
134. Calculate Keyboard sales.
135. Calculate Mouse sales.
136. Calculate Printer sales.
137. Calculate Monitor sales.
138. Use multiple criteria.
139. Compare regional totals.
140. Use XLOOKUP.
141. Search a salesperson.
142. Retrieve a sales amount.
143. Test Not Found.
144. Identify the lookup array.
145. Identify the return array.
146. Use XMATCH.
147. Find a product position.
148. Find the Monitor position.
149. Find the Keyboard position.
150. Understand XMATCH.
151. Use OFFSET.
152. Calculate the first three sales.
153. Calculate the next five sales.
154. Understand row offsets.
155. Understand column offsets.
156. Understand range height.
157. Understand range width.
158. Combine OFFSET and SUM.
159. Change a sales input.
160. Recalculate a dynamic range.
161. Use INDIRECT.
162. Create a text reference.
163. Understand dynamic references.
164. Review sales dates.
165. Review salesperson names.
166. Compare product records.
167. Filter sales by region.
168. Filter sales by product.
169. Sort sales amounts.
170. Identify high sales.
171. Identify low sales.
172. Compare discounts.
173. Compare discount amounts.
174. Check sales IDs.
175. Review sales dates.
176. Practise date-based lookup.
177. Identify lookup input cells.
178. Identify lookup output cells.
179. Compare lookup results.
180. Check formula ranges.
181. Inspect absolute references.
182. Inspect relative references.
183. Copy a sales formula.
184. Check formula results.
185. Explain VLOOKUP.
186. Explain XLOOKUP.
187. Explain SUMIFS.
188. Explain XMATCH.
189. Explain OFFSET.
190. Explain INDIRECT.
191. Review discount conditions.
192. Test boundary values.
193. Compare two salespersons.
194. Compare two products.
195. Compare two regions.
196. Analyse product sales.
197. Analyse regional sales.
198. Summarize sales data.
199. Review the sales worksheet.
200. Complete the sales worksheet.

## 🧑‍💼 Employee Data — 100 Practice Ideas

201. Review employee records.
202. Identify employee IDs.
203. Review employee names.
204. Identify departments.
205. Review salaries.
206. Review joining dates.
207. Calculate salary categories.
208. Test High salary.
209. Test Medium salary.
210. Test low salary.
211. Test salary above 90,000.
212. Test salary equal to 90,000.
213. Test salary below 90,000.
214. Test salary above 50,000.
215. Test salary equal to 50,000.
216. Test salary below 50,000.
217. Explain nested IF.
218. Use AND.
219. Check Finance department.
220. Check salary above 50,000.
221. Test both conditions.
222. Test only department condition.
223. Test only salary condition.
224. Test neither condition.
225. Use TODAY.
226. Calculate days since joining.
227. Test past joining dates.
228. Test future joining dates.
229. Test today's joining date.
230. Understand date subtraction.
231. Understand TODAY.
232. Review date formatting.
233. Use ROUND.
234. Use CEILING.
235. Use FLOOR.
236. Round to the nearest thousand.
237. Round upward to a thousand.
238. Round downward to a thousand.
239. Compare rounding results.
240. Test salaries divisible by 1,000.
241. Test salaries not divisible by 1,000.
242. Use INDEX.
243. Use MATCH.
244. Combine INDEX and MATCH.
245. Retrieve employee names.
246. Retrieve departments.
247. Retrieve salaries.
248. Retrieve joining dates.
249. Search using Employee ID.
250. Test a valid Employee ID.
251. Test an invalid Employee ID.
252. Understand exact matching.
253. Identify lookup ranges.
254. Identify return ranges.
255. Use XLOOKUP.
256. Retrieve departments using XLOOKUP.
257. Retrieve salaries using XLOOKUP.
258. Test Not Found.
259. Compare INDEX and MATCH.
260. Compare XLOOKUP.
261. Identify high-salary employees.
262. Identify Finance employees.
263. Compare employee salaries.
264. Review department information.
265. Compare joining dates.
266. Sort employees by salary.
267. Sort employees by joining date.
268. Filter employees by department.
269. Filter employees by salary.
270. Inspect employee IDs.
271. Check duplicate identifiers.
272. Inspect formula columns.
273. Check salary calculations.
274. Check date calculations.
275. Check lookup results.
276. Review nested IF conditions.
277. Understand AND.
278. Understand ROUND.
279. Understand CEILING.
280. Understand FLOOR.
281. Understand INDEX.
282. Understand MATCH.
283. Understand XLOOKUP.
284. Understand TODAY.
285. Copy formulas down.
286. Check cell references.
287. Use absolute references.
288. Use relative references.
289. Test different salaries.
290. Test different departments.
291. Test different joining dates.
292. Review the employee dataset.
293. Explain salary categories.
294. Explain employee eligibility.
295. Explain joining-date calculations.
296. Compare rounded salaries.
297. Compare lookup methods.
298. Summarize employee information.
299. Review the worksheet.
300. Complete the employee worksheet.

## 🧠 General Excel Skills — 100 Practice Ideas

301. Understand workbook structure.
302. Understand worksheet structure.
303. Identify rows.
304. Identify columns.
305. Identify cells.
306. Understand cell references.
307. Understand formulas.
308. Understand functions.
309. Understand formula arguments.
310. Understand operators.
311. Practise addition.
312. Practise subtraction.
313. Practise multiplication.
314. Practise division.
315. Use SUM.
316. Use IF.
317. Use AND.
318. Use OR.
319. Use LEFT.
320. Use FIND.
321. Use UPPER.
322. Use LOWER.
323. Use COUNTIFS.
324. Use AVERAGEIF.
325. Use FILTER.
326. Use VLOOKUP.
327. Use XLOOKUP.
328. Use XMATCH.
329. Use SUMIFS.
330. Use OFFSET.
331. Use INDIRECT.
332. Use TODAY.
333. Use ROUND.
334. Use CEILING.
335. Use FLOOR.
336. Use INDEX.
337. Use MATCH.
338. Understand nested functions.
339. Understand logical tests.
340. Understand TRUE.
341. Understand FALSE.
342. Understand relative references.
343. Understand absolute references.
344. Understand mixed references.
345. Use the dollar sign in references.
346. Copy formulas down.
347. Copy formulas across.
348. Understand formula autofill.
349. Inspect formula results.
350. Compare manual calculations.
351. Apply number formatting.
352. Apply date formatting.
353. Apply percentage formatting.
354. Adjust column widths.
355. Adjust row heights.
356. Use sorting.
357. Use filtering.
358. Identify duplicate values.
359. Identify missing values.
360. Understand data validation.
361. Understand conditional formatting.
362. Understand Excel tables.
363. Understand structured references.
364. Understand dynamic arrays.
365. Understand spill ranges.
366. Identify formula errors.
367. Troubleshoot #N/A.
368. Troubleshoot #VALUE!.
369. Troubleshoot #REF!.
370. Troubleshoot #NAME?.
371. Troubleshoot #DIV/0!.
372. Troubleshoot #SPILL!.
373. Check formula spelling.
374. Check parentheses.
375. Check quotation marks.
376. Check cell references.
377. Check data types.
378. Check number formats.
379. Check date formats.
380. Understand automatic calculation.
381. Understand manual calculation.
382. Save a workbook.
383. Rename a worksheet.
384. Create a new worksheet.
385. Copy a worksheet.
386. Move a worksheet.
387. Protect a worksheet.
388. Freeze panes.
389. Use Find and Replace.
390. Navigate using keyboard shortcuts.
391. Use the formula bar.
392. Use the Name Box.
393. Understand the ribbon.
394. Use AutoSum.
395. Use the fill handle.
396. Use the function wizard.
397. Explore formula auditing.
398. Trace precedents.
399. Trace dependents.
400. Complete general Excel practice.

## 🚀 Advanced Practice and Learning Habits — 100 Ideas

401. Create a sample student dataset.
402. Create a sample sales dataset.
403. Create a sample employee dataset.
404. Apply formulas to sample records.
405. Compare formula approaches.
406. Use multiple criteria.
407. Build nested conditions.
408. Create lookup exercises.
409. Create conditional calculations.
410. Practise dynamic references.
411. Practise dynamic arrays.
412. Practise date-based calculations.
413. Practise text extraction.
414. Practise salary analysis.
415. Practise sales analysis.
416. Practise student analysis.
417. Build a summary table.
418. Build a formula reference sheet.
419. Document formula assumptions.
420. Test formula boundaries.
421. Test blank input cells.
422. Test invalid lookup values.
423. Test duplicate values.
424. Test missing records.
425. Test different data types.
426. Check formula consistency.
427. Review formula dependencies.
428. Use named ranges.
429. Understand workbook links.
430. Understand worksheet references.
431. Understand range references.
432. Explore Excel charts.
433. Create a column chart.
434. Create a bar chart.
435. Create a line chart.
436. Create a pie chart.
437. Add chart titles.
438. Format chart labels.
439. Compare chart results.
440. Explore PivotTables.
441. Summarize sales by region.
442. Summarize sales by product.
443. Summarize employees by department.
444. Summarize students by grade.
445. Explore PivotCharts.
446. Create a basic dashboard.
447. Add KPI cards.
448. Add slicers.
449. Understand interactive reports.
450. Practise sorting and filtering.
451. Clean inconsistent text.
452. Remove unnecessary spaces.
453. Standardize date formats.
454. Standardize number formats.
455. Check data quality.
456. Identify inconsistent entries.
457. Maintain source data.
458. Separate input and output areas.
459. Create readable headings.
460. Use consistent naming conventions.
461. Keep backup copies.
462. Document changes.
463. Test formulas before sharing.
464. Check workbook compatibility.
465. Review modern Excel functions.
466. Learn keyboard shortcuts.
467. Improve formula readability.
468. Avoid unnecessary manual calculations.
469. Automate repetitive tasks.
470. Practise independent problem-solving.
471. Explain a formula in your own words.
472. Write a formula without looking at examples.
473. Compare different lookup methods.
474. Understand function limitations.
475. Identify suitable functions for tasks.
476. Combine mathematical functions.
477. Combine logical functions.
478. Combine text functions.
479. Combine lookup functions.
480. Combine date functions.
481. Create a personal Excel notes sheet.
482. Maintain a formula practice journal.
483. Record difficult formulas.
484. Review mistakes.
485. Correct formula errors.
486. Repeat difficult exercises.
487. Practise with new sample values.
488. Explore official Excel documentation.
489. Learn about Excel tables.
490. Learn about dynamic arrays.
491. Learn about conditional formatting.
492. Learn about PivotTables.
493. Learn about charts.
494. Learn about dashboards.
495. Learn about data validation.
496. Learn about Power Query.
497. Explore advanced reporting.
498. Improve spreadsheet design.
499. Build confidence with Excel.
500. Complete the PR-1 Fundamental Booster learning journey!

---

# 🎓 18. Learning Outcomes

After completing this workbook, learners should have practical exposure to:

- Basic Excel formulas.
- Mathematical operations.
- Conditional statements.
- Nested IF functions.
- Logical functions.
- Text functions.
- Lookup functions.
- Reference functions.
- Date calculations.
- Salary calculations.
- Sales calculations.
- Student performance calculations.
- Conditional summaries.
- Dynamic Excel functions.
- Formula troubleshooting.

---

# 🚀 19. Future Improvements

The workbook can be extended with additional features in future versions:

- 📊 Interactive Excel dashboards.
- 📈 Student performance charts.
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

# 🏁 20. Conclusion

**PR-1 Fundamental Booster** is a practical Excel learning project that introduces important spreadsheet functions through student, sales, and employee datasets.

The project helps learners understand how formulas can be used to calculate values, apply conditions, retrieve information, manipulate text, and analyse data.

By practising the exercises in all three worksheets, learners can develop a stronger foundation in Microsoft Excel.

Keep practising, keep exploring, and keep improving! 💚

---

## 🌟 Thank You!

### 📊 Learn Excel | Practise Formulas | Analyse Data | Grow Your Skills

**Happy Learning! 🚀**
