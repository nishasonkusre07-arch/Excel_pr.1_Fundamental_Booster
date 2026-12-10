# 📊✨ Project 1 – Fundamental Booster

> 🚀 **Build your Excel foundation, one formula at a time!**

Welcome to **Fundamental Booster** — a Microsoft Excel practice project focused on strengthening spreadsheet skills through real-world style student, employee, and sales data.

This workbook gives practice with data entry, formatting, cell references, logical formulas, lookup functions, text functions, dynamic references, and data analysis.

---

## 🎯🎓 Project Objectives

By completing this workbook, you will practise how to:

- 📌 Use **Relative and Absolute Cell References** correctly.
- 🧠 Apply `IF`, Nested `IF`, `AND`, and `OR` logical functions.
- 🔢 Calculate totals, averages, counts, and conditional summaries.
- 📊 Use `COUNTIFS`, `SUMIFS`, and `AVERAGEIFS` for data analysis.
- 🔍 Search and retrieve information using `VLOOKUP`, `XLOOKUP`, `XMATCH`, and `INDEX` with `MATCH`.
- ✍️ Manipulate text with `LEFT`, `FIND`, `UPPER`, and `LOWER`.
- 🔗 Create dynamic references using `INDIRECT` and `OFFSET`.
- 📅 Work with date, time, and mathematical functions.
- 🧹 Extract matching records using the `FILTER` function.
- 🎨 Format headings, dates, currency, percentages, and other worksheet data.

---

## 📁🗂️ Workbook Structure

The Excel workbook contains **4 worksheets**:

| #️⃣ | Worksheet | 📖 Description |
|---|---|---|
| 1️⃣ | `1.Formatting` | Project topics, main tasks, and a formula guide. |
| 2️⃣ | `Student_Grade` | Student marks, total marks, percentages, grade-related analysis, and lookup practice. |
| 3️⃣ | `Employee_Data` | Employee details, text functions, salary and department searches, and employee analysis. |
| 4️⃣ | `Sales_Data` | Sales records, discount calculations, sales summaries, and dynamic search practice. |

---

## 🧩📚 Topics Covered

### 1️⃣ Cell References & Formatting
- Relative cell references
- Absolute cell references
- Data input and worksheet formatting
- Headings, currency, percentage, and date formats

### 2️⃣ 🧠 Logical Functions
- `IF`
- Nested `IF`
- `AND`
- `OR`

These functions help make decisions based on one or more conditions.

### 3️⃣ 🔢 Calculation & Summary Functions
- `SUM` – Adds numbers.
- `AVERAGE` – Calculates the average.
- `ROUND` – Rounds a number to a specified number of digits.
- `COUNTIFS` – Counts records that meet multiple criteria.
- `SUMIFS` – Adds values that meet multiple criteria.
- `AVERAGEIFS` – Calculates the average for records matching multiple criteria.
- `AVERAGEIF` – Calculates the average for values that meet one condition.

### 4️⃣ 🔎 Lookup & Reference Functions
- `VLOOKUP` – Searches vertically in a table.
- `XLOOKUP` – Searches a range and returns a matching result.
- `XMATCH` – Returns the relative position of a matching item.
- `INDEX` – Returns a value from a selected position.
- `MATCH` – Finds the position of a matching item.

### 5️⃣ ✍️ Text Functions
- `LEFT` – Extracts characters from the beginning of text.
- `FIND` – Finds the position of text within another text.
- `UPPER` – Converts text to uppercase.
- `LOWER` – Converts text to lowercase.

### 6️⃣ 🔗 Dynamic Reference Functions
- `INDIRECT` – Creates a cell or range reference from text.
- `OFFSET` – Returns a reference shifted from a starting cell.

### 7️⃣ 🗃️ Dynamic Array Function
- `FILTER` – Returns records that match a given condition.

### 8️⃣ 📅 Date, Time & Math
- Practise date and time related functions.
- Apply mathematical calculations in spreadsheet data.

---

## 🧮💡 Sample Excel Formulas

### 🏅 Grade Calculation
```excel
=IF(H2>=90,"A",IF(H2>=80,"B",IF(H2>=65,"C","D")))
```
➡️ Assigns a grade based on the value in `H2`.

### ✅ Multiple Conditions with AND
```excel
=IF(AND(C2>80,D2>80),"Yes","No")
```
➡️ Returns **Yes** when both conditions are satisfied.

### 📊 Count Values Above 60
```excel
=COUNTIFS(C2:C21,">60")
```
➡️ Counts values greater than 60 in the selected range.

### 💰 Conditional Sales Total
```excel
=SUMIFS(E2:E21,B2:B21,"Laptop",C2:C21,"West")
```
➡️ Adds sales amounts for Laptop sales in the West region.

### 🔍 Search with VLOOKUP
```excel
=VLOOKUP(I25,A2:J21,2,FALSE)
```
➡️ Looks up the ID in `I25` and returns the matching value from the second column of the selected table.

### ✂️ Extract First Name
```excel
=LEFT(B2,FIND(" ",B2)-1)
```
➡️ Extracts the first name from a full name containing a space.

### 🔗 Dynamic Range Total
```excel
=SUM(OFFSET(E2,0,0,5,1))
```
➡️ Adds the first five cells in the range starting at `E2`.

### 🧹 Filter Student Records
```excel
=FILTER(A2:J21,H2:H21>80,"No records")
```
➡️ Returns student records where the value in column `H` is greater than 80.

---

## 🛠️📝 How to Use This Workbook

1. 📂 Open `Excel_pr.1_Fundamental_Booster.xlsx` in Microsoft Excel.
2. 📖 Start with the `1.Formatting` worksheet and read the project instructions.
3. 🎓 Open the `Student_Grade` worksheet and practise student marks and analysis formulas.
4. 👩‍💼 Open the `Employee_Data` worksheet and practise employee lookups, text functions, and salary analysis.
5. 🛒 Open the `Sales_Data` worksheet and practise discount calculations, sales summaries, and searches.
6. ⌨️ Enter or review formulas in the required cells.
7. 🎨 Apply suitable formatting to headings, currency, percentages, and dates.
8. 🔎 Check the results displayed by Excel.
9. 💾 Save your completed workbook.

---

## 🌟📈 Skills You Will Develop

| 💻 Skill | 🎯 What You Practise |
|---|---|
| Excel Basics | Data entry, cell references, and formatting |
| Formula Writing | Writing and applying Excel formulas |
| Logical Thinking | Using conditions to return results |
| Data Analysis | Counting, adding, and averaging records |
| Lookup Skills | Finding information from tables |
| Text Handling | Extracting and changing text |
| Dynamic References | Working with flexible cell and range references |
| Data Filtering | Displaying records that match conditions |

---

## 🏁✅ Expected Learning Outcomes

After completing this project, learners should be able to:

- 💪 Use important Excel formulas with more confidence.
- 🧮 Perform calculations on student, employee, and sales data.
- 🔍 Search and retrieve information from worksheets.
- 📊 Create conditional summaries and analyse records.
- ✍️ Apply text functions to organize names and other text.
- 🎨 Format spreadsheet data clearly and correctly.
- 🚀 Build a stronger foundation for advanced Excel practice.

---

## 📌📂 Project File

- **Excel Workbook:** `Excel_pr.1_Fundamental_Booster.xlsx`
- **Documentation:** `README.md`

## Explanation video : 

https://drive.google.com/file/d/1zKczaIQdcX-jUpVj1DaezEcXyK_KxQ8p/view?usp=sharing

## 🙌 connect with me:

Linkedin : www.linkedin.com/in/nisha-sonkusre-283526415
g-mail : nishasonkusre07@gmail.com

Thank you for exploring **Fundamental Booster**!

Keep practising, try the formulas yourself, and check each result carefully. Every formula you learn is another step towards becoming more confident in Microsoft Excel. 🌈📊

**✨ Learn • Practise • Analyse • Improve!**
