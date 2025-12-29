# 📊 Excel Formulas for Data Analysts (3+ Years Experience)

This document contains **essential Excel formulas** required for a Data Analyst,  
structured from **daily-use → advanced**, with **clear syntax and usage**.

---

## 🔥 MOST USED EXCEL FORMULAS (DAILY BASIS)

---

### XLOOKUP
Formula:  
=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode])

How to use:  
=XLOOKUP(A2, A:A, B:B)

---

### IF
Formula:  
=IF(logical_test, value_if_true, value_if_false)

How to use:  
=IF(A2>=50000,"High Salary","Low Salary")

---

### SUMIFS
Formula:  
=SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2])

How to use:  
=SUMIFS(C:C, A:A,"East", B:B,"Jan")

---

### COUNTIFS
Formula:  
=COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2])

How to use:  
=COUNTIFS(A:A,"Completed", B:B,">=01-01-2024")

---

### AVERAGEIFS
Formula:  
=AVERAGEIFS(average_range, criteria_range1, criteria1)

How to use:  
=AVERAGEIFS(C:C, A:A,"Sales")

---

### IFERROR
Formula:  
=IFERROR(value, value_if_error)

How to use:  
=IFERROR(A2/B2,0)

---

### TEXT
Formula:  
=TEXT(value, format_text)

How to use:  
=TEXT(A2,"yyyy-mm")

---

### LEFT
Formula:  
=LEFT(text, [num_chars])

How to use:  
=LEFT(A2,4)

---

### RIGHT
Formula:  
=RIGHT(text, [num_chars])

How to use:  
=RIGHT(A2,2)

---

### MID
Formula:  
=MID(text, start_num, num_chars)

How to use:  
=MID(A2,2,5)

---

### TRIM
Formula:  
=TRIM(text)

How to use:  
=TRIM(A2)

---

### CLEAN
Formula:  
=CLEAN(text)

How to use:  
=CLEAN(A2)

---

### TEXTJOIN
Formula:  
=TEXTJOIN(delimiter, ignore_empty, text1, [text2])

How to use:  
=TEXTJOIN("-",TRUE,A2,B2,C2)

---

## 🟢 BASIC FORMULAS

---

### SUM
Formula:  
=SUM(number1, [number2])

How to use:  
=SUM(A1:A10)

---

### AVERAGE
Formula:  
=AVERAGE(number1, [number2])

How to use:  
=AVERAGE(A1:A10)

---

### COUNT
Formula:  
=COUNT(value1, [value2])

How to use:  
=COUNT(A1:A10)

---

### MAX
Formula:  
=MAX(number1, [number2])

How to use:  
=MAX(A:A)

---

### MIN
Formula:  
=MIN(number1, [number2])

How to use:  
=MIN(A:A)

---

### ROUND
Formula:  
=ROUND(number, num_digits)

How to use:  
=ROUND(A2,2)

---

### TODAY
Formula:  
=TODAY()

How to use:  
=TODAY()

---

### NOW
Formula:  
=NOW()

How to use:  
=NOW()

---

## 🟡 INTERMEDIATE FORMULAS

---

### VLOOKUP (Legacy Files)
Formula:  
=VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])

How to use:  
=VLOOKUP(A2,B:C,2,FALSE)

---

### INDEX
Formula:  
=INDEX(array, row_num, [column_num])

How to use:  
=INDEX(B:B,5)

---

### MATCH
Formula:  
=MATCH(lookup_value, lookup_array, [match_type])

How to use:  
=MATCH(A2,A:A,0)

---

### INDEX + MATCH
Formula:  
=INDEX(return_range, MATCH(lookup_value, lookup_range, 0))

How to use:  
=INDEX(B:B, MATCH(A2,A:A,0))

---

### OFFSET
Formula:  
=OFFSET(reference, rows, cols)

How to use:  
=OFFSET(A1,1,2)

---

### SUBTOTAL
Formula:  
=SUBTOTAL(function_num, ref1)

How to use:  
=SUBTOTAL(9,A:A)

---

### UNIQUE
Formula:  
=UNIQUE(array)

How to use:  
=UNIQUE(A:A)

---

### SORT
Formula:  
=SORT(array, [sort_index], [sort_order])

How to use:  
=SORT(A2:C100,3,-1)

---

### FILTER
Formula:  
=FILTER(array, include)

How to use:  
=FILTER(A:C,B:B="East")

---

### LEN
Formula:  
=LEN(text)

How to use:  
=LEN(A2)

---

## 🔵 ADVANCED FORMULAS

---

### LET
Formula:  
=LET(name1, value1, calculation)

How to use:  
=LET(x,A2*B2,x*0.1)

---

### LAMBDA
Formula:  
=LAMBDA(parameter, calculation)

How to use:  
=LAMBDA(x,y,x*y)

---

### UPPER
Formula:  
=UPPER(text)

How to use:  
=UPPER(A2)

---

### LOWER
Formula:  
=LOWER(text)

How to use:  
=LOWER(A2)

---

### PROPER
Formula:  
=PROPER(text)

How to use:  
=PROPER(A2)

---

### YEAR
Formula:  
=YEAR(date)

How to use:  
=YEAR(A2)

---

### MONTH
Formula:  
=MONTH(date)

How to use:  
=MONTH(A2)

---

### DAY
Formula:  
=DAY(date)

How to use:  
=DAY(A2)

---

### EOMONTH
Formula:  
=EOMONTH(start_date, months)

How to use:  
=EOMONTH(A2,0)

---

### DATEDIF
Formula:  
=DATEDIF(start_date, end_date, unit)

How to use:  
=DATEDIF(A2,B2,"M")

---

### NETWORKDAYS
Formula:  
=NETWORKDAYS(start_date, end_date)

How to use:  
=NETWORKDAYS(A2,B2)

---

### WORKDAY
Formula:  
=WORKDAY(start_date, days)

How to use:  
=WORKDAY(A2,5)

---

### RANK
Formula:  
=RANK(number, ref)

How to use:  
=RANK(A2,A:A)

---

### PERCENTILE
Formula:  
=PERCENTILE(array, k)

How to use:  
=PERCENTILE(A:A,0.9)

---

### CORREL
Formula:  
=CORREL(array1, array2)

How to use:  
=CORREL(A:A,B:B)

---

### FORECAST
Formula:  
=FORECAST.LINEAR(x, known_y, known_x)

How to use:  
=FORECAST.LINEAR(A2,B:B,A:A)

---

## 🟣 LOGICAL & VALIDATION

---

### AND
Formula:  
=AND(logical1, logical2)

How to use:  
=AND(A2>50,B2="Yes")

---

### OR
Formula:  
=OR(logical1, logical2)

How to use:  
=OR(A2>50,B2="Yes")

---

### ISBLANK
Formula:  
=ISBLANK(value)

How to use:  
=ISBLANK(A2)

---

### ISNUMBER
Formula:  
=ISNUMBER(value)

How to use:  
=ISNUMBER(A2)

---

## 🟤 DASHBOARD & REPORTING

---

### SPARKLINE
Formula:  
=SPARKLINE(data)

How to use:  
=SPARKLINE(A2:E2)

---

### CHOOSE
Formula:  
=CHOOSE(index_num, value1, value2)

How to use:  
=CHOOSE(A2,"Low","Medium","High")

---

## 📌 FINAL NOTES

- Focus on daily-use formulas first
- Combine Excel with SQL & BI tools
- Power Query can replace many formulas

⭐ Star the repo if this helped you
