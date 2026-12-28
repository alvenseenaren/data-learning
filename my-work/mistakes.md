# Mistakes log 2026-12-07

Count(countA)&Unique( You can combine this pair of formulas for more convenient use)

For unique numbers we can use just Count with Unique

If we are expecting only numbers and nothing more use only Count. if all data are required we need CountA







CountIf works only for 2 arguments, first - area of search, second equals what we are looking for exactly. Example: 1st area is A2:A99, but 2nd will be "text". 

Detailed example: =COUNTIF(A2:A99; "text")

Countifs can work for different search settings and count multiple arguments, but can easily replace CountIf and better use Countifs even for simple search with 1 search criteria. In case search task will be added so we can just add new arguments for existing formula







Always check and double-сheck all $ symbols when working with argument with different rows

$B$2:$B$241, not $B2:$B241.


# Mistakes log2 2026-12-08

1)CountIFS works only with pairs argument. Think twice what are you should add.

2)Criteria not quoted or split apart: Маг*, "<>"="Trial", ">="10. The whole condition (operator + value) goes inside one pair of quotes: "<>Trial", ">=10"

3) Carefully choose AVERAGEIF or AVERAGEIFS with 2 search criterias, and IMPORTANT first row should be what you want to see.

4) MAXIFS, think twice between > and >=, depending on request

5) Funnel, Remember the right formula how to count ALL numbers and not forget about full data and their mathemathical routes.

6) Share of total instead of share of its own group: a source's conversion rate = contracts ÷ candidates from that source.
  
7) Cyrillic «С» in C2:C81: the range wasn't highlighted → check the keyboard layout.

8) Sheet name before text: 'Merc'!"M-037". The sheet name is only needed for cell references.

9)Sorting a single column detached revenue from its rows. Always select the whole table.

10) Hardcoded name in SUMIFS ("text") instead of a reference to cell J3: after sorting, labels and totals got mismatched.

11) SUBTOTAL over the whole table counts cells, not rows. Use a single column.


# Mistakes log3 2026-12-09
Short learning day


From the trainer review

K1: used March instead of May. Copied the formula and forgot to change the month.
Comparison operator: wrote => instead of >=.
K5: got the answer through a helper cell instead of a single formula.

From XLOOKUP (X2–X3)

Used ; instead of \ inside curly braces, so the columns stacked vertically instead of side by side.
Hardcoded the ID as "M-024" instead of referencing cell A1, so the formula didn't update.
Referenced the answer cell (F9, the name) instead of the ID input cell.

Lesson: all formulas should read from one input cell, not from each other's results.

# Mistakes log4 2026-12-08
2nd part
X6: solved it in one formula, without a helper cell.
XLOOKUP is useful, but it has a pitfall: it returns only the first match, while the data may have more rows with the same value.
FILTER can be used to double-check XLOOKUP


# Mistakes log 2026-12-12

- Always check the keyboard language. Cyrillic М is not the same as Latin M.
- Check the ranges in COUNTIFS and double-check the criteria.
- Double-check the bounds: "<=100" and ">=200" instead of ">=100" and "<=200" (K13).
- When I drag a formula down, check the $ signs.


# Mistakes log 2026-12-14
### Sheets functions
- AVERAGEIF order is (range; criterion; average_range). AVERAGEIFS starts with average_range.
- No "=" inside a formula, only at the start.
- The criteria range must be the column with the names, not the numbers.
- Criteria range and sum range must have the same length (full column, not a short list).
- Check the whole range: C2:C81, not C41:C81.
- Always check results against the source data, not against my own formula.
- Dirty data: LEN finds hidden spaces, TRIM removes them.

### QUERY
- Commas only between columns: select B, sum(G). No comma before where / group by / order by / pivot / label.
- Order: select → where → group by → pivot → order by → label.
- A column next to count() or avg() must also be in group by.
- count() goes inside select, not at the end.
- "and" is only for conditions in where.
- Text in where uses single quotes: 'Маг'.
- Column letters must be Latin (C), not Cyrillic (С).
- Sheet names must match exactly (Наёмники with ё).

## Mistakes log 2026-12-16
- I wrote group by count(D), but correct is group by D
- Always re-read the task criteria a few times. Check once more before pressing Enter.
- First visualise what I really need to see in the result usinq QUERY
- I forgot the difference between COUNT and COUNTA: COUNT counts only numbers, COUNTA counts all non-empty cells (text too)
- I wrote desc after group by, but desc works only inside order by: order by sum(G) desc.
- I didn't check the keyboard layout and typed a Cyrillic "с" instead of a Latin "c".

## Mistakes log 2026-12-18
1) Forgot the clause order → SELECT → FROM → WHERE → ORDER BY → LIMIT → OFFSET
2) Mixed up math symbols: used != instead of = → read the task: "equal" is =
3) Copied the word "column" from the template → replace it with a real column name
4) Forgot DISTINCT → use SELECT DISTINCT when the task says "without duplicates"
5) Mixed up ASC/DESC a few times → ASC = smallest first (oldest year, -118 before -87); DESC = biggest first
6) Sorted by two columns by mistake → the first column in ORDER BY is the main one; the second only breaks ties


## Mistakes log 2026-12-22
- I wanted to find the average years employed that for each role
- But I got one row because I only used SELECT and FROM and forgot to add GROUP BY
- GROUP BY is needed if we need one row for each group


## 2026-12-28

- WHERE filters rows before grouping. HAVING filters groups after grouping. ORDER BY sorts the result.
- To count several values in SQL, use `SUM(CASE WHEN status IN ('Hired', 'Offer') THEN 1 ELSE 0 END) AS total`. Use `=` for one value and `IN` for several.
- In Sheets, use one COUNTIFS for each value and add them with `+`.
- Used SORTN arguments in SORT. SORT shows all rows, but SORTN shows only the first N rows.

