# Mistakes log 2026-12-07

Count(countA)&Unique( You can combine this pair of formulas for more convenient use)

For unique numbers we can use just Count with Unique

For all numbers and letters use Count/CountA alone

If we are expecting only numbers and nothing more use only Count. if all data are required we need CountA







CountIf works only for 2 arguments, first - area of search, second equals what we are looking for exactly. Example: 1st area is A2:A99, but 2nd will be "text". 

Detailed example: =COUNTIF(A2:A99; "text")

Countifs can work for different search settings and count multiple arguments, but can easily replace CountIf and better use Countifs even for simple search with 1 search criteria. In case search task will be added so we can just add new arguments for existing formula







Always check and double-сheck all $ symbols when working with argument with different rows

$B$2:$B$241, not $B2:$B241.

