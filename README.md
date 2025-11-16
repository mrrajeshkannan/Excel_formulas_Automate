# Excel_formulas_Automate
My reference excel related formulas and excel automation


#  Sorting in character cells :-


<img width="189" height="289" alt="image" src="https://github.com/user-attachments/assets/7c765cc2-0c79-4f8f-8488-b732cbea8a0a" />
Sorting in character cell is prity chalenges you can use the formula to A to B column.


```
=TEXT(--LEFT(A1, SUMPRODUCT(--ISNUMBER(--MID(A1,ROW($1:$5),1)))),"00") &
MID(A1, SUMPRODUCT(--ISNUMBER(--MID(A1,ROW($1:$5),1)))+1, 50)

```
