### home

|||
|---|---|
| ■ [TRIM Text](#TRIM)||

[home](#home)
### TRIM
```vba
   Do While Cells(r,1)<>""
      myArry(n) = Trim(Cells(r,7).text)
      a = ExtractElement(Cells(r,8),1,"-")
      c = InsertComma(ExtractElement(Cells(r,8),2,"-"))
      d = ExtractElement(c,1,",")
      myArry2(n) = a & "-" & d
      r = r+1
      n = n+1
   Loop
   
   On Error Resume Next
   For Each data In myArry   
       arry.Add data, data
   Next
```









