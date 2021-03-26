### home

|||
|---|---|
| ■ [IsInArray](#IsInArray) ||

[home](#home)
### IsInArray
- if = -1 mean not in Array
```vba
   Function IsInArray(stringToBeFound As String, arr As Variant) As Boolean
   
        IsInArray = (UBound(Filter(arr, stringToBeFound)) > -1)

   End Function
```








