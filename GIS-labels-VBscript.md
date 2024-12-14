Basic form: label the number of cut and plant for forest compartment (林班)
```VBscript
Function FindLabel ( [OBJECTID_3], [优势_1], [采伐亩], [采伐蓄] )
  num = CStr(Round( [采伐亩], 2))
  FindLabel = [OBJECTID_3] &"-"& [优势_1]   &vbnewline & "--------" &vbnewline&+ [采伐亩] &"亩"+"-"+num
End Function
```
Code above are used to show how many trees was cut