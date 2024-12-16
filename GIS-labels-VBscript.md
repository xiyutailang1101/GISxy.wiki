Basic form: label the number of cut and plant for forest compartment (林班)
```VBscript
Function FindLabel ( [OBJECTID_3], [优势_1], [采伐亩], [采伐蓄] )
  num1 = CStr(Round( [采伐亩], 1))
  num2 = CStr(Round( [采伐蓄], 2))
  FindLabel = [OBJECTID_3] &"-"& [优势_1]   &vbnewline & "--------" &vbnewline&+ num1 &"亩"+"-"+num2
End Function
```
Code above are used to show how many trees was cut.

Code below shows how to mask specific labels. Label filter.

```VBscript
Function FindLabel ( [XIANG_NAME], [isFarm] )
if [isFarm] = 0 then
  Findlabel = [XIANG_NAME] 
else
  Findlabel = " "
end if
End Function
```