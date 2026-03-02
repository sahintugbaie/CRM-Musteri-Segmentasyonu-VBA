Attribute VB_Name = "Module1"

Sub Makro3()
Attribute Makro3.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Makro3 Makro
'

'
Sayfa1.Range("G2:G19946").ClearContents
Sayfa1.Range("M2:M19946").ClearContents
Sayfa1.Range("P2:P19946").ClearContents
Sayfa1.Range("Q2:P19946").ClearContents
Sayfa1.Range("S2:S19946").ClearContents


    Range("F2").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=MAX(C[-1])-RC[-1]"
    Range("F2").Select
    Selection.AutoFill Destination:=Range("F2:F19946")
    Range("F2:F19946").Select
    Range("G2").Select
    ActiveCell.FormulaR1C1 = "=((INT(5-PERCENTRANK(C[-1],RC[-1],1)*5)))"
    Range("G2").Select
    Selection.AutoFill Destination:=Range("G2:G19946")
    Range("G2:G19946").Select
    Range("L2").Select
    ActiveCell.FormulaR1C1 = "=SUM(RC[-2]:RC[-1])"
    Range("L2").Select
    Selection.AutoFill Destination:=Range("L2:L19946")
    Range("L2:L19946").Select
    Range("M2").Select
    ActiveCell.FormulaR1C1 = "=INT(PERCENTRANK(C[-1],RC[-1],1)*5)"
    Range("M2").Select
    Selection.AutoFill Destination:=Range("M2:M19946")
    Range("M2:M19946").Select
    Range("P2").Select
        ActiveCell.FormulaR1C1 = "=SUM(RC[-2]:RC[-1])"
    Range("P2").Select
    Selection.AutoFill Destination:=Range("P2:P19946")
    Range("P2:P19946").Select
    Range("Q2").Select
    ActiveCell.FormulaR1C1 = "=INT(PERCENTRANK(C[-1],RC[-1],1)*5)"
    Range("Q2").Select
    Selection.AutoFill Destination:=Range("Q2:Q19946")
    Range("Q2:Q19946").Select
    Range("S2").Select
     ActiveCell.FormulaR1C1 = "=CONCATENATE(RC[-12],RC[-6],RC[-2])"
    Range("S2").Select
    Selection.AutoFill Destination:=Range("S2:S19946")
    Range("S2:S19946").Select
End Sub

Sub segment()

For j = 3 To 148


If Sayfa2.Range("B" & j).Value = Sayfa2.Range("O5").Value Then

Sayfa2.Range("O6").Value = Sayfa2.Range("C" & j).Value
End If
  
  
Next j

End Sub

     
 
Sub rf_score_bul()


For i = 2 To 19946

  
If Sayfa1.Range("A" & i).Value = Sayfa2.Range("O4").Value Then

Sayfa2.Range("O5").Value = Sayfa1.Range("S" & i).Value
End If
  
  
Next i

End Sub
    
    
    


