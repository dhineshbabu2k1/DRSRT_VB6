Attribute VB_Name = "MDL"

Public ree As rdoEnvironment, DBCon, SD, BNKAC, BNKTYP
Public RCC As rdoConnection
Public CMD As Command, DBDT As Date, NWDT As Date, TM, maxp, PICLOC, MODCG, COMPNAM, SYSNAM, TCSYSNAM, DBCB As Double



Public Function rdoconn()
On Error Resume Next
Set ree = rdoEnvironments(0)
Set RCC = ree.OpenConnection("dsnrtMF", rdDriverNoPrompt, False, "uid=RTMF;pwd=SAI_BABA")
Set CMD = New Command
Set CMD.ActiveConnection = de.cn
CMD.CommandType = adCmdText
NWDT = Format(Now, "DD-MMM-YY")
Dim rr As rdoResultset, RR1 As rdoResultset
Set rr = RCC.OpenResultset("SELECT MAX(DAT) AS DBDT FROM DAYBOOK")
If rr!DBDT <> "" Then
DBDT = Format(rr!DBDT, "DD-MMM-YY")
    If DBDT > NWDT Then
    MsgBox "CHECK DATE. YOU ARE ENTERED WITH BEFORE DATE. " & DBDT, 16
    End
    End If
End If
Set RR1 = RCC.OpenResultset("SELECT NVL(SUM(RECEIPT-PAYMENT),0) AS CL FROM DAYBOOK ")
DBCB = RR1!cl

'If DateDiff("N", TM, Format(Now, "HH:MM")) > 9 Then End

End Function
Public Sub GetBankDet(BnkNm As String)
    BNKAC = 0
    BNKTYP = "S/B"
    
    If BnkNm = "IOB" Then
    BNKAC = 19024
    BNKTYP = "S/B"
    ElseIf BnkNm = "AB" Then
    BNKAC = 548
    BNKTYP = "S/B"
    ElseIf BnkNm = "SBI" Then
    BNKAC = 3866
    BNKTYP = "S/B"
    ElseIf BnkNm = "IB" Then
    BNKAC = 81326
    BNKTYP = "C/A"
    ElseIf BnkNm Then
    BNKAC = 26179
    BNKTYP = "C/A"
    
    End If
End Sub

Public Sub bind_dc(ByVal srcSQL As String, ByVal srcBindField As String, ByRef srcDC, Optional srcColBound As String, Optional ShowFirstRec As Boolean)
    Dim RS As New Recordset
    
    
    RS.CursorLocation = adUseClient
    RS.Open srcSQL, DBCon, adOpenStatic, adLockOptimistic
    
    With srcDC
        .ListField = srcBindField
        .BoundColumn = srcColBound
        Set .RowSource = RS
        'Display the first record
        If ShowFirstRec = True Then
            If Not RS.RecordCount < 1 Then
                .BoundText = RS.Fields(srcColBound)
                .Tag = RS.RecordCount & "*~~~~~*" & RS.Fields(srcColBound)
            Else
                .Tag = "0*~~~~~*0"
            End If
        End If
    End With
    Set RS = Nothing
End Sub
Public Function inwords(num As Long)

oNES = Array("One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine")
tens = Array("Ten", "Twenty", "Thirty", "Fourty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety")
teeNS = Array("Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen")
others = Array("Hundred", "Thousand", "Lakh", "Crore")
msg = ""
TXT = ""
CNT = 1
Do While num > 0
If CNT = 2 Then div = 10 Else div = 100
q = Int(num / div)
r = num Mod div
If r > 0 And CNT > 1 Then TXT = others(CNT - 2) & "  " & msg & "  " & TXT
If r > 0 And r < 10 Then
    msg = oNES(r - 1)
Else
    If r > 10 And r < 20 Then
        msg = teeNS((r Mod 10) - 1)
    ElseIf r <> 0 Then
        R1 = r Mod 10
        q1 = Int(r / 10)
        If R1 = 0 Then
            msg = tens(q1 - 1)
        Else
            msg = tens(q1 - 1) & oNES(R1 + -1)
        End If
    End If
End If
num = q
CNT = CNT + 1
Loop
If r > 0 And CNT > 1 Then TXT = msg & "  " & TXT
inwords = Trim(TXT) & " Rupees only."
End Function


