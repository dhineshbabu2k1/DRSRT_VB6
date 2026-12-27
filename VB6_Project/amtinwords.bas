Attribute VB_Name = "amtinwords"
Public amountinrupees
Public suma
Dim t1, t2, t3, t4, t5, t6, t7, t8, t9
Dim words
'Public SLBL
Dim ww
Public Sub PINT()
Dim l
t1 = ""
t2 = ""
t3 = ""
t4 = ""
t5 = ""
t6 = ""
t7 = ""
t8 = ""
t9 = ""
words = ""
suma = ""
Dim A

A = Val(amountinrupees)
ww = A
l = Len(A)

If l = 1 Then
t2 = Right(Val(amountinrupees), 1)
ElseIf l = 2 Then
t2 = Right(Val(amountinrupees), 2)
ElseIf l = 3 Then
t2 = Right(Val(amountinrupees), 2)
t3 = Left(Val(amountinrupees), 1)
ElseIf l = 4 Then
t2 = Right(Val(amountinrupees), 2)
t3 = Right(Val(amountinrupees), 3)
t3 = Left(t3, 1)
t4 = Left(Val(amountinrupees), 1)

ElseIf l = 5 Then
t2 = Right(Val(amountinrupees), 2)
t3 = Right(Val(amountinrupees), 3)
t3 = Left(t3, 1)
t4 = Left(Val(amountinrupees), 2)
ElseIf l = 6 Then
t2 = Right(Val(amountinrupees), 2)
t3 = Right(Val(amountinrupees), 3)
t3 = Left(t3, 1)
t4 = Right(Val(amountinrupees), 5)
t4 = Left(t4, 2)
t5 = Left(Val(amountinrupees), 1)
ElseIf l = 7 Then
t2 = Right(Val(amountinrupees), 2)
t3 = Right(Val(amountinrupees), 3)
t3 = Left(t3, 1)
t4 = Right(Val(amountinrupees), 5)
t4 = Left(t4, 2)
t5 = Left(Val(amountinrupees), 2)
End If
Call tens
Call hund
Call thous
Call lak
suma = t9 + t8 + t7 + t6


End Sub


Private Sub pwords()

If ww = 1 Then
words = "One"
ElseIf ww = 2 Then
words = "Two"
ElseIf ww = 3 Then
words = "Three"
ElseIf ww = 4 Then
words = "Four"
ElseIf ww = 5 Then
words = "Five"
ElseIf ww = 6 Then
words = "Six"
ElseIf ww = 7 Then
words = "Seven"
ElseIf ww = 8 Then
words = "Eight"
ElseIf ww = 9 Then
words = "Nine"
ElseIf ww = 10 Then
words = "Ten"
ElseIf ww = 11 Then
words = "Eleven"
ElseIf ww = 12 Then
words = "Twelve"
ElseIf ww = 13 Then
words = "Thirteen"
ElseIf ww = 14 Then
words = "Forteen"
ElseIf ww = 15 Then
words = "Fivfteen"
ElseIf ww = 16 Then
words = "Sixteen"
ElseIf ww = 17 Then
words = "Seventeen"
ElseIf ww = 18 Then
words = "Eighteen"
ElseIf ww = 19 Then
words = "Ninteen"
ElseIf ww = 20 Then
words = "Twenty"
ElseIf ww = 21 Then
words = "Twenty One"
ElseIf ww = 22 Then
words = "Twenty Two"
ElseIf ww = 23 Then
words = "Twenty Three"
ElseIf ww = 24 Then
words = "Twenty Four"
ElseIf ww = 25 Then
words = "Twenty Five"
ElseIf ww = 26 Then
words = "Twenty Six"
ElseIf ww = 27 Then
words = "Twenty Seven"
ElseIf ww = 28 Then
words = "Twenty Eight"
ElseIf ww = 29 Then
words = "Twenty Nine"
ElseIf ww = 30 Then
words = "Thirty"

ElseIf ww = 31 Then
words = "Thirty One"
ElseIf ww = 32 Then
words = "Thirty Two"
ElseIf ww = 33 Then
words = "Thirty Three"
ElseIf ww = 34 Then
words = "Thirty Four"
ElseIf ww = 35 Then
words = "Thirty Five"
ElseIf ww = 36 Then
words = "Thirty Six"
ElseIf ww = 37 Then
words = "Thirty Seven"
ElseIf ww = 38 Then
words = "Thirty Eight"
ElseIf ww = 39 Then
words = "Thirty Nine"
ElseIf ww = 40 Then
words = "Forty"

ElseIf ww = 41 Then
words = "Forty One"
ElseIf ww = 42 Then
words = "Forty Two"
ElseIf ww = 43 Then
words = "Forty Three"
ElseIf ww = 44 Then
words = "Forty Four"
ElseIf ww = 45 Then
words = "Forty Five"
ElseIf ww = 46 Then
words = "Forty Six"
ElseIf ww = 47 Then
words = "Forty Seven"
ElseIf ww = 48 Then
words = "Forty Eight"
ElseIf ww = 49 Then
words = "Forty Nine"
ElseIf ww = 50 Then
words = "Fifty"


ElseIf ww = 51 Then
words = "Fifty One"
ElseIf ww = 52 Then
words = "Fifty Two"
ElseIf ww = 53 Then
words = "Fifty Three"
ElseIf ww = 54 Then
words = "Fifty Four"
ElseIf ww = 55 Then
words = "Fifty Five"
ElseIf ww = 56 Then
words = "Fifty Six"
ElseIf ww = 57 Then
words = "Fifty Seven"
ElseIf ww = 58 Then
words = "Fifty Eight"
ElseIf ww = 59 Then
words = "Fifty Nine"
ElseIf ww = 60 Then
words = "Sixty"


ElseIf ww = 61 Then
words = "Sixty One"
ElseIf ww = 62 Then
words = "Sixty Two"
ElseIf ww = 63 Then
words = "Sixty Three"
ElseIf ww = 64 Then
words = "Sixty Four"
ElseIf ww = 65 Then
words = "Sixty Five"
ElseIf ww = 66 Then
words = "Sixty Six"
ElseIf ww = 67 Then
words = "Sixty Seven"
ElseIf ww = 68 Then
words = "Sixty Eight"
ElseIf ww = 69 Then
words = "Sixty Nine"
ElseIf ww = 70 Then
words = "Seventy"


ElseIf ww = 71 Then
words = "Seventy One"
ElseIf ww = 72 Then
words = "Seventy Two"
ElseIf ww = 73 Then
words = "Seventy Three"
ElseIf ww = 74 Then
words = "Seventy Four"
ElseIf ww = 75 Then
words = "Seventy Five"
ElseIf ww = 76 Then
words = "Seventy Six"
ElseIf ww = 77 Then
words = "Seventy Seven"
ElseIf ww = 78 Then
words = "Seventy Eight"
ElseIf ww = 79 Then
words = "Seventy Nine"
ElseIf ww = 80 Then
words = "Eighty"


ElseIf ww = 81 Then
words = "Eighty One"
ElseIf ww = 82 Then
words = "Eighty Two"
ElseIf ww = 83 Then
words = "Eighty Three"
ElseIf ww = 84 Then
words = "Eighty Four"
ElseIf ww = 85 Then
words = "Eighty Five"
ElseIf ww = 86 Then
words = "Eighty Six"
ElseIf ww = 87 Then
words = "Eighty Seven"
ElseIf ww = 88 Then
words = "Eighty Eight"
ElseIf ww = 89 Then
words = "Eighty Nine"
ElseIf ww = 90 Then
words = "Ninty"

ElseIf ww = 91 Then
words = "Ninty One"
ElseIf ww = 92 Then
words = "Ninty Two"
ElseIf ww = 93 Then
words = "Ninty Three"
ElseIf ww = 94 Then
words = "Ninty Four"
ElseIf ww = 95 Then
words = "Ninty Five"
ElseIf ww = 96 Then
words = "Ninty Six"
ElseIf ww = 97 Then
words = "Ninty Seven"
ElseIf ww = 98 Then
words = "Ninty Eight"
ElseIf ww = 99 Then
words = "Ninty Nine"
End If


End Sub

Private Sub tens()
ww = 0
words = ""
ww = Val(t2)
Call pwords
t6 = words + " Rupees Only"

End Sub
Private Sub hund()
If Val(t2) > 0 Then
If Val(t3) > 0 Then
ww = 0
words = ""
ww = Val(t3)
Call pwords
t7 = words + " hundred and  "
End If
Else
If Val(t3) > 0 Then
ww = 0
words = ""
ww = Val(t3)
Call pwords
t7 = words + " hundred "
End If
End If

End Sub

Private Sub thous()
If Val(t4) > 0 Then

ww = 0
words = ""
ww = Val(t4)
Call pwords
t8 = words + " thousand "
End If

End Sub
Private Sub lak()
If Val(t5) > 0 Then
ww = 0
words = ""
ww = Val(t5)
Call pwords
t9 = words + " lakhs "
End If

End Sub

