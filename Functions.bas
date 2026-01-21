Attribute VB_Name = "Functions"
Option Explicit

Public Declare Function DeleteFile Lib "kernel32" Alias "DeleteFileA" (ByVal lpFileName As String) As Long

Function crypt(Action As String, Key As String, Src As String) As String
Dim Count As Integer, KeyPos As Integer, KeyLen As Integer, SrcAsc As Integer, dest As String, offset As Integer, TmpSrcAsc, SrcPos
KeyLen = Len(Key)

If Action = "E" Then
    Randomize
    offset = (Rnd * 10000 Mod 255) + 1

    dest = Hex$(offset)  ' problem with "offset" of single digit hex numbers
    ' when decodeing, decode procedure is looking for 2 digits, whereis lower number produce single digit hex numbers (ie 1,2,3,12...)
    If Len(dest) = 1 Then   ' adds 0 in front of single digit hex numbers
        dest = "0" + dest
    End If

    For SrcPos = 1 To Len(Src)
        SrcAsc = (Asc(Mid$(Src, SrcPos, 1)) + offset) Mod 255
        If KeyPos < KeyLen Then KeyPos = KeyPos + 1 Else KeyPos = 1
        'Fill Dest$ with HEX representation of Encrypted field
        'Hex used to keep nasties such as eof or lf from mangling stream
        'Use format$ to make Hex$ return " 0" instead of "0" when the same
        'values are Xor'ed together (Null) - keeps placeholder for decrypt
        SrcAsc = SrcAsc Xor Asc(Mid$(Key, KeyPos, 1))
        dest = dest + Format$(Hex$(SrcAsc), "@@")
        offset = SrcAsc

    Next

ElseIf Action = "D" Then
    offset = Val("&H" + Left$(Src, 2))
    For SrcPos = 3 To Len(Src) Step 2
        SrcAsc = Val("&H" + Trim(Mid$(Src, SrcPos, 2)))
        If KeyPos < KeyLen Then KeyPos = KeyPos + 1 Else KeyPos = 1
        TmpSrcAsc = SrcAsc Xor Asc(Mid$(Key, KeyPos, 1))
        If TmpSrcAsc <= offset Then
            TmpSrcAsc = 255 + TmpSrcAsc - offset
        Else
            TmpSrcAsc = TmpSrcAsc - offset
        End If
        dest = dest + Chr(TmpSrcAsc)
        offset = SrcAsc
    Next

End If
crypt = dest
End Function

Function Neartenb(pvalue As Currency) As Currency

Neartenb = Int(((pvalue / 100) + 0.05) * 10) * 10 'CLng(pvalue / 10) * 10

End Function

Function Nearten(pvalue As Variant) As Currency

'Dim lint As Long
'Dim lstr As String

'lint = Int(pvalue)
'lstr = Str(lint)

'If Val(Right(lstr, 1)) < 5 Then
'    lstr = Left(lstr, Len(lstr) - 1) & "0"
'Else
'    If Val(Right(Left(lstr, Len(lstr) - 1), 1)) = 9 Then
'        lstr = Left(lstr, Len(lstr) - 3) & (Val(Right(Left(lstr, Len(lstr) - 2), 1)) + 1) & "0" & "0"
'    Else
'        lstr = Left(lstr, Len(lstr) - 2) & (Val(Right(Left(lstr, Len(lstr) - 1), 1)) + 1) & "0"
'    End If
'End If

Nearten = CLng(pvalue / 10) * 10 'Val(lstr)

End Function

Public Function English(ByVal N As Currency) As String
    Const THOUSAND = 1000@
    Const MILLION = THOUSAND * THOUSAND
    Const BILLION = THOUSAND * MILLION
    Const TRILLION = THOUSAND * BILLION

    If (N = 0@) Then English = "zero": Exit Function

    Dim Buf As String: If (N < 0@) Then Buf = "negative " Else Buf = ""
    Dim Frac As Currency: Frac = Abs(N - Fix(N))
    If (N < 0@ Or Frac <> 0@) Then N = Abs(Fix(N))
    Dim AtLeastONE As Integer: AtLeastONE = N >= 1

    If (N >= TRILLION) Then
        Debug.Print N
        Buf = Buf & EnglishDigitGroup(Int(N / TRILLION)) & " Trillion"
        N = N - Int(N / TRILLION) * TRILLION ' Mod overflows
        If (N >= 1@) Then Buf = Buf & " "
    End If
    
    If (N >= BILLION) Then
        Debug.Print N
        Buf = Buf & EnglishDigitGroup(Int(N / BILLION)) & " Billion"
        N = N - Int(N / BILLION) * BILLION ' Mod still overflows
        If (N >= 1@) Then Buf = Buf & " "
    End If

    If (N >= MILLION) Then
        Debug.Print N
        Buf = Buf & EnglishDigitGroup(N \ MILLION) & " Million"
        N = N Mod MILLION
        If (N >= 1@) Then Buf = Buf & " "
    End If

    If (N >= THOUSAND) Then
        Debug.Print N
        Buf = Buf & EnglishDigitGroup(N \ THOUSAND) & " Thousand"
        N = N Mod THOUSAND
        If (N >= 1@) Then Buf = Buf & " "
    End If

    If (N >= 1@) Then
        Debug.Print N
        Buf = Buf & EnglishDigitGroup(N)
    End If

    If (Frac = 0@) Then
        'Buf = Buf & " exactly"
        'Buf = Buf & " PESOS ONLY"
        Buf = Buf & " Pesos"
    ElseIf (Int(Frac * 100@) = Frac * 100@) Then
        If AtLeastONE Then Buf = Buf & " Pesos and "
        Buf = Buf & Format$(Frac * 100@, "00") & "/100" '& " ONLY"
    Else
        If AtLeastONE Then Buf = Buf & " and "
        Buf = Buf & Format$(Frac * 10000@, "0000") & "/10000" '& " ONLY"
    End If

    English = Buf
End Function

Private Function EnglishDigitGroup(ByVal N As Integer) As String
    Const HUNDRED = " Hundred"
    Const ONE = "One"
    Const TWO = "Two"
    Const THREE = "Three"
    Const FOUR = "Four"
    Const FIVE = "Five"
    Const SIX = "Six"
    Const SEVEN = "Seven"
    Const EIGHT = "Eight"
    Const NINE = "Nine"
    Dim Buf As String: Buf = ""
    Dim Flag As Integer: Flag = False

    'Do hundreds
    Select Case (N \ 100)
    Case 0: Buf = "":  Flag = False
    Case 1: Buf = ONE & HUNDRED: Flag = True
    Case 2: Buf = TWO & HUNDRED: Flag = True
    Case 3: Buf = THREE & HUNDRED: Flag = True
    Case 4: Buf = FOUR & HUNDRED: Flag = True
    Case 5: Buf = FIVE & HUNDRED: Flag = True
    Case 6: Buf = SIX & HUNDRED: Flag = True
    Case 7: Buf = SEVEN & HUNDRED: Flag = True
    Case 8: Buf = EIGHT & HUNDRED: Flag = True
    Case 9: Buf = NINE & HUNDRED: Flag = True
    End Select
   
    If (Flag <> False) Then N = N Mod 100
    If (N > 0) Then
        If (Flag <> False) Then Buf = Buf & " "
    Else
        EnglishDigitGroup = Buf
        Exit Function
    End If
      
    'Do tens (except teens)
    Select Case (N \ 10)
    Case 0, 1: Flag = False
    Case 2: Buf = Buf & "Twenty": Flag = True
    Case 3: Buf = Buf & "Thirty": Flag = True
    Case 4: Buf = Buf & "Forty": Flag = True
    Case 5: Buf = Buf & "Fifty": Flag = True
    Case 6: Buf = Buf & "Sixty": Flag = True
    Case 7: Buf = Buf & "Seventy": Flag = True
    Case 8: Buf = Buf & "Eighty": Flag = True
    Case 9: Buf = Buf & "Ninety": Flag = True
    End Select
   
    If (Flag <> False) Then N = N Mod 10
    If (N > 0) Then
        'If (Flag <> False) Then Buf = Buf & "-"
        If (Flag <> False) Then Buf = Buf & " "
    Else
        EnglishDigitGroup = Buf
        Exit Function
    End If
    
    'Do ones and teens
    Select Case (N)
    Case 0: ' do nothing
    Case 1: Buf = Buf & ONE
    Case 2: Buf = Buf & TWO
    Case 3: Buf = Buf & THREE
    Case 4: Buf = Buf & FOUR
    Case 5: Buf = Buf & FIVE
    Case 6: Buf = Buf & SIX
    Case 7: Buf = Buf & SEVEN
    Case 8: Buf = Buf & EIGHT
    Case 9: Buf = Buf & NINE
    Case 10: Buf = Buf & "Ten"
    Case 11: Buf = Buf & "Eleven"
    Case 12: Buf = Buf & "Twelve"
    Case 13: Buf = Buf & "Thirteen"
    Case 14: Buf = Buf & "Fourteen"
    Case 15: Buf = Buf & "Fifteen"
    Case 16: Buf = Buf & "Sixteen"
    Case 17: Buf = Buf & "Seventeen"
    Case 18: Buf = Buf & "Eighteen"
    Case 19: Buf = Buf & "Nineteen"
    End Select

    EnglishDigitGroup = Buf
End Function

