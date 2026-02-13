Attribute VB_Name = "Main"
' === Serial Number Generator ===

Function GenerateBaseSerial() As String
    Dim categoryCode As String, sourceCode As String, applicationCode As String
    Dim yearCode As String, materialCode As String, freqCode As String
    Dim typeCode As String, gainCode As String

    Select Case Range("C2").Value
        Case "Antenna": categoryCode = "A"
        Case "Cable Assembly": categoryCode = "C"
        Case "Smart Antenna": categoryCode = "S"
        Case "Module": categoryCode = "M"
        Case "Integration system": categoryCode = "I"
        Case "Outdoor antenna": categoryCode = "O"
        Case "Mechanic": categoryCode = "B"
        Case "Thermal & Heatsink": categoryCode = "T"
        Case Else: categoryCode = ""
    End Select

    Select Case Range("C3").Value
        Case "Lynwave": sourceCode = "L"
        Case "Purchased": sourceCode = "O"
        Case "OEM": sourceCode = "E"
        Case Else: sourceCode = ""
    End Select

    applicationCode = Range("C4").Value
    yearCode = Right(Range("C5").Value, 2)

    Select Case Range("C6").Value
        Case "PCB": materialCode = "P"
        Case "FPCB": materialCode = "F"
        Case "Metal": materialCode = "M"
        Case "Other": materialCode = "B"
        Case Else: materialCode = ""
    End Select

    Select Case Range("C7").Value
        Case "None": freqCode = "00"
        Case "LTE": freqCode = "01"
        Case "LoRa": freqCode = "02"
        Case "Z-wave": freqCode = "03"
        Case "DECT": freqCode = "04"
        Case "Wifi b/g/n": freqCode = "05"
        Case "低頻": freqCode = "06"
        Case "2G/3G": freqCode = "07"
        Case "NFC": freqCode = "08"
        Case "Wifi a/n/ac/ax": freqCode = "09"
        Case "GPS": freqCode = "10"
        Case "其他": freqCode = "11"
        Case "Numerous": freqCode = "12"
        Case "5GNR": freqCode = "15"
        Case "WiFi 6E": freqCode = "16"
        Case "GSM+IMT": freqCode = "21"
        Case "Wifi Dual-band": freqCode = "22"
        Case "GPRS": freqCode = "23"
        Case "WiFi Tri-band": freqCode = "24"
        Case Else: freqCode = ""
    End Select

    Select Case Range("C8").Value
        Case "Monopole": typeCode = "0"
        Case "Dipole": typeCode = "1"
        Case "PIFA": typeCode = "2"
        Case "Loop": typeCode = "3"
        Case "Chip": typeCode = "4"
        Case "Coil": typeCode = "5"
        Case "Numerous types": typeCode = "6"
        Case "Patch": typeCode = "7"
        Case "None": typeCode = "8"
        Case Else: typeCode = ""
    End Select

    Select Case Range("C9").Value
        Case "AA": gainCode = "AA"
        Case "1" To "99": gainCode = Format(Range("C9").Value, "00")
        Case Else: gainCode = ""
    End Select

    GenerateBaseSerial = categoryCode & sourceCode & applicationCode & yearCode & materialCode & "-" & freqCode & typeCode & gainCode
End Function

Function GetExternalSheet(yearCode As String, filePath As String) As Worksheet
    Dim wbExternal As Workbook
    Dim sheetName As String

    sheetName = "20" & yearCode & "成品BOM"
    On Error Resume Next
    Set wbExternal = Workbooks.Open(filePath)
    Set GetExternalSheet = wbExternal.Sheets(sheetName)
    On Error GoTo 0

    If GetExternalSheet Is Nothing Then
        MsgBox "Sheet '" & sheetName & "' not found.", vbExclamation
        wbExternal.Close False
    End If
End Function

Sub CopyColumnC(wsExternal As Worksheet, wsPastPN As Worksheet)
    Dim lastRow As Long
    lastRow = wsExternal.Cells(wsExternal.Rows.Count, 1).End(xlUp).Row
    wsExternal.Range("C3:C" & lastRow).Copy Destination:=wsPastPN.Range("A4")
End Sub

Function GetNextAvailable12thDigit(wsPastPN As Worksheet, BaseSerial As String) As String
    Dim usedChars As Collection, checkRow As Long, fullPN As String, nextChar As String
    Dim validChars As Variant, i As Long, baseLength As Long
    Dim wsGenerated As Worksheet

    validChars = Array("0", "1", "2", "3", "4", "5", "6", "7", "8", "9", _
                       "A", "B", "C", "D", "E", "F", "G", "H", "J", "K", _
                       "L", "M", "N", "P", "Q", "R", "S", "T", "U", "V", _
                       "W", "X", "Y", "Z")

    Set usedChars = New Collection
    baseLength = Len(BaseSerial)

    For checkRow = 4 To wsPastPN.Cells(wsPastPN.Rows.Count, 2).End(xlUp).Row
        fullPN = wsPastPN.Cells(checkRow, 2).Value
        If Left(fullPN, baseLength) = BaseSerial Then
            nextChar = Mid(fullPN, baseLength + 1, 1)
            On Error Resume Next: usedChars.Add nextChar, nextChar: On Error GoTo 0
        End If
    Next checkRow

    On Error Resume Next
    Set wsGenerated = ThisWorkbook.Sheets("Generated PNs")
    On Error GoTo 0

    If Not wsGenerated Is Nothing Then
        For checkRow = 2 To wsGenerated.Cells(wsGenerated.Rows.Count, 1).End(xlUp).Row
            fullPN = wsGenerated.Cells(checkRow, 1).Value
            If Left(fullPN, baseLength) = BaseSerial Then
                nextChar = Mid(fullPN, baseLength + 1, 1)
                On Error Resume Next: usedChars.Add nextChar, nextChar: On Error GoTo 0
            End If
        Next checkRow
    End If

    For i = LBound(validChars) To UBound(validChars)
        On Error Resume Next
        usedChars.Item validChars(i)
        If Err.Number <> 0 Then
            GetNextAvailable12thDigit = validChars(i)
            Exit Function
        End If
        Err.Clear: On Error GoTo 0
    Next i

    GetNextAvailable12thDigit = "?"
End Function

Sub PreparePastPNSheet(BaseSerial As String, yearCode As String)
    Dim wsPastPN As Worksheet

    On Error Resume Next
    Set wsPastPN = ThisWorkbook.Sheets("past PN")
    On Error GoTo 0

    If wsPastPN Is Nothing Then
        Set wsPastPN = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsPastPN.Name = "past PN"
    Else
        wsPastPN.Cells.Clear
    End If

    wsPastPN.Range("A1").Value = "Generated PN"
    wsPastPN.Range("A2").Value = BaseSerial
    wsPastPN.Range("A3").Value = "20" & yearCode & " past PN"
    wsPastPN.Range("A1:A3").Font.Bold = True
End Sub

Sub LogMatchingPNs(wsPastPN As Worksheet, BaseSerial As String, yearCode As String)
    Dim checkRow As Long, pasteRow As Long, fullPN As String

    wsPastPN.Range("B3").Value = "20" & yearCode & " past PN starting with Generated PN"
    pasteRow = 4
    For checkRow = 4 To wsPastPN.Cells(wsPastPN.Rows.Count, 1).End(xlUp).Row
        fullPN = wsPastPN.Cells(checkRow, 1).Value
        If Left(fullPN, Len(BaseSerial)) = BaseSerial Then
            wsPastPN.Cells(pasteRow, 2).Value = fullPN
            pasteRow = pasteRow + 1
        End If
    Next checkRow
End Sub

Sub EnsureGeneratedPNsSheet()
    Dim wsGenerated As Worksheet
    On Error Resume Next
    Set wsGenerated = ThisWorkbook.Sheets("Generated PNs")
    On Error GoTo 0

    If wsGenerated Is Nothing Then
        Set wsGenerated = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsGenerated.Name = "Generated PNs"
        wsGenerated
                wsGenerated.Range("A1").Value = "Generated PN"
        wsGenerated.Range("A1").Font.Bold = True
    End If
End Sub

Sub GenerateCheckAndStoreSerial()
    Dim BaseSerial As String, yearCode As String, filePath As String
    Dim wsExternal As Worksheet, wsPastPN As Worksheet, wsGenerated As Worksheet
    Dim nextDigit As String, fullSerial12 As String, cableCount As Long
    Dim suffix As String, fullPN As String, i As Long
    Dim existingPNs As Collection, logRow As Long
    Dim lastRowGen As Long

    ' Step 1: Extract year code and file path
    yearCode = Right(Sheets("Main").Range("C5").Value, 2)
    filePath = "C:\Users\LYN20241115\OneDrive - 綠億科技股份有限公司\桌面\複本 成品BOM.xls"

    ' Step 2: Generate base serial
    BaseSerial = GenerateBaseSerial()

    ' Step 3: Open external BOM sheet
    Set wsExternal = GetExternalSheet(yearCode, filePath)
    If wsExternal Is Nothing Then Exit Sub

    ' Step 4: Prepare "past PN" sheet
    PreparePastPNSheet BaseSerial, yearCode
    Set wsPastPN = ThisWorkbook.Sheets("past PN")

    ' Step 5: Copy column C from external sheet
    CopyColumnC wsExternal, wsPastPN
    wsExternal.Parent.Close SaveChanges:=False

    ' Step 6: Log matching PNs
    LogMatchingPNs wsPastPN, BaseSerial, yearCode

    ' Step 7: Ensure "Generated PNs" sheet exists
    Call EnsureGeneratedPNsSheet
    Set wsGenerated = ThisWorkbook.Sheets("Generated PNs")
    
    ' Step 8: Find next available 12th digit using column B of "past PN"
    nextDigit = GetNextAvailable12thDigit(wsPastPN, BaseSerial)
    fullSerial12 = BaseSerial & nextDigit
    
    ' Step 9: Determine suffix format based on cable count
    cableCount = Sheets("Main").Range("C10").Value
    Set existingPNs = New Collection
    
    ' Check for existing fullPNs with same fullSerial12 in both sheets
    For i = 4 To wsPastPN.Cells(wsPastPN.Rows.Count, 1).End(xlUp).Row
        If Left(wsPastPN.Cells(i, 1).Value, Len(fullSerial12)) = fullSerial12 Then
            On Error Resume Next
            existingPNs.Add wsPastPN.Cells(i, 1).Value, wsPastPN.Cells(i, 1).Value
            On Error GoTo 0
        End If
    Next i
    
    For i = 2 To wsGenerated.Cells(wsGenerated.Rows.Count, 1).End(xlUp).Row
        If Left(wsGenerated.Cells(i, 1).Value, Len(fullSerial12)) = fullSerial12 Then
            On Error Resume Next
            existingPNs.Add wsGenerated.Cells(i, 1).Value, wsGenerated.Cells(i, 1).Value
            On Error GoTo 0
        End If
    Next i
    
    ' Generate suffix based on cable count
    If cableCount <= 3 Then
        For i = 0 To 99
            suffix = Format(i, "00")
            fullPN = fullSerial12 & "-" & suffix
            On Error Resume Next
            existingPNs.Item fullPN
            If Err.Number <> 0 Then Exit For
            Err.Clear
        Next i
    Else
        For i = 0 To 25
            suffix = Chr(65 + i) ' A-Z
            fullPN = fullSerial12 & "-" & suffix
            On Error Resume Next
            existingPNs.Item fullPN
            If Err.Number <> 0 Then Exit For
            Err.Clear
        Next i
    End If

    ' Step 10: Display and store the full PN; TO DO: UPLOAD TO NAS
    Sheets("Main").Range("C1").Value = fullPN
    
    ' Log to "Generated PNs"
    lastRowGen = wsGenerated.Cells(wsGenerated.Rows.Count, 1).End(xlUp).Row + 1
    wsGenerated.Cells(lastRowGen, 1).Value = fullPN
    
    ' Log to column H and I in "Main" with headers
    With Sheets("Main")
        If .Range("H1").Value = "" Then .Range("H1").Value = "Generated PNs"
        If .Range("I1").Value = "" Then .Range("I1").Value = "Timestamp"
        
        logRow = .Cells(.Rows.Count, "H").End(xlUp).Row + 1
        If logRow < 2 Then logRow = 2 ' Ensure we don't overwrite header
        
        .Cells(logRow, "H").Value = fullPN
        .Cells(logRow, "I").Value = Format(Now, "yyyy-mm-dd hh:nn:ss")
        .Cells(logRow, "I").NumberFormat = "yyyy-mm-dd hh:mm:ss"
    End With
End Sub


