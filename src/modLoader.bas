Option Explicit

Public Sub LoadData_ToSKUSheet(ByVal wb As Workbook)
    Dim cfg As AutoLoadConfig, wsNorm As Worksheet
    Dim skus As Object, sku As Variant
    On Error GoTo Failed
    cfg = ReadConfig(wb)
    Set wsNorm = EnsureNormalizedSheet(wb, cfg)
    If wsNorm Is Nothing Then Exit Sub
    Set skus = NormalizedSkus(wsNorm)
    RequireBatch wb, cfg, wsNorm, skus, False
    SetBatchProperty wsNorm, "GC_BatchLoaded", "NO"
    ' Preflight all destinations before clearing any of them.
    For Each sku In skus.Keys
        ReadSkuConfig wb, cfg, CStr(sku)
        LoadOneSku wb, cfg, True
    Next sku
    For Each sku In skus.Keys
        ReadSkuConfig wb, cfg, CStr(sku)
        LoadOneSku wb, cfg, False
    Next sku
    SetBatchProperty wsNorm, "GC_BatchLoaded", "YES"
    MsgBox "Load Data completed. Platform: " & cfg.ShopCode & "; SKUs: " & skus.Count, vbInformation
    Exit Sub
Failed:
    MsgBox "Load Data stopped: " & Err.Description & vbCrLf & "XML export is blocked until Load Data succeeds.", vbExclamation
End Sub

Private Sub LoadOneSku(ByVal wb As Workbook, ByRef cfg As AutoLoadConfig, ByVal validateOnly As Boolean)
    Dim wsOutput As Worksheet
    Dim wsNorm As Worksheet
    Dim lastRow As Long
    Dim totalCopiesPerSet As Long
    Dim i As Long, outRow As Long, dataSetCount As Long
    Dim startCol As Long, destCol As Long
    Dim tempValue As String
    Dim rawOID As String
    Dim rawBarcode As String
    Dim encodedBarcode As String
    Dim j As Long
    Dim copyCount As Long
    Dim copyIdx As Long
    Dim colDATE As Long, colSHOP As Long, ColSku As Long, colFN As Long
    Dim rowNum As Long
    Dim setIndex As Long, fieldCol As Long
    Dim totalSets As Double

    ' Calculate configuration values before validating them.
    totalCopiesPerSet = cfg.CopyNameA + cfg.CopyNameB + cfg.CopyNameC + cfg.CopyNameD + cfg.CopyOID + cfg.CopyBarcode

    If cfg.SetsPerRow <= 0 Then
        Err.Raise vbObjectError + 2200, , "Invalid sets per row for SKU: " & cfg.sku
    End If

    If cfg.CopyNameA < 0 Or cfg.CopyNameB < 0 Or cfg.CopyNameC < 0 Or _
       cfg.CopyNameD < 0 Or cfg.CopyOID < 0 Or cfg.CopyBarcode < 0 Then
        Err.Raise vbObjectError + 2201, , "Negative copy count for SKU: " & cfg.sku
    End If

    If totalCopiesPerSet <= 0 Then
        Err.Raise vbObjectError + 2202, , "No output copies for SKU: " & cfg.sku
    End If
    Set wsNorm = EnsureNormalizedSheet(wb, cfg)
    If wsNorm Is Nothing Then Err.Raise vbObjectError + 2203, , "Invalid NormalizedInput schema."
    
    If cfg.sku = "" Then
        Err.Raise vbObjectError + 2204, , "Empty SKU."
    End If

    On Error Resume Next
    Set wsOutput = wb.Sheets(cfg.sku)
    On Error GoTo 0
    
    If wsOutput Is Nothing Then
        Err.Raise vbObjectError + 2205, , "Sheet '" & cfg.sku & "' does not exist."
    End If

    colDATE = GetHeaderColumn(wsOutput, "DATE")
    colSHOP = GetHeaderColumn(wsOutput, "SHOP")
    ColSku = GetHeaderColumn(wsOutput, "SKU")
    colFN = GetHeaderColumn(wsOutput, "FN")

    If colDATE = 0 Or colSHOP = 0 Or ColSku = 0 Or colFN = 0 Then
        Err.Raise vbObjectError + 2206, , cfg.sku & ": Missing DATE, SHOP, SKU or FN."
    End If

    ' Check the template before clearing existing output.
    If cfg.SetsPerRow > wsOutput.Columns.Count \ totalCopiesPerSet Then
        Err.Raise vbObjectError + 2207, , cfg.sku & ": Output exceeds the worksheet column limit."
    End If

    fieldCol = cfg.SetsPerRow * totalCopiesPerSet
    If colDATE <= fieldCol Or colSHOP <= fieldCol Or ColSku <= fieldCol Or colFN <= fieldCol Then
        Err.Raise vbObjectError + 2208, , cfg.sku & ": DATE, SHOP, SKU and FN must follow all output sets."
    End If

    For setIndex = 0 To cfg.SetsPerRow - 1
        fieldCol = setIndex * totalCopiesPerSet + _
                   cfg.CopyNameA + cfg.CopyNameB + cfg.CopyNameC + cfg.CopyNameD + 1
        For j = 1 To cfg.CopyOID
            If Right$(Replace$(UCase$(Trim$(CStr(wsOutput.Cells(1, fieldCol).value))), "_", "-"), 4) <> "-OID" Then
                Err.Raise vbObjectError + 2209, , cfg.sku & ": Expected Nx_OID or Nx-OID in column " & fieldCol
            End If
            fieldCol = fieldCol + 1
        Next j
        For j = 1 To cfg.CopyBarcode
            If Right$(Replace$(UCase$(Trim$(CStr(wsOutput.Cells(1, fieldCol).value))), "_", "-"), 3) <> "-BC" Then
                Err.Raise vbObjectError + 2210, , cfg.sku & ": Expected Nx_BC or Nx-BC in column " & fieldCol
            End If
            fieldCol = fieldCol + 1
        Next j
    Next setIndex

    lastRow = wsNorm.Cells(wsNorm.rows.Count, "G").End(xlUp).Row
    If lastRow < 2 Then
        Err.Raise vbObjectError + 2211, , "No normalized data. Run Translate Input first."
    End If

    If wsOutput.ProtectContents Then Err.Raise vbObjectError + 2212, , "Protected output sheet: " & cfg.sku
    For i = 2 To lastRow
        If StrComp(Trim$(CStr(wsNorm.Cells(i, "A").Value2)), cfg.sku, vbTextCompare) = 0 Then
            copyCount = CLng(Val(wsNorm.Cells(i, "H").Value2))
            If copyCount <= 0 Then Err.Raise vbObjectError + 2213, , "Invalid normalized Qty on row " & i
            totalSets = totalSets + copyCount
            ' Validate barcode encoding before clearing destinations.
            If cfg.CopyBarcode > 0 Then encodedBarcode = CODE128_LIBRE(CStr(wsNorm.Cells(i, "G").Value2))
        End If
    Next i
    If totalSets = 0 Or totalSets > CDbl(wsOutput.Rows.Count - 1) * cfg.SetsPerRow Then
        Err.Raise vbObjectError + 2214, , "Invalid output row count for SKU: " & cfg.sku
    End If
    If validateOnly Then Exit Sub

    wsOutput.rows("2:" & wsOutput.rows.Count).ClearContents

    outRow = 2
    dataSetCount = 0
        
    For i = 2 To lastRow
        If UCase$(Trim$(CStr(wsNorm.Cells(i, "A").value))) = UCase$(cfg.sku) Then
        
            copyCount = CLng(Val(wsNorm.Cells(i, "H").value))
            If copyCount <= 0 Then copyCount = 1
            
            rawOID = CStr(wsNorm.Cells(i, "F").value)
            rawBarcode = CStr(wsNorm.Cells(i, "G").value)
            
            If rawBarcode <> "" And cfg.CopyBarcode > 0 Then
                encodedBarcode = CODE128_LIBRE(rawBarcode)
            Else
                encodedBarcode = ""
            End If
            
            For copyIdx = 1 To copyCount
                startCol = (dataSetCount Mod cfg.SetsPerRow) * totalCopiesPerSet + 1

                If dataSetCount > 0 And (dataSetCount Mod cfg.SetsPerRow) = 0 Then
                    outRow = outRow + 1
                End If

                destCol = startCol

                tempValue = wsNorm.Cells(i, "B").value
                For j = 1 To cfg.CopyNameA
                    If cfg.HasHeader And j = cfg.CopyNameA Then
                        wsOutput.Cells(outRow, destCol).value = HeaderNameFromNameA(tempValue)
                    Else
                        wsOutput.Cells(outRow, destCol).value = tempValue
                    End If
                    destCol = destCol + 1
                Next j

                tempValue = wsNorm.Cells(i, "C").value
                For j = 1 To cfg.CopyNameB
                    wsOutput.Cells(outRow, destCol).value = tempValue
                    destCol = destCol + 1
                Next j

                tempValue = wsNorm.Cells(i, "D").value
                For j = 1 To cfg.CopyNameC
                    wsOutput.Cells(outRow, destCol).value = tempValue
                    destCol = destCol + 1
                Next j

                tempValue = wsNorm.Cells(i, "E").value
                For j = 1 To cfg.CopyNameD
                    wsOutput.Cells(outRow, destCol).value = tempValue
                    destCol = destCol + 1
                Next j

                For j = 1 To cfg.CopyOID
                    wsOutput.Cells(outRow, destCol).NumberFormat = "@"
                    wsOutput.Cells(outRow, destCol).value = rawOID
                    destCol = destCol + 1
                Next j

                For j = 1 To cfg.CopyBarcode
                    wsOutput.Cells(outRow, destCol).value = encodedBarcode
                    destCol = destCol + 1
                Next j

                dataSetCount = dataSetCount + 1
            Next copyIdx
        End If
    Next i

    For rowNum = 2 To outRow
        wsOutput.Cells(rowNum, colDATE).value = cfg.DateYMD
        wsOutput.Cells(rowNum, colSHOP).value = cfg.ShopCode
        wsOutput.Cells(rowNum, ColSku).value = cfg.skuCode
        wsOutput.Cells(rowNum, colFN).value = cfg.DateMMDD & "-" & cfg.ShopCode & "-" & cfg.sku & "-" & Format$(rowNum - 1, "00")
    Next rowNum

End Sub


' Only the final Name A copy in each set uses the first space-delimited word.
' Keep normalized names and all other copies unchanged.
Private Function HeaderNameFromNameA(ByVal fullName As String) As String
    Dim trimmedName As String, firstSpace As Long
    trimmedName = Trim$(fullName)
    firstSpace = InStr(1, trimmedName, " ", vbBinaryCompare)
    If firstSpace > 0 Then
        HeaderNameFromNameA = Left$(trimmedName, firstSpace - 1)
    Else
        HeaderNameFromNameA = trimmedName
    End If
End Function

Public Sub ClearData_BySKU(ByVal wb As Workbook)
    Dim cleared As Long
    On Error GoTo Failed
    cleared = ClearSkuOutputData(wb)
    If cleared = 0 Then
        MsgBox "No SKUs found in Database.", vbExclamation
    Else
        MsgBox "Data cleared for all Database SKUs. Sheets: " & cleared, vbInformation
    End If
    Exit Sub
Failed:
    MsgBox "Clear Data stopped: " & Err.Description, vbExclamation
End Sub

' Raises errors to the caller so Translate cannot continue after a failed clear.
' Validate every destination, including normalized output when requested,
' before clearing any cell contents.
Public Function ClearSkuOutputData(ByVal wb As Workbook, Optional ByVal clearNormalized As Boolean = False) As Long
    Dim ws As Worksheet, wsNorm As Worksheet, wsDatabase As Worksheet
    Dim skus As Object, sku As Variant
    Dim r As Long, skuName As String

    Set wsDatabase = wb.Worksheets("Database")
    Set wsNorm = wb.Worksheets("NormalizedInput")
    If clearNormalized And wsNorm.ProtectContents Then
        Err.Raise vbObjectError + 2219, , "Protected output sheet: NormalizedInput"
    End If
    If StrComp(Trim$(CStr(wsDatabase.Range("A1").Value2)), "SKU", vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 2216, , "Database!A1 must be SKU."
    End If
    Set skus = CreateObject("Scripting.Dictionary")
    skus.CompareMode = vbTextCompare
    For r = 2 To wsDatabase.Cells(wsDatabase.Rows.Count, "A").End(xlUp).Row
        skuName = Trim$(CStr(wsDatabase.Cells(r, "A").Value2))
        If skuName <> "" Then skus(skuName) = True
    Next r
    If skus.Count = 0 Then
        Exit Function
    End If
    ' Preflight all Database SKU sheets, independent of input and batch state.
    For Each sku In skus.Keys
        Select Case UCase$(CStr(sku))
            Case "DATABASE", "AUTOLOAD-INPUT", "NORMALIZEDINPUT", "VERSION"
                Err.Raise vbObjectError + 2217, , "Reserved worksheet name in Database SKU list: " & CStr(sku)
        End Select
        Set ws = wb.Worksheets(CStr(sku))
        If ws.ProtectContents Then Err.Raise vbObjectError + 2215, , "Protected output sheet: " & CStr(sku)
        If GetHeaderColumn(ws, "DATE") = 0 Or GetHeaderColumn(ws, "SHOP") = 0 Or _
           GetHeaderColumn(ws, "SKU") = 0 Or GetHeaderColumn(ws, "FN") = 0 Then
            Err.Raise vbObjectError + 2218, , "Invalid SKU output sheet: " & CStr(sku)
        End If
    Next sku
    SetBatchProperty wsNorm, "GC_BatchLoaded", "NO"
    If clearNormalized Then
        SetBatchProperty wsNorm, "GC_BatchReady", "NO"
        wsNorm.rows("2:" & wsNorm.rows.Count).ClearContents
    End If
    For Each sku In skus.Keys
        Set ws = wb.Worksheets(CStr(sku))
        ws.rows("2:" & ws.rows.Count).ClearContents
    Next sku
    ClearSkuOutputData = skus.Count
End Function

Private Function GetHeaderColumn(ws As Worksheet, ByVal headerName As String) As Long
    Dim lastCol As Long
    Dim colIdx As Long
    
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    
    For colIdx = 1 To lastCol
        If UCase$(Trim$(CStr(ws.Cells(1, colIdx).value))) = UCase$(headerName) Then
            GetHeaderColumn = colIdx
            Exit Function
        End If
    Next colIdx
    
    GetHeaderColumn = 0
End Function
