Attribute VB_Name = "SortWritPetition"
Sub SortWritPetitionData()
    '
    ' SortWritPetitionData Macro
    ' Sorts Writ Petition data by custom office order
    '
    
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim sortOrder As Variant
    Dim dataRange As Range
    Dim grandTotalRow As Long
    Dim tempRow As Range
    
    ' Define the custom sort order
    sortOrder = Array( _
        "DC OFFICE DHARWAD", _
        "AC OFFICE DHARWAD", _
        "TALUK OFFICE ALNAVAR", _
        "TALUK OFFICE ANNIGERI", _
        "TALUK OFFICE DHARWAD", _
        "TALUK OFFICE HUBLI", _
        "TALUK OFFICE HUBLI NAGAR", _
        "TALUK OFFICE KALGATAGI", _
        "TALUK OFFICE KUNDGOL", _
        "TALUK OFFICE NAVALGUND", _
        "DDLR OFFICE DHARWAD", _
        "ADLR City Survey office Dharwad", _
        "ADLR CITY SURVEY OFFICE HUBLI", _
        "ADLR OFFICE ANNIGERI", _
        "ADLR OFFICE DHARWAD", _
        "ADLR OFFICE HUBLI", _
        "ADLR OFFICE HUBLI NAGAR", _
        "ADLR OFFICE KUNDGOL", _
        "ADLR OFFICE NAVALGUND")
    
    ' Set reference to active worksheet
    Set ws = ActiveSheet
    
    ' Find the last row with data
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' Find Grand Total row
    grandTotalRow = 0
    For i = lastRow To 1 Step -1
        If ws.Cells(i, 1).Value = "Grand Total" Then
            grandTotalRow = i
            Exit For
        End If
    Next i
    
    ' Add helper column for sort order
    Dim helperCol As Long
    helperCol = ws.UsedRange.Columns.Count + 1
    
    ' Fill helper column with sort order indices
    For i = 1 To lastRow
        If ws.Cells(i, 1).Value <> "Grand Total" And ws.Cells(i, 1).Value <> "" Then
            ' Find the index in sortOrder array
            Dim j As Long
            Dim found As Boolean
            found = False
            
            For j = LBound(sortOrder) To UBound(sortOrder)
                If ws.Cells(i, 1).Value = sortOrder(j) Then
                    ws.Cells(i, helperCol).Value = j
                    found = True
                    Exit For
                End If
            Next j
            
            ' If not found in sort order, set high value to place at end
            If Not found Then
                ws.Cells(i, helperCol).Value = 999
            End If
        End If
    Next i
    
    ' Set data range (excluding headers and Grand Total)
    Dim dataStart As Long
    dataStart = 1
    
    ' Find actual data start (skip header rows)
    For i = 1 To lastRow
        If ws.Cells(i, 1).Value <> "" And ws.Cells(i, 1).Value <> "Department Names" Then
            dataStart = i
            Exit For
        End If
    Next i
    
    ' Sort data if we have rows to sort
    If dataStart < lastRow Then
        ' Determine sort range (exclude Grand Total if present)
        Dim sortEndRow As Long
        If grandTotalRow > 0 Then
            sortEndRow = grandTotalRow - 1
        Else
            sortEndRow = lastRow
        End If
        
        ' Create sort range
        Set dataRange = ws.Range(ws.Cells(dataStart, 1), ws.Cells(sortEndRow, helperCol))
        
        ' Sort by helper column
        With ws.Sort
            .SortFields.Clear
            .SortFields.Add Key:=ws.Columns(helperCol), Order:=xlAscending
            .SetRange dataRange
            .Header = xlNo
            .MatchCase = False
            .Orientation = xlTopToBottom
            .Apply
        End With
    End If
    
    ' Delete helper column
    ws.Columns(helperCol).Delete
    
    ' Show completion message
    MsgBox "Writ Petition data sorted successfully!" & vbCrLf & _
           "Offices arranged in custom order.", vbInformation, "Sort Complete"
    
End Sub

Sub DisplaySortOrder()
    '
    ' DisplaySortOrder Macro
    ' Displays the sort order that will be applied
    '
    
    Dim sortOrder As Variant
    Dim message As String
    Dim i As Long
    
    sortOrder = Array( _
        "DC OFFICE DHARWAD", _
        "AC OFFICE DHARWAD", _
        "TALUK OFFICE ALNAVAR", _
        "TALUK OFFICE ANNIGERI", _
        "TALUK OFFICE DHARWAD", _
        "TALUK OFFICE HUBLI", _
        "TALUK OFFICE HUBLI NAGAR", _
        "TALUK OFFICE KALGATAGI", _
        "TALUK OFFICE KUNDGOL", _
        "TALUK OFFICE NAVALGUND", _
        "DDLR OFFICE DHARWAD", _
        "ADLR City Survey office Dharwad", _
        "ADLR CITY SURVEY OFFICE HUBLI", _
        "ADLR OFFICE ANNIGERI", _
        "ADLR OFFICE DHARWAD", _
        "ADLR OFFICE HUBLI", _
        "ADLR OFFICE HUBLI NAGAR", _
        "ADLR OFFICE KUNDGOL", _
        "ADLR OFFICE NAVALGUND")
    
    message = "Sort Order Applied:" & vbCrLf & vbCrLf
    
    For i = LBound(sortOrder) To UBound(sortOrder)
        message = message & (i + 1) & ". " & sortOrder(i) & vbCrLf
    Next i
    
    MsgBox message, vbInformation, "Custom Sort Order"
    
End Sub
