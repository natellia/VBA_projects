Attribute VB_Name = "Module7"
Sub newStyle()
    Dim sheetname As String
    sheetname = ActiveSheet.name

    Dim myDynamicEntries As Collection
    Set myDynamicEntries = New Collection

    Dim EntryObj As Entry
    Dim ws As Worksheet
    Dim factor As Variant

    ' Find last row in column C starting at C2
    Dim lastRow As Long
    With Worksheets(sheetname)
        lastRow = .Cells(.Rows.count, "C").End(xlUp).row
    End With

    Dim rng As Range
    Dim row As Range

    ' Populate the dictionary of factoring companies
    Worksheets("CustDirectory").Activate
    Set rng = Range("A2:C28")

    Dim factorList As Object
    Set factorList = CreateObject("Scripting.Dictionary")

    For Each row In rng.Rows
        factorList(row.Cells(1, 2).Value) = True
    Next row

    ' Set up main sheet reference
    Set ws = Worksheets(sheetname)

    ' Variables for looping
    Dim currentRow As Long
    currentRow = 1

    Do While currentRow <= lastRow
        Dim factoringCo As String
        factoringCo = Trim(ws.Cells(currentRow, 3).Value)

        If factorList.Exists(factoringCo) Then
            Dim newEntry As Entry
            Set newEntry = New Entry

            With newEntry
                .amount = ws.Cells(currentRow, 4).Value
                .CheckNo = ws.Cells(currentRow, 2).Value
                .DatePaid = ws.Cells(currentRow, 1).Value
                .factoringCo = factoringCo

                Dim rowPtr As Long
                rowPtr = currentRow + 1

                Do While rowPtr <= lastRow And _
                         ws.Cells(rowPtr, 1).Value = "" And _
                         ws.Cells(rowPtr, 4).Value <> ""

                    .AddPayment ws.Cells(rowPtr, 4).Value
                    rowPtr = rowPtr + 1
                Loop

                currentRow = rowPtr ' Skip over payment lines
            End With

            myDynamicEntries.Add newEntry

        Else
            currentRow = currentRow + 1
        End If
    Loop

    ' Group by unique factoring companies
    Dim uniqueFactors As Object
    Set uniqueFactors = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 1 To myDynamicEntries.count
        factor = myDynamicEntries(i).factoringCo
        If Not uniqueFactors.Exists(factor) Then
            uniqueFactors.Add factor, True
        End If
    Next i

    ' Create a worksheet for each factoring company
    Dim wsNew As Worksheet
    Dim factorName As Variant
    Dim rowIndex As Long

    For Each factorName In uniqueFactors.Keys
        Dim cleanName As String
        cleanName = CleanSheetName(factorName)

        ' Create and fill new worksheet
        Set wsNew = ThisWorkbook.Sheets.Add(After:=Sheets(Sheets.count))
        wsNew.name = cleanName

        With wsNew
            .Cells(1, 1).Value = "Date"
            .Cells(1, 2).Value = "Check #"
            .Cells(1, 3).Value = "Payee/Pro"
            .Cells(1, 4).Value = "Amount"
        End With

        rowIndex = 2

        ' Print entries for this factor
        For i = 1 To myDynamicEntries.count
            Set EntryObj = myDynamicEntries(i)

            If StrComp(EntryObj.factoringCo, factorName, vbTextCompare) = 0 Then
                wsNew.Cells(rowIndex, 1).Value = EntryObj.DatePaid
                wsNew.Cells(rowIndex, 2).Value = EntryObj.CheckNo
                wsNew.Cells(rowIndex, 3).Value = EntryObj.factoringCo
                wsNew.Cells(rowIndex, 4).Value = EntryObj.amount
                rowIndex = rowIndex + 1

                Dim j As Long
                For j = LBound(EntryObj.AllPayments) To UBound(EntryObj.AllPayments)
                    wsNew.Cells(rowIndex, 4).Value = EntryObj.AllPayments(j)
                    rowIndex = rowIndex + 1
                Next j

            End If
        Next i

        ' If no entries were written (besides header), delete the sheet
        If rowIndex = 2 Then
            Application.DisplayAlerts = False
            wsNew.Delete
            Application.DisplayAlerts = True
        End If
    Next factorName
End Sub

Function CleanSheetName(name As Variant) As String
    Dim invalidChars As Variant
    invalidChars = Array("\", "/", "*", "[", "]", ":", "?", Chr(34))

    Dim ch As Variant
    For Each ch In invalidChars
        name = Replace(name, ch, "_")
    Next ch

    ' Truncate to 31 characters max
    If Len(name) > 31 Then name = Left(name, 31)

    CleanSheetName = name
End Function

