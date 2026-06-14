Attribute VB_Name = "Module1"
Sub CheckItems()

    Dim conn As Object
    Dim rs As Object
    Dim wsIn As Worksheet
    Dim wsOut As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim sql As String
    Dim itemList As String
    Dim inputDict As Object
    Dim key As String
    Dim outputRow As Long

    Set wsIn = ActiveWorkbook.Sheets("CHECK")
    Set wsOut = ActiveWorkbook.Sheets("RESULT")

    '===== ?????? RESULT =====
    wsOut.Cells.Clear
    wsOut.Range("A1").Value = "ITEMNO"
    wsOut.Range("B1").Value = "DESCRIPTION"
    wsOut.Range("C1").Value = "LOCATION"
    wsOut.Range("D1").Value = "STOCKUNIT"
    wsOut.Range("E1").Value = "CATEGORY"
    wsOut.Range("F1").Value = "ON-HAND"
     wsOut.Range("G1").Value = "ON-ORDER"
    wsOut.Range("H1").Value = "ON-BOOKING"
    wsOut.Range("I1").Value = "AVALIABLE"
    lastRow = wsIn.Cells(wsIn.Rows.Count, "A").End(xlUp).Row

    '===== ??? input ??? =====
    Set inputDict = CreateObject("Scripting.Dictionary")

    For i = 7 To lastRow
        key = Trim(wsIn.Cells(i, 1).Value)
        If key <> "" Then
            If Not inputDict.exists(key) Then
                inputDict.Add key, True
                itemList = itemList & "'" & key & "',"
            End If
        End If
    Next i

    itemList = Left(itemList, Len(itemList) - 1)

    '===== CONNECT SQL =====
    Set conn = CreateObject("ADODB.Connection")

    conn.Open "Provider=SQLOLEDB;" & _
              "Data Source=ERP_DATABASE;" & _
              "Initial Catalog=YOUR_SERVER;" & _
              "User ID=YOUR_USER;"

    '===== QUERY (JOIN DESCRIPTION) =====
sql = "SELECT * FROM vw_ItemLocationStock " & _
      "WHERE ITEMNO IN (" & itemList & ")"
    Set rs = conn.Execute(sql)

    '===== WRITE RESULT =====
    outputRow = 2

    Do While Not rs.EOF

        wsOut.Cells(outputRow, 1).Value = rs.Fields("ITEMNO").Value
        wsOut.Cells(outputRow, 2).Value = rs.Fields("DESCRIPTION").Value
        wsOut.Cells(outputRow, 3).Value = rs.Fields("LOCATION").Value
        wsOut.Cells(outputRow, 4).Value = rs.Fields("STOCKUNIT").Value
        wsOut.Cells(outputRow, 5).Value = rs.Fields("CATEGORY").Value
        wsOut.Cells(outputRow, 6).Value = rs.Fields("ON-HAND").Value
         wsOut.Cells(outputRow, 7).Value = rs.Fields("ON-ORDER").Value
         wsOut.Cells(outputRow, 8).Value = rs.Fields("ON-BOOKING").Value
         wsOut.Cells(outputRow, 9).Value = rs.Fields("AVAILABLE").Value
        
        outputRow = outputRow + 1
        rs.MoveNext

    Loop

   rs.Close
conn.Close

'===== CONVERT RESULT TO TABLE =====
Dim tbl As ListObject
Dim lastDataRow As Long
Dim lastDataCol As Long

lastDataRow = wsOut.Cells(wsOut.Rows.Count, 1).End(xlUp).Row
lastDataCol = wsOut.Cells(1, wsOut.Columns.Count).End(xlToLeft).Column

'ź table    
On Error Resume Next
wsOut.ListObjects("ItemResult").Delete
On Error GoTo 0

'   ҧ table     
Set tbl = wsOut.ListObjects.Add( _
    xlSrcRange, _
    wsOut.Range(wsOut.Cells(1, 1), wsOut.Cells(lastDataRow, lastDataCol)), _
    , xlYes)

tbl.Name = "ItemResult"
tbl.TableStyle = "TableStyleLight1"

'  Ѻ  Ҵ column
wsOut.Columns.AutoFit

MsgBox "Complete!"

End Sub


