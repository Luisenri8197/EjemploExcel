Attribute VB_Name = "Módulo2"
Sub UnirFilasDescripcionBK_LK()
    Dim ws As Worksheet
    Dim i As Long
    Dim ultimaFila As Long
    Dim textoAcumulado As String
    Dim filaID As Long
    
    Set ws = ActiveSheet
    ultimaFila = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    
    i = 1
    Do While i <= ultimaFila
        If ws.Cells(i, "B").Value <> "" Then
            ' Guardamos la fila donde está el ID
            filaID = i
            ' Empezamos acumulando la descripción de esa fila (columna L)
            textoAcumulado = ws.Cells(i, "L").Value
            
            ' Recorremos las filas siguientes mientras el ID esté vacío
            Do While i + 1 <= ultimaFila And ws.Cells(i + 1, "B").Value = ""
                textoAcumulado = textoAcumulado & " " & ws.Cells(i + 1, "L").Value
                i = i + 1
            Loop
            
            ' Al terminar, dejamos todo en la columna K de la fila con ID
            ws.Cells(filaID, "K").Value = textoAcumulado
        End If
        i = i + 1
    Loop
End Sub

Sub UnirFilasDescripcionBQ_PQ()
    Dim ws As Worksheet
    Dim i As Long
    Dim ultimaFila As Long
    Dim textoAcumulado As String
    Dim filaID As Long
    
    Set ws = ActiveSheet
    ultimaFila = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    
    i = 1
    Do While i <= ultimaFila
        If ws.Cells(i, "B").Value <> "" Then
            ' Guardamos la fila donde está el ID
            filaID = i
            ' Empezamos acumulando la descripción de esa fila (columna Q)
            textoAcumulado = ws.Cells(i, "Q").Value
            
            ' Recorremos las filas siguientes mientras el ID esté vacío
            Do While i + 1 <= ultimaFila And ws.Cells(i + 1, "B").Value = ""
                textoAcumulado = textoAcumulado & " " & ws.Cells(i + 1, "Q").Value
                i = i + 1
            Loop
            
            ' Al terminar, dejamos todo en la columna P de la fila con ID
            ws.Cells(filaID, "P").Value = textoAcumulado
        End If
        i = i + 1
    Loop
End Sub

Sub EliminarFilasIDVacio()
    Dim ws As Worksheet
    Dim i As Long
    Dim ultimaFila As Long
    
    Set ws = ActiveSheet
    ultimaFila = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    
    ' Recorremos desde abajo hacia arriba para evitar problemas al borrar
    For i = ultimaFila To 1 Step -1
        If Trim(ws.Cells(i, "B").Value) = "" Then
            ws.Rows(i).Delete
        End If
    Next i
End Sub
