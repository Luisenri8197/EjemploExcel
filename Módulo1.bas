Attribute VB_Name = "Módulo1"
Sub UnirFilasDescripcionBMN()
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
            ' Empezamos acumulando la descripción de esa fila
            textoAcumulado = ws.Cells(i, "N").Value
            
            ' Recorremos las filas siguientes mientras el ID esté vacío
            Do While i + 1 <= ultimaFila And ws.Cells(i + 1, "B").Value = ""
                textoAcumulado = textoAcumulado & " " & ws.Cells(i + 1, "N").Value
                i = i + 1
            Loop
            
            ' Al terminar, dejamos todo en la columna M de la fila con ID
            ws.Cells(filaID, "M").Value = textoAcumulado
        End If
        i = i + 1
    Loop
End Sub
