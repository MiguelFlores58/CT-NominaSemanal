On Error Resume Next ' Capturar errores

Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = True ' (Opcional) Hacer visible Excel
objExcel.DisplayAlerts = False ' Desactivar alertas de Excel

' Obtener la ruta del archivo desde los argumentos
If WScript.Arguments.Count > 0 Then
    filePath = WScript.Arguments(0) + WScript.Arguments(1) + " RPA Presupuesto.xlsx"
Else
    ' Si no se proporciona argumento, mostrar un mensaje de error
    WScript.Echo "Error: Debe proporcionar la ruta del archivo Excel."
    WScript.Quit
End If

' Abrir el archivo de Excel
Set wb = objExcel.Workbooks.Open(filePath)
Set ws = wb.Sheets(1) ' Asumiendo que trabajamos en la primera hoja

' Establecer los encabezados
ws.Range("A1").Value = "Frente/Partida"
ws.Range("B1").Value = "Cve"
ws.Range("C1").Value = "Nombre"
ws.Range("D1").Value = "Cantidad"
ws.Range("E1").Value = "Unidad"
ws.Range("F1").Value = "Precio"
ws.Range("G1").Value = "Total"
ws.Range("H1").Value = "Total por tarjeta"

' Encontrar la última fila con datos
lastRow = ws.UsedRange.Rows.Count

' Recorrer las filas para calcular totales y aplicar formatos
Dim currentGroup, groupTotal
currentGroup = ws.Cells(2, "A").Value ' Inicializar con el primer grupo
groupTotal = 0

For i = 2 To lastRow
    ' Verificar si es una nueva agrupación o el final del archivo
    If ws.Cells(i, "A").Value <> "" Then
        If currentGroup <> "" Then
            ws.Cells(i - 1, "H").Value = groupTotal
        End If
        currentGroup = ws.Cells(i, "A").Value
        groupTotal = 0
    End If

    ' Intentar calcular el total (con manejo de errores)
    On Error Resume Next ' Ignorar errores de conversión
    cantidad = CDbl(ws.Cells(i, "D").Value)
    precio = CDbl(Replace(Replace(ws.Cells(i, "F").Value, "$", ""), ",", ""))

    If Err.Number = 0 Then ' Si no hubo error en la conversión
        ws.Cells(i, "G").Value = cantidad * precio
        ws.Cells(i, "G").NumberFormat = "$#,##0.00"
        groupTotal = groupTotal + ws.Cells(i, "G").Value
    End If

    On Error GoTo 0 ' Restaurar el manejo de errores

    ' Aplicar formato a las celdas (solo si los valores son numéricos)
    If IsNumeric(ws.Cells(i, "D").Value) Then ws.Cells(i, "D").NumberFormat = "#,##0.00"
    If IsNumeric(ws.Cells(i, "F").Value) Then ws.Cells(i, "F").NumberFormat = "$#,##0.00"
    If IsNumeric(ws.Cells(i, "G").Value) Then ws.Cells(i, "G").NumberFormat = "$#,##0.00"
Next

' Escribir el total del último grupo
If currentGroup <> "" Then
    ws.Cells(lastRow, "H").Value = groupTotal
End If

' Eliminar filas con valor en A y 0 en H, o con "text" en A
For i = lastRow To 2 Step -1 ' Recorrer en reversa para evitar problemas al eliminar filas
    If (ws.Cells(i, "A").Value <> "" And ws.Cells(i, "H").Value = 0) Or ws.Cells(i, "A").Value = "text" Then
        if ws.Cells(i + 1, "B").Value = "" THEN
            ws.Rows(i).Delete
        End If
    End If
Next

' Guardar y cerrar
wb.Save
wb.Close True
objExcel.Quit

If Err.Number <> 0 Then
    WScript.Echo "Ocurrió un error: " & Err.Description
End If