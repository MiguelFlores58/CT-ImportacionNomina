Dim objExcel, fijosWb, totalesWb, pagosWb, fijosSheet, totalesSheet, pagosSheet
Dim archivoFijos, archivoTotales, archivoPagos, numSemana, Directorio

' Recepción de argumentos (ubicaciones de los tres archivos y número de semana)
If WScript.Arguments.Count < 2 Then
    WScript.Echo "Faltan argumentos. Por favor, proporcione el directorio y el número de semana."
    WScript.Quit
End If

' Asignar directorio y número de semana
Directorio = "C:\robot\documentos\" ' Asegúrate de que la ruta termine con una barra invertida
numSemana = WScript.Arguments(1)

' Asignar las rutas de los archivos
archivoFijos = Directorio & "FIJOS SEM " & numSemana & ".xls"
archivoTotales = Directorio & "TOTALES SEM " & numSemana & ".xls"
archivoPagos = Directorio & "Pago de Nomina Obra 2024.xlsx"

' Mostrar las rutas para depuración
WScript.Echo "Archivo Fijos: " & archivoFijos
WScript.Echo "Archivo Totales: " & archivoTotales
WScript.Echo "Archivo Pagos: " & archivoPagos

' Crear objeto de Excel
Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = True ' Hacer visible Excel para depuración

' Intentar abrir los archivos
On Error Resume Next
Set fijosWb = objExcel.Workbooks.Open(archivoFijos)
If Err.Number <> 0 Then
    WScript.Echo "Error al abrir el archivo FIJOS SEM " & numSemana
    objExcel.Quit
    Set objExcel = Nothing
    WScript.Quit
End If

Set totalesWb = objExcel.Workbooks.Open(archivoTotales)
If Err.Number <> 0 Then
    WScript.Echo "Error al abrir el archivo TOTALES SEM " & numSemana
    objExcel.Quit
    Set objExcel = Nothing
    WScript.Quit
End If

Set pagosWb = objExcel.Workbooks.Open(archivoPagos)
If Err.Number <> 0 Then
    WScript.Echo "Error al abrir el archivo Pago de Nomina Obra 2024.xlsx"
    objExcel.Quit
    Set objExcel = Nothing
    WScript.Quit
End If
On Error GoTo 0 ' Restablecer manejo de errores

' Asignar las hojas de trabajo correspondientes
Set fijosSheet = fijosWb.Sheets("FIJOS SEM " & numSemana)
Set totalesSheet = totalesWb.Sheets("TOTALES SEM " & numSemana)
Set pagosSheet = pagosWb.Sheets("SEM " & numSemana)

' Procesar archivo Fijos
Dim lastRowFijos
lastRowFijos = fijosSheet.Cells(fijosSheet.Rows.Count, "A").End(-4162).Row ' -4162 es xlUp
fijosSheet.Columns("E:E").Insert
fijosSheet.Cells(1, 5).Value = "Nombre Completo"
fijosSheet.Range("E2:E" & lastRowFijos).Formula = "=D2 & "" "" & B2 & "" "" & C2"
fijosSheet.Range("A2:G" & lastRowFijos).Sort fijosSheet.Range("A2"), 1

' Procesar archivo Totales
Dim lastRowTotales
lastRowTotales = totalesSheet.Cells(totalesSheet.Rows.Count, "A").End(-4162).Row
totalesSheet.Range("A2:E" & lastRowTotales).Sort totalesSheet.Range("A2"), 1

' Procesar archivo Pagos
Dim i
For i = 1 To pagosSheet.Cells(pagosSheet.Rows.Count, "A").End(-4162).Row
    pagosSheet.Cells(i, 4).Formula = "=A" & i & "=G" & i ' Columna D
    pagosSheet.Cells(i, 5).Formula = "=B" & i & "=M" & i ' Columna E
    pagosSheet.Cells(i, 6).Formula = "=C" & i & "-O" & i ' Columna F
Next

' Copiar columna C de totales y pegarla en nueva columna después de la columna F en fijos
fijosSheet.Columns("G:G").Insert
fijosSheet.Cells(1, 7).Value = "Totales"
totalesSheet.Range("C2:C" & lastRowTotales).Copy
fijosSheet.Range("G2").PasteSpecial -4163 ' -4163 es xlPasteValues
fijosSheet.Range("G2:G" & lastRowFijos).NumberFormat = "0.00"

' Reemplazar "BBVA Bancomer" por "Tarjeta" en columna D de archivo Totales
For i = 2 To lastRowTotales
    If totalesSheet.Cells(i, 4).Value = "BBVA Bancomer" Then
        totalesSheet.Cells(i, 4).Value = "Tarjeta"
    End If
Next

' Copiar columnas D y E de totales a fijos después de la columna A
fijosSheet.Columns("B:B").Insert
fijosSheet.Columns("B:B").Insert
fijosSheet.Cells(1, 2).Value = "Forma de Pago"
fijosSheet.Cells(1, 3).Value = "Cuenta"
totalesSheet.Range("D2:D" & lastRowTotales).Copy
fijosSheet.Range("B2").PasteSpecial -4163 ' -4163 es xlPasteValues
totalesSheet.Range("E2:E" & lastRowTotales).Copy
fijosSheet.Range("C2").PasteSpecial -4163 ' -4163 es xlPasteValues

' Copiar columnas A a I de fijos al archivo Pagos en la hoja Sem{numSemana} a partir de H4
fijosSheet.Range("A2:I" & lastRowFijos).Copy
pagosSheet.Range("G1").PasteSpecial -4163 ' -4163 es xlPasteValues

' Eliminar columna G en fijos
fijosSheet.Columns("G:G").Delete

' Ordenar archivo fijos por la nueva columna G (Clave del departamento)
fijosSheet.Range("A2:I" & lastRowFijos).Sort fijosSheet.Range("G2"), 1

' Guardar y cerrar archivos
fijosWb.Save
totalesWb.Save
pagosWb.Save

' Cerrar los libros de trabajo
fijosWb.Close False
totalesWb.Close False
pagosWb.Close False

' Liberar objetos y cerrar Excel
objExcel.Quit
Set objExcel = Nothing
Set fijosWb = Nothing
Set totalesWb = Nothing
Set pagosWb = Nothing
Set fijosSheet = Nothing
Set totalesSheet = Nothing
Set pagosSheet = Nothing

' Esperar un pequeño tiempo para asegurar que Excel haya cerrado completamente
WScript.Sleep 5000

On Error GoTo 0 ' Restablecer manejo de errores
