Dim objExcel, fijosWb, totalesWb, pagosWb, fijosSheet, totalesSheet, pagosSheet, archivoFijos, archivoTotales, archivoPagos, numSemana

' Recepción de argumentos (ubicaciones de los tres archivos y número de semana) DENTRO de la subrutina
If WScript.Arguments.Count < 2 Then
    WScript.Echo WScript.Arguments(0) + WScript.Arguments(1)
    WScript.Quit
End If

Directorio   = WScript.Arguments(0)
numSemana    = WScript.Arguments(1)

Directorio  = WScript.Arguments(0)
numSemana   = WScript.Arguments(1)

archivoFijos   = Directorio + "FIJOS SEM " + numSemana + ".xls"
archivoTotales = Directorio + "TOTALES SEM " + numSemana + ".xls"
archivoPagos   = Directorio + "Pago de Nomina Obra 2024.xlsx"

Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = False

Set fijosWb     = objExcel.Workbooks.Open(archivoFijos)
Set totalesWb   = objExcel.Workbooks.Open(archivoTotales)
Set pagosWb     = objExcel.Workbooks.Open(archivoPagos)

Set fijosSheet = fijosWb.Sheets("FIJOS SEM " & numSemana)
Set totalesSheet = totalesWb.Sheets("TOTALES SEM " & numSemana)
Set pagosSheet = pagosWb.Sheets("SEM " & numSemana)

' Agregar columna con concatenación de D + C + B en archivo Fijos
Dim lastRowFijos
lastRowFijos = fijosSheet.Cells(fijosSheet.Rows.Count, "A").End(-4162).Row ' -4162 es xlUp
fijosSheet.Columns("E:E").Insert
fijosSheet.Cells(1, 5).Value = "Nombre Completo"
fijosSheet.Range("E2:E" & lastRowFijos).Formula = "=D2 & "" "" & B2 & "" "" & C2"

' Ordenar archivo Fijos por columna A
fijosSheet.Range("A2:G" & lastRowFijos).Sort fijosSheet.Range("A2"), 1

' Ordenar archivo Totales por columna A
Dim lastRowTotales
lastRowTotales = totalesSheet.Cells(totalesSheet.Rows.Count, "A").End(-4162).Row
totalesSheet.Range("A2:E" & lastRowTotales).Sort totalesSheet.Range("A2"), 1

' Agregar fórmulas en columnas D,E y F en archivo de Pagos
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
fijosWb.Close
totalesWb.Close
pagosWb.Close

objExcel.Quit
