Attribute VB_Name = "Module1"
Option Explicit

Sub Limpieza()
  On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Call Fechas
    Call Texto_rev
    Call Monto
  
    MsgBox "Todas las macros terminaron correctamente.", vbInformation
    
Salida:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
    Resume Salida
End Sub


' ==============================================================================
' 1. MACRO FECHAS (Worksheets 3 y 4)
' ==============================================================================
Sub Fechas()
    Dim celdaActual As Range
    Dim f As Date
    Dim r As Long
    Dim contHoja3 As Long, contHoja4 As Long
    Dim valorAntes As Variant
    
    ' --- Hoja 3 ---
    r = 1
    Do While Worksheets(3).Range("C1").Offset(r, 0).Value <> ""
        Set celdaActual = Worksheets(3).Range("C1").Offset(r, 0)
        valorAntes = celdaActual.Value
        
        If ParsearFechaExacta(valorAntes, f) Then
            ' Solo cuenta si no era fecha real o si tenía otro formato visual
            If VarType(valorAntes) <> vbDate Or celdaActual.NumberFormat <> "yyyy-mm-dd" Then
                celdaActual.Value = DateSerial(Year(f), Month(f), Day(f))
                celdaActual.NumberFormat = "yyyy-mm-dd"
                contHoja3 = contHoja3 + 1
            End If
        End If
        r = r + 1
    Loop
    Call RegistrarLog(Worksheets(3).Name, "Formato de fecha", contHoja3)
    
    ' --- Hoja 4 ---
    r = 1
    Do While Worksheets(4).Range("D1").Offset(r, 0).Value <> ""
        Set celdaActual = Worksheets(4).Range("D1").Offset(r, 0)
        valorAntes = celdaActual.Value
        
        If ParsearFechaExacta(valorAntes, f) Then
            If VarType(valorAntes) <> vbDate Or celdaActual.NumberFormat <> "yyyy-mm-dd" Then
                celdaActual.Value = DateSerial(Year(f), Month(f), Day(f))
                celdaActual.NumberFormat = "yyyy-mm-dd"
                contHoja4 = contHoja4 + 1
            End If
        End If
        r = r + 1
    Loop
    Call RegistrarLog(Worksheets(4).Name, "Formato de fecha", contHoja4)
End Sub

' ==============================================================================
' 2. MACRO TEXTO (Worksheets 2 comparado contra Worksheets 1)
' ==============================================================================
Sub Texto_rev()
    ' Procesa Worksheets(2) Columna C
    Call ProcesarColumnaTexto(Worksheets(2), "C")
    
    ' Procesa Worksheets(3) Columnas D y E
    Call ProcesarColumnaTexto(Worksheets(3), "D")
    Call ProcesarColumnaTexto(Worksheets(3), "E")
End Sub

Private Sub ProcesarColumnaTexto(ByVal wsDestino As Worksheet, ByVal colLetra As String)
    Dim r As Long
    Dim ultimaFilaB As Long
    Dim celdaBuscar As Range
    Dim palabraOriginal As String
    Dim palabraLimpia As String
    Dim valorFinal As String
    Dim contTexto As Long
    
    r = 1
    ultimaFilaB = Worksheets(1).Cells(Worksheets(1).Rows.Count, "B").End(xlUp).Row
    
    Do While wsDestino.Range(colLetra & "1").Offset(r, 0).Value <> ""
        palabraOriginal = CStr(wsDestino.Range(colLetra & "1").Offset(r, 0).Value)
        palabraLimpia = LimpiarTexto(palabraOriginal)
        valorFinal = palabraLimpia
        
        ' Busca coincidencia en Worksheets(1) Columna B
        For Each celdaBuscar In Worksheets(1).Range("B1:B" & ultimaFilaB)
            If palabraLimpia = LimpiarTexto(CStr(celdaBuscar.Value)) Then
                valorFinal = CStr(celdaBuscar.Value)
                Exit For
            End If
        Next celdaBuscar
        
        ' Solo actualiza y cuenta si el texto realmente cambió
        If palabraOriginal <> valorFinal Then
            wsDestino.Range(colLetra & "1").Offset(r, 0).Value = valorFinal
            contTexto = contTexto + 1
        End If
        
        r = r + 1
    Loop
    
    Call RegistrarLog(wsDestino.Name, "Texto y acentos (Col " & colLetra & ")", contTexto)
End Sub

' ==============================================================================
' 3. MACRO MONTO (Worksheets 5)
' ==============================================================================
Sub Monto()
    Dim ws As Worksheet, r As Long, ultima As Long
    Dim v As Variant, contVacios As Long, contFuera As Long

    Set ws = Worksheets(5)
    ultima = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultima
        v = ws.Cells(r, "E").Value
        If IsEmpty(v) Or Trim(CStr(v)) = "" Then
            ws.Cells(r, "E").Value = 0
            contVacios = contVacios + 1
        ElseIf Not IsNumeric(v) Then
            ws.Cells(r, "E").Interior.Color = vbYellow
            contFuera = contFuera + 1
        ElseIf CDbl(v) < 0 Or CDbl(v) > 1 Then
            ws.Cells(r, "E").Interior.Color = vbYellow
            contFuera = contFuera + 1
        End If
    Next r
    RegistrarLog ws.Name, "Montos nulos a 0", contVacios
    RegistrarLog ws.Name, "Descuento fuera de 0-1 o no numérico", contFuera
End Sub


' ==============================================================================
' FUNCIÓN DE REGISTRO EN LOG_LIMPIEZA
' ==============================================================================
Sub RegistrarLog(ByVal nombreTabla As String, ByVal tipoProblema As String, ByVal filasCorregidas As Long)
    Dim wsLog As Worksheet
    Dim filaLibre As Long
    
    Set wsLog = ThisWorkbook.Sheets("Log_limpieza")
    
    ' Busca la siguiente fila vacía (si la hoja está en blanco, empieza en la fila 2)
    filaLibre = wsLog.Cells(wsLog.Rows.Count, "A").End(xlUp).Row + 1
    If filaLibre < 2 Then filaLibre = 2
    
    wsLog.Cells(filaLibre, "A").Value = Now               ' Fecha y hora
    wsLog.Cells(filaLibre, "B").Value = nombreTabla       ' Nombre de la hoja/tabla
    wsLog.Cells(filaLibre, "C").Value = tipoProblema      ' Tipo de problema corregido
    wsLog.Cells(filaLibre, "D").Value = filasCorregidas   ' Cantidad de filas modificadas
End Sub

' ==============================================================================
' FUNCIONES AUXILIARES
' ==============================================================================
Function ParsearFechaExacta(ByVal valor As Variant, ByRef fechaSalida As Date) As Boolean
    Dim Texto As String
    Dim partes() As String
    Dim dia As Integer, mes As Integer, anio As Integer
    
    If IsDate(valor) And VarType(valor) = vbDate Then
        fechaSalida = DateSerial(Year(valor), Month(valor), Day(valor))
        ParsearFechaExacta = True
        Exit Function
    End If
    
    Texto = LCase(Application.WorksheetFunction.Trim(CStr(valor)))
    Texto = Replace(Texto, " de ", " ")
    Texto = Replace(Texto, "/", " ")
    Texto = Replace(Texto, "-", " ")
    Texto = Application.WorksheetFunction.Trim(Texto)
    
    partes = Split(Texto, " ")
    
    If UBound(partes) = 2 Then
        If Len(partes(0)) = 4 And IsNumeric(partes(0)) And IsNumeric(partes(1)) And IsNumeric(partes(2)) Then
            anio = CInt(partes(0))
            mes = CInt(partes(1))
            dia = CInt(partes(2))
            fechaSalida = DateSerial(anio, mes, dia)
            ParsearFechaExacta = True
            Exit Function
        End If
        
        If Len(partes(2)) = 4 And IsNumeric(partes(0)) And IsNumeric(partes(2)) Then
            dia = CInt(partes(0))
            anio = CInt(partes(2))
            
            If IsNumeric(partes(1)) Then
                mes = CInt(partes(1))
            Else
                Select Case Left(partes(1), 3)
                    Case "ene", "jan": mes = 1
                    Case "feb": mes = 2
                    Case "mar": mes = 3
                    Case "abr", "apr": mes = 4
                    Case "may": mes = 5
                    Case "jun": mes = 6
                    Case "jul": mes = 7
                    Case "ago", "aug": mes = 8
                    Case "sep", "set": mes = 9
                    Case "oct": mes = 10
                    Case "nov": mes = 11
                    Case "dic", "dec": mes = 12
                    Case Else: ParsearFechaExacta = False: Exit Function
                End Select
            End If
            
            fechaSalida = DateSerial(anio, mes, dia)
            ParsearFechaExacta = True
            Exit Function
        End If
    End If
    
    ParsearFechaExacta = False
End Function

Function LimpiarTexto(ByVal Texto As String) As String
    Dim conAcentos As String
    Dim sinAcentos As String
    Dim i As Integer
    
    Texto = LCase(Application.WorksheetFunction.Trim(Texto))
    conAcentos = "áéíóúàèìòùäëïöüâêîôû"
    sinAcentos = "aeiouaeiouaeiouaeiou"
    
    For i = 1 To Len(conAcentos)
        Texto = Replace(Texto, Mid(conAcentos, i, 1), Mid(sinAcentos, i, 1))
    Next i
    
    LimpiarTexto = Texto
End Function

Function MontoCeroSiNulo(ByVal valor As Variant) As Double
    If IsNull(valor) Or IsEmpty(valor) Or Trim(CStr(valor)) = "" Then
        MontoCeroSiNulo = 0
    ElseIf IsNumeric(valor) Then
        MontoCeroSiNulo = CDbl(valor)
    Else
        MontoCeroSiNulo = 0
    End If
End Function
