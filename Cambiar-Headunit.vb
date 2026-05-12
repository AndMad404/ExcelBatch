Sub CambiarHeadunit()

    Dim FolderPath As String
    Dim FileName As String
    Dim wb As Workbook  ' [FIX] Declarada explicitamente (antes era variable implicita global)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    ' [FIX] Contadores para el resumen final
    Dim processed As Long
    Dim errors As Long
    Dim errLog As String

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Seleccione la carpeta que contiene los archivos"
        If .Show = True Then
            FolderPath = .SelectedItems(1) & "\"
        Else
            Exit Sub
        End If
    End With

    FileName = Dir(FolderPath & "*.xlsx")
    Do While FileName <> ""
        ' [FIX] Activar manejo de errores por cada archivo del lote
        On Error GoTo ErrHandler

        Set wb = Workbooks.Open(FileName:=FolderPath & FileName)

        ' [FIX] Iterar sobre todas las hojas en lugar de solo Sheets(1)
        For Each ws In wb.Worksheets
            lastRow = ws.Range("A" & ws.Rows.Count).End(xlUp).Row
            For i = 2 To lastRow
                Select Case ws.Range("A" & i).Value
                    Case "MarcaA Gen 3.1 Base Plus 6.5 Inch Multimedia"
                        ws.Range("A" & i).Value = "MarcaA-base-65-plus-gen31"
                    Case "MarcaA Gen 3.1 Base 6.5 Inch Multimedia"
                        ws.Range("A" & i).Value = "MarcaA-base-65-gen31"
                    Case "MarcaB Gen 4 Base Multimedia"
                        ws.Range("A" & i).Value = "MarcaB-base-7-gen4"
                    Case "MarcaB Gen 4 High Multimedia"
                        ws.Range("A" & i).Value = "MarcaB-high-116-gen4"
                    Case "MarcaB Gen 4 Mid Multimedia"
                        ws.Range("A" & i).Value = "MarcaB-mid-116-plus-gen4"
                    Case "MarcaB Gen 4.5 Base Multimedia"
                        ws.Range("A" & i).Value = "MarcaB-base-7-gen45"
                    Case "MarcaB Gen 4.5 High Multimedia"
                        ws.Range("A" & i).Value = "MarcaB-high-116-gen45"
                    Case "MarcaB Gen 4.5 Mid Multimedia"
                        ws.Range("A" & i).Value = "MarcaB-mid-116-plus-gen45"
                End Select
            Next i
        Next ws

        wb.Save
        wb.Close
        processed = processed + 1
        GoTo ContinueLoop

ErrHandler:
        ' [FIX] Registrar el error y continuar con el siguiente archivo
        errors = errors + 1
        errLog = errLog & "  - " & FileName & ": " & Err.Description & vbNewLine
        On Error Resume Next
        If Not wb Is Nothing Then wb.Close SaveChanges:=False
        On Error GoTo 0

ContinueLoop:
        ' [FIX] Resetear el handler antes de la siguiente iteracion
        On Error GoTo 0
        FileName = Dir()
    Loop

    ' [FIX] Resumen al finalizar (antes no habia confirmacion)
    Dim summary As String
    summary = "Proceso completado: " & processed & " archivo(s) procesado(s)."
    If errors > 0 Then
        summary = summary & vbNewLine & vbNewLine & _
                  errors & " archivo(s) con error:" & vbNewLine & errLog
        MsgBox summary, vbExclamation
    Else
        MsgBox summary, vbInformation
    End If

End Sub
