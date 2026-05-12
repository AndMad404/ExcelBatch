Sub CopiarYpegarColumnaYEliminarUltimaColumna()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim sFolder As String
    Dim sFile As String
    Dim lastColumn As Long  ' [FIX] Declarada al inicio del Sub, no dentro del For Each
    ' [FIX] Contadores para el resumen final
    Dim processed As Long
    Dim errors As Long
    Dim errLog As String

    With Application.FileDialog(msoFileDialogFolderPicker)
        .AllowMultiSelect = False
        .Title = "Seleccione la carpeta que contiene los archivos xlsx"
        If .Show <> -1 Then Exit Sub
        sFolder = .SelectedItems(1)
    End With

    sFile = Dir(sFolder & "\*.xlsx")
    Do While sFile <> ""
        ' [FIX] Activar manejo de errores por cada archivo del lote
        On Error GoTo ErrHandler

        Set wb = Workbooks.Open(sFolder & "\" & sFile)
        For Each ws In wb.Worksheets
            ' [FIX] ws.Rows.Count en lugar de Rows.Count sin prefijo
            ws.Range("P2:P" & ws.Range("P" & ws.Rows.Count).End(xlUp).Row).Copy _
                Destination:=ws.Range("D2")

            lastColumn = ws.Cells(2, ws.Columns.Count).End(xlToLeft).Column
            ws.Columns(lastColumn).Delete
        Next ws
        wb.Close SaveChanges:=True
        processed = processed + 1
        GoTo ContinueLoop

ErrHandler:
        ' [FIX] Registrar el error y continuar con el siguiente archivo
        errors = errors + 1
        errLog = errLog & "  - " & sFile & ": " & Err.Description & vbNewLine
        On Error Resume Next
        If Not wb Is Nothing Then wb.Close SaveChanges:=False
        On Error GoTo 0

ContinueLoop:
        ' [FIX] Resetear el handler antes de la siguiente iteracion
        On Error GoTo 0
        sFile = Dir()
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
