Sub ConvertToXlsx()
    Dim xSFD As FileDialog
    Dim xRFD As FileDialog
    Dim xSPath As String
    Dim xRPath As String
    Dim strPath As String
    Dim strFile As String
    Dim xWbk As Workbook
    ' [FIX] Contadores para el resumen final
    Dim processed As Long
    Dim errors As Long
    Dim errLog As String

    Set xSFD = Application.FileDialog(msoFileDialogFolderPicker)
    With xSFD
        .Title = "Selecciona la carpeta que contiene los archivos xls:"
        .InitialFileName = "C:\"
    End With

    If xSFD.Show <> -1 Then
        MsgBox "No se ha seleccionado una carpeta valida. La conversion se ha cancelado.", vbExclamation
        Exit Sub
    End If

    xSPath = xSFD.SelectedItems.Item(1)

    Set xRFD = Application.FileDialog(msoFileDialogFolderPicker)
    With xRFD
        .Title = "Selecciona una carpeta para guardar los nuevos archivos:"
        .InitialFileName = "C:\"
    End With

    If xRFD.Show <> -1 Then
        MsgBox "No se ha seleccionado una carpeta de destino valida. La conversion se ha cancelado.", vbExclamation
        Exit Sub
    End If

    xRPath = xRFD.SelectedItems.Item(1) & "\"
    strPath = xSPath & "\"
    strFile = Dir(strPath & "*.xls")

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Do While strFile <> ""
        ' [FIX] Activar manejo de errores por cada archivo del lote
        On Error GoTo ErrHandler

        Set xWbk = Workbooks.Open(FileName:=strPath & strFile)
        xWbk.SaveAs FileName:=xRPath & strFile & "x", _
            FileFormat:=xlOpenXMLWorkbook
        xWbk.Close SaveChanges:=False
        processed = processed + 1
        GoTo ContinueLoop

ErrHandler:
        ' [FIX] Registrar el error y continuar con el siguiente archivo
        errors = errors + 1
        errLog = errLog & "  - " & strFile & ": " & Err.Description & vbNewLine
        On Error Resume Next
        If Not xWbk Is Nothing Then xWbk.Close SaveChanges:=False
        On Error GoTo 0

ContinueLoop:
        ' [FIX] Resetear el handler antes de la siguiente iteracion
        On Error GoTo 0
        strFile = Dir
    Loop

    ' [FIX] Restaurar siempre, aunque haya habido errores
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    ' [FIX] Resumen al finalizar
    Dim summary As String
    summary = "Conversion completada: " & processed & " archivo(s) convertido(s)."
    If errors > 0 Then
        summary = summary & vbNewLine & vbNewLine & _
                  errors & " archivo(s) con error:" & vbNewLine & errLog
        MsgBox summary, vbExclamation
    Else
        MsgBox summary, vbInformation
    End If
End Sub

Sub ejecutarConvertToXlsx()
    MsgBox "Inserta primero la carpeta con los archivos Excel sin convertir y luego la carpeta destino.", vbInformation
    Call ConvertToXlsx
End Sub
