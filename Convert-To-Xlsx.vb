Sub ConvertToXlsx()
    Dim xSFD As FileDialog
    Dim xRFD As FileDialog
    Dim xSPath As String
    Dim xRPath As String
    Dim strFile As String
    Dim xWbk As Workbook

    Set xSFD = Application.FileDialog(msoFileDialogFolderPicker)
    With xSFD
        .Title = "Selecciona la carpeta que contiene los archivos xls:"
        .InitialFileName = "C:\"
    End With

    If xSFD.Show <> -1 Then
        MsgBox "No se ha seleccionado una carpeta válida. La conversión se ha cancelado.", vbExclamation
        Exit Sub
    End If

    xSPath = xSFD.SelectedItems.Item(1)

    Set xRFD = Application.FileDialog(msoFileDialogFolderPicker)
    With xRFD
        .Title = "Selecciona una carpeta para guardar los nuevos archivos:"
        .InitialFileName = "C:\"
    End With

    If xRFD.Show <> -1 Then
        MsgBox "No se ha seleccionado una carpeta de destino válida. La conversión se ha cancelado.", vbExclamation
        Exit Sub
    End If

    xRPath = xRFD.SelectedItems.Item(1) & "\"
    strPath = xSPath & "\"
    strFile = Dir(strPath & "*.xls")

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Do While strFile <> ""
        If Right(strFile, 3) = "xls" Then
            Set xWbk = Workbooks.Open(FileName:=strPath & strFile)
            xWbk.SaveAs FileName:=xRPath & strFile & "x", _
            FileFormat:=xlOpenXMLWorkbook
            xWbk.Close SaveChanges:=False
        End If
        strFile = Dir
    Loop

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox "La conversión se ha completado.", vbInformation
End Sub

Sub ejecutarConvertToXlsx()
    MsgBox "Inserta primero la carpeta con los archivos Excel sin convertir y luego la carpeta destino.", vbInformation
    Call ConvertToXlsx
End Sub

