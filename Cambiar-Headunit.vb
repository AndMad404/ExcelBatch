Sub CambiarHeadunit()
                    
    Dim FolderPath As String
    Dim FileName As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    
    'Abrir dialogo para seleccionar la carpeta de entrada
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Seleccione la carpeta que contiene los archivos"
        If .Show = True Then
            FolderPath = .SelectedItems(1) & "\"
        Else
            Exit Sub
        End If
    End With
    
    'Iterar por cada archivo en la carpeta seleccionada
    FileName = Dir(FolderPath & "*.xlsx")
    Do While FileName <> ""
        
        'Abrir el archivo y seleccionar la hoja de trabajo
        Set wb = Workbooks.Open(FileName:=FolderPath & FileName)
        Set ws = wb.Sheets(1)
        
        'Leer la columna A desde la línea 2 en adelante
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
        
        'Guardar los cambios y cerrar el archivo
        wb.Save
        wb.Close
        
        'Obtener el siguiente archivo en la carpeta
        FileName = Dir()
    Loop
    
End Sub
