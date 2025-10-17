Sub CopiarYpegarColumnaYEliminarUltimaColumna()
    'Definir variables
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim sFolder As String
    Dim sFile As String
    
    'Seleccionar la carpeta que contiene los archivos
    With Application.FileDialog(msoFileDialogFolderPicker)
        .AllowMultiSelect = False
        .Title = "Seleccione la carpeta que contiene los archivos xlsx"
        If .Show <> -1 Then Exit Sub
        sFolder = .SelectedItems(1)
    End With
    
    'Recorrer todos los archivos xlsx de la carpeta
    sFile = Dir(sFolder & "\*.xlsx")
    Do While sFile <> ""
        Set wb = Workbooks.Open(sFolder & "\" & sFile)
        For Each ws In wb.Worksheets
            'Copiar columna "Phone Retail Model" a la columna "phone"
            ws.Range("P2:P" & ws.Range("P" & Rows.Count).End(xlUp).Row).Copy Destination:=ws.Range("D2")
            
            'Eliminar última columna de la hoja (comenzando desde la segunda fila)
            Dim lastColumn As Long
            lastColumn = ws.Cells(2, ws.Columns.Count).End(xlToLeft).Column
            ws.Columns(lastColumn).Delete
        Next ws
        wb.Close SaveChanges:=True
        sFile = Dir()
    Loop
End Sub

