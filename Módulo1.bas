Sub CopiarAntecedentes()
    ' Definir rutas de los archivos (¡CAMBIAR ESTOS NOMBRES!)
    Dim rutaOrigen As String
    Dim rutaDestino As String
    
    rutaOrigen = "C:\Users\DAVID FELIPE\OneDrive\Desktop\David-OEFA\modelo de informe 2025\1_Antecedentes\Antecedentes.docx"
    rutaDestino = "C:\Users\DAVID FELIPE\OneDrive\Desktop\David-OEFA\2025\ICM\Informe de multa.docx"
    
    ' Abrir el archivo de origen (solo lectura)
    Documents.Open FileName:=rutaOrigen, ReadOnly:=True
    
    ' Seleccionar todo el contenido y copiarlo
    Selection.WholeStory
    Selection.Copy
    
    ' Cerrar el archivo de origen sin guardar cambios
    ActiveDocument.Close SaveChanges:=wdDoNotSaveChanges
    
    ' Abrir el archivo de destino
    Documents.Open FileName:=rutaDestino
    
    ' Ir al final del documento y pegar
    Selection.EndKey Unit:=wdStory
    Selection.Paste
  
    ' Guardar y cerrar el archivo de destino
    ActiveDocument.Save
    ActiveDocument.Close
End Sub

Sub CopiarObjeto()
    ' Definir rutas de los archivos (¡CAMBIAR ESTOS NOMBRES!)
    Dim rutaOrigen As String
    Dim rutaDestino As String
    
    rutaOrigen = "C:\Users\DAVID FELIPE\OneDrive\Desktop\David-OEFA\modelo de informe 2025\2_Objeto\Objeto_MP.docx"
    rutaDestino = "C:\Users\DAVID FELIPE\OneDrive\Desktop\David-OEFA\2025\ICM\Informe de multa.docx"
    
    ' Abrir el archivo de origen (solo lectura)
    Documents.Open FileName:=rutaOrigen, ReadOnly:=True
    
    ' Seleccionar todo el contenido y copiarlo
    Selection.WholeStory
    Selection.Copy
    
    ' Cerrar el archivo de origen sin guardar cambios
    ActiveDocument.Close SaveChanges:=wdDoNotSaveChanges
    
    ' Abrir el archivo de destino
    Documents.Open FileName:=rutaDestino
    
    ' Ir al final del documento y pegar
    Selection.EndKey Unit:=wdStory
    Selection.Paste
    
    ' Guardar y cerrar el archivo de destino
    ActiveDocument.Save
    ActiveDocument.Close
End Sub

Sub CopiarFormula()
    ' Definir rutas de los archivos (¡CAMBIAR ESTOS NOMBRES!)
    Dim rutaOrigen As String
    Dim rutaDestino As String
    
    rutaOrigen = "C:\Users\DAVID FELIPE\OneDrive\Desktop\David-OEFA\modelo de informe 2025\3_Fórmula para el cálculo de multa\Fórmula para el cálculo de multa.docx"
    rutaDestino = "C:\Users\DAVID FELIPE\OneDrive\Desktop\David-OEFA\2025\ICM\Informe de multa.docx"
    
    ' Abrir el archivo de origen (solo lectura)
    Documents.Open FileName:=rutaOrigen, ReadOnly:=True
    
    ' Seleccionar todo el contenido y copiarlo
    Selection.WholeStory
    Selection.Copy
    
    ' Cerrar el archivo de origen sin guardar cambios
    ActiveDocument.Close SaveChanges:=wdDoNotSaveChanges
    
    ' Abrir el archivo de destino
    Documents.Open FileName:=rutaDestino
    
    ' Ir al final del documento y pegar
    Selection.EndKey Unit:=wdStory
    Selection.Paste
  
    ' Guardar y cerrar el archivo de destino
    ActiveDocument.Save
    ActiveDocument.Close
End Sub
