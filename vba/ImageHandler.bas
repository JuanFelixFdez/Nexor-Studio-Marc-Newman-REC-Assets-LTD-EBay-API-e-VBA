Attribute VB_Name = "Módulo2"
Option Explicit

' =========================
' Descargar imaxe desde URL
' =========================
Public Function DownloadImage(ByVal imageUrl As String, ByVal savePath As String) As Boolean
    
    On Error GoTo ErrHandler
    
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    
    http.Open "GET", imageUrl, False
    http.Send
    
    If http.Status <> 200 Then
        DownloadImage = False
        Exit Function
    End If
    
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    
    stream.Type = 1 ' Binary
    stream.Open
    stream.Write http.ResponseBody
    stream.SaveToFile savePath, 2 ' Overwrite
    stream.Close
    
    DownloadImage = True
    Exit Function

ErrHandler:
    DownloadImage = False
End Function


' =========================
' Inserir imaxe desde ficheiro
' =========================
Public Sub InsertImageFromFile(ByVal filePath As String, ByVal targetCell As Range)
    
    Dim ws As Worksheet
    Set ws = targetCell.Worksheet
    
    Dim shp As Shape
    
    ' Eliminar imaxe previa asociada á cela
    For Each shp In ws.Shapes
        If shp.TopLeftCell.Address = targetCell.Address Then
            shp.Delete
        End If
    Next shp
    
    Set shp = ws.Shapes.AddPicture( _
        Filename:=filePath, _
        LinkToFile:=False, _
        SaveWithDocument:=True, _
        Left:=targetCell.Left, _
        Top:=targetCell.Top, _
        Width:=targetCell.Width, _
        Height:=targetCell.Height)
    
    shp.Placement = xlMoveAndSize
    
End Sub


' =========================
' Orquestrador completo
' =========================
Public Sub InsertImageFromUrl(ByVal imageUrl As String, ByVal targetCell As Range)
    
    Dim tempPath As String
    tempPath = Environ("TEMP") & "\excel_temp_image.jpg"
    
    If DownloadImage(imageUrl, tempPath) Then
        InsertImageFromFile tempPath, targetCell
    Else
        MsgBox "Error descargando la imagen.", vbExclamation
    End If
    
End Sub

