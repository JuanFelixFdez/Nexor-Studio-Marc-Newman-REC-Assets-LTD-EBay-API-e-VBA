Attribute VB_Name = "Módulo1"
Function testEcho(value As String) As String
    testEcho = value
End Function

Sub InsertTestImage()

    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim targetCell As Range
    Set targetCell = ws.Range("C5")

    Dim shp As Shape

    ' Eliminar imaxe previa asociada á cela
    For Each shp In ws.Shapes
        If shp.TopLeftCell.Address = targetCell.Address Then
            shp.Delete
        End If
    Next shp

    Dim imgPath As String
    imgPath = "C:\Temp\small-town-houses-hill-overlooking-ocean-colorful-background-scene-has-peaceful-serene-mood-381649110-3655190456.jpg"

    Set shp = ws.Shapes.AddPicture( _
        Filename:=imgPath, _
        LinkToFile:=False, _
        SaveWithDocument:=True, _
        Left:=targetCell.Left, _
        Top:=targetCell.Top, _
        Width:=targetCell.Width, _
        Height:=targetCell.Height)

    shp.Placement = xlMoveAndSize

End Sub

Sub DownloadTestImage()

    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    Dim imageUrl As String
    imageUrl = "https://upload.wikimedia.org/wikipedia/commons/3/3f/Fronalpstock_big.jpg"

    Dim savePath As String
    savePath = "C:\Temp\downloaded_test.jpg"

    http.Open "GET", imageUrl, False
    http.Send

    If http.Status = 200 Then
        
        Dim stream As Object
        Set stream = CreateObject("ADODB.Stream")
        
        stream.Type = 1 ' binary
        stream.Open
        stream.Write http.ResponseBody
        stream.SaveToFile savePath, 2 ' overwrite
        stream.Close
        
        MsgBox "Descarga completada correctamente."
        
    Else
        MsgBox "Error HTTP: " & http.Status
    End If

End Sub

