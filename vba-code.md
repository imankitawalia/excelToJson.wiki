Create a table

![image](https://user-images.githubusercontent.com/43350173/201681902-9ee8e071-1319-495a-b7e9-b9b10cc4ef61.png)


create a macro excel and below code on the insert -> button
`Private Sub excelToJson_Click()

MsgBox "Beginning to convert"


Set objectProperties = CreateObject("Scripting.Dictionary")
 
For Each c In ActiveSheet.ListObjects(1).HeaderRowRange.Cells
    objectProperties.Add c.Column, c.Value
Next
 
Dim collectionToJson As New Collection

 
For Each r In ActiveSheet.ListObjects(1).ListRows
    Set jsonObject = CreateObject("Scripting.Dictionary")
    
    For Each c In r.Range.Cells
        
        cVal = c.Value
        If c.Column = 3 Then
            cVal = "[" & """" & cVal & """" & "]"
        End If
        If c.Column = 4 Then
            Dim i As Variant
            'Dim splitArr() As String
            'i = InStr(cVal, ",")
            
            'MsgBox i
            'If i > 1 Then
                'splitArr = Split(cVal, ",")
                'MsgBox splitArr(0)
                'MsgBox splitArr(1)
            'End If
            cVal = "[{""name"":""partyId"",""value"":" & """" & cVal & """" & "}]"
        End If
        
        jsonObject.Add objectProperties(c.Column), cVal
    Next
    collectionToJson.Add jsonObject
Next
 
fileSaveName = Application.GetSaveAsFilename(fileFilter:="JSON Files (*.json), *.json")
 
If fileSaveName <> False Then
    fileNumber = FreeFile
    Open fileSaveName For Output As fileNumber
        Print #fileNumber, JsonConverter.ConvertToJson(collectionToJson, Whitespace:=2)
        Close fileNumber
     
End If
End Sub
`
