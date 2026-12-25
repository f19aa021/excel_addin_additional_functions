Attribute VB_Name = "md_commons"
'カスタムブロバティ内のキーが存在するか確認する
Function is_exist_key(ByVal target_key As String) As Boolean
    
    Dim property As Variant
    
    For Each property In ThisWorkbook.CustomDocumentProperties
        If property.Name = target_key Then
            is_exist_key = True
            Exit Function
        End If
    Next
    is_exist_key = False
    
End Function

