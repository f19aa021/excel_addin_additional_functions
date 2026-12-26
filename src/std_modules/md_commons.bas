Attribute VB_Name = "md_commons"
Public Const INITIAL_VALUE_FRAME_WIDTH As Integer = 144              '汎用パーツ>枠作成：枠の幅の初期値
Public Const INITIAL_VALUE_FRAME_HEIGHT As Integer = 72               '汎用パーツ>枠作成：枠の高さの初期値
Public Const INITIAL_VALUE_FRAME_COLOR As String = "赤"                 '汎用パーツ>枠作成：枠の色の初期値

'引数で指定されたキー名でカスタムブロバティが定義されているか確認し、真偽値で返す
Public Function is_exist_key(ByVal target_key As String) As Boolean
    
    'variable
    Dim property As Variant
    
    '定義済みのカスタムプロパティをひとつずつ走破
    For Each property In ThisWorkbook.CustomDocumentProperties
        '定義されているならその場でTrueを返し関数を終了
        If property.Name = target_key Then
            is_exist_key = True
            Exit Function
        End If
    Next
    '最後まで見つからなかった場合Falseを返し終了
    is_exist_key = False
    
End Function

Public Function get_color_code(ByVal color_name As String) As Long
    
    Select Case color_name
        Case "赤"
            get_color_code = RGB(255, 0, 0)
        Case "青"
            get_color_code = RGB(0, 0, 255)
        Case "黒"
            get_color_code = RGB(0, 0, 0)
        Case Else
            get_color_code = RGB(255, 0, 0)
    End Select

End Function
