Attribute VB_Name = "md_commons"
Public Const INITIAL_VALUE_FRAME_WIDTH As Integer = 144              '汎用パーツ>枠作成：枠の幅の初期値
Public Const INITIAL_VALUE_FRAME_HEIGHT As Integer = 72               '汎用パーツ>枠作成：枠の高さの初期値
Public Const INITIAL_VALUE_FRAME_COLOR As String = "赤"                 '汎用パーツ>枠作成：枠の色の初期値
Private color_palette As Object                                                             'カラーパレット(色の名前と色のHEX値の辞書オブジェクト)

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

'カラーパレットの初期化
Private Sub init_color_palette()
    
    '辞書オブジェクトを作成
    Set color_palette = CreateObject("Scripting.Dictionary")
    
    '[MEMO]色を追加する場合はここに記述すればそのまま反映される
    color_palette.Add "赤", RGB(255, 0, 0)
    color_palette.Add "青", RGB(0, 0, 255)
    color_palette.Add "黒", RGB(0, 0, 0)
    
End Sub

'引数の色の名前から、色のHEX値を取得
Public Function get_color_code(ByVal color_name As String) As Long
    
    'カラーパレットのオブジェクトがメモリ上に存在しない場合、カラーパレットを初期化
    If color_palette Is Nothing Then
        init_color_palette
    End If
    
    'カラーパレットに色の名前が定義済みか確認
    If color_palette.Exists(color_name) Then
        '定義済みの場合は、対応するHEX値を返す
        get_color_code = color_palette(color_name)
    Else
        '定義されていない場合は、デフォルト値として赤のHEX値を返す
        get_color_code = RGB(255, 0, 0)
    End If
    
End Function

'カラーパレットに定義済みの全ての色の名前を返す
Public Function get_color_names() As Variant
    
    'カラーパレットのオブジェクトがメモリ上に存在しない場合、カラーパレットを初期化
    If color_palette Is Nothing Then
        init_color_palette
    End If
    
    'カラーパレット辞書のキーを全て返す
    get_color_names = color_palette.Keys

End Function

