VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} fm_setting 
   Caption         =   "設定"
   ClientHeight    =   4968
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   5016
   OleObjectBlob   =   "fm_setting.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "fm_setting"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'フォームを開いたときの初期動作
Private Sub UserForm_Initialize()

    With ComboBoxFrameColor
        .AddItem "赤"
        .AddItem "青"
        .AddItem "黒"
    End With

    '設定フォームを開いたとき設定値のカスタムプロパティが定義されていなかった場合、
    '初期値を指定して定義
    'その後、フォームの項目にカスタムプロパティの値をセット
    With ThisWorkbook
        'FrameWidth
        If Not is_exist_key("cpFrameWidth") Then
            .CustomDocumentProperties.Add _
                Name:="cpFrameWidth", LinkToContent:=False, _
                Type:=msoPropertyTypeString, Value:=INITIAL_VALUE_FRAME_WIDTH
        End If
        Me.TextBoxFrameWidth.Value = .CustomDocumentProperties("cpFrameWidth").Value
        'FrameHeight
        If Not is_exist_key("cpFrameHeight") Then
            .CustomDocumentProperties.Add _
                Name:="cpFrameHeight", LinkToContent:=False, _
                Type:=msoPropertyTypeString, Value:=INITIAL_VALUE_FRAME_HEIGHT
        End If
        Me.TextBoxFrameHeight.Value = .CustomDocumentProperties("cpFrameHeight").Value
        'FrameColor
        If Not is_exist_key("cpFrameColor") Then
            .CustomDocumentProperties.Add _
                Name:="cpFrameColor", LinkToContent:=False, _
                Type:=msoPropertyTypeString, Value:=INITIAL_VALUE_FRAME_COLOR
        End If
        Me.ComboBoxFrameColor.Value = .CustomDocumentProperties("cpFrameColor").Value
    End With
    
End Sub

'枠の色選択コンボボックスが変更されたときの動作
Private Sub ComboBoxFrameColor_Change()

    'ラベルの横に置いた色サンプルを選択した色に変更
    Me.LabelFrameColorSample.BackColor = get_color_code(Me.ComboBoxFrameColor.Value)

End Sub

'保存ボタンをクリックしたときの動作
Private Sub CommandButtonSettingSave_Click()
    
    With ThisWorkbook
        '現在のページのキャプションタイトルを取得
        page_caption = MultiPage.Pages.Item(Me.MultiPage.Value).Caption
        
        'キャプションタイトルごとにどの項目を保存するか分岐
        Select Case page_caption
            '汎用パーツの場合
            Case "汎用パーツ"
                'FrameWidth
                .CustomDocumentProperties("cpFrameWidth").Value = Me.TextBoxFrameWidth.Value
                'FrameHeight
                .CustomDocumentProperties("cpFrameHeight").Value = Me.TextBoxFrameHeight.Value
                'FrameColor
                .CustomDocumentProperties("cpFrameColor").Value = Me.ComboBoxFrameColor.Value
        End Select
    End With
    
    Unload Me

End Sub

'キャンセルボタンをクリックしたときの動作
Private Sub CommandButtonSettingCancel_Click()

    '自身を閉じる
    Unload Me

End Sub

