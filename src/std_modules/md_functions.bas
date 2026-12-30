Attribute VB_Name = "md_functions"
'枠(中が空洞で枠線のみの四角形オブジェクト)を作成する
Sub MakeFrame(control As IRibbonControl)

    'variable
    Dim frame_width As Integer
    Dim frame_height As Integer
    Dim frame_color As Long
    
    'カスタムプロパティが定義されていなかった場合、
    '初期値を指定して定義
    'その後ワーク変数にセット
    With ThisWorkbook
        'FrameWidth
        If Not is_exist_key("cpFrameWidth") Then
            .CustomDocumentProperties.Add _
                Name:="cpFrameWidth", LinkToContent:=False, _
                Type:=msoPropertyTypeString, Value:=INITIAL_VALUE_FRAME_WIDTH
        End If
        frame_width = .CustomDocumentProperties("cpFrameWidth").Value
        'FrameHeight
        If Not is_exist_key("cpFrameHeight") Then
            .CustomDocumentProperties.Add _
                Name:="cpFrameHeight", LinkToContent:=False, _
                Type:=msoPropertyTypeString, Value:=INITIAL_VALUE_FRAME_HEIGHT
        End If
        frame_height = .CustomDocumentProperties("cpFrameHeight").Value
        'FrameColor
        If Not is_exist_key("cpFrameColor") Then
            .CustomDocumentProperties.Add _
                Name:="cpFrameColor", LinkToContent:=False, _
                Type:=msoPropertyTypeString, Value:=INITIAL_VALUE_FRAME_COLOR
        End If
        frame_color = get_color_code(.CustomDocumentProperties("cpFrameColor").Value)
    End With
    
    '現在地のセルに四角形を作成
    ActiveSheet.Shapes.AddShape( _
        msoShapeRectangle, _
        ActiveCell.Left, ActiveCell.Top, _
        frame_width, frame_height _
    ).Select
    
    '線を指定色に、塗りつぶしを色なしにする
    With Selection.ShapeRange
        .Line.ForeColor.RGB = frame_color
        .Fill.Visible = msoFalse
    End With
    
    'フォントの名前とサイズ､色を指定
    'なぜ：のちの作業中にテキストボックスとして転用する可能性を考慮
    With Selection.ShapeRange.TextFrame2.TextRange.Font
        .NameComplexScript = "Meiryo UI"
        .NameFarEast = "Meiryo UI"
        .Name = "Meiryo UI"
        .Size = 11
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Fill.Solid
    End With
    
End Sub
    
'フキダシを作成する
Sub MakeFukidashi(control As IRibbonControl)

    'variable
    Dim fukidashi_width As Integer
    Dim fukidashi_height As Integer
    Dim fukidashi_color As Long
    
    fukidashi_width = 156
    fukidashi_height = 67
    fukidashi_color = RGB(255, 0, 0)

    '現在地のセルにフキダシ(Callout)を作成
    ActiveSheet.Shapes.AddShape( _
        msoShapeRectangularCallout, _
        ActiveCell.Left, ActiveCell.Top, _
        fukidashi_width, fukidashi_height _
    ).Select
    
    '線を指定色に、塗りつぶしを白にする
    With Selection.ShapeRange
        .Line.ForeColor.RGB = fukidashi_color
        .Fill.ForeColor.RGB = vbWhite
        .Fill.Solid
    End With
    
    'フォントの名前とサイズ､色を指定
    With Selection.ShapeRange.TextFrame2.TextRange.Font
        .NameComplexScript = "Meiryo UI"
        .NameFarEast = "Meiryo UI"
        .Name = "Meiryo UI"
        .Size = 11
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Fill.Solid
    End With
    
End Sub

'コメントタグ(注釈する枠と一言コメントを書き込むテキストボックスをコネクタでつないだもの)を作成する
Sub MakeCommentTag(control As IRibbonControl)
    
    'variable
    Dim commenttag_color As Long                      'コメントタグの色
    Dim commenttag_frame As Shape                   'パーツ１：枠
    Dim commenttag_frame_width As Integer        'パーツ１：枠の幅
    Dim commenttag_frame_height As Integer       'パーツ１：枠の高さ
    Dim commenttag_connector As Shape              'パーツ２：コネクタ
    Dim commenttag_txtbox As Shape                    'パーツ３：テキストボックス
    Dim commenttag_txtbox_width As Integer        'パーツ３：テキストボックスの幅
    Dim commenttag_txtbox_height As Integer       'パーツ３：テキストボックスの高さ
    
    commenttag_color = RGB(255, 0, 0)
    commenttag_frame_width = 250
    commenttag_frame_height = 100
    commenttag_txtbox_width = 218
    commenttag_txtbox_height = 65
    
    'パーツ１：枠を作成
    Set commenttag_frame = ActiveSheet.Shapes.AddShape( _
        msoShapeRectangle, _
        ActiveCell.Left, ActiveCell.Top, _
        commenttag_frame_width, commenttag_frame_height _
    )
    
    '線を指定色に、塗りつぶしを色なしにする
    With commenttag_frame
        .Line.ForeColor.RGB = commenttag_color
        .Fill.Visible = msoFalse
    End With
    
    'フォントの名前とサイズ､色を指定
    With commenttag_frame.TextFrame2.TextRange.Font
        .NameComplexScript = "Meiryo UI"
        .NameFarEast = "Meiryo UI"
        .Name = "Meiryo UI"
        .Size = 11
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Fill.Solid
    End With
    
    'パーツ２：コネクタを作成
    Set commenttag_connector = ActiveSheet.Shapes.AddConnector( _
        msoConnectorElbow, _
        ActiveCell.Left + 250, ActiveCell.Top + 50, _
        557, 516 _
    )
    
    '枠の右側にコネクタを接続
    commenttag_connector.ConnectorFormat.BeginConnect commenttag_frame, 4
    
    '線を指定色にする
    With commenttag_connector.Line
        .ForeColor.RGB = commenttag_color
    End With
    
    'パーツ３：テキストボックスの作成
    Set commenttag_txtbox = ActiveSheet.Shapes.AddShape( _
        msoShapeRectangle, _
        ActiveCell.Left + 400, ActiveCell.Top + 50, _
        commenttag_txtbox_width, commenttag_txtbox_height _
    )
    
    '線を指定色に、塗りつぶしを白にする
    With commenttag_txtbox
        .Line.ForeColor.RGB = commenttag_color
        .Fill.ForeColor.RGB = vbWhite
        .Fill.Solid
    End With
    
    'フォントの名前とサイズ､色を指定
    With commenttag_txtbox.TextFrame2.TextRange.Font
        .NameComplexScript = "Meiryo UI"
        .NameFarEast = "Meiryo UI"
        .Name = "Meiryo UI"
        .Size = 11
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Fill.Solid
    End With
    
    'テキストボックスの左側にコネクタを接続
    commenttag_connector.ConnectorFormat.EndConnect commenttag_txtbox, 2
    
    '全選択
    'なぜ：作成後まとめて移動しやすいように
    commenttag_frame.Select False
    commenttag_connector.Select False
    commenttag_txtbox.Select False

End Sub

'方眼紙の新規シートを作成
Sub MakeNewSheetOfGraphPaper(control As IRibbonControl)
    
    '現在アクティブなシートの後ろに作成
    Sheets.Add After:=ActiveSheet
    
    'セルを全選択
    Cells.Select
    'フォントを変更
    With Selection
        .Font.Name = "Meiryo UI"
        .Font.Size = 11
    End With
    '列幅を方眼紙になるよう調整
    Selection.ColumnWidth = 1.82
    
    '全選択を解除(A1セルを選択)
    Range("A1").Select

End Sub

'方眼紙上に表を作成する
Sub MakeTableForGraphPaper(control As IRibbonControl)

    '実行前
    '方眼紙上で表にしたい範囲を選択する
    
    Dim table_st_pos_row As Integer     '開始位置(表の左上)の行を保持
    Dim table_st_pos_cmn As Integer    '開始位置(表の左上)の列を保持
    Dim num_table_row As Integer       '選択範囲の行数を保持
    Dim num_table_cmn As Integer      '選択範囲の列数を保持
    Dim st_pos_cmn As Integer            '各列の開始位置
    Dim i As Integer                            '列開始から列終了までのカウンタ
    
    table_st_pos_row = Selection.Row
    table_st_pos_cmn = Selection.Column
    num_table_row = Selection.Rows.Count
    num_table_cmn = Selection.Columns.Count
    
    '中の縦罫線なしで格子を設定
    Selection.Borders.LineStyle = xlContinuous
    Selection.Borders(xlInsideVertical).LineStyle = xlNone
        
    '全て白背景にする
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    
    '列の開始位置に表の開始位置を格納
    st_pos_cmn = table_st_pos_cmn
    '列開始から列終了までForループ
    For i = 1 To num_table_cmn
        '値があった場合
        If Cells(table_st_pos_row, table_st_pos_cmn + i).Value <> "" Then
            '列開始から値があったところまでの範囲で右線のみ罫線を設定
            With Range( _
                Cells(table_st_pos_row, st_pos_cmn), _
                Cells( _
                    table_st_pos_row + num_table_row - 1, _
                    table_st_pos_cmn + i - 1 _
                ) _
            ).Borders(xlEdgeRight)
                .LineStyle = xIContinuous
                .ColorIndex = 0
            End With
            '各列の開始位置を更新
            st_pos_cmn = table_st_pos_cmn + i
        End If
    Next i
    
    '見出しの背景色を設定
    With Range( _
        Cells(table_st_pos_row, table_st_pos_cmn), _
        Cells(table_st_pos_row, table_st_pos_cmn + num_table_cmn - 1) _
    ).Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent2
        .TintAndShade = 0.799981688894314
        .PatternTintAndShade = 0
    End With
    
    '表の全体を選択(最初の選択に戻す)
    Range( _
        Cells(table_st_pos_row, table_st_pos_cmn), _
        Cells( _
            table_st_pos_row + num_table_row - 1, _
            table_st_pos_cmn + num_table_cmn - 1 _
        ) _
    ).Select
    
End Sub

'設定ウインドウを表示
Sub Setting(control As IRibbonControl)
    
    fm_setting.Show

End Sub

