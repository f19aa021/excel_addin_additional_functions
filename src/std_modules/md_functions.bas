Attribute VB_Name = "md_functions"
Sub MakeFrame(control As IRibbonControl)

    'variable
    Dim frame_width As Integer
    Dim frame_height As Integer
    Dim frame_color As Integer
    
    'frame_width = Val(ThisWorkbook.CustomDocumentProperties("cpFrameWidth").Value)
    'frame_height = Val(ThisWorkbook.CustomDocumentProperties("cpFrameHeight").Value)
    frame_width = 144
    frame_height = 72
    frame_color = RGB(255, 0, 0)
    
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
    With Selection.ShapeRange.TextFrame2.TextRange.Font
        .NameComplexScript = "Meiryo UI"
        .NameFarEast = "Meiryo UI"
        .Name = "Meiryo UI"
        .Size = 11
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Fill.Solid
    End With
    
End Sub
    
Sub MakeFukidashi(control As IRibbonControl)

    'フキダシの作成
    ActiveSheet.Shapes.AddShape(msoShapeRectangularCallout, ActiveCell.Left, ActiveCell.Top, 156, 67).Select
    With Selection.ShapeRange
        .Line.ForeColor.RGB = RGB(255, 0, 0)
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Fill.Solid
    End With
    With Selection.ShapeRange.TextFrame2.TextRange.Font
        .NameComplexScript = "Meiryo UI"
        .NameFarEast = "Meiryo UI"
        .Name = "Meiryo UI"
        .Size = 11
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Fill.Solid
    End With
    
End Sub

Sub MakeCommentTag(control As IRibbonControl)
    
    'コメントタグ
    Dim rect As Shape
    Dim connector As Shape
    Dim chgbox As Shape
    
    '枠
    Set rect = ActiveSheet.Shapes.AddShape(msoShapeRectangle, ActiveCell.Left, ActiveCell.Top, 250, 100)
    rect.Select
    With Selection.ShapeRange
        .Line.ForeColor.RGB = RGB(255, 0, 0)
        .Fill.Visible = msoFalse
    End With
    With Selection.ShapeRange.TextFrame2.TextRange.Font
        .NameComplexScript = "Meiryo UI"
        .NameFarEast = "Meiryo UI"
        .Name = "Meiryo UI"
        .Size = 11
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Fill.Solid
    End With
    
    'コネクタ
    Set connector = ActiveSheet.Shapes.AddConnector(msoConnectorElbow, ActiveCell.Left + 250, ActiveCell.Top + 50, 557, 516)
    connector.Select
    Selection.ShapeRange.ConnectorFormat.BeginConnect rect, 4
    With Selection.ShapeRange.Line
        .ForeColor.RGB = RGB(255, 0, 0)
    End With
    
    'コメントボックス
    Set chgbox = ActiveSheet.Shapes.AddShape(msoShapeRectangle, ActiveCell.Left + 400, ActiveCell.Top + 50, 218, 65)
    chgbox.Select
    With Selection.ShapeRange
        .Line.ForeColor.RGB = RGB(255, 0, 0)
        .Fill.ForeColor.RGB = RGB(255, 255, 204)
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Fill.Solid
    End With
    With Selection.ShapeRange.TextFrame2.TextRange.Font
        .NameComplexScript = "Meiryo UI"
        .NameFarEast = "Meiryo UI"
        .Name = "Meiryo UI"
        Size = 11
        '.Fill.ForeColor.RGB = RGB(255, 0, 0)
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Fill.Solid
        '.Bold = msoTrue
    End With
    'Selection.ShapeRange(1).TextFrame2.TextRange.Characters.Text = "変更ID： " & Chr(13) & ""
    connector.Select
    Selection.ShapeRange.ConnectorFormat.EndConnect chgbox, 2
    
    '全選択
    rect.Select False
    connector.Select False
    chgbox.Select False

End Sub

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
        Range( _
            Cells(table_st_pos_row, st_pos_cmn), _
            Cells( _
                    table_st_pos_row + num_table_row - 1, _
                    table_st_pos_cmn + i - 1 _
                ) _
            ).Borders(xlEdgeRight).LineStyle = xIContinuous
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
    End With
        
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

Sub Setting(control As IRibbonControl)

    fm_setting.Show

End Sub

