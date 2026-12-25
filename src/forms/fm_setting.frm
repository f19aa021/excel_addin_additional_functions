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
Private Sub UserForm_Initialize()

    With ThisWorkbook
        If is_exist_key("cpFrame Width") Then
            Me.TextBox1.Value = .CustomDocumentProperties("cpFrame Width").Value
        End If
        If is_exist_key("cpFrameHeight") Then
            Me.TextBox2.Value = .CustomDocumentProperties("cpFrameHeight").Value
        End If
    End With
    
End Sub

Private Sub CommandButtonSettingSave_Click()

    With ThisWorkbook
        page_caption = MultiPagel.Pages.Item(Me.MultiPagel.Value).Caption
        Select Case page_caption
        
        Case "汎用パーツ"
            If is_exist_key("cpFrame Width") Then
                .CustomDocumentProperties("cpFrameWidth").Value = Me.TextBox1.Value
            Else
                .CustomDocumentProperties.Add _
                    Name:="cpFrameWidth", LinkToContent:=False, _
                    Type:=msoPropertyTypeString, Value:=Me.TextBox1.Value
            End If
        
            If is_exist_key("cpFrameHeight") Then
                .CustomDocument Properties("cpFrameHeight").Value = Me.TextBox2.Value
            Else
                .CustomDocumentProperties.Add _
                    Name:="cpFrameHeight", LinkToContent:=False, _
                    Type:=msoPropertyTypeString, Value:=Me.TextBox2.Value
            End If
        End Select
    End With
    
    Unload Me

End Sub

Private Sub CommandButtonSettingCancel_Click()

    Unload.Me

End Sub

