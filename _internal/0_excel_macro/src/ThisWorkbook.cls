Attribute VB_Name = "현재_통합_문서"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Workbook_Open()
    NewsletterParser.ActivateInput
End Sub

Private Sub Workbook_Activate()
    NewsletterParser.ActivateInput
End Sub

Private Sub Workbook_Deactivate()
    NewsletterParser.RemovePasteShortcut
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    NewsletterParser.RemovePasteShortcut
End Sub
