Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Worksheet_Activate()
    NewsletterParser.ActivateInput
End Sub

Private Sub Worksheet_Deactivate()
    NewsletterParser.RemovePasteShortcut
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    NewsletterParser.UpdatePasteShortcut Me, Target
End Sub

' VBA 편집기에서 "Microsoft Excel Objects > 최종 업로드"를 열고
' 이 코드를 시트 코드 창에 붙여넣으세요.
' 아카데미 원문 여러 건은 아카데미 연번 1의 B열에 한 번에 붙여넣으세요.
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim oldEvents As Boolean
    Dim rawText As String
    Dim targetRow As Long
    Dim pastedRow As Range
    Dim pastedCell As Range
    Dim lineText As String

    If Target.Column <> 2 Then Exit Sub
    If Target.Areas.Count <> 1 Then Exit Sub
    oldEvents = Application.EnableEvents
    On Error GoTo Failed

    ' 일반 붙여넣기로 나뉜 행·열을 복원합니다. 병합 셀은 템플릿에 없습니다.
    For Each pastedRow In Target.Rows
        lineText = ""
        For Each pastedCell In pastedRow.Cells
            If lineText <> "" Then lineText = lineText & vbTab
            If Not IsError(pastedCell.Value2) Then lineText = lineText & CStr(pastedCell.Value2)
        Next pastedCell
        If rawText <> "" Then rawText = rawText & vbLf
        rawText = rawText & lineText
    Next pastedRow
    If Not NewsletterParser.LooksLikeRawText(rawText) Then Exit Sub
    targetRow = Target.Cells(1, 1).Row

    Application.EnableEvents = False

    ' 방금 붙여넣기를 먼저 되돌려 기존 행을 안전하게 보존한 뒤 파싱 결과를 씁니다.
    Application.Undo
    NewsletterParser.RegisterRawTextAtRow Me, rawText, targetRow
    If targetRow = 1 Then Me.Range("B1").ClearContents

    Application.EnableEvents = oldEvents
    ' MsgBox "원문을 등록했습니다.", vbInformation
    Exit Sub

Failed:
    Application.EnableEvents = oldEvents
    MsgBox "등록하지 못했습니다." & vbCrLf & vbCrLf & Err.Description, vbExclamation
End Sub
