Attribute VB_Name = "modCreatorMark"
Option Explicit

' =============================================================================
' modCreatorMark - Workbook Version & Metadata Custom Property Helper
' =============================================================================

Public Sub EnsureEvidenceFlowCreatorMark()
    Const PropertyName As String = "EvidenceFlowCreatorMark"
    Dim PropertyValue As String
    PropertyValue = "EvidenceFlow v6.1.1"

    On Error Resume Next
    ThisWorkbook.CustomDocumentProperties(PropertyName).Value = PropertyValue
    If Err.Number <> 0 Then
        Err.Clear
        ThisWorkbook.CustomDocumentProperties.Add _
            Name:=PropertyName, _
            LinkToContent:=False, _
            Type:=msoPropertyTypeString, _
            Value:=PropertyValue
    End If
    On Error GoTo 0
End Sub

Public Sub VerifyEvidenceFlowCreatorMark()
    On Error GoTo MarkNotFound
    Dim CreationMark As String
    CreationMark = CStr(ThisWorkbook.CustomDocumentProperties("EvidenceFlowCreatorMark").Value)
    MsgBox "Build Version:" & vbCrLf & vbCrLf & CreationMark, vbInformation, "EvidenceFlow"
    Exit Sub

MarkNotFound:
    MsgBox "Build Version property not found. Running initializer will set it.", vbExclamation, "EvidenceFlow"
End Sub

Public Sub CreatorMarkButton()
    On Error Resume Next
    Dim shp As Shape
    Set shp = ActiveSheet.Shapes(Application.Caller)
    If Not shp Is Nothing Then
        shp.Top = shp.Top + 1
        shp.Left = shp.Left + 1
        DoEvents
    End If
    VerifyEvidenceFlowCreatorMark
    If Not shp Is Nothing Then
        shp.Top = shp.Top - 1
        shp.Left = shp.Left - 1
    End If
    On Error GoTo 0
End Sub
