Attribute VB_Name = "BulkSmsHelpers"
Option Explicit

Private Const STATUS_HEADER As String = "SMS Status"
Private Const RESPONSE_HEADER As String = "SMS Response"
Private Const ERROR_HEADER As String = "SMS Error"

Public Sub EnsureSmsOutputColumns()
    Dim ws As Worksheet
    Set ws = ActiveSheet

    Call EnsureHeader(ws, STATUS_HEADER)
    Call EnsureHeader(ws, RESPONSE_HEADER)
    Call EnsureHeader(ws, ERROR_HEADER)
End Sub

Public Sub HighlightMappedColumn(ByVal headerName As String)
    Dim ws As Worksheet
    Dim headerCell As Range

    Set ws = ActiveSheet
    ws.Cells.Interior.ColorIndex = xlColorIndexNone

    Set headerCell = FindHeaderCell(ws, headerName)
    If Not headerCell Is Nothing Then
        ws.Columns(headerCell.Column).Interior.Color = RGB(255, 242, 204)
    End If
End Sub

Public Function GetHeaderList() As String
    Dim ws As Worksheet
    Dim lastColumn As Long
    Dim items() As String
    Dim col As Long

    Set ws = ActiveSheet
    lastColumn = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    ReDim items(1 To lastColumn)

    For col = 1 To lastColumn
        items(col) = CStr(ws.Cells(1, col).Value)
    Next col

    GetHeaderList = Join(items, "|")
End Function

Private Sub EnsureHeader(ByVal ws As Worksheet, ByVal headerName As String)
    Dim lastColumn As Long

    If FindHeaderCell(ws, headerName) Is Nothing Then
        lastColumn = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, lastColumn).Value = headerName
    End If
End Sub

Private Function FindHeaderCell(ByVal ws As Worksheet, ByVal headerName As String) As Range
    Dim headerRange As Range

    Set headerRange = ws.Rows(1).Find(What:=headerName, LookIn:=xlValues, LookAt:=xlWhole)
    If Not headerRange Is Nothing Then
        Set FindHeaderCell = headerRange
    End If
End Function
