Option Explicit

'========================================
' 設定
'========================================
Private Const CFG_SHEET As String = "Control"

' ズーム倍率のセル（例：Control!B1 に倍率）
Private Const CFG_ZOOM_CELL As String = "B1"

' 対象ブック（フルパス）のリスト範囲
' 例：Control!B2:B100 に 1行1パス
Private Const CFG_LIST_RANGE As String = "B2:B100"

' 処理後にブックを開いたままにするか
' False: マクロが開いたブックは閉じる（既に開いてたブックは当然そのまま）
Private Const KEEP_WORKBOOK_OPEN As Boolean = False

' マクロが開いたブックを閉じるとき、保存するか
' True: Save / False: 保存せず閉じる
Private Const SAVE_IF_OPENED_BY_MACRO As Boolean = True

' 一般的なズーム範囲（Excelの仕様）
Private Const ZOOM_MIN As Long = 10
Private Const ZOOM_MAX As Long = 400


'========================================
' エントリーポイント
'========================================
Public Sub ApplyZoomToAllSheets_MultiBooks()
    Dim ctrl As Worksheet
    Dim zoomRate As Long
    Dim errLog As String

    ' 元の状態退避（最後に復帰）
    Dim prevWb As Workbook
    Dim prevWs As Worksheet
    On Error Resume Next
    Set prevWb = ActiveWorkbook
    Set prevWs = ActiveSheet
    On Error GoTo 0

    Set ctrl = GetWorksheetOrFail(CFG_SHEET)
    If ctrl Is Nothing Then Exit Sub

    ' ズーム取得＆バリデーション
    If Not TryGetZoomRate(ctrl.Range(CFG_ZOOM_CELL).Value, zoomRate, errLog) Then
        MsgBox errLog, vbExclamation, "ズーム倍率エラー"
        Exit Sub
    End If

    ' リスト範囲を処理
    ProcessWorkbookList ctrl, zoomRate, errLog

    ' 元のアクティブ状態へ復帰（可能な範囲で）
    On Error Resume Next
    If Not prevWb Is Nothing Then prevWb.Activate
    If Not prevWs Is Nothing Then prevWs.Activate
    On Error GoTo 0

    If Len(errLog) > 0 Then
        MsgBox "完了しました（ただし一部エラーあり）:" & vbCrLf & vbCrLf & errLog, vbExclamation, "ズーム統一"
    Else
        MsgBox "完了しました。ズーム倍率: " & zoomRate & "%", vbInformation, "ズーム統一"
    End If
End Sub


'========================================
' リスト範囲の各行（フルパス）を処理
'========================================
Private Sub ProcessWorkbookList(ByVal ctrl As Worksheet, ByVal zoomRate As Long, ByRef errLog As String)
    Dim rng As Range, cell As Range
    Dim path As String
    Dim wb As Workbook
    Dim openedByMe As Boolean

    On Error GoTo EH

    Set rng = ctrl.Range(CFG_LIST_RANGE)

    For Each cell In rng.Cells
        path = Trim$(CStr(cell.Value))
        If Len(path) = 0 Then
            ' 空行はスキップ（B2:B100 の途中が空でも継続）
            GoTo ContinueNext
        End If

        openedByMe = False
        Set wb = ResolveWorkbookByPath(path, openedByMe, errLog)
        If wb Is Nothing Then GoTo ContinueNext

        ' ズーム適用（複数ウィンドウ対応）
        ApplyZoomToWorkbookAllSheets wb, zoomRate
        
        ' 表示変更を「変更あり」として扱わせる
        If openedByMe Then
            wb.Saved = False
        End If

        ' マクロが開いたブックのみ、設定に応じて閉じる
        If openedByMe Then
            If Not KEEP_WORKBOOK_OPEN Then
                On Error Resume Next
                wb.Close SaveChanges:=SAVE_IF_OPENED_BY_MACRO
                On Error GoTo 0
            End If
        End If

ContinueNext:
        Set wb = Nothing
    Next cell

    Exit Sub

EH:
    errLog = errLog & "リスト処理中にエラー: " & Err.Description & vbCrLf
End Sub


'========================================
' ブック内全シートへズーム適用（複数ウィンドウにも対応）
'========================================
Private Sub ApplyZoomToWorkbookAllSheets(ByVal wb As Workbook, ByVal zoomRate As Long)
    Dim ws As Worksheet
    Dim w As Window

    For Each w In wb.Windows
        w.Activate
        For Each ws In wb.Worksheets
            ws.Activate
            w.Zoom = zoomRate
        Next ws
    Next w
End Sub


'========================================
' パス専用：Workbookを解決（開いていればそれ、無ければOpen）
'========================================
Private Function ResolveWorkbookByPath(ByVal path As String, ByRef openedByMe As Boolean, ByRef errLog As String) As Workbook
    Dim wb As Workbook

    ' 既に開いているか（FullName一致）
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
            Set ResolveWorkbookByPath = wb
            Exit Function
        End If
    Next wb

    ' ファイル存在チェック
    If Len(Dir$(path)) = 0 Then
        errLog = errLog & "ファイルが存在しません: " & path & vbCrLf
        Exit Function
    End If

    ' 開く
    On Error GoTo EH
    Set ResolveWorkbookByPath = Workbooks.Open(Filename:=path, UpdateLinks:=False, ReadOnly:=False)
    openedByMe = True
    Exit Function

EH:
    errLog = errLog & "ブックを開けませんでした: " & path & " / " & Err.Description & vbCrLf
    Set ResolveWorkbookByPath = Nothing
End Function


'========================================
' ズーム倍率の取得とバリデーション（整数のみ）
'========================================
Private Function TryGetZoomRate(ByVal v As Variant, ByRef zoomRate As Long, ByRef errLog As String) As Boolean
    Dim s As String
    s = Trim$(CStr(v))

    If Len(s) = 0 Then
        errLog = CFG_SHEET & "!" & CFG_ZOOM_CELL & " に倍率が未入力です。"
        TryGetZoomRate = False
        Exit Function
    End If

    If Not IsNumeric(s) Then
        errLog = "倍率は数値で入力してください: " & s
        TryGetZoomRate = False
        Exit Function
    End If

    ' 小数は拒否（事故防止）
    If InStr(1, s, ".", vbTextCompare) > 0 Then
        errLog = "倍率は整数(%)で入力してください（小数は不可）: " & s
        TryGetZoomRate = False
        Exit Function
    End If

    zoomRate = CLng(s)

    If zoomRate < ZOOM_MIN Or zoomRate > ZOOM_MAX Then
        errLog = "倍率は " & ZOOM_MIN & "% ～ " & ZOOM_MAX & "% の範囲で指定してください。入力値: " & zoomRate & "%"
        TryGetZoomRate = False
        Exit Function
    End If

    TryGetZoomRate = True
End Function


'========================================
' 管理シート取得
'========================================
Private Function GetWorksheetOrFail(ByVal sheetName As String) As Worksheet
    On Error GoTo EH
    Set GetWorksheetOrFail = ThisWorkbook.Worksheets(sheetName)
    Exit Function
EH:
    MsgBox "管理シート '" & sheetName & "' が見つかりません。作成して名前を合わせてください。", vbExclamation, "設定不足"
    Set GetWorksheetOrFail = Nothing
End Function
