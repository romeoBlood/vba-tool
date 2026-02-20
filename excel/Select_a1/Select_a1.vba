Option Explicit

'========================
' 設定
'========================
Private Const CFG_SHEET As String = "Control"
Private Const CFG_BASEFOLDER_CELL As String = "B1"      ' 任意：空ならフルパス前提
Private Const CFG_LIST_RANGE As String = "B2:B100"      ' ここに複数ファイル指定（複数セルOK）
Private Const KEEP_WORKBOOK_OPEN As Boolean = False      ' 処理後に対象ブックを閉じる
Private Const SAVE_IF_OPENED_BY_MACRO As Boolean = True ' マクロが開いた場合に保存するか（必要ならTrue）


'========================
' ボタンから呼ぶ入口
'========================
Public Sub Btn_SelectA1_AllSheets_MultiFiles_FromCells()
    Dim baseFolder As String
    Dim targets As Collection
    Dim errors As Collection
    Set errors = New Collection

    On Error GoTo FailFast

    baseFolder = GetBaseFolder(ThisWorkbook, CFG_SHEET, CFG_BASEFOLDER_CELL)
    Set targets = GetTargetPathsFromRange(ThisWorkbook, CFG_SHEET, CFG_LIST_RANGE, baseFolder)

    If targets.Count = 0 Then
        MsgBox "対象ファイルが見つかりませんでした。" & vbCrLf & _
               "・" & CFG_SHEET & "!" & CFG_LIST_RANGE & " にファイル名/パスを入れてください。", vbExclamation
        Exit Sub
    End If

    ProcessMultipleWorkbooks targets, errors, KEEP_WORKBOOK_OPEN, SAVE_IF_OPENED_BY_MACRO

    ShowResultMessage targets, errors
    Exit Sub

FailFast:
    MsgBox "エラーが発生しました: " & Err.Description, vbCritical
End Sub

'========================
' 複数ブック処理
'========================
Private Sub ProcessMultipleWorkbooks(ByVal targets As Collection, ByVal errors As Collection, _
                                     ByVal keepOpen As Boolean, ByVal saveIfOpenedByMacro As Boolean)
    Dim i As Long
    For i = 1 To targets.Count
        Dim fullPath As String
        fullPath = CStr(targets(i))

        ' 入力検証：フォルダ/拡張子無し/Excel以外を弾く
        Dim reason As String
        If Not ValidateTargetPath(fullPath, reason) Then
            errors.Add "入力不正: " & fullPath & "（" & reason & "）"
            GoTo NextItem
        End If

        ProcessOneWorkbook fullPath, errors, keepOpen, saveIfOpenedByMacro

NextItem:
    Next i
End Sub

Private Sub ProcessOneWorkbook(ByVal fullPath As String, ByVal errors As Collection, _
                               ByVal keepOpen As Boolean, ByVal saveIfOpenedByMacro As Boolean)

    Dim wb As Workbook
    Dim wasOpen As Boolean
    wasOpen = False

    ' すでに開いているか（FullName一致）
    Dim w As Workbook
    For Each w In Application.Workbooks
        If StrComp(w.FullName, fullPath, vbTextCompare) = 0 Then
            Set wb = w
            wasOpen = True
            Exit For
        End If
    Next w

    ' 開いてなければ開く
    If wb Is Nothing Then
        If Dir(fullPath) = "" Then
            errors.Add "見つかりません: " & fullPath
            Exit Sub
        End If
        On Error GoTo OpenErr
        Set wb = Workbooks.Open(Filename:=fullPath, ReadOnly:=False)
        On Error GoTo 0
    End If

    ' 全シートA1選択
    On Error GoTo CoreErr
    SelectA1AllSheets_Core wb
    On Error GoTo 0

    ' 開いたのがマクロで、閉じる運用なら閉じる
    If (Not wasOpen) And (Not keepOpen) Then
        If saveIfOpenedByMacro Then
            wb.Close SaveChanges:=True
        Else
            wb.Close SaveChanges:=False
        End If
    End If

    Exit Sub

OpenErr:
    errors.Add "開けません: " & fullPath & "（" & Err.Description & "）"
    Exit Sub

CoreErr:
    errors.Add "処理失敗: " & fullPath & "（" & Err.Description & "）"
    Exit Sub
End Sub

'========================
' 全ワークシートA1選択
'========================
Private Sub SelectA1AllSheets_Core(ByVal wb As Workbook)
    Dim ws As Worksheet

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error GoTo SafeExit

    ' 全シートA1（可視シートのみ）
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            ws.Activate
            ws.Range("A1").Select
        End If
    Next ws

    ' 左端（インデックス最小）の可視シートをアクティブにする
    Dim leftMost As Worksheet
    Set leftMost = Nothing

    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            If leftMost Is Nothing Then
                Set leftMost = ws
            ElseIf ws.Index < leftMost.Index Then
                Set leftMost = ws
            End If
        End If
    Next ws

    If Not leftMost Is Nothing Then
        leftMost.Activate
        leftMost.Range("A1").Select
    End If

    SafeExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    ' マクロで開いて保存する運用なら、変更フラグを立てる（必要なら）
    wb.Saved = False
End Sub

'========================
' 入力取得：ベースフォルダ
'========================
Private Function GetBaseFolder(ByVal controlWb As Workbook, ByVal sheetName As String, ByVal addr As String) As String
    Dim v As String
    v = Trim(CStr(controlWb.Worksheets(sheetName).Range(addr).Value))

    If v = "" Then
        GetBaseFolder = ""
        Exit Function
    End If

    ' 末尾\ を揃える
    If Right$(v, 1) <> "\" And Right$(v, 1) <> "/" Then v = v & "\"
    GetBaseFolder = v
End Function

'========================
' 入力取得：対象パス（複数セル + カンマ/改行区切り対応）
'========================
Private Function GetTargetPathsFromRange(ByVal controlWb As Workbook, ByVal sheetName As String, _
                                        ByVal rangeAddr As String, ByVal baseFolder As String) As Collection
    Dim col As New Collection
    Dim ws As Worksheet
    Set ws = controlWb.Worksheets(sheetName)

    Dim c As Range
    For Each c In ws.Range(rangeAddr).Cells
        Dim raw As String
        raw = Trim(CStr(c.Value))
        If raw <> "" Then
            ' ★ ここだけ変更：分解しない
            col.Add ResolveToFullPath(raw, baseFolder)
        End If
    Next c

    ' 重複排除（キーにFullPath文字列）
    Dim uniq As New Collection
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 1 To col.Count
        Dim p As String
        p = CStr(col(i))
        If Not dict.Exists(LCase$(p)) Then
            dict.Add LCase$(p), True
            uniq.Add p
        End If
    Next i

    Set GetTargetPathsFromRange = uniq
End Function


'========================
' パス解決：フルパスならそのまま／ファイル名だけなら baseFolder と結合
'========================
Private Function ResolveToFullPath(ByVal inputPath As String, ByVal baseFolder As String) As String
    Dim p As String
    p = inputPath

    ' 先頭/末尾のダブルクォート除去（セルに "C:\xxx.xlsx" みたいに書いてもOK）
    If Left$(p, 1) = """" And Right$(p, 1) = """" And Len(p) >= 2 Then
        p = Mid$(p, 2, Len(p) - 2)
    End If

    ' すでにフルパスっぽい（C:\ or \\server\）
    If (Len(p) >= 2 And Mid$(p, 2, 1) = ":") Or (Left$(p, 2) = "\\") Then
        ResolveToFullPath = p
        Exit Function
    End If

    ' baseFolderが空なら、そのまま返す（= フルパス前提の運用）
    If baseFolder = "" Then
        ResolveToFullPath = p
        Exit Function
    End If

    ResolveToFullPath = baseFolder & p
End Function

'========================
' inputPath が「フォルダ」や「拡張子なし」を弾く
' 返り値: True=OK / False=NG（理由は reason に入る）
'========================
Private Function ValidateTargetPath(ByVal fullPath As String, ByRef reason As String) As Boolean
    reason = ""

    Dim p As String
    p = Trim$(fullPath)

    If p = "" Then
        reason = "空です"
        ValidateTargetPath = False
        Exit Function
    End If

    ' 末尾が \ や / はフォルダ扱い
    Dim lastChar As String
    lastChar = Right$(p, 1)
    If lastChar = "\" Or lastChar = "/" Then
        reason = "フォルダパスです（末尾が \ または /）"
        ValidateTargetPath = False
        Exit Function
    End If

    ' 拡張子が無い（= ファイル名っぽくない）ものを弾く
    Dim dotPos As Long
    dotPos = InStrRev(p, ".")
    If dotPos = 0 Or dotPos = Len(p) Then
        reason = "拡張子がありません（例: .xlsx）"
        ValidateTargetPath = False
        Exit Function
    End If

    ' Excelファイル拡張子以外を弾く（必要なら追加）
    Dim ext As String
    ext = LCase$(Mid$(p, dotPos + 1))
    Select Case ext
        Case "xlsx", "xlsm", "xls", "xlsb"
            ' OK
        Case Else
            reason = "Excelファイルではない拡張子です: ." & ext
            ValidateTargetPath = False
            Exit Function
    End Select

    ' フォルダの実在チェック（親フォルダ）
    Dim folderPath As String
    folderPath = Left$(p, InStrRev(p, "\"))
    If folderPath <> "" Then
        If Dir(folderPath, vbDirectory) = "" Then
            reason = "親フォルダが存在しません: " & folderPath
            ValidateTargetPath = False
            Exit Function
        End If
    End If

    ValidateTargetPath = True
End Function


'========================
' 結果表示
'========================
Private Sub ShowResultMessage(ByVal targets As Collection, ByVal errors As Collection)
    Dim msg As String
    msg = "処理対象: " & targets.Count & " 件" & vbCrLf

    If errors.Count = 0 Then
        msg = msg & "すべて正常にA1へ移動しました。"
        MsgBox msg, vbInformation
        Exit Sub
    End If

    msg = msg & "失敗: " & errors.Count & " 件" & vbCrLf & vbCrLf

    Dim i As Long
    For i = 1 To errors.Count
        msg = msg & "・" & CStr(errors(i)) & vbCrLf
    Next i

    MsgBox msg, vbExclamation
End Sub

