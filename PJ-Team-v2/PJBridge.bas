Attribute VB_Name = "PJBridge"
Option Explicit
' PJ Team pilot. Shared workbook contains NO executable instructions in journal cells.
Private Const PJSignature As String = "PJTEAM-1"
Private Const PJLogSheet As String = "PJ_Log"
Private Const PJHubSheet As String = "PJ_Team"
Private Const N As Long = 20
Private Const FirstEventRow As Long = 4
Private isRunning As Boolean, slot As Long, home As String, token As String
Private scheduled As Date, scheduledProc As String, seq As Long, tickBusy As Boolean

Private lockFile As Integer

Private Function existsSheet(ByVal nme As String) As Boolean
    Dim w As Worksheet
    For Each w In ThisWorkbook.Worksheets
        If w.Name = nme Then existsSheet = True
    Next
End Function

Private Function freshToken() As String
    Randomize
    freshToken = Format$(Now, "yyyymmddhhnnss") & "-" & Hex$(CLng(Rnd() * 1000000000#))
End Function

Public Sub PJ_Setup()
    On Error GoTo failed
    Dim w As Worksheet, journal As Worksheet, i As Long
    If existsSheet(PJHubSheet) Or existsSheet(PJLogSheet) Then
        MsgBox "初期化済みです。PJ_Start を実行してください。": Exit Sub
    End If
    If ThisWorkbook.FileFormat <> xlOpenXMLWorkbookMacroEnabled Then
        MsgBox "先に空のマクロ有効ブック（.xlsm）として保存してください。": Exit Sub
    End If
    If MsgBox("このブックに共有用のシートを2枚追加します。試験用の空ブックで実行してください。", vbOKCancel) <> vbOK Then Exit Sub
    Set w = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
    w.Name = PJHubSheet
    Set journal = ThisWorkbook.Worksheets.Add(After:=w)
    journal.Name = PJLogSheet
    With w
        .Columns("A").ColumnWidth = 5
        .Columns("B").ColumnWidth = 28
        .Columns("C").ColumnWidth = 78
        .Rows("2:14").RowHeight = 28
        .Range("B2:C2").Merge
        .Range("B2").Value2 = "工程ノート  |  OneDrive 共同編集テスト"
        .Range("B4").Value2 = "ブック ID"
        .Range("C4").Value2 = freshToken()
        .Range("B5").Value2 = "形式"
        .Range("C5").Value2 = PJSignature
        .Range("B7").Value2 = "1   接続"
        .Range("C7").Value2 = "自動保存を確認し、Alt + F8 から PJ_Start を実行します。"
        .Range("B8").Value2 = "2   利用者番号"
        .Range("C8").Value2 = "同じ番号を他の端末と共有しないでください。初期登録は 1 番です。"
        .Range("B9").Value2 = "3   Edge"
        .Range("C9").Value2 = "PJ-Team.html の「Excel 接続」で、作成された専用フォルダーを選びます。"
        .Range("B10").Value2 = "4   終了"
        .Range("C10").Value2 = "Edge で切断し、PJ_Stop を実行してから Excel の保存完了を確認します。"
        .Range("B12").Value2 = "注意"
        .Range("C12").Value2 = "PJ_Log は同期用です。編集、並べ替え、行列の削除は行わないでください。"
        .Range("B13").Value2 = "確認"
        .Range("C13").Value2 = "他の端末での受信を確認してから、次の操作へ進んでください。"
        .Range("B4:B13").Font.Bold = True
        .Range("B4:B13").Interior.Color = RGB(226, 243, 241)
        .Range("B2:C2").Interior.Color = RGB(19, 46, 70)
        .Range("B2").Font.Color = vbWhite
        .Range("B2").Font.Size = 16
        .Range("B2").Font.Bold = True
    End With
    With journal
        .Columns("A:T").ColumnWidth = 22
        .Rows("1:3").RowHeight = 23
        .Range("A1:T1").Interior.Color = RGB(19, 46, 70)
        .Range("A1:T1").Font.Color = vbWhite
        .Range("A3:T3").Interior.Color = RGB(226, 243, 241)
        For i = 1 To N
            .Cells(1, i).Value2 = "利用者 " & CStr(i)
            .Cells(3, i).Value2 = "更新記録（編集禁止）"
        Next
    End With
    PJ_Upgrade
    Exit Sub
failed:
    MsgBox "初期化できませんでした。" & Err.Description, vbExclamation
End Sub

Private Function autoFlag() As String
    On Error Resume Next
    autoFlag = "0"
    If ThisWorkbook.AutoSaveOn Then autoFlag = "1"
End Function

Private Function projectFolder() As String
    Dim userRoot As String, id As String, fs As Object, subPath As String
    id = CStr(ThisWorkbook.Worksheets(PJHubSheet).Range("C4").Value2)
    If id Like "*[!0-9A-Fa-f-]*" Or Len(id) < 10 Or Len(id) > 60 Then Err.Raise 5
    userRoot = Environ$("USERPROFILE")
    If Mid$(userRoot, 2, 2) <> ":\" Or InStr(1, userRoot, "OneDrive", vbTextCompare) > 0 Then Err.Raise 76
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.GetDrive(Left$(userRoot, 2)).DriveType <> 2 Then Err.Raise 76
    subPath = userRoot & "\PJTeamLocal"
    ensureLocal subPath
    subPath = subPath & "\PJ-" & id
    ensureLocal subPath
    projectFolder = subPath & "\"
End Function

Private Sub ensureLocal(ByVal folder As String)
    Dim fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(folder) Then MkDir folder
    If (fs.GetFolder(folder).Attributes And 1024) <> 0 Then Err.Raise 76
End Sub

Private Function getSlot(ByVal forcePrompt As Boolean) As Long
    Dim path As String, f As Integer, v As Variant, saved As String
    path = projectFolder() & "slot.txt"
    If Len(Dir$(path)) > 0 Then
        f = FreeFile
        Open path For Input As #f
        If Not EOF(f) Then Line Input #f, saved
        Close #f
    End If
    If Not forcePrompt And (saved Like "#" Or saved Like "##") Then
        If Val(saved) >= 1 And Val(saved) <= N Then getSlot = CLng(saved): Exit Function
    End If
    v = Application.InputBox("自分専用の番号（1～20）を入力してください。別のPCと共有しないでください。", "利用者番号の登録", saved, Type:=1)
    If VarType(v) = vbBoolean Then Exit Function
    If v < 1 Or v > N Or v <> Fix(v) Then Err.Raise 5
    f = FreeFile
    Open path For Output As #f
    Print #f, CStr(CLng(v))
    Close #f
    getSlot = CLng(v)
End Function

Public Sub PJ_User()
    On Error GoTo failed
    If isRunning Then MsgBox "共同編集を終了してから変更してください。": Exit Sub
    Dim chosen As Long
    chosen = getSlot(True)
    If chosen > 0 Then MsgBox "次回から利用者 " & chosen & " 番で開始します。"
    Exit Sub
failed:
    MsgBox "番号を保存できません。" & Err.Description, vbExclamation
End Sub

Private Sub unlockLocal()
    On Error Resume Next
    If lockFile > 0 Then Close #lockFile
    If lockFile > 0 Then Application.StatusBar = False
    lockFile = 0
End Sub

Private Sub addControl(ByVal ws As Worksheet, ByVal pos As Double, ByVal labelText As String, ByVal proc As String, ByVal shade As Long)
    Dim btn As Shape
    On Error Resume Next
    ws.Shapes("btn_" & proc).Delete
    On Error GoTo 0
    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, pos, ws.Range("B15").Top, 122, 32)
    With btn
        .Name = "btn_" & proc
        .Fill.ForeColor.RGB = shade
        .Line.Visible = msoFalse
        .TextFrame.Characters.Text = labelText
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
        .TextFrame.HorizontalAlignment = xlHAlignCenter
        .TextFrame.VerticalAlignment = xlVAlignCenter
        .Placement = xlFreeFloating
        .OnAction = proc
    End With
End Sub

Public Sub PJ_Upgrade()
    On Error GoTo failed
    Dim ws As Worksheet, x As Double
    If isRunning Then MsgBox "共同編集を終了してください。": Exit Sub
    If Not existsSheet(PJLogSheet) Then Err.Raise 5
    Set ws = ThisWorkbook.Worksheets(PJHubSheet)
    If ws.Range("C5").Value2 <> PJSignature Then Err.Raise 5
    ws.Range("B2").Value2 = "工程ノート  |  共同編集  0.2"
    ws.Range("C7").Value2 = "自動保存を確認し、下の「共同編集開始」を押します。"
    ws.Range("C8").Value2 = "番号はこのPCに記憶します。他の利用者やPCと重複させないでください。"
    ws.Range("C9").Value2 = "共通のHTMLをEdgeで開き、初回は専用フォルダーを選びます。"
    ws.Range("C10").Value2 = "Edgeで切断し「共同編集終了」を押して、保存完了を確認します。"
    x = ws.Range("B15").Left
    addControl ws, x, "共同編集開始", "PJ_Start", RGB(8, 111, 99)
    addControl ws, x + 130, "共同編集終了", "PJ_Stop", RGB(145, 65, 54)
    addControl ws, x + 260, "接続先を確認", "PJ_Check", RGB(35, 69, 100)
    addControl ws, x + 390, "利用者番号の変更", "PJ_User", RGB(35, 69, 100)
    ws.Activate
    MsgBox "ボタンを設定しました。ブックを保存してください。"
    Exit Sub
failed:
    MsgBox "ボタンの設定に失敗しました。" & Err.Description, vbExclamation
End Sub

Private Sub cleanExitFiles()
    Dim f As Integer, raw As String, parts As Variant
    If Len(Dir$(home & "PJ-Send.txt")) = 0 Then Exit Sub
    f = FreeFile
    Open home & "PJ-Send.txt" For Binary Access Read Lock Write As #f
    If LOF(f) < 1 Or LOF(f) > 8192 Then Close #f: Exit Sub
    raw = Space$(LOF(f))
    Get #f, , raw
    Close #f
    parts = Split(Replace(raw, vbCr, ""), vbLf)
    If UBound(parts) <> 2 Then Exit Sub
    If parts(0) <> PJSignature & "|" & token Or parts(2) <> "END" Then Exit Sub
    If Left$(parts(1), 2) <> "S|" Or Right$(parts(1), Len("%22ts%22%3A0%7D")) <> "%22ts%22%3A0%7D" Then Exit Sub
    If ThisWorkbook.Worksheets(PJLogSheet).Cells(2, slot).Value2 <> parts(1) Then Exit Sub
    Kill home & "PJ-State.txt"
    Kill home & "PJ-Send.txt"
End Sub


Public Sub PJ_Start()
    On Error GoTo failed
    Dim id As String, f As Integer, firstRun As Boolean
    If isRunning Then MsgBox "接続済みです。先に PJ_Stop を実行してください。": Exit Sub
    If Not existsSheet(PJHubSheet) Or Not existsSheet(PJLogSheet) Then MsgBox "作成者が PJ_Setup を実行してください。": Exit Sub
    If ThisWorkbook.ReadOnly Then MsgBox "読み取り専用です。": Exit Sub
    If ThisWorkbook.Worksheets(PJHubSheet).Range("C5").Value2 <> PJSignature Then Err.Raise 5
    id = CStr(ThisWorkbook.Worksheets(PJHubSheet).Range("C4").Value2)
    If id Like "*[!0-9A-Fa-f-]*" Or Len(id) < 10 Then Err.Raise 5
    If autoFlag() <> "1" Then
        If MsgBox("自動保存がオフです。ローカル単独試験のみで進めますか？", vbOKCancel + vbExclamation) <> vbOK Then Exit Sub
    End If
    slot = getSlot(False)
    If slot = 0 Then Exit Sub
    home = projectFolder() & "User-" & Format$(slot, "00")
    firstRun = (Len(Dir$(home, vbDirectory)) = 0)
    ensureLocal home
    home = home & "\"
    f = FreeFile
    Open home & "session.lock" For Binary Access Read Write Lock Read Write As #f
    lockFile = f
    token = id & "|" & CStr(slot) & "|" & freshToken()
    If firstRun Then showLocalPath
    scheduledProc = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PJ_Tick"
    isRunning = True: seq = 0
    Snapshot
    Application.StatusBar = "工程ノート  |  利用者 " & slot & " 番で実行中。Edgeで接続してください。"
    PJ_Tick
    Exit Sub
failed:
    unlockLocal
    isRunning = False
    MsgBox "接続準備に失敗しました。" & Err.Description, vbExclamation
End Sub

Private Sub showLocalPath()
    Dim scratch As String
    scratch = InputBox("必要なら Ctrl+C でコピーし、Edgeのフォルダー選択欄に貼り付けます。", "利用者 " & slot & " 番の接続先", home)
End Sub

Public Sub PJ_Check()
    On Error GoTo failed
    If Not existsSheet(PJHubSheet) Or Not existsSheet(PJLogSheet) Then
        MsgBox "PJ_Setup の実行が必要です。": Exit Sub
    End If
    Dim ws As Worksheet, c As Long, cellsUsed As Long
    Set ws = ThisWorkbook.Worksheets(PJLogSheet)
    For c = 1 To N
        cellsUsed = cellsUsed + Application.Max(0, ws.Cells(ws.Rows.Count, c).End(xlUp).Row - 3)
    Next
    If isRunning Then showLocalPath
    MsgBox "利用者番号  " & slot & vbCrLf & "ブック ID  " & ThisWorkbook.Worksheets(PJHubSheet).Range("C4").Value2 & vbCrLf & _
           "自動保存  " & IIf(autoFlag() = "1", "ON", "OFF") & vbCrLf & _
           "ローカル連携  " & IIf(isRunning, "実行中", "停止中") & vbCrLf & _
           "更新記録セル数  " & CStr(cellsUsed) & vbCrLf & _
           "出力回数  " & CStr(seq) & vbCrLf & home, vbInformation
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub Snapshot()
    Dim ws As Worksheet, col As Long, last As Long, data As Variant
    Dim r As Long, f As Integer, rawRow As String, nErr As Long, txt As String
    On Error GoTo failed
    Set ws = ThisWorkbook.Worksheets(PJLogSheet)
    seq = seq + 1
    f = FreeFile
    Open home & "PJ-State.txt" For Output Access Write Lock Write As #f
    Print #f, PJSignature & "|" & token & "|" & CStr(seq) & "|" & autoFlag()
    For col = 1 To N
        rawRow = CStr(ws.Cells(2, col).Value2)
        If Len(rawRow) > 0 Then Print #f, CStr(col) & "|" & rawRow
        last = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
        If last >= FirstEventRow Then
            data = ws.Range(ws.Cells(3, col), ws.Cells(last, col)).Value2
            For r = 2 To UBound(data, 1)
                rawRow = CStr(data(r, 1))
                If Len(rawRow) > 0 Then Print #f, CStr(col) & "|" & rawRow
            Next
        End If
    Next
    Print #f, "END|" & CStr(seq)
    Close #f
    Exit Sub
failed:
    nErr = Err.Number: txt = Err.Description
    On Error Resume Next
    Close #f
    On Error GoTo 0
    Err.Raise nErr, , txt
End Sub

Private Sub Consume()
    Dim f As Integer, ws As Worksheet, raw As String, lines As Variant, total As Long
    Dim i As Long, entryText As String, fields As Variant, last As Long, data As Variant
    Dim known As Object, k As String, batch() As Variant, count As Long, out() As Variant
    Dim nErr As Long, txt As String
    If Len(Dir$(home & "PJ-Send.txt")) = 0 Then Exit Sub
    On Error GoTo failed
    f = FreeFile
    Open home & "PJ-Send.txt" For Binary Access Read As #f
    If LOF(f) < 1 Or LOF(f) > 8000000 Then Close #f: Exit Sub
    raw = Space$(LOF(f))
    Get #f, , raw
    Close #f
    f = 0
    lines = Split(Replace(raw, vbCr, ""), vbLf)
    total = UBound(lines)
    If total < 2 Then Exit Sub
    If lines(0) <> PJSignature & "|" & token Or lines(total) <> "END" Then Exit Sub
    If Left$(lines(1), 2) <> "S|" Or Len(lines(1)) > 4096 Then Err.Raise 5
    Set ws = ThisWorkbook.Worksheets(PJLogSheet)
    If ThisWorkbook.ReadOnly Then Err.Raise 70
    If CStr(ws.Cells(2, slot).Value2) <> lines(1) Then ws.Cells(2, slot).Value2 = CStr(lines(1))
    If total = 2 Then Exit Sub
    Set known = CreateObject("Scripting.Dictionary")
    last = ws.Cells(ws.Rows.Count, slot).End(xlUp).Row
    data = ws.Range(ws.Cells(2, slot), ws.Cells(last, slot)).Value2
    For i = 3 To UBound(data, 1)
        entryText = CStr(data(i, 1))
        If Len(entryText) > 0 Then
            fields = Split(entryText, "|")
            known(fields(1) & "|" & fields(2)) = entryText
        End If
    Next
    ReDim batch(1 To total)
    For i = 2 To total - 1
        entryText = lines(i)
        If Left$(entryText, 2) <> "E|" Or Len(entryText) > 21000 Then Err.Raise 5
        fields = Split(entryText, "|")
        If UBound(fields) <> 4 Then Err.Raise 5
        k = fields(1) & "|" & fields(2)
        If known.Exists(k) Then
            If known(k) <> entryText Then Err.Raise 5
        Else
            count = count + 1
            batch(count) = entryText
            known(k) = entryText
        End If
    Next
    If count > 0 Then
        ReDim out(1 To count, 1 To 1)
        For i = 1 To count
            out(i, 1) = batch(i)
        Next
        ws.Cells(last + 1, slot).Resize(count, 1).Value2 = out
    End If
    Exit Sub
failed:
    nErr = Err.Number: txt = Err.Description
    On Error Resume Next
    If f > 0 Then Close #f
    On Error GoTo 0
    Err.Raise nErr, , txt
End Sub

Public Sub PJ_Tick()
    If Not isRunning Or tickBusy Then Exit Sub
    On Error GoTo failed
    tickBusy = True
    Consume
    Snapshot
    tickBusy = False
    scheduled = Now + TimeSerial(0, 0, 3)
    Application.OnTime EarliestTime:=scheduled, Procedure:=scheduledProc
    Exit Sub
failed:
    unlockLocal
    isRunning = False: tickBusy = False
    MsgBox "同期を停止しました。未送信データをEdgeで保存してください。" & vbCrLf & Err.Description, vbExclamation
End Sub

Public Sub PJ_Stop()
    Dim issue As String
    If Not isRunning Then Exit Sub
    isRunning = False
    On Error Resume Next
    Application.OnTime EarliestTime:=scheduled, Procedure:=scheduledProc, Schedule:=False
    Err.Clear
    On Error GoTo finish
    Consume
    cleanExitFiles
finish:
    issue = Err.Description
    unlockLocal
    If Len(issue) > 0 Then MsgBox "通信を停止しました。ファイルの整理が完了していません。専用フォルダーを確認してください。", vbExclamation
End Sub

Public Sub Auto_Close()
    PJ_Stop
End Sub