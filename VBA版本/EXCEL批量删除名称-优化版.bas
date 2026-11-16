Attribute VB_Name = "CleanNamesFast"
Option Explicit

'==============================================================
' Excel 工具箱：定义名称清理 + 外部链接中断
' 版本 v1.3
'--------------------------------------------------------------
' 三个入口（Alt+F8 里选一个运行）：
'   清理名称_主入口        只删除定义名称
'   中断链接_主入口        只中断外部工作簿链接
'   清理名称并断链_主入口   两件事都做（先清名称，再断链）
'
' 用法：
'   1) 新建空白工作簿 → Alt+F11 → 文件/导入本 .bas
'      → 另存为 .xlsm（或放进 PERSONAL.XLSB）。
'   2) 不要在被处理的文件里运行本宏（会提示）。
'   3) 运行上面任一入口，可一次多选文件。
'
' 清名称原理：xlsx/xlsm 本质是 zip，名称全在 xl/workbook.xml 的
'   <definedNames> 节点里，整块摘掉即可，30 万个约 1 秒。
'
' 断链原理：Workbook.LinkSources 列出外部链接，
'   Workbook.BreakLink 把引用外部工作簿的公式永久转成当前值。
'   注意：断链不可逆，公式会变成数值，所以纯断链模式下
'         备份文件一律保留，不会被自动删除。
'
' 历史修正：
'   v1.1 VBA 单条逻辑行最多 25 个续行符，内嵌脚本拆成 5 段。
'   v1.2 删不掉的名称改为跳过并继续；.xlsb 新增转换法；
'        状态栏显示速度/时间；剩余 < 10 自动删备份。
'   v1.3 新增中断外部链接。
'==============================================================

Private Const MAKE_BACKUP As Boolean = True
Private Const PS_NAME As String = "wb_clean_names.ps1"
Private Const OUT_NAME As String = "wb_clean_names.log"

' 剩余名称少于这个数，就认为清理成功，自动删掉备份文件（省空间）
Private Const AUTO_DEL_BACKUP_WHEN_REMAIN_LT As Long = 10

' 对象模型删除时，删不掉的名称达到这个数就停手
Private Const MAX_STUCK As Long = 200

' 状态栏刷新间隔（秒）
Private Const UI_INTERVAL As Double = 2

' 任务模式
Private Const MODE_NAMES As Long = 1
Private Const MODE_LINKS As Long = 2
Private Const MODE_BOTH As Long = 3

' 多步处理时，暂缓删除备份（由最后一步统一决定）
Private mHoldBackup As Boolean

' .xlsb / .xls 处理方式的选择结果（每批重置，避免沿用上一批的选择）
Private mAskedStrategy As Boolean
Private mStrategyChoice As VbMsgBoxResult

' 需要保留的名称（.NET 正则）。留空 = 全部删除。
' 例：Private Const KEEP_PATTERN As String = "^_xlnm\.(Print_Area|Print_Titles|FilterDatabase)$"
Private Const KEEP_PATTERN As String = ""


'==============================================================
' 三个入口
'==============================================================
Public Sub 清理名称_主入口()
    RunBatch MODE_NAMES
End Sub

Public Sub 中断链接_主入口()
    RunBatch MODE_LINKS
End Sub

Public Sub 清理名称并断链_主入口()
    RunBatch MODE_BOTH
End Sub


'--------------------------------------------------------------
' 批量处理
'--------------------------------------------------------------
Private Sub RunBatch(ByVal mode As Long)

    Dim files As Variant
    Dim i As Long, n As Long
    Dim p As String, ext As String
    Dim report As String, okN As Long, partN As Long, failN As Long
    Dim tAll As Double, status As String
    Dim tip As String, title As String, bakTip As String

    files = PickFiles()
    If Not IsArray(files) Then Exit Sub

    n = UBound(files) - LBound(files) + 1

    mAskedStrategy = False          ' 每一批重新询问 .xlsb 处理方式
    mStrategyChoice = vbCancel

    Select Case mode
        Case MODE_NAMES
            title = "清理名称 v1.3"
            tip = "· 删除全部定义名称（含打印区域、筛选范围）"
            bakTip = "· 剩余名称少于 " & AUTO_DEL_BACKUP_WHEN_REMAIN_LT & " 个时自动删除备份（省空间）"
        Case MODE_LINKS
            title = "中断外部链接 v1.3"
            tip = "· 把引用外部工作簿的公式永久转成当前数值，并移除链接源" & vbCrLf & _
                  "· 断链不可逆，公式会变成数值"
            bakTip = "· 断链不可逆，备份文件一律保留，不会自动删除"
        Case Else
            title = "清名称 + 断链接 v1.3"
            tip = "· 先删除全部定义名称，再把外部链接转成数值" & vbCrLf & _
                  "· 断链不可逆，两步都成功才会删备份"
            bakTip = "· 两步都成功后自动删除备份（省空间）"
    End Select

    If MsgBox("即将处理 " & n & " 个文件：" & vbCrLf & vbCrLf & _
              tip & vbCrLf & _
              "· 处理前自动备份到同目录（文件名带 _备份_ 时间戳）" & vbCrLf & _
              "· 已打开的文件会先关闭（有未保存改动会询问）" & vbCrLf & _
              bakTip & vbCrLf & vbCrLf & _
              "是否继续？", vbYesNo + vbExclamation, title) <> vbYes Then Exit Sub

    tAll = Timer
    Application.AskToUpdateLinks = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    For i = LBound(files) To UBound(files)

        p = CStr(files(i))
        ext = LCase$(Mid$(p, InStrRev(p, ".") + 1))

        Application.StatusBar = "(" & (i - LBound(files) + 1) & "/" & n & ") " & p
        DoEvents

        status = ProcessOne(p, ext, mode)

        Select Case StatusKind(status)
            Case 1: partN = partN + 1
            Case 0: okN = okN + 1
            Case Else: failN = failN + 1
        End Select

        report = report & p & vbCrLf & "    → " & status & vbCrLf & vbCrLf

    Next i

    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.AskToUpdateLinks = True

    MsgBox "处理结束" & vbCrLf & vbCrLf & _
           "成功：" & okN & " 个    部分完成：" & partN & " 个    失败/跳过：" & failN & " 个" & vbCrLf & _
           "总耗时：" & Format(Timer - tAll, "0.0") & " 秒" & vbCrLf & vbCrLf & _
           Left$(report, 1200), vbInformation, "完成"

End Sub


'--------------------------------------------------------------
' 单个文件处理
'--------------------------------------------------------------
Private Function ProcessOne(ByVal p As String, ByVal ext As String, ByVal mode As Long) As String

    Dim bak As String, t As Double
    Dim nameRes As String, linkRes As String

    If Not CloseIfOpen(p) Then
        ProcessOne = "跳过（文件正被占用，或用户取消）"
        Exit Function
    End If

    If MAKE_BACKUP Then
        bak = BackupFile(p)
        If Len(bak) = 0 Then
            ProcessOne = "跳过（备份失败，检查磁盘空间/权限）"
            Exit Function
        End If
    End If

    t = Timer

    ' ---- 第一步：清名称 ----
    If mode = MODE_NAMES Or mode = MODE_BOTH Then
        If mode = MODE_BOTH Then mHoldBackup = True    ' 备份留到最后统一决定
        nameRes = DoCleanNames(p, ext, bak, t)
        mHoldBackup = False
    End If

    ' ---- 第二步：断链接 ----
    If mode = MODE_LINKS Or mode = MODE_BOTH Then
        linkRes = DoBreakLinks(p)
    End If

    ' ---- 组合结果 ----
    Select Case mode

        Case MODE_NAMES
            ProcessOne = nameRes

        Case MODE_LINKS
            ' 断链不可逆（公式已变成数值），备份一律保留，不做自动删除
            ProcessOne = linkRes

        Case Else
            If StatusKind(nameRes) = 2 Then
                ' 清名称就失败了，后面没意义
                ProcessOne = nameRes & vbCrLf & "      └ 断链：" & linkRes
            ElseIf StatusKind(linkRes) <> 0 Then
                ProcessOne = "部分完成 · " & StripPrefix(nameRes) & vbCrLf & _
                             "      └ 断链：" & linkRes
            Else
                ProcessOne = nameRes & vbCrLf & "      └ 断链：" & StripPrefix(linkRes)
                If StatusKind(nameRes) = 0 Then ProcessOne = ProcessOne & BackupSuffix(bak, 0)
            End If

    End Select

End Function


'--------------------------------------------------------------
' 清名称（含格式路由）
'--------------------------------------------------------------
Private Function DoCleanNames(ByVal p As String, ByVal ext As String, ByVal bak As String, ByVal t0 As Double) As String

    Dim rc As Long, outTxt As String, remainCnt As Long

    Select Case ext

        Case "xlsx", "xlsm", "xltx", "xltm"

            rc = RunCleanScript(p, outTxt)

            If rc = 0 Then
                remainCnt = GetNum(outTxt, "kept")
                DoCleanNames = "完成 · 快路径 · 删除 " & Format(GetNum(outTxt, "removed"), "#,##0") & _
                               " 个 · 剩余 " & remainCnt & " 个 · " & Format(Timer - t0, "0.00") & " 秒" & _
                               BackupSuffix(bak, remainCnt)
            Else
                DoCleanNames = CleanByOM(p, bak, t0)
            End If

        Case Else

            Select Case AskXlsbStrategy(ext)
                Case vbYes
                    DoCleanNames = CleanByConvert(p, ext, bak, t0)
                Case vbNo
                    DoCleanNames = CleanByOM(p, bak, t0)
                Case Else
                    DoCleanNames = "跳过（你选择了跳过 ." & ext & " 文件）"
            End Select

    End Select

End Function


'--------------------------------------------------------------
' 中断全部外部工作簿链接
'--------------------------------------------------------------
Private Function DoBreakLinks(ByVal p As String) As String

    Dim wb As Workbook
    Dim links As Variant, i As Long, n As Long
    Dim okN As Long, failN As Long, failMsg As String
    Dim calcMode As Long, nm As String, t As Double, errTxt As String

    On Error GoTo Fail

    t = Timer
    Application.StatusBar = "正在打开（含大量名称时较慢，请勿操作）… " & p
    DoEvents

    calcMode = Application.Calculation        ' 先记下，异常时才能正确还原
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Set wb = Application.Workbooks.Open(Filename:=p, UpdateLinks:=0, ReadOnly:=False)

    Application.Calculation = xlCalculationManual

    links = wb.LinkSources(xlExcelLinks)

    If IsEmpty(links) Then
        wb.Close SaveChanges:=False
        Application.Calculation = calcMode
        Application.StatusBar = False
        DoBreakLinks = "完成 · 断链 · 没有外部链接"
        Exit Function
    End If

    n = UBound(links) - LBound(links) + 1

    For i = LBound(links) To UBound(links)

        nm = CStr(links(i))

        Application.StatusBar = "中断外部链接 " & (i - LBound(links) + 1) & "/" & n & "：" & nm
        DoEvents

        Err.Clear
        On Error Resume Next
        wb.BreakLink Name:=nm, Type:=xlLinkTypeExcelLinks
        If Err.Number = 0 Then
            okN = okN + 1
        Else
            failN = failN + 1
            If Len(failMsg) = 0 Then failMsg = "错误 " & Err.Number & "：" & Err.Description
        End If
        On Error GoTo Fail

    Next i

    Application.StatusBar = False
    Application.Calculation = calcMode

    wb.Save
    wb.Close SaveChanges:=False

    If failN = 0 Then
        DoBreakLinks = "完成 · 断链 · 中断 " & okN & " 个外部链接 · " & Format(Timer - t, "0.0") & " 秒"
    Else
        DoBreakLinks = "部分完成 · 断链 · 成功 " & okN & "/" & n & " 个 · " & failMsg & _
                       " · " & Format(Timer - t, "0.0") & " 秒"
    End If
    Exit Function

Fail:
    errTxt = "错误 " & Err.Number & "：" & Err.Description
    Application.StatusBar = False
    If calcMode = 0 Then calcMode = xlCalculationAutomatic
    Application.Calculation = calcMode
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    DoBreakLinks = "失败 · 断链出错：" & errTxt

End Function


'--------------------------------------------------------------
' 转换法：xlsb/xls → xlsx/xlsm → 清理 → 转回原格式
'--------------------------------------------------------------
Private Function CleanByConvert(ByVal p As String, ByVal ext As String, ByVal bak As String, ByVal t0 As Double) As String

    Dim fso As Object, tmp As String, outTxt As String
    Dim wb As Workbook
    Dim fmtTmp As Long, fmtBack As Long, rc As Long
    Dim remainCnt As Long
    Dim hasVba As Boolean
    Dim errTxt As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error GoTo Fail

    ' ① 原文件 → 临时 xlsx / xlsm（此时原文件只读不写）
    Application.StatusBar = "① 正在转换为中间格式（大文件需要一会儿）… " & fso.GetFileName(p)
    DoEvents

    Set wb = Application.Workbooks.Open(Filename:=p, UpdateLinks:=0, ReadOnly:=False)

    ' 保守处理：读不到 HasVBProject 时按"有宏"对待，用 .xlsm 中转，绝不会丢宏
    hasVba = True
    On Error Resume Next
    hasVba = wb.HasVBProject
    Err.Clear
    On Error GoTo Fail

    If hasVba Then
        fmtTmp = xlOpenXMLWorkbookMacroEnabled      ' 52  .xlsm
        tmp = fso.BuildPath(fso.GetParentFolderName(p), "_tmp_clean_" & fso.GetBaseName(p) & ".xlsm")
    Else
        fmtTmp = xlOpenXMLWorkbook                  ' 51  .xlsx
        tmp = fso.BuildPath(fso.GetParentFolderName(p), "_tmp_clean_" & fso.GetBaseName(p) & ".xlsx")
    End If

    If fso.FileExists(tmp) Then fso.DeleteFile tmp, True
    wb.SaveAs Filename:=tmp, FileFormat:=fmtTmp
    wb.Close SaveChanges:=False
    Set wb = Nothing

    ' ② 清理临时文件（秒级）
    Application.StatusBar = "② 正在清理名称 … " & fso.GetFileName(p)
    DoEvents

    rc = RunCleanScript(tmp, outTxt)

    If rc <> 0 Then
        On Error Resume Next
        fso.DeleteFile tmp, True
        On Error GoTo Fail
        CleanByConvert = CleanByOM(p, bak, t0)
        Exit Function
    End If

    ' ③ 转回原格式
    Application.StatusBar = "③ 正在转回 ." & ext & " … " & fso.GetFileName(p)
    DoEvents

    If ext = "xlsb" Then
        fmtBack = xlExcelBinaryWorkbook             ' 50
    Else
        fmtBack = xlExcel8                          ' 56  .xls
    End If

    Set wb = Application.Workbooks.Open(Filename:=tmp, UpdateLinks:=0, ReadOnly:=False)
    remainCnt = wb.Names.Count
    wb.SaveAs Filename:=p, FileFormat:=fmtBack
    wb.Close SaveChanges:=False
    Set wb = Nothing

    On Error Resume Next
    fso.DeleteFile tmp, True
    On Error GoTo Fail

    Application.StatusBar = False

    CleanByConvert = "完成 · 转换法 · 删除 " & Format(GetNum(outTxt, "removed"), "#,##0") & _
                     " 个 · 剩余 " & remainCnt & " 个 · " & Format(Timer - t0, "0.0") & " 秒" & _
                     BackupSuffix(bak, remainCnt)
    Exit Function

Fail:
    errTxt = "错误 " & Err.Number & "：" & Err.Description
    Application.StatusBar = False
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    If Len(tmp) > 0 Then
        If fso.FileExists(tmp) Then fso.DeleteFile tmp, True
    End If
    CleanByConvert = "失败 · 转换法出错：" & errTxt & "（原文件未改动）"

End Function


'--------------------------------------------------------------
' 对象模型法：逐个删除
' 要点一：永远删第 k 个，k 从 1 开始、只在删不掉时才 +1。
'         Names(i) 是从头线性扫描，i 越大越慢，倒序删除是 O(n^2)。
' 要点二：个别名称删不掉时跳过继续，不要整批放弃。
'--------------------------------------------------------------
Private Function CleanByOM(ByVal p As String, ByVal bak As String, ByVal t0 As Double) As String

    Dim wb As Workbook
    Dim k As Long, total As Long, done As Long, stuck As Long, after As Long
    Dim calcMode As Long, lastUpd As Double
    Dim errNo As Long, errMsg As String, stuckNames As String, errTxt As String
    Dim elapsed As Double, rate As Double, etaSec As Double

    On Error GoTo Fail

    Application.StatusBar = "正在打开（含大量名称，可能需要几十秒，请勿操作）… " & p
    DoEvents

    calcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Set wb = Application.Workbooks.Open(Filename:=p, UpdateLinks:=0, ReadOnly:=False)

    If wb.ProtectStructure Then
        On Error Resume Next
        wb.Unprotect
        On Error GoTo Fail
        If wb.ProtectStructure Then
            wb.Close SaveChanges:=False
            Application.Calculation = calcMode
            Application.StatusBar = False
            CleanByOM = "失败 · 工作簿结构受保护，无法删除名称"
            Exit Function
        End If
    End If

    total = wb.Names.Count

    If total = 0 Then
        wb.Close SaveChanges:=False
        Application.Calculation = calcMode
        Application.StatusBar = False
        CleanByOM = "完成 · 原本就没有名称" & BackupSuffix(bak, 0)
        Exit Function
    End If

    k = 1
    lastUpd = Timer

    Do While k <= wb.Names.Count

        Err.Clear
        wb.Names(k).Delete

        If Err.Number = 0 Then
            done = done + 1
        Else
            stuck = stuck + 1
            If errNo = 0 Then
                errNo = Err.Number
                errMsg = Err.Description
            End If
            Err.Clear
            If stuck <= 3 Then
                If Len(stuckNames) > 0 Then stuckNames = stuckNames & "、"
                stuckNames = stuckNames & wb.Names(k).Name
                Err.Clear
            End If
            k = k + 1
            If stuck >= MAX_STUCK Then Exit Do
        End If

        If Timer - lastUpd >= UI_INTERVAL Then

            elapsed = Timer - t0
            If elapsed < 0.001 Then elapsed = 0.001
            rate = done / elapsed
            If rate > 0 Then
                etaSec = (total - done) / rate
            Else
                etaSec = 0
            End If

            Application.StatusBar = _
                "名称清理中 | " & Format(done, "#,##0") & "/" & Format(total, "#,##0") & _
                " | " & Format(done / total, "0.0%") & _
                " | 速度: " & Format(rate, "0.0") & " 个/秒" & _
                " | 已耗时: " & Format(elapsed / 60, "0.0") & " 分钟" & _
                " | 剩余: " & Format(etaSec / 60, "0.0") & " 分钟" & _
                " | 完成时间: " & Format(Now + etaSec / 86400, "hh:mm:ss")

            DoEvents
            lastUpd = Timer

        End If

    Loop

    Application.StatusBar = False
    Application.Calculation = calcMode

    after = wb.Names.Count
    wb.Save
    wb.Close SaveChanges:=False

    If after = 0 Then

        CleanByOM = "完成 · 对象模型 · 删除 " & Format(done, "#,##0") & " 个 · " & _
                    Format(Timer - t0, "0.0") & " 秒" & BackupSuffix(bak, after)

    ElseIf after < AUTO_DEL_BACKUP_WHEN_REMAIN_LT Then

        CleanByOM = "完成（残留 " & after & " 个删不掉）· 删除 " & Format(done, "#,##0") & " 个 · " & _
                    "错误 " & errNo & "：" & errMsg & " · 例如：" & stuckNames & " · " & _
                    Format(Timer - t0, "0.0") & " 秒" & BackupSuffix(bak, after)

    Else

        CleanByOM = "部分完成 · 删除 " & Format(done, "#,##0") & " 个，剩余 " & Format(after, "#,##0") & _
                    " 个 · 错误 " & errNo & "：" & errMsg & " · 例如：" & stuckNames & " · " & _
                    Format(Timer - t0, "0.0") & " 秒"

    End If

    Exit Function

Fail:
    errTxt = "错误 " & Err.Number & "：" & Err.Description
    Application.StatusBar = False
    If calcMode = 0 Then calcMode = xlCalculationAutomatic
    Application.Calculation = calcMode
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    CleanByOM = "失败 · 对象模型出错：" & errTxt

End Function


'--------------------------------------------------------------
' .xlsb / .xls 的处理方式选择（同一批只问一次）
'--------------------------------------------------------------
Private Function AskXlsbStrategy(ByVal ext As String) As VbMsgBoxResult

    If mAskedStrategy Then
        AskXlsbStrategy = mStrategyChoice
        Exit Function
    End If

    mStrategyChoice = MsgBox( _
        "目标文件是 ." & ext & " 二进制格式，名称存在二进制里，无法直接改写。" & vbCrLf & vbCrLf & _
        "【是】转换法（推荐）：临时转成 .xlsx / .xlsm 清理，再转回 ." & ext & "。" & vbCrLf & _
        "      30 万个约 1 分钟，不会卡在删不掉的名称上。" & vbCrLf & _
        "      注意：整个文件会被 Excel 重新保存一次，数字签名会失效；" & vbCrLf & _
        "            如果是「共享工作簿」，请改用逐个删除。" & vbCrLf & vbCrLf & _
        "【否】逐个删除：不改格式，30 万个约 15~20 分钟，个别坏名称会跳过。" & vbCrLf & vbCrLf & _
        "【取消】跳过所有 ." & ext & " 文件。", _
        vbYesNoCancel + vbQuestion, "选择处理方式（本批次只问一次）")

    mAskedStrategy = True
    AskXlsbStrategy = mStrategyChoice

End Function


'--------------------------------------------------------------
' 快路径：调用 PowerShell 直接改写 xl/workbook.xml
' 返回 0 = 成功
'--------------------------------------------------------------
Private Function RunCleanScript(ByVal p As String, ByRef outTxt As String) As Long

    Dim fso As Object, ps As String, outFile As String
    Dim cmd As String, sh As Object

    Set fso = CreateObject("Scripting.FileSystemObject")
    ps = fso.BuildPath(Environ$("TEMP"), PS_NAME)
    outFile = fso.BuildPath(Environ$("TEMP"), OUT_NAME)

    If Not EnsureScript(ps) Then
        outTxt = "无法生成 PowerShell 脚本"
        RunCleanScript = -1
        Exit Function
    End If

    On Error Resume Next
    Kill outFile
    On Error GoTo 0

    Application.StatusBar = "正在改写 xl/workbook.xml … " & fso.GetFileName(p)
    DoEvents

    cmd = "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File " & _
          Quote(ps) & " -Path " & Quote(p) & " -Log " & Quote(outFile)

    If Len(KEEP_PATTERN) > 0 Then cmd = cmd & " -KeepPattern " & Quote(KEEP_PATTERN)

    Set sh = CreateObject("WScript.Shell")
    RunCleanScript = sh.Run(cmd, 0, True)     ' 0=隐藏窗口，True=同步等待

    outTxt = ReadTextFile(outFile)
    If Len(outTxt) = 0 Then outTxt = "(无输出)"

End Function


'--------------------------------------------------------------
' 工具函数
'--------------------------------------------------------------
Private Function StatusKind(ByVal s As String) As Long
    ' 0=完成 1=部分完成 2=失败 3=跳过
    If Left$(s, 2) = "失败" Then
        StatusKind = 2
    ElseIf Left$(s, 4) = "部分完成" Then
        StatusKind = 1
    ElseIf Left$(s, 2) = "跳过" Then
        StatusKind = 3
    Else
        StatusKind = 0
    End If
End Function


Private Function StripPrefix(ByVal s As String) As String
    Dim k As Long
    k = InStr(s, " · ")
    If k > 0 Then
        StripPrefix = Mid$(s, k + 3)
    Else
        StripPrefix = s
    End If
End Function


Private Function BackupSuffix(ByVal bak As String, ByVal remainCnt As Long) As String

    If mHoldBackup Then Exit Function
    If Len(bak) = 0 Then Exit Function
    If remainCnt >= AUTO_DEL_BACKUP_WHEN_REMAIN_LT Then Exit Function

    On Error Resume Next
    Kill bak
    If Err.Number = 0 Then BackupSuffix = " · 已删备份"
    On Error GoTo 0

End Function


Private Function PickFiles() As Variant

    Dim v As Variant

    v = Application.GetOpenFilename( _
            FileFilter:="Excel 文件 (*.xlsx;*.xlsm;*.xlsb;*.xls;*.xltx;*.xltm),*.xlsx;*.xlsm;*.xlsb;*.xls;*.xltx;*.xltm", _
            Title:="选择要处理的 Excel 文件（可 Ctrl 多选）", _
            MultiSelect:=True)

    If VarType(v) = vbBoolean Then Exit Function       ' 用户点了取消
    PickFiles = v

End Function


Private Function CloseIfOpen(ByVal p As String) As Boolean

    Dim i As Long, wb As Workbook

    For i = Application.Workbooks.Count To 1 Step -1

        Set wb = Application.Workbooks(i)

        If StrComp(wb.FullName, p, vbTextCompare) = 0 Then

            If wb Is ThisWorkbook Then
                MsgBox "本宏不能在被处理的文件里运行。" & vbCrLf & vbCrLf & _
                       "请新建一个空白工作簿，导入本模块后在那里运行。", vbExclamation
                Exit Function
            End If

            If Not wb.Saved Then
                Select Case MsgBox("《" & wb.Name & "》有未保存的修改，是否先保存？", _
                                   vbYesNoCancel + vbQuestion)
                    Case vbYes: wb.Save
                    Case vbCancel: Exit Function
                End Select
            End If

            wb.Close SaveChanges:=False

        End If

    Next i

    CloseIfOpen = True

End Function


Private Function BackupFile(ByVal p As String) As String

    Dim fso As Object, dst As String

    On Error Resume Next

    Set fso = CreateObject("Scripting.FileSystemObject")

    dst = fso.BuildPath(fso.GetParentFolderName(p), _
          fso.GetBaseName(p) & "_备份_" & Format(Now, "yyyymmdd_hhnnss") & "." & fso.GetExtensionName(p))

    fso.CopyFile p, dst, True
    If Err.Number = 0 Then BackupFile = dst

    On Error GoTo 0

End Function


Private Function EnsureScript(ByVal ps As String) As Boolean

    Dim fso As Object, f As Object

    Set fso = CreateObject("Scripting.FileSystemObject")

    If fso.FileExists(ps) Then
        If fso.GetFile(ps).Size > 0 Then
            EnsureScript = True
            Exit Function
        End If
    End If

    On Error GoTo Fail
    Set f = fso.CreateTextFile(ps, True, False)      ' 内容是纯 ASCII，用 ANSI 写即可
    f.Write PsTemplate
    f.Close
    EnsureScript = True
    Exit Function

Fail:
    On Error Resume Next
    If Not f Is Nothing Then f.Close

End Function


Private Function ReadTextFile(ByVal p As String) As String

    Dim fso As Object, f As Object, s As String

    On Error Resume Next

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(p) Then Exit Function

    Set f = fso.OpenTextFile(p, 1)
    s = f.ReadAll
    f.Close

    ReadTextFile = Trim$(s)

End Function


Private Function Quote(ByVal s As String) As String
    Quote = Chr$(34) & s & Chr$(34)
End Function


Private Function GetNum(ByVal s As String, ByVal key As String) As Long

    Dim k As Long, i As Long, j As Long

    k = InStr(1, s, key & "=", vbTextCompare)
    If k = 0 Then Exit Function

    k = k + Len(key) + 1
    i = k
    Do While i <= Len(s)
        Select Case Mid$(s, i, 1)
            Case "0" To "9"
                i = i + 1
            Case Else
                Exit Do
        End Select
    Loop

    j = i - k
    If j <= 0 Then Exit Function

    GetNum = Val(Mid$(s, k, j))

End Function


'--------------------------------------------------------------
' 内嵌 PowerShell 脚本（纯 ASCII，运行时写到 %TEMP%）
' 注意：VBA 单条逻辑行最多 25 个续行符，故拆成 5 段 × 15 行。
'       以后要改脚本，请保持每段不超过 20 个元素。
'--------------------------------------------------------------
Private Function PsTemplate() As String

    Dim g1 As Variant, g2 As Variant, g3 As Variant, g4 As Variant, g5 As Variant
    Dim s As String

    g1 = Array( _
    "param(", _
    "    [Parameter(Mandatory=$true)][string]$Path,", _
    "    [string]$KeepPattern = '',", _
    "    [string]$Log = ''", _
    ")", _
    "$ErrorActionPreference = 'Stop'", _
    "Add-Type -AssemblyName System.IO.Compression | Out-Null", _
    "Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null", _
    "function Write-Result([string]$s) {", _
    "    if ([string]::IsNullOrEmpty($Log)) { Write-Output $s }", _
    "    else { Set-Content -LiteralPath $Log -Value $s -Encoding ASCII -Force }", _
    "}", _
    "if (-not (Test-Path -LiteralPath $Path)) { Write-Result 'ERR:FILE_NOT_FOUND'; exit 2 }", _
    "$sw = [System.Diagnostics.Stopwatch]::StartNew()", _
    "$zip = $null")

    g2 = Array( _
    "try {", _
    "    $zip = [System.IO.Compression.ZipFile]::Open($Path, 'Update')", _
    "    $entry = $zip.GetEntry('xl/workbook.xml')", _
    "    if ($null -eq $entry) { Write-Result 'ERR:NO_WORKBOOK_XML'; exit 3 }", _
    "    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)", _
    "    $xml = $reader.ReadToEnd()", _
    "    $reader.Close()", _
    "    $start = $xml.IndexOf('<definedNames')", _
    "    if ($start -lt 0) { Write-Result 'OK:removed=0;kept=0;ms=0'; exit 0 }", _
    "    $closeTag = $xml.IndexOf('</definedNames>', $start)", _
    "    if ($closeTag -lt 0) {", _
    "        $selfClose = $xml.IndexOf('/>', $start)", _
    "        if ($selfClose -lt 0) { Write-Result 'ERR:BAD_XML'; exit 4 }", _
    "        $end = $selfClose + 2", _
    "    } else {")

    g3 = Array( _
    "        $end = $closeTag + '</definedNames>'.Length", _
    "    }", _
    "    $block = $xml.Substring($start, $end - $start)", _
    "    $origCount = ([regex]::Matches($block, '<definedName\b')).Count", _
    "    $keptCount = 0", _
    "    if ([string]::IsNullOrEmpty($KeepPattern)) {", _
    "        $newXml = $xml.Substring(0, $start) + $xml.Substring($end)", _
    "    } else {", _
    "        $inner = $block -replace '(?s)^<definedNames[^>]*>', ''", _
    "        $inner = $inner -replace '(?s)</definedNames>\s*$', ''", _
    "        $sb = New-Object System.Text.StringBuilder", _
    "        $pat = '(?s)<definedName\b[^>]*>.*?</definedName>|<definedName\b[^>]*/>'", _
    "        $npat = 'name=(\u0022[^\u0022]*\u0022|[^\s>]+)'", _
    "        foreach ($m in [regex]::Matches($inner, $pat)) {", _
    "            $nm = ''")

    g4 = Array( _
    "            $nmMatch = [regex]::Match($m.Value, $npat)", _
    "            if ($nmMatch.Success) { $nm = $nmMatch.Groups[1].Value.Trim([char]34) }", _
    "            if ($nm -match $KeepPattern) { [void]$sb.Append($m.Value); $keptCount++ }", _
    "        }", _
    "        if ($sb.Length -gt 0) {", _
    "            $newXml = $xml.Substring(0, $start) + '<definedNames>' + $sb.ToString() + '</definedNames>' + $xml.Substring($end)", _
    "        } else {", _
    "            $newXml = $xml.Substring(0, $start) + $xml.Substring($end)", _
    "        }", _
    "    }", _
    "    $entry.Delete()", _
    "    $newEntry = $zip.CreateEntry('xl/workbook.xml', [System.IO.Compression.CompressionLevel]::Optimal)", _
    "    $st = $newEntry.Open()", _
    "    $writer = New-Object System.IO.StreamWriter($st, (New-Object System.Text.UTF8Encoding($false)))", _
    "    $writer.Write($newXml)")

    g5 = Array( _
    "    $writer.Flush()", _
    "    $writer.Close()", _
    "    $st.Close()", _
    "    $sw.Stop()", _
    "    $removed = $origCount - $keptCount", _
    "    Write-Result ('OK:removed={0};kept={1};ms={2}' -f $removed, $keptCount, $sw.ElapsedMilliseconds)", _
    "    exit 0", _
    "}", _
    "catch {", _
    "    Write-Result ('ERR:' + $_.Exception.Message)", _
    "    exit 5", _
    "}", _
    "finally {", _
    "    if ($null -ne $zip) { $zip.Dispose() }", _
    "}")

    s = Join(g1, vbCrLf)
    s = s & vbCrLf & Join(g2, vbCrLf)
    s = s & vbCrLf & Join(g3, vbCrLf)
    s = s & vbCrLf & Join(g4, vbCrLf)
    s = s & vbCrLf & Join(g5, vbCrLf)

    PsTemplate = s

End Function
