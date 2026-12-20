Attribute VB_Name = "模块1"
Option Explicit

#If VBA7 Then
    Private Type OPENFILENAMEW
        lStructSize As Long
        hwndOwner As LongPtr
        hInstance As LongPtr
        lpstrFilter As LongPtr
        lpstrCustomFilter As LongPtr
        nMaxCustFilter As Long
        nFilterIndex As Long
        lpstrFile As LongPtr
        nMaxFile As Long
        lpstrFileTitle As LongPtr
        nMaxFileTitle As Long
        lpstrInitialDir As LongPtr
        lpstrTitle As LongPtr
        Flags As Long
        nFileOffset As Integer
        nFileExtension As Integer
        lpstrDefExt As LongPtr
        lCustData As LongPtr
        lpfnHook As LongPtr
        lpTemplateName As LongPtr
        pvReserved As LongPtr
        dwReserved As Long
        FlagsEx As Long
    End Type
    Private Declare PtrSafe Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef lpofn As OPENFILENAMEW) As Long
#Else
    Private Type OPENFILENAMEW
        lStructSize As Long
        hwndOwner As Long
        hInstance As Long
        lpstrFilter As Long
        lpstrCustomFilter As Long
        nMaxCustFilter As Long
        nFilterIndex As Long
        lpstrFile As Long
        nMaxFile As Long
        lpstrFileTitle As Long
        nMaxFileTitle As Long
        lpstrInitialDir As Long
        lpstrTitle As Long
        Flags As Long
        nFileOffset As Integer
        nFileExtension As Integer
        lpstrDefExt As Long
        lCustData As Long
        lpfnHook As Long
        lpTemplateName As Long
        pvReserved As Long
        dwReserved As Long
        FlagsEx As Long
    End Type
    Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef lpofn As OPENFILENAMEW) As Long
#End If
'==================================================================================================
'  领料单 EBOM 自动汇总宏（标准 VBA，兼容 WPS 表格 / Microsoft Excel，无需手动添加引用）
'  ① ImportEbomAndFillConsole     ：选择外部 EBOM，识别 A/B 型，写入操作台 A~C（D 列留空）
'  ①B ImportPastedEbomAndFillConsole：直接读取“EBOM粘贴区”工作表，识别 A/B 型并写入操作台
'  ② GenerateRequisition          ：按操作台 D 列开线数量（填 0 或留空自动跳过，绝不乘 0）生成领料单
'  辅助：ClearLineQuantities / ClearRequisitionData / RestoreDefaultRules / ClearPasteData / RestorePasteTemplate
'==================================================================================================

Private Const SH_CON As String = "操作台"
Private Const SH_PASTE As String = "EBOM粘贴区"
Private Const SH_TPL As String = "领料单"
Private Const SH_RULES As String = "规则配置"
Private Const SH_AUD As String = "核对明细"
Private Const SH_FRONT As String = "前段物料汇总"
Private Const SH_PEND As String = "待确认物料"
Private Const SRC_PASTE_TAG As String = "EBOM 来源：工作表【EBOM粘贴区】"

Private Const ROW_DATA As Long = 3
Private Const ROW_RULE As Long = 2
Private Const PREBUILT_LAST As Long = 52

Private Const MODE_CODE As String = "按捷翼码分列"
Private Const MODE_PIECE As String = "按厂家号合并件数"
Private Const MODE_LEN As String = "按长度尾数折算汇总"
Private Const MODE_LEN_ALT As String = "折算总米数"

Private Const DEF_FRONT As String = "1FL,1TM,1WS,1SW,1ST"
Private Const DEF_EXCLUDE As String = "焊点胶带"
Private Const DEF_REAR As String = "1HS,1CL,1LK,1ZC,1TP,1CT,1CO,1FU,1FB,1GR,1HO,1NT,1GT,1PT,1TI,1LB,1FT,1BU,1BS,1PR,1RL"
Private Const DEF_TAPE As String = "胶带,海绵,泡棉,1TP"
Private Const FSEP As String = "|"

Private Type TEbom
    MainName As String
    Fmt As String
    Hdr As Long
    LastCol As Long
    Data As Variant
    ModuleCol As Long
    ModNameCol As Long
    NameCol As Long
    JettyCol As Long
    SpnCol As Long
    DesignCol As Long
    TotalCol As Long
    UnitCol As Long
    NoteCol As Long
    ConfigCol As Long
    CandCols(1 To 512) As Long
    CandN As Long
    MatchCol(1 To 512) As Long
End Type

' 运行期内存数组（仅在单次执行期间使用）
Private mNCfg As Long, mN As Long, gON As Long
Private mCfgQty() As Double, mCfgDisp() As String, mCfgKey() As String
Private mName() As String, mSPN() As String, mCode() As String, mUnit() As String, mUnitText() As String
Private mNote() As String, mMisc() As String, mReason() As String, mNoteDetail() As String
Private mBadUnit() As Boolean, mNoteHit() As Boolean
Private mRaw() As Double, mFallbackMM() As Double, mUseQty() As Double

Private oName() As String, oSPN() As String, oCode() As String, oRawUnit() As String, oFinalUnit() As String, oNote() As String
Private oFinalQty() As Double, oRawTotal() As Double, oGrouped() As Boolean, mOutUse() As Double

'==================================================================================================
'  公开入口（按钮绑定）
'==================================================================================================

Public Sub ImportEbomAndFillConsole(Optional ByVal Quiet As Boolean = False)
    Dim path As String
    On Error GoTo ErrPick
    path = PickEbomFile()
    If Len(path) > 0 Then DoImportEbom path, False, Quiet
    Exit Sub
ErrPick:
    If Not Quiet Then MsgBox "无法打开文件选择框：" & vbCrLf & Err.Description, vbExclamation, "EBOM 领料操作台"
End Sub

Public Sub ImportEbomFromPath(ByVal ebomPath As String, Optional ByVal Quiet As Boolean = False, Optional ByVal SheetName As String = "")
    DoImportEbom ebomPath, False, Quiet, SheetName
End Sub

Public Sub ImportPastedEbomAndFillConsole(Optional ByVal Quiet As Boolean = False)
    DoImportEbom "", True, Quiet
End Sub

Private Sub DoImportEbom(ByVal path As String, ByVal fromPaste As Boolean, ByVal Quiet As Boolean, Optional ByVal targetSheet As String = "")
    Dim oldScreen As Boolean, oldAlerts As Boolean, oldEvents As Boolean, oldSec As Long
    Dim wb As Workbook, owns As Boolean, errText As String, finalMsg As String
    Dim ws As Worksheet, wsPaste As Worksheet, unlocked As Boolean, nCfg As Long, proj As String, e As TEbom
    Dim srcText As String

    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldEvents = Application.EnableEvents
    oldSec = Application.AutomationSecurity
    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.AutomationSecurity = 3

    Set ws = ThisWorkbook.Worksheets(SH_CON)
    If fromPaste Then
        On Error Resume Next
        Set wsPaste = ThisWorkbook.Worksheets(SH_PASTE)
        On Error GoTo Fail
        If wsPaste Is Nothing Then Err.Raise vbObjectError + 2103, , "找不到工作表“" & SH_PASTE & "”。"
        ScanEbomSheet wsPaste, e, True
        srcText = SRC_PASTE_TAG
    Else
        path = TrimEx(path)
        If Len(path) = 0 Then Err.Raise vbObjectError + 2100, , "未指定 EBOM 文件路径。"
        If Dir$(path, vbNormal) = "" Then Err.Raise vbObjectError + 2102, , "找不到 EBOM 文件：" & vbCrLf & path
        Set wb = OpenEbomReadOnly(path, owns)
        If Not ScanEbom(wb, e, targetSheet, Quiet) Then GoTo CleanExit
        srcText = "EBOM 路径：" & path
    End If

    ws.Unprotect
    unlocked = True
    FillConsoleFromEbom ws, e, srcText, IIf(fromPaste, "手工粘贴EBOM", path), nCfg, proj
    finalMsg = "已识别 " & IIf(e.Fmt = "A", "A 型（横向配置矩阵）", "B 型（纵向模块堆叠）") & "，来源：“" & e.MainName & "”。" & vbCrLf & _
               "已自动导入 " & nCfg & " 个配置零件号，项目名称：“" & proj & "”。" & vbCrLf & vbCrLf & _
               "请在左侧 D 列填写需要的开线数量（填 0 或留空的配置自动跳过），再点击“2. 生成领料单”。"
    GoTo CleanExit

Fail:
    errText = Err.Description
    If Err.Number > 0 Then errText = "运行时错误 " & Err.Number & "：" & Err.Description
    Resume CleanExit

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then
        If owns Then wb.Close SaveChanges:=False
    End If
    Set wb = Nothing
    If unlocked Then ProtectConsole ws
    Application.CutCopyMode = False
    Application.AutomationSecurity = oldSec
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    If Len(errText) > 0 Then
        ThisWorkbook.Worksheets(SH_CON).Unprotect
        ThisWorkbook.Worksheets(SH_CON).Range("F4").Value = "导入失败：" & errText
        ProtectConsole ThisWorkbook.Worksheets(SH_CON)
        If Not Quiet Then MsgBox "导入 EBOM 失败！" & vbCrLf & vbCrLf & errText, vbCritical, "EBOM 领料操作台"
    ElseIf Len(finalMsg) > 0 Then
        On Error Resume Next
        ThisWorkbook.Worksheets(SH_CON).Activate
        ThisWorkbook.Worksheets(SH_CON).Range("D" & ROW_DATA).Select
        On Error GoTo 0
        If Not Quiet Then MsgBox finalMsg, vbInformation, "EBOM 领料操作台"
    End If
    On Error GoTo 0
End Sub

Public Sub GenerateRequisition(Optional ByVal Quiet As Boolean = False)
    Dim oldScreen As Boolean, oldAlerts As Boolean, oldEvents As Boolean, oldSec As Long
    Dim wbEbom As Workbook, owns As Boolean, wb As Workbook, ws As Worksheet, wsRules As Worksheet, wsPaste As Worksheet, tpl As Worksheet
    Dim errText As String, path As String, picked As String, fromPaste As Boolean, chosenSheet As String
    Dim projectName As String, demandDate As String, receiver As String, lenUnit As String, mode As String, finalMsg As String
    Dim roundStep As Double, allowance As Double, excludeBag As Boolean, unlocked As Boolean
    Dim frontRules As Object, rearRules As Object, exclusions As Object, forced As Object, tapeRules As Object, bags As Object
    Dim k As Variant, e As TEbom, nRear As Long, nFront As Long, nPend As Long, nBad As Long, nMiss As Long, i As Long

    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldEvents = Application.EnableEvents
    oldSec = Application.AutomationSecurity
    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.AutomationSecurity = 3

    Set wb = ThisWorkbook
    Set ws = wb.Worksheets(SH_CON)
    AllocRun

    fromPaste = IsPasteSource(ws)
    If fromPaste Then
        path = "手工粘贴EBOM"
    Else
        path = StoredPath(ws)
        If Len(path) = 0 Or Dir$(path, vbNormal) = "" Then
            picked = PickEbomFile()
            If Len(picked) = 0 Then GoTo CleanExit
            path = picked
            chosenSheet = ""
        Else
            chosenSheet = StoredSheetName(ws)
        End If
    End If

    ReadParameters ws, path, projectName, demandDate, receiver, lenUnit, roundStep, allowance, mode, excludeBag
    LoadActiveDemands ws

    Set wsRules = EnsureRulesSheet(wb)
    Set frontRules = CreateObject("Scripting.Dictionary")
    Set rearRules = CreateObject("Scripting.Dictionary")
    Set exclusions = CreateObject("Scripting.Dictionary")
    Set forced = CreateObject("Scripting.Dictionary")
    Set tapeRules = CreateObject("Scripting.Dictionary")
    ReadRules wsRules, frontRules, rearRules, exclusions, forced, tapeRules
    If frontRules.Count + rearRules.Count = 0 Then
        Err.Raise vbObjectError + 2001, , "规则配置中没有前段或后段捷翼码前缀，无法分类。"
    End If

    If fromPaste Then
        On Error Resume Next
        Set wsPaste = wb.Worksheets(SH_PASTE)
        On Error GoTo Fail
        If wsPaste Is Nothing Then Err.Raise vbObjectError + 2103, , "找不到工作表“" & SH_PASTE & "”。"
        ScanEbomSheet wsPaste, e, True
    Else
        Set wbEbom = OpenEbomReadOnly(path, owns)
        If Not ScanEbom(wbEbom, e, chosenSheet, Quiet) Then GoTo CleanExit
        If excludeBag Then
            Set bags = CollectAirbagCodes(wbEbom)
            For Each k In bags.Keys
                If Not forced.Exists(CStr(k)) Then forced.Add CStr(k), "气囊线分表总成（自动排除）"
            Next k
        End If
    End If

    MatchActiveConfigs e, nMiss
    If nMiss >= mNCfg Then
        Err.Raise vbObjectError + 2002, , "当前 EBOM 与操作台已填数量的配置零件号不匹配，请重新导入 EBOM 配置。"
    End If

    AggregateEbom e, exclusions
    ClassifyMaterials frontRules, rearRules, forced
    BuildRearOutputs lenUnit, mode, roundStep, allowance, tapeRules
    CleanBrokenNames wb

    For i = 1 To mN
        If mMisc(i) = "前段" Then nFront = nFront + 1
        If mMisc(i) = "待确认" Then
            nPend = nPend + 1
            If mBadUnit(i) Then nBad = nBad + 1
        End If
    Next i

    nRear = gON
    WriteAudit wb
    WriteFrontSummary wb
    WritePending wb

    If gON > 0 Then
        Set tpl = WriteTemplate(wb, nRear, projectName, demandDate, receiver)
        finalMsg = "领料单已生成并写入“" & SH_TPL & "”工作表。" & vbCrLf & vbCrLf
    Else
        finalMsg = "已完成计算，但没有需要领料的后段物料，“" & SH_TPL & "”表保持原样。" & vbCrLf & vbCrLf
    End If

    finalMsg = finalMsg & _
        "EBOM：" & IIf(e.Fmt = "A", "A 型横向矩阵", "B 型纵向堆叠") & "，主表“" & e.MainName & "”" & vbCrLf & _
        "有效配置：" & mNCfg & " 个（已跳过 0 或空值配置）；后段领料单 " & gON & " 行；前段 " & nFront & " 种；待确认 " & nPend & " 种。" & vbCrLf & _
        "项目：“" & projectName & "”；需求时间：" & demandDate & "；领料人：" & receiver & vbCrLf & _
        "长度输出：" & lenUnit & "（步长 " & FmtNum(roundStep) & " " & lenUnit & "，余量 " & FmtNum(allowance) & "%）；定长模式：" & mode & "；排除气囊线：" & IIf(excludeBag, "是", "否") & "。" & vbCrLf & _
        "已刷新：核对明细、前段物料汇总。"

    If nMiss > 0 Then finalMsg = finalMsg & vbCrLf & "提示：有 " & nMiss & " 个配置在当前 EBOM 中未匹配，已跳过。"
    If nPend > 0 Then
        finalMsg = finalMsg & vbCrLf & "警告：有 " & nPend & " 种物料待确认"
        If nBad > 0 Then finalMsg = finalMsg & "（其中同一捷翼码单位冲突 " & nBad & " 种）"
        finalMsg = finalMsg & "，详见“待确认物料”，均未写入领料单。"
    End If

    ws.Unprotect
    unlocked = True
    ws.Range("F3").Value = IIf(fromPaste, SRC_PASTE_TAG, "EBOM 路径：" & path)
    ws.Range("H7").Value = projectName
    ProtectConsole ws
    unlocked = False

    If Not wbEbom Is Nothing Then
        If owns Then wbEbom.Close SaveChanges:=False
    End If
    Set wbEbom = Nothing

    If gON > 0 Then
        tpl.Activate
    ElseIf nFront > 0 Then
        wb.Worksheets(SH_FRONT).Activate
    Else
        wb.Worksheets(SH_AUD).Activate
    End If
    GoTo CleanExit

Fail:
    errText = Err.Description
    If Err.Number > 0 Then errText = "运行时错误 " & Err.Number & "：" & Err.Description
    Resume CleanExit

CleanExit:
    On Error Resume Next
    Application.CutCopyMode = False
    If Not wbEbom Is Nothing Then
        If owns Then wbEbom.Close SaveChanges:=False
    End If
    Set wbEbom = Nothing
    If unlocked Then ProtectConsole ws
    Application.AutomationSecurity = oldSec
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    If Len(errText) > 0 Then
        ThisWorkbook.Worksheets(SH_CON).Unprotect
        ThisWorkbook.Worksheets(SH_CON).Range("F4").Value = "生成失败：" & errText
        ProtectConsole ThisWorkbook.Worksheets(SH_CON)
        If Not Quiet Then MsgBox "生成领料单失败！" & vbCrLf & vbCrLf & errText, vbCritical, "EBOM 领料操作台"
    ElseIf Len(finalMsg) > 0 And Not Quiet Then
        MsgBox finalMsg, IIf(nPend > 0 Or nMiss > 0, vbExclamation, vbInformation), "EBOM 领料操作台"
    End If
    On Error GoTo 0
End Sub

Public Sub ClearLineQuantities(Optional ByVal Quiet As Boolean = False)
    Dim ws As Worksheet, lastRow As Long, errText As String
    On Error GoTo EH
    Set ws = ThisWorkbook.Worksheets(SH_CON)
    ws.Unprotect
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If ws.Cells(ws.Rows.Count, 4).End(xlUp).Row > lastRow Then lastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
    If lastRow >= ROW_DATA Then ws.Range("D" & ROW_DATA & ":D" & lastRow).ClearContents
    ProtectConsole ws
    If Not Quiet Then MsgBox "已清空 D 列“开线数量”，左侧配置清单保留。", vbInformation, "EBOM 领料操作台"
    Exit Sub
EH:
    errText = Err.Description
    On Error Resume Next
    ProtectConsole ws
    If Not Quiet Then MsgBox "清空失败：" & errText, vbExclamation, "EBOM 领料操作台"
End Sub

Public Sub ClearRequisitionData(Optional ByVal Quiet As Boolean = False)
    Dim ws As Worksheet, footerRow As Long, clearedRows As Long
    Dim oldScreen As Boolean, oldAlerts As Boolean, errText As String
    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set ws = ThisWorkbook.Worksheets(SH_TPL)
    footerRow = FindTemplateFooterRow(ws)
    If footerRow < 13 Then Err.Raise vbObjectError + 3001, , "模板“" & SH_TPL & "”中找不到 Applicant/申领人 签字栏，或结构异常。"

    clearedRows = footerRow - 12
    If footerRow > 13 Then
        ws.Rows("13:" & (footerRow - 1)).Delete Shift:=xlUp
    End If
    ws.Range("A12:K12").ClearContents
    ws.Rows(12).RowHeight = 18
    ws.PageSetup.CenterHeader = ""
    ws.PageSetup.PrintTitleRows = "$7:$11"
    ws.PageSetup.PrintArea = "A1:K16"

    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    If Not Quiet Then
        MsgBox "已清空“" & SH_TPL & "”生成的明细数据与序号（原 " & clearedRows & " 行，保留空白第 12 行格式模板及底部签字栏）。", vbInformation, "EBOM 领料操作台"
    End If
    Exit Sub
EH:
    errText = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    If Not Quiet Then MsgBox "清除领料单失败：" & errText, vbExclamation, "EBOM 领料操作台"
End Sub

Public Sub RestoreDefaultRules(Optional ByVal Quiet As Boolean = False)
    Dim ws As Worksheet, old As Boolean, errText As String
    old = Application.ScreenUpdating
    On Error GoTo EH
    Application.ScreenUpdating = False
    Set ws = EnsureRulesSheet(ThisWorkbook)
    WriteDefaultRules ws
    ws.Activate
    Application.ScreenUpdating = old
    If Not Quiet Then
        MsgBox "已恢复默认分类规则：" & vbCrLf & _
               "A列前段前缀 " & UBound(Split(DEF_FRONT, ",")) + 1 & " 个；B列排除备注“焊点胶带”；C列后段前缀 " & _
               UBound(Split(DEF_REAR, ",")) + 1 & " 个；D列黑名单已清空；E列胶带种类 " & UBound(Split(DEF_TAPE, ",")) + 1 & " 个。", vbInformation, "EBOM 领料操作台"
    End If
    Exit Sub
EH:
    errText = Err.Description
    Application.ScreenUpdating = old
    If Not Quiet Then MsgBox "恢复默认规则失败：" & errText, vbExclamation, "EBOM 领料操作台"
End Sub

Public Sub ClearPasteData(Optional ByVal Quiet As Boolean = False)
    Dim ws As Worksheet, lastR As Long, lastC As Long, errText As String
    On Error GoTo EH
    Set ws = ThisWorkbook.Worksheets(SH_PASTE)
    lastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastC < 52 Then lastC = 52
    If lastR >= 4 Then
        On Error Resume Next
        ws.Range(ws.Cells(4, 1), ws.Cells(lastR, lastC)).UnMerge
        On Error GoTo EH
        ws.Range(ws.Cells(4, 1), ws.Cells(lastR, lastC)).ClearContents
        If lastR > 103 Then ws.Rows("104:" & lastR).Delete Shift:=xlUp
    End If
    ' 若第 14 列起曾残留横向矩阵配置表头，清空数据区时一并清掉 N3:AZ3（保留 A3:M3 标准模板）
    If lastC >= 14 Then ws.Range(ws.Cells(3, 14), ws.Cells(3, lastC)).ClearContents
    ws.Activate
    ws.Range("A4").Select
    If Not Quiet Then MsgBox "已清空第 4 行起的数据区及矩阵扩展列，第 1~3 行模板表头保留。", vbInformation, "EBOM 领料操作台"
    Exit Sub
EH:
    errText = Err.Description
    If Not Quiet Then MsgBox "清空粘贴区失败：" & errText, vbExclamation, "EBOM 领料操作台"
End Sub

Public Sub RestorePasteTemplate(Optional ByVal Quiet As Boolean = False)
    Dim ws As Worksheet, old As Boolean, errText As String, lastR As Long, lastC As Long
    old = Application.ScreenUpdating
    On Error GoTo EH
    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets(SH_PASTE)
    lastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastC < 52 Then lastC = 52
    On Error Resume Next
    ws.Rows("1:3").UnMerge
    On Error GoTo EH
    ws.Range(ws.Cells(1, 1), ws.Cells(3, lastC)).Clear
    ws.Range("A1:I1").Merge
    ws.Range("A1").Value = "EBOM 手动粘贴区（支持 A型横向矩阵 / B型纵向堆叠；整表粘贴可从 A1 覆盖）"
    With ws.Range("A1:P1")
        .Interior.Color = RGB(31, 45, 61)
        .Font.Name = "微软雅黑": .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
    End With
    ws.Range("A1").IndentLevel = 1

    Dim hints As Variant, heads As Variant, c As Long
    hints = Array("B型填各配置号；A型填主模块号", "选填：线束名称(如 车身线束)", "必填：品类(如 护套/胶带/电线)", "选填：图纸号", _
                  "必填：生产料号(如 1HS-01426)", "必填：厂家号(如 34967-1001)", "选填：厂家", "必填数字：单车图纸用量", _
                  "选填：工艺余量", "选填：有值时优先使用", "必填：p / mm / m", "选填：焊点胶带等归前段", _
                  "A型标简码；B型留空", "A型配置列1（在下方第3行写配置号）", "A型配置列2（在下方第3行写配置号）", "A型配置列3（可继续向右加列）")
    heads = Array("模块号/Harness Family Part No.", "模块名称/Harness Family Name", "材料名称/Part Name", "图纸号/Drawing ID", _
                  "捷翼号/Jetty No.(生产)", "厂家号/SPN(生产)", "厂家/Supplier(生产)", "图纸用量/Design Quantity", _
                  "工艺余量/Process Allowance", "总用量/Total Quantity", "单位/Unit（mm、p、g）", "备注/Notes", _
                  "配置", "", "", "")
    For c = 1 To 16
        With ws.Cells(2, c)
            .Value = hints(c - 1): .Interior.Color = RGB(238, 241, 245): .Font.Name = "微软雅黑": .Font.Size = 8.5
            .Font.Color = RGB(75, 85, 99): .WrapText = True: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(198, 206, 216)
        End With
        With ws.Cells(3, c)
            .Value = heads(c - 1)
            .Interior.Color = IIf(c <= 13, RGB(228, 233, 239), RGB(238, 242, 246))
            .Font.Name = "微软雅黑": .Font.Size = 9.5: .Font.Bold = True
            .Font.Color = RGB(31, 41, 55): .WrapText = True: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(198, 206, 216)
            If c > 13 Then .NumberFormat = "@"
        End With
    Next c
    ws.Rows(1).RowHeight = 34: ws.Rows(2).RowHeight = 28: ws.Rows(3).RowHeight = 36
    ws.Range("A4:B103,D4:G103,K4:M103").NumberFormat = "@"
    ws.Range("H4:J103").NumberFormat = "General"
    ws.Range("A4:P103").Borders.LineStyle = xlContinuous
    ws.Range("A4:P103").Borders.Color = RGB(198, 206, 216)
    ws.Range("A4:A103,E4:F103,H4:H103,K4:K103").Interior.Color = RGB(250, 249, 245)
    Application.ScreenUpdating = old
    If Not Quiet Then MsgBox "已恢复《EBOM粘贴区》第 1~3 行标准模板表头。", vbInformation, "EBOM 领料操作台"
    Exit Sub
EH:
    errText = Err.Description
    Application.ScreenUpdating = old
    If Not Quiet Then MsgBox "恢复粘贴模板失败：" & errText, vbExclamation, "EBOM 领料操作台"
End Sub

Public Sub FillSamplePasteTypeA(Optional ByVal Quiet As Boolean = False)
    Dim ws As Worksheet, old As Boolean, errText As String
    old = Application.ScreenUpdating
    On Error GoTo EH
    Application.ScreenUpdating = False
    RestorePasteTemplate True
    ClearPasteData True
    Set ws = ThisWorkbook.Worksheets(SH_PASTE)
    ws.Range("N3").Value = "8320238FJ1"
    ws.Range("O3").Value = "8320232FJ1"
    ws.Range("P3").Value = "8320235FJ1"
    Dim rowsData As Variant, r As Long, c As Long
    rowsData = Array( _
        Array("8320231FJ1", "地板线束总成", "电线", "DL100", "1FL-03805", "FLRY-A0.22-V", "广州电缆", 1200, "", "", "mm", "", "ALL", "X", "X", "X"), _
        Array("8320231FJ1", "地板线束总成", "护套", "BD100", "1HS-01426", "34967-1001", "Molex", 1, "", "", "p", "", "ALL", "X", "X", "X"), _
        Array("8320231FJ1", "地板线束总成", "护套", "BD210", "1HS-01068", "560123-0200", "Molex", 1, "", "", "p", "", "OMS", "X", "", ""), _
        Array("8320231FJ1", "地板线束总成", "胶带", "T10", "1TP-00014", "LY1027025", "胶带厂", 3500, "", "", "mm", "", "ALL", "X", "X", "X") _
    )
    For r = 0 To 3
        For c = 0 To 15
            ws.Cells(4 + r, 1 + c).Value = rowsData(r)(c)
        Next c
    Next r
    ws.Activate
    ws.Range("A4").Select
    Application.ScreenUpdating = old
    If Not Quiet Then MsgBox "已填入【A型横向矩阵】示例（N3:P3 为配置号，下方标 X）。可直接修改后点击“识别配置并去操作台”。", vbInformation, "EBOM 领料操作台"
    Exit Sub
EH:
    errText = Err.Description
    Application.ScreenUpdating = old
    If Not Quiet Then MsgBox "填充 A 型示例失败：" & errText, vbExclamation, "EBOM 领料操作台"
End Sub

Public Sub FillSamplePasteTypeB(Optional ByVal Quiet As Boolean = False)
    Dim ws As Worksheet, old As Boolean, errText As String, rowsData As Variant, r As Long, c As Long
    old = Application.ScreenUpdating
    On Error GoTo EH
    Application.ScreenUpdating = False
    RestorePasteTemplate True
    ClearPasteData True
    Set ws = ThisWorkbook.Worksheets(SH_PASTE)
    rowsData = Array( _
        Array("8325003CDE8400", "车身线束", "电线", "DL008", "1FL-03805", "FLRY-A0.22-V", "广州电缆", 7025, "", "", "mm", "", ""), _
        Array("8325003CDE8400", "车身线束", "护套", "BD100", "1HS-01426", "34967-1001", "Molex", 1, "", "", "p", "", ""), _
        Array("8325003CDE8400", "车身线束", "胶带", "SP797", "1TP-00352", "CH268-38", "凯密科", 60, "", "", "mm", "焊点胶带", ""), _
        Array("8325003CDE8500", "车身线束", "护套", "BD100", "1HS-01426", "34967-1001", "Molex", 2, "", "", "p", "", ""), _
        Array("8325003CDE8500", "车身线束", "胶带", "SP801", "1TP-00014", "LY1027025", "胶带厂", 4200, "", "", "mm", "", "") _
    )
    For r = 0 To 4
        For c = 0 To 12
            ws.Cells(4 + r, 1 + c).Value = rowsData(r)(c)
        Next c
    Next r
    ws.Activate
    ws.Range("A4").Select
    Application.ScreenUpdating = old
    If Not Quiet Then MsgBox "已填入【B型纵向堆叠】示例（A 列填各配置零件号）。可直接修改后点击“识别配置并去操作台”。", vbInformation, "EBOM 领料操作台"
    Exit Sub
EH:
    errText = Err.Description
    Application.ScreenUpdating = old
    If Not Quiet Then MsgBox "填充 B 型示例失败：" & errText, vbExclamation, "EBOM 领料操作台"
End Sub

'==================================================================================================
'  EBOM 选择、读取、格式与主表识别
'==================================================================================================

Private Function PickEbomFile() As String
    Dim startDir As String, picked As String, v As Variant
    startDir = ThisWorkbook.Path
    If Len(startDir) > 0 Then
        If LCase$(Left$(startDir, 4)) = "http" Then
            startDir = ""
        Else
            On Error Resume Next
            If Dir$(startDir, vbDirectory) = "" Then startDir = ""
            On Error GoTo 0
        End If
    End If

    ' 优先调用 Windows 原生文件选择框，避免 WPS 云文档文件框点击“浏览”闪退
    On Error GoTo FallbackDlg
    picked = PickFileWin32("选择 EBOM 工作簿（.xlsx / .xlsm / .xls）", startDir)
    PickEbomFile = picked
    Exit Function

FallbackDlg:
    On Error GoTo 0
    v = Application.GetOpenFilename("Excel 工作簿 (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls,所有文件 (*.*),*.*", 1, "选择 EBOM 工作簿（.xlsx / .xlsm / .xls）")
    If VarType(v) = vbString Then PickEbomFile = CStr(v)
End Function

Private Function PickFileWin32(ByVal titleText As String, ByVal initDir As String) As String
    Dim ofn As OPENFILENAMEW
    Dim filterStr As String, buf As String, ret As Long, nulPos As Long
    filterStr = "Excel 工作簿 (*.xlsx; *.xlsm; *.xls)" & vbNullChar & "*.xlsx;*.xlsm;*.xls" & vbNullChar & _
                "所有文件 (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    buf = String$(32768, vbNullChar)

    ofn.lStructSize = LenB(ofn)
    On Error Resume Next
    ofn.hwndOwner = Application.Hwnd
    On Error GoTo 0
    ofn.lpstrFilter = StrPtr(filterStr)
    ofn.nFilterIndex = 1
    ofn.lpstrFile = StrPtr(buf)
    ofn.nMaxFile = Len(buf) - 1
    If Len(initDir) > 0 Then ofn.lpstrInitialDir = StrPtr(initDir)
    ofn.lpstrTitle = StrPtr(titleText)
    ofn.Flags = &H81808 ' OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_NOCHANGEDIR

    ret = GetOpenFileNameW(ofn)
    If ret <> 0 Then
        nulPos = InStr(buf, vbNullChar)
        If nulPos > 1 Then PickFileWin32 = Left$(buf, nulPos - 1)
    End If
End Function

Private Function OpenEbomReadOnly(ByVal path As String, ByRef owns As Boolean) As Workbook
    Dim wb As Workbook
    owns = False
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
            If wb Is ThisWorkbook Then Err.Raise vbObjectError + 2101, , "不能把宏所在工作簿本身当作 EBOM。"
            Set OpenEbomReadOnly = wb
            Exit Function
        End If
    Next wb
    Set wb = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True, AddToMru:=False)
    owns = True
    Set OpenEbomReadOnly = wb
End Function

Private Function FindEbomHeader(ByVal ws As Worksheet, Optional ByVal scanRows As Long = 5, Optional ByVal preferLastAfterRow3 As Boolean = False) As Long
    Dim r As Long, c As Long, lastCol As Long, s As String, hiM As Boolean, hiN As Boolean, firstHit As Long
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastCol > 1000 Then lastCol = 1000
    For r = 1 To scanRows
        hiM = False
        hiN = False
        For c = 1 To lastCol
            s = NormHeader(ws.Cells(r, c).Value)
            If InStr(1, s, "模块号", vbTextCompare) > 0 Then hiM = True
            If InStr(1, s, "材料名称", vbTextCompare) > 0 Then hiN = True
            If hiM And hiN Then
                If Not preferLastAfterRow3 Then
                    FindEbomHeader = r
                    Exit Function
                Else
                    If firstHit = 0 Then firstHit = r
                    If r >= 4 Then FindEbomHeader = r
                End If
                Exit For
            End If
        Next c
    Next r
    If FindEbomHeader = 0 Then FindEbomHeader = firstHit
End Function

Private Function IgnoredSheet(ByVal nm As String) As Boolean
    nm = UCase$(TrimEx(nm))
    If nm = "配置表" Or nm = "铝线" Or nm = "气囊线" Or nm = "以太网" Or InStr(1, nm, "FAKRA", vbTextCompare) > 0 Then
        IgnoredSheet = True
        Exit Function
    End If
    If nm Like "SHEET[0-9]*" Then IgnoredSheet = True
End Function

Private Function FindCol(ByRef e As TEbom, ByVal k1 As String, ByVal k2 As String, ByVal rightmost As Boolean) As Long
    Dim c As Long, h As String, hit As Boolean, res As Long
    For c = 1 To e.LastCol
        h = NormHeader(e.Data(1, c))
        hit = (InStr(1, h, k1, vbTextCompare) > 0)
        If hit And Len(k2) > 0 Then hit = (InStr(1, h, k2, vbTextCompare) > 0)
        If hit Then
            res = c
            If Not rightmost Then Exit For
        End If
    Next c
    FindCol = res
End Function

Private Function SignalValue(ByVal v As Variant) As Boolean
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Or VarType(v) = vbBoolean Then Exit Function
    If IsNumeric(v) And VarType(v) <> vbDate Then
        SignalValue = (CDbl(v) > 0#)
        Exit Function
    End If
    s = UCase$(TrimEx(CStr(v)))
    SignalValue = (s = "X" Or s = "√")
End Function

Private Function FactorOf(ByVal v As Variant) As Double
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Or VarType(v) = vbBoolean Then Exit Function
    If IsNumeric(v) And VarType(v) <> vbDate Then
        If CDbl(v) > 0# Then FactorOf = CDbl(v)
    Else
        s = UCase$(TrimEx(CStr(v)))
        If s = "X" Or s = "√" Then FactorOf = 1#
    End If
End Function

Private Function ScanEbom(ByVal wb As Workbook, ByRef e As TEbom, Optional ByVal targetSheet As String = "", Optional ByVal Quiet As Boolean = False) As Boolean
    Dim mainWs As Worksheet
    Set mainWs = PickEbomSheet(wb, targetSheet, Quiet)
    If mainWs Is Nothing Then Exit Function
    ScanEbomSheet mainWs, e, False
    ScanEbom = True
End Function

Private Function PickEbomSheet(ByVal wb As Workbook, ByVal targetSheet As String, ByVal Quiet As Boolean) As Worksheet
    Dim ws As Worksheet, i As Long, cnt As Long, hdr As Long, recIdx As Long, firstHdrIdx As Long
    Dim msg As String, ans As String, idx As Long, matched As Worksheet, oldScr As Boolean

    cnt = wb.Worksheets.Count
    If cnt = 0 Then Err.Raise vbObjectError + 2201, , "工作簿中没有可用工作表。"

    ' 1. 若已指定目标工作表（如导入后点击“生成领料单”或测试脚本传参），直接定位该表
    targetSheet = TrimEx(targetSheet)
    If Len(targetSheet) > 0 Then
        On Error Resume Next
        Set matched = wb.Worksheets(targetSheet)
        On Error GoTo 0
        If Not matched Is Nothing Then
            Set PickEbomSheet = matched
            Exit Function
        End If
    End If

    ' 2. 只有 1 个工作表时直接读取，无需弹窗
    If cnt = 1 Then
        Set PickEbomSheet = wb.Worksheets(1)
        Exit Function
    End If

    ' 3. 多个工作表：先扫描推荐项（同时含“模块号”“材料名称”且非忽略分表）
    For i = 1 To cnt
        Set ws = wb.Worksheets(i)
        hdr = FindEbomHeader(ws)
        If hdr > 0 Then
            If firstHdrIdx = 0 Then firstHdrIdx = i
            If recIdx = 0 And Not IgnoredSheet(ws.Name) Then recIdx = i
        End If
    Next i
    If recIdx = 0 Then recIdx = firstHdrIdx

    ' 静默模式（自动化测试）：直接取推荐主表
    If Quiet Then
        If recIdx > 0 Then
            Set PickEbomSheet = wb.Worksheets(recIdx)
            Exit Function
        End If
        Err.Raise vbObjectError + 2201, , "在 EBOM 前 5 行中未找到同一行同时含“模块号”“材料名称”的主表。"
    End If

    ' 交互模式：弹窗列出全部工作表，让用户手动选择正确的工作表（默认预填推荐序号）
    msg = "检测到该工作簿共有 " & cnt & " 个工作表，请输入要导入的工作表序号（或完整表名）：" & vbCrLf & vbCrLf
    For i = 1 To cnt
        Set ws = wb.Worksheets(i)
        hdr = FindEbomHeader(ws)
        msg = msg & i & ". " & ws.Name
        If i = recIdx And hdr > 0 Then
            msg = msg & "  [推荐：检测到EBOM表头]"
        ElseIf hdr > 0 Then
            msg = msg & "  [含EBOM表头]"
        End If
        msg = msg & vbCrLf
    Next i
    msg = msg & vbCrLf & "提示：直接回车使用默认序号，点击“取消”中止导入。"

    oldScr = Application.ScreenUpdating
    Application.ScreenUpdating = True
    Do
        ans = InputBox(msg, "选择 EBOM 工作表", IIf(recIdx > 0, CStr(recIdx), "1"))
        If StrPtr(ans) = 0 Or Len(TrimEx(ans)) = 0 Then
            Application.ScreenUpdating = oldScr
            Exit Function
        End If
        ans = TrimEx(ans)
        Set matched = Nothing
        If IsNumeric(ans) Then
            idx = CLng(Val(ans))
            If idx >= 1 And idx <= cnt Then Set matched = wb.Worksheets(idx)
        End If
        If matched Is Nothing Then
            For i = 1 To cnt
                If StrComp(wb.Worksheets(i).Name, ans, vbTextCompare) = 0 Then
                    Set matched = wb.Worksheets(i)
                    Exit For
                End If
            Next i
        End If
        If Not matched Is Nothing Then
            Application.ScreenUpdating = oldScr
            Set PickEbomSheet = matched
            Exit Function
        End If
        MsgBox "未找到序号或名称为“" & ans & "”的工作表，请输入 1~" & cnt & " 之间的序号或准确表名。", vbExclamation, "选择 EBOM 工作表"
    Loop
End Function

Private Sub ScanEbomSheet(ByVal mainWs As Worksheet, ByRef e As TEbom, Optional ByVal isPasteSheet As Boolean = False)
    Dim c As Long, r As Long, hdr As Long, lastRow As Long, miss As String, hit As Boolean
    If isPasteSheet Then
        hdr = FindEbomHeader(mainWs, 10, True)
    Else
        hdr = FindEbomHeader(mainWs, 5, False)
    End If
    If hdr = 0 Then Err.Raise vbObjectError + 2201, , "在“" & mainWs.Name & "”前 " & IIf(isPasteSheet, 10, 5) & " 行中未找到同一行同时含“模块号”和“材料名称”的表头行。"

    e.MainName = mainWs.Name
    e.Hdr = hdr
    e.LastCol = mainWs.UsedRange.Column + mainWs.UsedRange.Columns.Count - 1
    lastRow = mainWs.UsedRange.Row + mainWs.UsedRange.Rows.Count - 1
    If lastRow <= hdr Then Err.Raise vbObjectError + 2202, , "工作表“" & mainWs.Name & "”只有表头，没有数据行。"

    e.Data = mainWs.Range(mainWs.Cells(hdr, 1), mainWs.Cells(lastRow, e.LastCol)).Value2
    If Not IsArray(e.Data) Then Err.Raise vbObjectError + 2203, , "无法把 EBOM 表读入内存数组。"

    e.ModuleCol = FindCol(e, "模块号", "", False)
    e.ModNameCol = FindCol(e, "模块名称", "", False)
    e.NameCol = FindCol(e, "材料名称", "", False)
    e.JettyCol = FindCol(e, "捷翼号", "生产", True)
    e.SpnCol = FindCol(e, "厂家号", "生产", True)
    e.DesignCol = FindCol(e, "图纸用量", "", False)
    e.TotalCol = FindCol(e, "总用量", "", False)
    e.UnitCol = FindCol(e, "单位", "", False)
    e.NoteCol = FindCol(e, "备注", "", False)
    e.ConfigCol = FindCol(e, "配置", "", False)

    If e.ModuleCol = 0 Then miss = miss & "模块号、"
    If e.NameCol = 0 Then miss = miss & "材料名称、"
    If e.JettyCol = 0 Then miss = miss & "捷翼号(生产)、"
    If e.SpnCol = 0 Then miss = miss & "厂家号(生产)、"
    If e.DesignCol = 0 Then miss = miss & "图纸用量、"
    If e.UnitCol = 0 Then miss = miss & "单位、"
    If Len(miss) > 0 Then Err.Raise vbObjectError + 2204, , "EBOM 表第 " & hdr & " 行缺少必需列：" & Left$(miss, Len(miss) - 1)

    ' A型：配置列右侧表头非空，且数据区含 X/x/√ 或正数字的列为配置列；0、-、/、空自动忽略。
    e.CandN = 0
    If e.ConfigCol > 0 Then
        For c = e.ConfigCol + 1 To e.LastCol
            If Len(CleanText(e.Data(1, c))) > 0 Then
                hit = False
                For r = 2 To UBound(e.Data, 1)
                    If SignalValue(e.Data(r, c)) Then
                        hit = True
                        Exit For
                    End If
                Next r
                If hit Then
                    e.CandN = e.CandN + 1
                    If e.CandN <= 512 Then e.CandCols(e.CandN) = c
                End If
            End If
        Next c
    End If
    e.Fmt = IIf(e.CandN > 0, "A", "B")
End Sub

'==================================================================================================
'  按钮①：导入 EBOM 配置零件号与默认参数到操作台
'==================================================================================================

Private Sub FillConsoleFromEbom(ByVal ws As Worksheet, ByRef e As TEbom, ByVal srcText As String, ByVal fallbackProj As String, ByRef nCfg As Long, ByRef proj As String)
    Dim codes() As String, names() As String, dict As Object
    Dim r As Long, key As String, nm As String, i As Long, j As Long, tc As String, tn As String, lastOld As Long, modName As String

    Set dict = CreateObject("Scripting.Dictionary")
    If e.ModNameCol > 0 Then
        For r = 2 To UBound(e.Data, 1)
            nm = CleanText(e.Data(r, e.ModNameCol))
            If Len(nm) > 0 Then
                modName = nm
                Exit For
            End If
        Next r
    End If

    If e.Fmt = "A" Then
        For i = 1 To e.CandN
            ReDim Preserve codes(1 To i)
            ReDim Preserve names(1 To i)
            codes(i) = CleanText(e.Data(1, e.CandCols(i)))
            names(i) = modName
        Next i
        nCfg = e.CandN
    Else
        For r = 2 To UBound(e.Data, 1)
            key = CleanText(e.Data(r, e.ModuleCol))
            If Len(key) > 0 Then
                If Not dict.Exists(UCase$(key)) Then
                    dict.Add UCase$(key), 1
                    nCfg = nCfg + 1
                    ReDim Preserve codes(1 To nCfg)
                    ReDim Preserve names(1 To nCfg)
                    codes(nCfg) = key
                    names(nCfg) = IIf(e.ModNameCol > 0, CleanText(e.Data(r, e.ModNameCol)), "")
                End If
            End If
        Next r
    End If
    If nCfg = 0 Then Err.Raise vbObjectError + 2301, , "在“" & e.MainName & "”中没有识别到任何配置零件号，请检查第 4 行起是否有有效数据。"

    For i = 2 To nCfg
        tc = codes(i)
        tn = names(i)
        j = i - 1
        Do While j >= 1
            If StrComp(codes(j), tc, vbTextCompare) <= 0 Then Exit Do
            codes(j + 1) = codes(j)
            names(j + 1) = names(j)
            j = j - 1
        Loop
        codes(j + 1) = tc
        names(j + 1) = tn
    Next i

    lastOld = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If ws.Cells(ws.Rows.Count, 1).End(xlUp).Row > lastOld Then lastOld = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ws.Cells(ws.Rows.Count, 4).End(xlUp).Row > lastOld Then lastOld = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
    If lastOld >= ROW_DATA Then ws.Range("A" & ROW_DATA & ":D" & lastOld).ClearContents

    If ROW_DATA + nCfg - 1 > PREBUILT_LAST Then
        ws.Range("A" & PREBUILT_LAST & ":D" & PREBUILT_LAST).Copy
        ws.Range("A" & (PREBUILT_LAST + 1) & ":D" & (ROW_DATA + nCfg - 1)).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
    End If

    For i = 1 To nCfg
        r = ROW_DATA + i - 1
        ws.Cells(r, 1).Value = i
        ws.Cells(r, 2).NumberFormat = "@"
        ws.Cells(r, 2).Value = codes(i)
        ws.Cells(r, 3).NumberFormat = "@"
        ws.Cells(r, 3).Value = names(i)
        ws.Cells(r, 4).NumberFormat = "General"
        ws.Cells(r, 4).ClearContents
    Next i

    proj = names(1)
    If Len(proj) = 0 Then proj = ProjectFromFile(fallbackProj)
    ws.Range("H7").NumberFormat = "@"
    ws.Range("H7").Value = proj
    ws.Range("H8").NumberFormat = "@"
    ws.Range("H8").Value = Format$(Date, "yyyymmdd")
    ws.Range("F3").Value = srcText
    ws.Range("F4").Value = "识别结果：" & IIf(e.Fmt = "A", "A 型（横向配置矩阵）", "B 型（纵向模块堆叠）") & "；来源：" & e.MainName & "；共 " & nCfg & " 个配置"
End Sub

Private Function ProjectFromFile(ByVal path As String) As String
    Dim fn As String, stem As String, parts() As String, i As Long, s As String
    fn = Mid$(path, InStrRev(path, Application.PathSeparator) + 1)
    stem = fn
    i = InStrRev(stem, ".")
    If i > 0 Then stem = Left$(stem, i - 1)
    parts = Split(stem, "_")
    For i = LBound(parts) To UBound(parts)
        s = TrimEx(parts(i))
        If Len(s) > 0 And InStr(1, s, "EBOM", vbTextCompare) = 0 And Not (Len(s) >= 8 And s Like "*[0-9]*" And AscW(Mid$(s, 1, 1)) < 128) Then
            ProjectFromFile = s
            Exit Function
        End If
    Next i
    If Len(ProjectFromFile) = 0 Then ProjectFromFile = "未命名项目"
End Function

'==================================================================================================
'  读取操作台参数、活动需求（仅 D 列 > 0）与规则配置
'==================================================================================================

Private Sub ReadParameters(ByVal ws As Worksheet, ByVal path As String, ByRef projectName As String, ByRef demandDate As String, _
                           ByRef receiver As String, ByRef lenUnit As String, ByRef roundStep As Double, _
                           ByRef allowance As Double, ByRef mode As String, ByRef excludeBag As Boolean)
    projectName = CleanText(ws.Range("H7").Value)
    If Len(projectName) = 0 Then projectName = ProjectFromFile(path)

    demandDate = FormatDateText(ws.Range("H8").Value)
    If Len(demandDate) = 0 Then demandDate = Format$(Date, "yyyymmdd")

    receiver = CleanText(ws.Range("H9").Value)
    If Len(receiver) = 0 Then receiver = "样线中心"

    lenUnit = LCase$(CleanText(ws.Range("H10").Value))
    If lenUnit <> "mm" Then lenUnit = "m"

    roundStep = ParseNum(ws.Range("H11").Value)
    If roundStep <= 0# Then roundStep = 10#

    allowance = ParseNum(ws.Range("H12").Value)
    If Len(CleanText(ws.Range("H12").Value)) = 0 Then allowance = 0#
    If allowance < 0# Then allowance = 0#

    mode = CleanText(ws.Range("H13").Value)
    If mode = MODE_LEN_ALT Then mode = MODE_LEN
    If mode <> MODE_CODE And mode <> MODE_PIECE And mode <> MODE_LEN Then mode = MODE_PIECE

    excludeBag = (CleanText(ws.Range("H14").Value) <> "否")
End Sub

Private Function FormatDateText(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then
        FormatDateText = Format$(v, "yyyymmdd")
        Exit Function
    End If
    If IsNumeric(v) Then
        If CDbl(v) >= 1# And CDbl(v) <= 2958465# Then
            FormatDateText = Format$(CDate(CDbl(v)), "yyyymmdd")
        Else
            FormatDateText = Format$(CDbl(v), "0")
        End If
        Exit Function
    End If
    s = CleanText(v)
    If Len(s) > 0 Then
        If (s Like "####-##-##" Or s Like "####/##/##") And IsDate(s) Then
            FormatDateText = Format$(CDate(s), "yyyymmdd")
        Else
            FormatDateText = s
        End If
    End If
End Function

' 关键防错：仅读取开线数量 > 0 的配置；填 0、负数或留空的配置彻底跳过，绝不参与乘算或输出 0 数量行。
Private Sub LoadActiveDemands(ByVal ws As Worksheet)
    Dim dict As Object, r As Long, lastRow As Long, key As String, disp As String, q As Double, idx As Long
    mNCfg = 0
    Set dict = CreateObject("Scripting.Dictionary")
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If ws.Cells(ws.Rows.Count, 4).End(xlUp).Row > lastRow Then lastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row

    For r = ROW_DATA To lastRow
        q = ParseNum(ws.Cells(r, 4).Value2)
        If q > 0# Then
            disp = CleanText(ws.Cells(r, 2).Value2)
            If Len(disp) > 0 Then
                key = UCase$(disp)
                If dict.Exists(key) Then
                    idx = CLng(dict(key))
                    mCfgQty(idx) = mCfgQty(idx) + q
                Else
                    mNCfg = mNCfg + 1
                    If mNCfg > 256 Then Err.Raise vbObjectError + 2903, , "活动配置超过 256 个，请分批处理。"
                    mCfgDisp(mNCfg) = disp
                    mCfgKey(mNCfg) = key
                    mCfgQty(mNCfg) = q
                    dict.Add key, mNCfg
                End If
            End If
        End If
    Next r
    If mNCfg = 0 Then
        Err.Raise vbObjectError + 2401, , "操作台 D 列没有大于 0 的开线数量（填 0 或留空的配置不参与领料）。请至少为一个配置填写大于 0 的数量。"
    End If
End Sub

Private Function EnsureRulesSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet, r As Long, c As Long, lastRow As Long, found As Boolean
    On Error Resume Next
    Set ws = wb.Worksheets(SH_RULES)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = SH_RULES
    End If
    For c = 1 To 5
        lastRow = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        For r = ROW_RULE To lastRow
            If Len(CleanText(ws.Cells(r, c).Value)) > 0 Then
                found = True
                Exit For
            End If
        Next r
        If found Then Exit For
    Next c
    If Not found Then WriteDefaultRules ws
    Set EnsureRulesSheet = ws
End Function

Private Sub ReadRules(ByVal ws As Worksheet, ByVal front As Object, ByVal rear As Object, ByVal excl As Object, ByVal forced As Object, ByVal tapeRules As Object)
    Dim r As Long, lastRow As Long, s As String, toks As Variant, t As Variant
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = ROW_RULE To lastRow: AddTokens front, CleanText(ws.Cells(r, 1).Value), True: Next r

    lastRow = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    For r = ROW_RULE To lastRow: AddTokens rear, CleanText(ws.Cells(r, 3).Value), True: Next r

    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    For r = ROW_RULE To lastRow
        s = CleanText(ws.Cells(r, 2).Value)
        If Len(s) > 0 Then AddTokens excl, s, False
    Next r

    lastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
    For r = ROW_RULE To lastRow
        toks = SplitTokens(CleanText(ws.Cells(r, 4).Value), True)
        For Each t In toks
            s = UCase$(CStr(t))
            If Len(s) > 0 And Not forced.Exists(s) Then forced.Add s, "指定捷翼码黑名单（规则配置D列）"
        Next t
    Next r

    lastRow = ws.Cells(ws.Rows.Count, 5).End(xlUp).Row
    For r = ROW_RULE To lastRow
        s = CleanText(ws.Cells(r, 5).Value)
        If Len(s) > 0 Then AddTokens tapeRules, s, True
    Next r
    If tapeRules.Count = 0 Then AddTokens tapeRules, DEF_TAPE, True
End Sub

Private Function SplitTokens(ByVal raw As String, ByVal splitSpaces As Boolean) As Variant
    Dim s As String, a As Variant, t As Variant, out() As String, n As Long, ch As Variant
    s = Replace(Replace(Replace(raw, vbCrLf, FSEP), vbCr, FSEP), vbLf, FSEP)
    For Each ch In Array(",", "，", "、", ";", "；", vbTab): s = Replace(s, ch, FSEP): Next ch
    If splitSpaces Then s = Replace(Replace(s, " ", FSEP), ChrW(12288), FSEP)
    a = Split(s, FSEP)
    For Each t In a
        t = TrimEx(CStr(t))
        If Len(CStr(t)) > 0 Then
            n = n + 1
            ReDim Preserve out(1 To n)
            out(n) = CStr(t)
        End If
    Next t
    If n > 0 Then SplitTokens = out Else SplitTokens = Array()
End Function

Private Sub AddTokens(ByVal dict As Object, ByVal raw As String, ByVal asPrefix As Boolean)
    Dim t As Variant
    If Len(raw) = 0 Then Exit Sub
    For Each t In SplitTokens(raw, asPrefix)
        If asPrefix Then t = UCase$(CStr(t))
        If Not dict.Exists(CStr(t)) Then dict.Add CStr(t), CStr(t)
    Next t
End Sub

Private Sub WriteDefaultRules(ByVal ws As Worksheet)
    Dim arr As Variant, i As Long
    On Error Resume Next
    ws.Cells.UnMerge
    ws.AutoFilterMode = False
    On Error GoTo 0
    ws.Cells.Clear
    ws.Cells.Font.Name = "微软雅黑"
    ws.Cells.Font.Size = 10
    ws.Range("A1:E1").Value = Array("前段捷翼码前缀", "前段排除备注关键字", "后段捷翼码前缀", "强制归前段/排除的指定捷翼码", "胶带类换算取整种类（仅mm/m生效）")
    ws.Range("A1:E1").Interior.Color = RGB(31, 45, 61)
    ws.Range("A1:E1").Font.Color = RGB(255, 255, 255)
    ws.Range("A1:E1").Font.Bold = True
    arr = Split(DEF_FRONT, ",")
    For i = 0 To UBound(arr)
        ws.Cells(i + 2, 1).NumberFormat = "@"
        ws.Cells(i + 2, 1).Value = arr(i)
    Next i
    ws.Range("B2").NumberFormat = "@"
    ws.Range("B2").Value = DEF_EXCLUDE
    arr = Split(DEF_REAR, ",")
    For i = 0 To UBound(arr)
        ws.Cells(i + 2, 3).NumberFormat = "@"
        ws.Cells(i + 2, 3).Value = arr(i)
    Next i
    arr = Split(DEF_TAPE, ",")
    For i = 0 To UBound(arr)
        ws.Cells(i + 2, 5).NumberFormat = "@"
        ws.Cells(i + 2, 5).Value = arr(i)
    Next i
    With ws.Range("A1:E22")
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(198, 206, 216)
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Range("A2:A6").Interior.Color = RGB(255, 255, 255)
    ws.Range("B2").Interior.Color = RGB(246, 247, 249)
    ws.Range("C2:C22").Interior.Color = RGB(255, 255, 255)
    ws.Range("D2:D22").Interior.Color = RGB(246, 247, 249)
    ws.Range("E2:E22").Interior.Color = RGB(255, 255, 255)
    ws.Range("A1:E1").HorizontalAlignment = xlCenter
    ws.Range("A1:E1").RowHeight = 32
    ws.Columns(1).ColumnWidth = 22
    ws.Columns(2).ColumnWidth = 26
    ws.Columns(3).ColumnWidth = 22
    ws.Columns(4).ColumnWidth = 40
    ws.Columns(5).ColumnWidth = 34
    ws.Range("A2:C22").HorizontalAlignment = xlCenter
    ws.Range("D2:D22").HorizontalAlignment = xlLeft
    ws.Range("E2:E22").HorizontalAlignment = xlCenter
End Sub

'==================================================================================================
'  气囊线子表排除；需求配置与 EBOM 匹配；物料级跨配置聚合
'==================================================================================================

Private Function CollectAirbagCodes(ByVal wb As Workbook) As Object
    Dim out As Object, ws As Worksheet, lastR As Long, lastC As Long, data As Variant
    Dim c As Long, r As Long, hdrCol As Long, ascCode As Integer, s As String, t As Variant, p As Long, ch As String, text As String
    Set out = CreateObject("Scripting.Dictionary")
    For Each ws In wb.Worksheets
        If TrimEx(ws.Name) = "气囊线" Then Exit For
    Next ws
    If ws Is Nothing Then
        Set CollectAirbagCodes = out
        Exit Function
    End If
    lastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    data = ws.Range(ws.Cells(ws.UsedRange.Row, ws.UsedRange.Column), ws.Cells(lastR, lastC)).Value2
    If Not IsArray(data) Then
        Set CollectAirbagCodes = out
        Exit Function
    End If
    For c = 1 To UBound(data, 2)
        If InStr(1, CleanText(data(1, c)), "总成号", vbTextCompare) > 0 Then
            hdrCol = c
            Exit For
        End If
    Next c
    For r = 1 To UBound(data, 1)
        For c = IIf(hdrCol > 0, hdrCol, 1) To IIf(hdrCol > 0, hdrCol, UBound(data, 2))
            text = ValueText(data(r, c))
            If Len(text) > 0 And InStr(1, text, "1ZC-", vbTextCompare) > 0 Then
                s = Replace(Replace(Replace(text, vbCrLf, FSEP), vbCr, FSEP), vbLf, FSEP)
                For Each t In Array(" ", vbTab, ChrW(12288), ",", "，", ";", "；", "、", "/", "\"): s = Replace(s, CStr(t), FSEP): Next t
                For Each t In Split(s, FSEP)
                    t = TrimEx(CStr(t))
                    p = InStr(1, CStr(t), "1ZC-", vbTextCompare)
                    If p > 0 Then
                        t = Mid$(CStr(t), p)
                        For p = 1 To Len(CStr(t))
                            ch = Mid$(CStr(t), p, 1)
                            ascCode = Asc(UCase$(ch))
                            If Not ((ascCode >= 48 And ascCode <= 57) Or (ascCode >= 65 And ascCode <= 90) Or ch = "-") Then
                                t = Left$(CStr(t), p - 1)
                                Exit For
                            End If
                        Next p
                        If Len(CStr(t)) > 4 Then out(UCase$(CStr(t))) = True
                    End If
                Next t
            End If
        Next c
    Next r
    Set CollectAirbagCodes = out
End Function

Private Sub MatchActiveConfigs(ByRef e As TEbom, ByRef nMiss As Long)
    Dim j As Long, k As Long, r As Long, key As String, found As Boolean, mk As String, target As String
    For j = 1 To mNCfg
        found = False
        target = StripSuffix(mCfgKey(j))
        If e.Fmt = "A" Then
            For k = 1 To e.CandN
                key = UCase$(CleanText(e.Data(1, e.CandCols(k))))
                If key = mCfgKey(j) Then
                    e.MatchCol(j) = e.CandCols(k)
                    found = True
                    Exit For
                End If
            Next k
            If Not found Then
                For k = 1 To e.CandN
                    If StripSuffix(UCase$(CleanText(e.Data(1, e.CandCols(k))))) = target Then
                        e.MatchCol(j) = e.CandCols(k)
                        found = True
                        Exit For
                    End If
                Next k
            End If
        Else
            For r = 2 To UBound(e.Data, 1)
                mk = UCase$(CleanText(e.Data(r, e.ModuleCol)))
                If mk = mCfgKey(j) Or StripSuffix(mk) = target Then
                    found = True
                    Exit For
                End If
            Next r
            If found Then e.MatchCol(j) = 1
        End If
        If Not found Then nMiss = nMiss + 1
    Next j
End Sub

Private Sub AggregateEbom(ByRef e As TEbom, ByVal exclusions As Object)
    Dim dictMat As Object, dictUse As Object, dictUnit As Object
    Dim rr As Long, j As Long, k As Long, kv As Variant, usedN As Long, idx As Long, col As Long
    Dim usedJ() As Long, usedF() As Double, factor As Double, qty As Double, isFallback As Boolean, totalVal As Double
    Dim eff As Double, weight As Double, rowMM As Double
    Dim nm As String, spn As String, code As String, unit As String, remark As String, matKey As String, key As String, moduleKey As String, target As String

    Set dictMat = CreateObject("Scripting.Dictionary")
    Set dictUse = CreateObject("Scripting.Dictionary")
    Set dictUnit = CreateObject("Scripting.Dictionary")
    mN = 0
    ReDim usedJ(1 To mNCfg)
    ReDim usedF(1 To mNCfg)

    For rr = 2 To UBound(e.Data, 1)
        usedN = 0
        If e.Fmt = "A" Then
            For j = 1 To mNCfg
                col = e.MatchCol(j)
                If col > 0 Then
                    factor = FactorOf(e.Data(rr, col))
                    If factor > 0# Then
                        usedN = usedN + 1
                        usedJ(usedN) = j
                        usedF(usedN) = factor
                    End If
                End If
            Next j
        Else
            moduleKey = UCase$(CleanText(e.Data(rr, e.ModuleCol)))
            If Len(moduleKey) > 0 Then
                For j = 1 To mNCfg
                    If e.MatchCol(j) > 0 Then
                        If moduleKey = mCfgKey(j) Then
                            usedN = 1
                            usedJ(1) = j
                            usedF(1) = 1#
                            Exit For
                        End If
                    End If
                Next j
                If usedN = 0 Then
                    target = StripSuffix(moduleKey)
                    For j = 1 To mNCfg
                        If e.MatchCol(j) > 0 Then
                            If StripSuffix(mCfgKey(j)) = target Then
                                usedN = 1
                                usedJ(1) = j
                                usedF(1) = 1#
                                Exit For
                            End If
                        End If
                    Next j
                End If
            End If
        End If

        If usedN > 0 Then
            isFallback = False
            totalVal = 0#
            If e.TotalCol > 0 Then totalVal = ParseNum(e.Data(rr, e.TotalCol))
            If totalVal > 0# Then
                qty = totalVal
            Else
                qty = ParseNum(e.Data(rr, e.DesignCol))
                isFallback = True
            End If

            If qty > 0# Then
                nm = CleanText(e.Data(rr, e.NameCol))
                spn = CleanText(e.Data(rr, e.SpnCol))
                code = CleanText(e.Data(rr, e.JettyCol))
                unit = LCase$(CleanText(e.Data(rr, e.UnitCol)))
                If Len(code) > 0 Then matKey = UCase$(code) Else matKey = Chr$(2) & UCase$(nm) & Chr$(2) & UCase$(spn)

                If Len(matKey) > 2 Then
                    If dictMat.Exists(matKey) Then
                        idx = CLng(dictMat(matKey))
                        If StrComp(unit, mUnit(idx), vbBinaryCompare) <> 0 Then mBadUnit(idx) = True
                        If InStr(1, " / " & mUnitText(idx) & " / ", " / " & unit & " / ", vbBinaryCompare) = 0 Then
                            mUnitText(idx) = mUnitText(idx) & " / " & unit
                        End If
                    Else
                        mN = mN + 1
                        If mN > 8000 Then Err.Raise vbObjectError + 2902, , "物料种类超过 8000，请分批处理。"
                        idx = mN
                        dictMat.Add matKey, idx
                        mName(idx) = nm
                        mSPN(idx) = spn
                        mCode(idx) = code
                        mUnit(idx) = unit
                        mUnitText(idx) = unit
                        mBadUnit(idx) = False
                        mNote(idx) = ""
                        mNoteHit(idx) = False
                        mRaw(idx) = 0#
                        mFallbackMM(idx) = 0#
                        mReason(idx) = ""
                        mNoteDetail(idx) = ""
                    End If

                    If e.NoteCol > 0 Then
                        remark = CleanText(e.Data(rr, e.NoteCol))
                        If Len(remark) > 0 Then
                            If InStr(1, "；" & mNote(idx) & "；", "；" & remark & "；", vbTextCompare) = 0 Then
                                mNote(idx) = mNote(idx) & IIf(Len(mNote(idx)) > 0, "；", "") & remark
                            End If
                            If Not mNoteHit(idx) Then
                                For Each kv In exclusions.Keys
                                    If InStr(1, remark, CStr(kv), vbTextCompare) > 0 Then
                                        mNoteHit(idx) = True
                                        Exit For
                                    End If
                                Next kv
                            End If
                        End If
                    End If

                    For k = 1 To usedN
                        j = usedJ(k)
                        eff = qty * usedF(k)
                        weight = eff * mCfgQty(j)
                        key = CStr(idx) & FSEP & CStr(j)
                        If dictUse.Exists(key) Then dictUse(key) = CDbl(dictUse(key)) + eff Else dictUse.Add key, eff
                        mRaw(idx) = mRaw(idx) + weight
                        If isFallback Then
                            If unit = "mm" Then
                                rowMM = weight
                                mFallbackMM(idx) = mFallbackMM(idx) + rowMM
                            ElseIf unit = "m" Then
                                rowMM = weight * 1000#
                                mFallbackMM(idx) = mFallbackMM(idx) + rowMM
                            End If
                        End If
                        key = CStr(idx) & FSEP & unit
                        If dictUnit.Exists(key) Then dictUnit(key) = CDbl(dictUnit(key)) + weight Else dictUnit.Add key, weight
                    Next k
                End If
            End If
        End If
    Next rr

    For idx = 1 To mN
        For j = 1 To mNCfg
            key = CStr(idx) & FSEP & CStr(j)
            If dictUse.Exists(key) Then mUseQty(idx, j) = CDbl(dictUse(key))
        Next j
        For Each kv In dictUnit.Keys
            If Left$(CStr(kv), Len(CStr(idx)) + 1) = CStr(idx) & FSEP Then
                mNoteDetail(idx) = mNoteDetail(idx) & IIf(Len(mNoteDetail(idx)) > 0, "；", "") & Mid$(CStr(kv), Len(CStr(idx)) + 2) & "：" & FmtNum(CDbl(dictUnit(kv)))
            End If
        Next kv
    Next idx
End Sub

'==================================================================================================
'  分类、三种定长模式、散装余量、mm/m 单位输出与排序
'==================================================================================================

Private Sub ClassifyMaterials(ByVal front As Object, ByVal rear As Object, ByVal forced As Object)
    Dim i As Long, key As String, pref As String
    For i = 1 To mN
        key = UCase$(mCode(i))
        pref = UCase$(ExtractPrefix(mCode(i)))
        If Len(mCode(i)) = 0 Then
            mMisc(i) = "待确认": mReason(i) = "捷翼码(生产)为空"
        ElseIf mBadUnit(i) Then
            mMisc(i) = "待确认": mReason(i) = "单位冲突：同一捷翼码在不同行使用了不同单位（" & mUnitText(i) & "）"
        ElseIf forced.Exists(key) Then
            mMisc(i) = "前段": mReason(i) = "强制归前段：" & CStr(forced(key))
        ElseIf mNoteHit(i) Then
            mMisc(i) = "前段": mReason(i) = "备注命中排除关键字（" & mNote(i) & "）"
        ElseIf front.Exists(pref) Then
            mMisc(i) = "前段": mReason(i) = "前段捷翼码前缀"
        ElseIf rear.Exists(pref) Then
            mMisc(i) = "后段": mReason(i) = "后段捷翼码前缀"
        Else
            mMisc(i) = "待确认": mReason(i) = "未识别捷翼码前缀“" & pref & "”"
        End If
    Next i
End Sub

Private Function LengthSuffix(ByVal code As String) As String
    Dim p As Long, s As String, i As Long, ch As Integer
    p = InStrRev(code, "-")
    If p <= 0 Or p = Len(code) Then Exit Function
    s = Mid$(code, p + 1)
    For i = 1 To Len(s)
        ch = Asc(Mid$(s, i, 1))
        If ch < 48 Or ch > 57 Then Exit Function
    Next i
    LengthSuffix = s
End Function

Private Function IsTapeMaterial(ByVal i As Long, ByVal tapeRules As Object) As Boolean
    Dim pref As String, k As Variant
    pref = UCase$(ExtractPrefix(mCode(i)))
    If Len(pref) > 0 And tapeRules.Exists(pref) Then
        IsTapeMaterial = True
        Exit Function
    End If
    For Each k In tapeRules.Keys
        If Len(CStr(k)) > 0 Then
            If InStr(1, mName(i), CStr(k), vbTextCompare) > 0 Then
                IsTapeMaterial = True
                Exit Function
            End If
        End If
    Next k
End Function

Private Function IsFixedLength(ByVal i As Long) As Boolean
    Dim code As String, pref As String
    code = UCase$(mCode(i))
    pref = UCase$(ExtractPrefix(code))
    If mUnit(i) <> "p" Or Len(LengthSuffix(code)) = 0 Then Exit Function
    IsFixedLength = (pref = "1CT" Or pref = "1FT" Or pref = "1GT" Or pref = "1PT" Or pref = "1TP")
End Function

Private Sub AppendOut(ByVal nm As String, ByVal spn As String, ByVal code As String, ByVal rawUnit As String, ByVal finalUnit As String, ByVal grouped As Boolean)
    gON = gON + 1
    If gON > 8000 Then Err.Raise vbObjectError + 2901, , "物料种类超过 8000，请分批处理。"
    oName(gON) = nm
    oSPN(gON) = spn
    oCode(gON) = code
    oRawUnit(gON) = rawUnit
    oFinalUnit(gON) = finalUnit
    oGrouped(gON) = grouped
    oRawTotal(gON) = 0#
    oFinalQty(gON) = 0#
    oNote(gON) = ""
End Sub

Private Sub BuildRearOutputs(ByVal lenUnit As String, ByVal mode As String, ByVal stepVal As Double, ByVal pct As Double, ByVal tapeRules As Object)
    Dim i As Long, j As Long, oi As Long, gkey As String, lenStr As String
    Dim raw As Double, rawMM As Double, adjMM As Double, finalVal As Double, rawUnit As String, note As String
    Dim dictOut As Object, dictUse As Object, key As String, factorLen As Double

    Set dictOut = CreateObject("Scripting.Dictionary")
    Set dictUse = CreateObject("Scripting.Dictionary")
    gON = 0

    For i = 1 To mN
        If mMisc(i) = "后段" Then
            If IsFixedLength(i) And mode <> MODE_CODE Then
                gkey = UCase$(mName(i)) & FSEP & UCase$(mSPN(i))
                lenStr = LengthSuffix(mCode(i))
                If dictOut.Exists(gkey) Then
                    oi = CLng(dictOut(gkey))
                    If Right$(oNote(oi), 1) <> "：" Then oNote(oi) = oNote(oi) & "、"
                    If mode = MODE_LEN Then
                        oNote(oi) = oNote(oi) & mCode(i) & "(" & lenStr & "mm)"
                    Else
                        oNote(oi) = oNote(oi) & mCode(i)
                    End If
                Else
                    If mode = MODE_PIECE Then
                        Call AppendOut(mName(i), mSPN(i), mCode(i), "p", "p", True)
                        oNote(gON) = "按厂家号合并件数；组成：" & mCode(i)
                    Else
                        Call AppendOut(mName(i), mSPN(i), mCode(i), lenUnit, lenUnit, True)
                        oNote(gON) = "按长度尾数折算汇总；组成：" & mCode(i) & "(" & lenStr & "mm)"
                    End If
                    oi = gON
                    dictOut.Add gkey, oi
                End If

                factorLen = 1#
                If mode = MODE_LEN Then
                    factorLen = IIf(lenUnit = "mm", CDbl(lenStr), CDbl(lenStr) / 1000#)
                End If
                For j = 1 To mNCfg
                    raw = mUseQty(i, j) * factorLen
                    key = CStr(oi) & FSEP & CStr(j)
                    If dictUse.Exists(key) Then dictUse(key) = CDbl(dictUse(key)) + raw Else dictUse.Add key, raw
                Next j
                oRawTotal(oi) = oRawTotal(oi) + mRaw(i) * factorLen
            Else
                rawUnit = mUnit(i)
                raw = mRaw(i)
                note = ""
                If (rawUnit = "mm" Or rawUnit = "m") And IsTapeMaterial(i, tapeRules) Then
                    rawMM = IIf(rawUnit = "mm", raw, raw * 1000#)
                    adjMM = rawMM
                    If pct > 0# And mFallbackMM(i) > 0# Then adjMM = rawMM + mFallbackMM(i) * pct / 100#

                    If lenUnit = "mm" Then
                        finalVal = CeilStep(adjMM, stepVal)
                        Call AppendOut(mName(i), mSPN(i), mCode(i), rawUnit, "mm", False)
                        note = "胶带保持mm：原始汇总 " & FmtNum(rawMM) & " mm"
                        If mFallbackMM(i) > 0# And pct > 0# Then
                            note = note & "（其中图纸回退 " & FmtNum(mFallbackMM(i)) & " mm 加 " & FmtNum(pct) & "% 余量）"
                        ElseIf pct > 0# Then
                            note = note & "（来自EBOM总用量，不重复加余量）"
                        End If
                        note = note & " → 步长 " & FmtNum(stepVal) & " mm 向上取整 " & FmtNum(finalVal) & " mm"
                    Else
                        finalVal = CeilStep(adjMM / 1000#, stepVal)
                        Call AppendOut(mName(i), mSPN(i), mCode(i), rawUnit, "m", False)
                        note = "胶带换算为m：原始汇总 " & FmtNum(rawMM) & " mm"
                        If mFallbackMM(i) > 0# And pct > 0# Then
                            note = note & "（其中图纸回退 " & FmtNum(mFallbackMM(i)) & " mm 加 " & FmtNum(pct) & "% 余量）"
                        End If
                        note = note & "；折合 " & FmtNum(adjMM / 1000#) & " m → 步长 " & FmtNum(stepVal) & " m 向上取整 " & FmtNum(finalVal) & " m"
                    End If
                ElseIf rawUnit = "p" Then
                    finalVal = CleanFloat(raw)
                    Call AppendOut(mName(i), mSPN(i), mCode(i), "p", "p", False)
                    note = "完全 1:1（P/p 统一为 p），按件直接领料 " & FmtNum(finalVal) & " p"
                Else
                    finalVal = CleanFloat(raw)
                    Call AppendOut(mName(i), mSPN(i), mCode(i), rawUnit, rawUnit, False)
                    note = "完全 1:1（非胶带，单位“" & rawUnit & "”），不加余量不取整，直接领料 " & FmtNum(finalVal) & " " & rawUnit
                End If
                oi = gON
                oRawTotal(oi) = CleanFloat(raw)
                oFinalQty(oi) = finalVal
                oNote(oi) = note
                For j = 1 To mNCfg
                    dictUse.Add CStr(oi) & FSEP & CStr(j), mUseQty(i, j)
                Next j
            End If
        End If
    Next i

    For oi = 1 To gON
        If oGrouped(oi) Then
            oRawTotal(oi) = CleanFloat(oRawTotal(oi))
            If oFinalUnit(oi) = "p" Then
                oFinalQty(oi) = oRawTotal(oi)
                oNote(oi) = oNote(oi) & "；件数合计 " & FmtNum(oFinalQty(oi)) & " p"
            Else
                oFinalQty(oi) = CeilStep(oRawTotal(oi), stepVal)
                oNote(oi) = oNote(oi) & "；合计 " & FmtNum(oRawTotal(oi)) & " " & oFinalUnit(oi) & " → 步长 " & FmtNum(stepVal) & " 取整 " & FmtNum(oFinalQty(oi)) & " " & oFinalUnit(oi)
            End If
        End If
        For j = 1 To mNCfg
            key = CStr(oi) & FSEP & CStr(j)
            If dictUse.Exists(key) Then mOutUse(oi, j) = CDbl(dictUse(key))
        Next j
    Next oi
End Sub

Private Sub SortIds(ByRef ids() As Long, ByVal n As Long, ByVal outputRows As Boolean)
    Dim i As Long, j As Long, cur As Long, cmp As Long
    For i = 2 To n
        cur = ids(i)
        j = i - 1
        Do While j >= 1
            If outputRows Then
                cmp = StrComp(oName(cur) & Chr$(1) & oCode(cur), oName(ids(j)) & Chr$(1) & oCode(ids(j)), vbTextCompare)
            Else
                cmp = StrComp(mName(cur) & Chr$(1) & mCode(cur), mName(ids(j)) & Chr$(1) & mCode(ids(j)), vbTextCompare)
            End If
            If cmp >= 0 Then Exit Do
            ids(j + 1) = ids(j)
            j = j - 1
        Loop
        ids(j + 1) = cur
    Next i
End Sub

'==================================================================================================
'  输出辅助工作表与打印模板“领料单”
'==================================================================================================

Private Function ResetSheet(ByVal wb As Workbook, ByVal nm As String, ByVal tabRgb As Long) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(nm)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
    End If
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    On Error Resume Next
    ws.Tab.Color = tabRgb
    On Error GoTo 0
    Set ResetSheet = ws
End Function

Private Sub StyleTable(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long, ByVal hdrColor As Long)
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Name = "微软雅黑"
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = hdrColor
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .RowHeight = 30
    End With
    If lastRow >= 2 Then
        With ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol))
            .Font.Name = "微软雅黑"
            .Font.Size = 10
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(203, 213, 225)
            .Borders.Weight = xlThin
        End With
        On Error Resume Next
        ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).AutoFilter
        On Error GoTo 0
    End If
End Sub

Private Sub SetWidths(ByVal ws As Worksheet, ParamArray widths() As Variant)
    Dim i As Long
    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next i
End Sub

Private Sub WriteAudit(ByVal wb As Workbook)
    Dim ws As Worksheet, ids() As Long, i As Long, j As Long, k As Long, r As Long, cTot As Long, ncol As Long
    Dim arr() As Variant, widths() As Variant

    Set ws = ResetSheet(wb, SH_AUD, RGB(71, 85, 105))
    ReDim ids(1 To IIf(gON > 0, gON, 1))
    For i = 1 To gON: ids(i) = i: Next i
    If gON > 1 Then SortIds ids, gON, True

    cTot = 7 + mNCfg * 2
    ncol = cTot + 3
    ReDim arr(1 To gON + 1, 1 To ncol)
    arr(1, 1) = "序号": arr(1, 2) = "材料名称": arr(1, 3) = "厂家号": arr(1, 4) = "捷翼码": arr(1, 5) = "原始单位": arr(1, 6) = "分类"
    For j = 1 To mNCfg
        arr(1, 7 + (j - 1) * 2) = mCfgDisp(j) & " 单车用量"
        arr(1, 8 + (j - 1) * 2) = mCfgDisp(j) & " 需求量小计"
    Next j
    arr(1, cTot) = "总计"
    arr(1, cTot + 1) = "领料单位"
    arr(1, cTot + 2) = "领料数量"
    arr(1, cTot + 3) = "计算说明（仅列本次活动配置）"

    For k = 1 To gON
        r = k + 1
        i = ids(k)
        arr(r, 1) = k
        arr(r, 2) = oName(i)
        arr(r, 3) = oSPN(i)
        arr(r, 4) = oCode(i)
        arr(r, 5) = oRawUnit(i)
        arr(r, 6) = "后段"
        For j = 1 To mNCfg
            If mOutUse(i, j) <> 0# Then
                arr(r, 7 + (j - 1) * 2) = CleanFloat(mOutUse(i, j))
                arr(r, 8 + (j - 1) * 2) = CleanFloat(mOutUse(i, j) * mCfgQty(j))
            End If
        Next j
        arr(r, cTot) = oRawTotal(i)
        arr(r, cTot + 1) = oFinalUnit(i)
        arr(r, cTot + 2) = oFinalQty(i)
        arr(r, cTot + 3) = oNote(i)
    Next k

    ws.Range(ws.Cells(1, 3), ws.Cells(gON + 1, 4)).NumberFormat = "@"
    ws.Range(ws.Cells(1, 1), ws.Cells(gON + 1, ncol)).Value = arr
    StyleTable ws, gON + 1, ncol, RGB(31, 45, 61)

    If gON > 0 Then
        ws.Range(ws.Cells(2, 1), ws.Cells(gON + 1, 1)).NumberFormat = "0"
        ws.Range(ws.Cells(2, 7), ws.Cells(gON + 1, cTot + 2)).NumberFormat = "#,##0.######"
        ws.Range(ws.Cells(2, 5), ws.Cells(gON + 1, 6)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(2, cTot), ws.Cells(gON + 1, cTot + 2)).Font.Bold = True
        ws.Range(ws.Cells(2, cTot + 1), ws.Cells(gON + 1, cTot + 2)).Interior.Color = RGB(238, 242, 246)
        ws.Range(ws.Cells(2, cTot + 3), ws.Cells(gON + 1, cTot + 3)).WrapText = True
    End If

    ReDim widths(0 To ncol - 1)
    widths(0) = 6: widths(1) = 14: widths(2) = 20: widths(3) = 22: widths(4) = 9: widths(5) = 8
    For j = 1 To mNCfg
        widths(6 + (j - 1) * 2) = 15
        widths(7 + (j - 1) * 2) = 16
    Next j
    widths(cTot - 1) = 14: widths(cTot) = 10: widths(cTot + 1) = 14: widths(cTot + 2) = 68
    For j = 0 To ncol - 1: ws.Columns(j + 1).ColumnWidth = widths(j): Next j

    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("G2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub WriteFrontSummary(ByVal wb As Workbook)
    Dim ws As Worksheet, ids() As Long, n As Long, i As Long, j As Long, r As Long, raw As Double, arr() As Variant
    Set ws = ResetSheet(wb, SH_FRONT, RGB(60, 78, 98))
    ReDim ids(1 To IIf(mN > 0, mN, 1))
    For i = 1 To mN
        If mMisc(i) = "前段" Then
            n = n + 1
            ids(n) = i
        End If
    Next i
    If n > 1 Then SortIds ids, n, False

    ReDim arr(1 To n + 1, 1 To 9)
    arr(1, 1) = "序号": arr(1, 2) = "材料名称": arr(1, 3) = "厂家号": arr(1, 4) = "捷翼码"
    arr(1, 5) = "原始单位": arr(1, 6) = "需求数量（原始单位）": arr(1, 7) = "折合米数(m)": arr(1, 8) = "前段归类依据": arr(1, 9) = "备注 / 说明"

    For j = 1 To n
        i = ids(j)
        r = j + 1
        raw = CleanFloat(mRaw(i))
        arr(r, 1) = j
        arr(r, 2) = mName(i)
        arr(r, 3) = mSPN(i)
        arr(r, 4) = mCode(i)
        arr(r, 5) = mUnit(i)
        arr(r, 6) = raw
        If mUnit(i) = "mm" Then arr(r, 7) = Int(raw / 10# + 0.5000000001) / 100#
        arr(r, 8) = mReason(i)
        arr(r, 9) = mNote(i)
    Next j

    ws.Range("C1:D" & n + 1).NumberFormat = "@"
    ws.Range("A1:I" & n + 1).Value = arr
    StyleTable ws, n + 1, 9, RGB(60, 78, 98)
    If n > 0 Then
        ws.Range("A2:A" & n + 1).NumberFormat = "0"
        ws.Range("F2:F" & n + 1).NumberFormat = "#,##0.##"
        ws.Range("G2:G" & n + 1).NumberFormat = "0.00"
        ws.Range("E2:E" & n + 1).HorizontalAlignment = xlCenter
        ws.Range("G2:G" & n + 1).Interior.Color = RGB(238, 242, 246)
        ws.Range("G2:G" & n + 1).Font.Bold = True
        ws.Range("I2:I" & n + 1).WrapText = True
    End If
    SetWidths ws, 6, 14, 24, 24, 9, 20, 14, 40, 30
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub WritePending(ByVal wb As Workbook)
    Dim ws As Worksheet, ids() As Long, n As Long, i As Long, j As Long, r As Long, arr() As Variant
    For i = 1 To mN
        If mMisc(i) = "待确认" Then
            n = n + 1
            ReDim Preserve ids(1 To n)
            ids(n) = i
        End If
    Next i
    If n = 0 Then
        On Error Resume Next
        Set ws = wb.Worksheets(SH_PEND)
        If Not ws Is Nothing Then
            Application.DisplayAlerts = False
            ws.Delete
        End If
        On Error GoTo 0
        Exit Sub
    End If

    If n > 1 Then SortIds ids, n, False
    Set ws = ResetSheet(wb, SH_PEND, RGB(120, 53, 15))
    ReDim arr(1 To n + 1, 1 To 8)
    arr(1, 1) = "序号": arr(1, 2) = "材料名称": arr(1, 3) = "厂家号": arr(1, 4) = "捷翼码"
    arr(1, 5) = "单位": arr(1, 6) = "备注": arr(1, 7) = "待确认原因": arr(1, 8) = "需求汇总（原始单位）"

    For j = 1 To n
        i = ids(j)
        r = j + 1
        arr(r, 1) = j
        arr(r, 2) = mName(i)
        arr(r, 3) = mSPN(i)
        arr(r, 4) = mCode(i)
        arr(r, 5) = mUnitText(i)
        arr(r, 6) = mNote(i)
        arr(r, 7) = mReason(i)
        If mBadUnit(i) Then arr(r, 8) = mNoteDetail(i) Else arr(r, 8) = CleanFloat(mRaw(i))
    Next j

    ws.Range("C1:D" & n + 1).NumberFormat = "@"
    ws.Range("H1:H" & n + 1).NumberFormat = "@"
    ws.Range("A1:H" & n + 1).Value = arr
    StyleTable ws, n + 1, 8, RGB(120, 53, 15)
    ws.Range("A2:H" & n + 1).WrapText = True
    ws.Range("F2:H" & n + 1).Interior.Color = RGB(250, 249, 245)
    For j = 1 To n
        If Not mBadUnit(ids(j)) Then ws.Cells(j + 1, 8).NumberFormat = "#,##0.######"
    Next j
    SetWidths ws, 6, 14, 22, 22, 11, 26, 48, 28
End Sub

Private Function FindTemplateFooterRow(ByVal ws As Worksheet) As Long
    Dim scanLast As Long, r As Long, fText As String
    scanLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 12 To scanLast
        fText = CleanText(ws.Cells(r, 1).Value)
        If InStr(1, fText, "Applicant", vbTextCompare) > 0 Or InStr(1, fText, "申领人", vbTextCompare) > 0 Then
            FindTemplateFooterRow = r
            Exit Function
        End If
    Next r
End Function

Private Function WriteTemplate(ByVal wb As Workbook, ByVal nRear As Long, ByVal projectName As String, ByVal demandDate As String, ByVal receiver As String) As Worksheet
    Dim ws As Worksheet, footerRow As Long, oldRows As Long, delta As Long
    Dim lastData As Long, lastFooter As Long, k As Long, i As Long, outArr() As Variant, ids() As Long, fText As String

    On Error Resume Next
    Set ws = wb.Worksheets(SH_TPL)
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise vbObjectError + 3000, , "找不到打印模板工作表“" & SH_TPL & "”。"

    footerRow = FindTemplateFooterRow(ws)
    If footerRow <= 12 Then Err.Raise vbObjectError + 3001, , "模板“" & SH_TPL & "”中找不到 Applicant/申领人 签字栏，或结构异常。"

    oldRows = footerRow - 12
    delta = nRear - oldRows
    If delta > 0 Then
        ws.Rows(footerRow & ":" & (footerRow + delta - 1)).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    ElseIf delta < 0 Then
        ws.Rows((12 + nRear) & ":" & (footerRow - 1)).Delete Shift:=xlUp
    End If

    lastData = 12 + nRear - 1
    lastFooter = 12 + nRear + 3
    ws.Range("A12:K12").Copy
    ws.Range("A12:K" & lastData).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    ws.Range("D7").Formula = "=IF(" & SH_CON & "!H7="""",""""," & SH_CON & "!H7)"
    ws.Range("C12:D" & lastData).NumberFormat = "@"
    ws.Range("G12:G" & lastData).NumberFormat = "@"
    ws.Range("K12:K" & lastData).NumberFormat = "@"
    ws.Range("A12:K" & lastData).WrapText = True

    ReDim outArr(1 To nRear, 1 To 11)
    ReDim ids(1 To nRear)
    For k = 1 To nRear: ids(k) = k: Next k
    If nRear > 1 Then SortIds ids, nRear, True

    For k = 1 To nRear
        i = ids(k)
        outArr(k, 1) = k
        outArr(k, 2) = oName(i)
        outArr(k, 3) = oSPN(i)
        outArr(k, 4) = oCode(i)
        outArr(k, 5) = oFinalQty(i)
        outArr(k, 6) = oFinalUnit(i)
        outArr(k, 7) = demandDate
        outArr(k, 11) = receiver
    Next k

    ws.Range("A12:K" & lastData).Value = outArr
    ws.Rows("12:" & lastData).AutoFit
    For k = 12 To lastData
        If ws.Rows(k).RowHeight < 18 Then ws.Rows(k).RowHeight = 18
    Next k

    If Len(CleanText(projectName)) > 0 Then
        ws.PageSetup.CenterHeader = "物料所在项目：" & CleanText(projectName)
    Else
        ws.PageSetup.CenterHeader = ""
    End If
    ws.PageSetup.PrintTitleRows = "$7:$11"
    ws.PageSetup.PrintArea = "A1:K" & lastFooter
    ws.PageSetup.FitToPagesWide = 1
    ws.PageSetup.FitToPagesTall = False

    fText = CleanText(ws.Cells(lastFooter - 3, 1).Value)
    If InStr(1, fText, "Applicant", vbTextCompare) = 0 And InStr(1, fText, "申领人", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 3002, , "模板行调整后签字栏位置校验失败。"
    End If
    Set WriteTemplate = ws
End Function

Private Sub CleanBrokenNames(ByVal wb As Workbook)
    Dim i As Long
    On Error Resume Next
    For i = wb.Names.Count To 1 Step -1
        If InStr(1, wb.Names(i).RefersTo, "#REF!", vbTextCompare) > 0 Then wb.Names(i).Delete
    Next i
    On Error GoTo 0
End Sub

'==================================================================================================
'  基础工具函数
'==================================================================================================

Private Sub AllocRun()
    ReDim mCfgQty(1 To 256): ReDim mCfgDisp(1 To 256): ReDim mCfgKey(1 To 256)
    ReDim mName(1 To 8000): ReDim mSPN(1 To 8000): ReDim mCode(1 To 8000): ReDim mUnit(1 To 8000): ReDim mUnitText(1 To 8000)
    ReDim mNote(1 To 8000): ReDim mMisc(1 To 8000): ReDim mReason(1 To 8000): ReDim mNoteDetail(1 To 8000)
    ReDim mBadUnit(1 To 8000): ReDim mNoteHit(1 To 8000): ReDim mRaw(1 To 8000): ReDim mFallbackMM(1 To 8000): ReDim mUseQty(1 To 8000, 1 To 256)
    ReDim oName(1 To 8000): ReDim oSPN(1 To 8000): ReDim oCode(1 To 8000): ReDim oRawUnit(1 To 8000): ReDim oFinalUnit(1 To 8000): ReDim oNote(1 To 8000)
    ReDim oFinalQty(1 To 8000): ReDim oRawTotal(1 To 8000): ReDim oGrouped(1 To 8000): ReDim mOutUse(1 To 8000, 1 To 256)
End Sub

Private Function IsPasteSource(ByVal ws As Worksheet) As Boolean
    IsPasteSource = (InStr(1, CleanText(ws.Range("F3").Value), SH_PASTE, vbTextCompare) > 0)
End Function

Private Function StoredPath(ByVal ws As Worksheet) As String
    Dim s As String, p As Long
    If IsPasteSource(ws) Then Exit Function
    s = CleanText(ws.Range("F3").Value)
    p = InStr(s, "：")
    If p > 0 Then StoredPath = TrimEx(Mid$(s, p + 1))
End Function

Private Function StoredSheetName(ByVal ws As Worksheet) As String
    Dim s As String, p1 As Long, p2 As Long, nm As String
    If IsPasteSource(ws) Then Exit Function
    s = CleanText(ws.Range("F4").Value)
    p1 = InStr(1, s, "来源：", vbTextCompare)
    If p1 = 0 Then Exit Function
    p1 = p1 + 3
    p2 = InStr(p1, s, "；", vbTextCompare)
    If p2 > p1 Then nm = TrimEx(Mid$(s, p1, p2 - p1)) Else nm = TrimEx(Mid$(s, p1))
    If Len(nm) > 0 And StrComp(nm, SH_PASTE, vbTextCompare) <> 0 Then StoredSheetName = nm
End Function

Private Sub ProtectConsole(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Protect DrawingObjects:=False, Contents:=True, Scenarios:=False
End Sub

Private Function ValueText(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbString
            ValueText = CStr(v)
        Case vbBoolean
            ValueText = IIf(v, "TRUE", "FALSE")
        Case vbDate
            ValueText = Format$(v, "yyyymmdd")
        Case Else
            If IsNumeric(v) Then
                If CDbl(v) = Fix(CDbl(v)) Then ValueText = Format$(CDbl(v), "0") Else ValueText = CStr(v)
            Else
                ValueText = CStr(v)
            End If
    End Select
End Function

Private Function CleanText(ByVal v As Variant) As String
    CleanText = TrimEx(ValueText(v))
End Function

Private Function TrimEx(ByVal s As String) As String
    Dim st As Long, en As Long
    st = 1
    en = Len(s)
    Do While st <= en
        If Not IsSpace(Mid$(s, st, 1)) Then Exit Do
        st = st + 1
    Loop
    Do While en >= st
        If Not IsSpace(Mid$(s, en, 1)) Then Exit Do
        en = en - 1
    Loop
    If en >= st Then TrimEx = Mid$(s, st, en - st + 1)
End Function

Private Function IsSpace(ByVal ch As String) As Boolean
    Select Case AscW(ch)
        Case 32, 9, 10, 13, 160, 12288
            IsSpace = True
    End Select
End Function

Private Function NormHeader(ByVal v As Variant) As String
    Dim s As String, o As String, i As Long
    s = CleanText(v)
    For i = 1 To Len(s)
        If Not IsSpace(Mid$(s, i, 1)) Then o = o & Mid$(s, i, 1)
    Next i
    NormHeader = UCase$(o)
End Function

Private Function ParseNum(ByVal v As Variant) As Double
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Or VarType(v) = vbBoolean Then Exit Function
    If IsNumeric(v) Then
        ParseNum = CDbl(v)
        Exit Function
    End If
    s = Replace(Replace(TrimEx(CStr(v)), ",", ""), "，", "")
    If IsNumeric(s) Then ParseNum = CDbl(s)
End Function

Private Function ExtractPrefix(ByVal code As String) As String
    Dim s As String, p As Long
    s = TrimEx(code)
    p = InStr(1, s, "-", vbBinaryCompare)
    If p = 0 Then p = InStr(1, s, "－", vbBinaryCompare)
    If p > 1 Then
        ExtractPrefix = Left$(s, p - 1)
    ElseIf p = 0 Then
        ExtractPrefix = s
    End If
End Function

Private Function StripSuffix(ByVal s As String) As String
    Dim t As String, p As Long, u As String, i As Long, ok As Boolean
    t = UCase$(TrimEx(s))
    Do
        p = InStrRev(t, "-")
        If p <= 1 Then Exit Do
        u = Mid$(t, p + 1)
        If Len(u) < 1 Or Len(u) > 2 Then Exit Do
        ok = True
        For i = 1 To Len(u)
            If Not (Mid$(u, i, 1) Like "[0-9]") Then
                ok = False
                Exit For
            End If
        Next i
        If Not ok Then Exit Do
        t = Left$(t, p - 1)
    Loop
    StripSuffix = t
End Function

Private Function CleanFloat(ByVal v As Double) As Double
    If Abs(v) < 0.000000000000001 Then CleanFloat = 0# Else CleanFloat = Round(v, 9)
End Function

Private Function CeilStep(ByVal rawVal As Double, ByVal stepVal As Double) As Double
    Dim q As Double, n As Double
    If rawVal <= 0# Then Exit Function
    If stepVal <= 0# Then stepVal = 1#
    q = rawVal / stepVal
    n = Int(q)
    If q - n > 0.000000001 Then n = n + 1
    If n = 0 And rawVal > 0# Then n = 1
    CeilStep = CleanFloat(n * stepVal)
End Function

Private Function FmtNum(ByVal v As Double) As String
    Dim s As String
    s = Format$(v, "0.##########")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    FmtNum = s
End Function
