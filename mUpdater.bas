Attribute VB_Name = "mUpdater"
Option Explicit

' EBOM生成领料单 表格宏 · 在线版本检测与安全旁路更新（mUpdater）
' 仅在手动点击操作台「检查更新」按钮或运行 CheckForUpdate 时联网，绝不在打开文件时自动联网。
' 安全策略：
'   1) 检查源优先级：Gitee raw 清单（国内首选） -> GitHub raw 清单（兜底）；不依赖个人站点；
'   2) 旁路下载策略：Windows 无法原地覆盖当前打开的 .xlsm，故下载到同目录（只读时弹窗选目录），
'      校验文件字节数 >= min_bytes 且首 2 字节为 OOXML/ZIP 魔数 "PK" (&H50 &H4B)，防 HTML 登录/404 页伪装；
'   3) 下载失败（限流/防火墙/校验不通过）时自动删除残片并用浏览器打开 Gitee/GitHub Release 页面；
'   4) 全程不访问 VBProject，不调用 WScript.Shell，兼容 WPS 与 Excel。

Private Const UPD_MANIFEST_GITEE As String = "https://gitee.com/yangchenzhao1/harness-ebom-requisition/raw/main/latest.json"
Private Const UPD_MANIFEST_GITHUB As String = "https://raw.githubusercontent.com/a850395344/harness-ebom-requisition/main/latest.json"
Private Const UPD_RELEASE_GITEE As String = "https://gitee.com/yangchenzhao1/harness-ebom-requisition/releases"
Private Const UPD_RELEASE_GITHUB As String = "https://github.com/a850395344/harness-ebom-requisition/releases"
Private Const UPD_DEFAULT_MIN_BYTES As Long = 100000
Private Const UPD_FILE_PREFIX As String = "EBOM生成领料单_v"

' 获取当前内置表格宏版本号（来自 CFG_MACRO_VERSION）。
Public Function UPD_CurrentVersion() As String
    UPD_CurrentVersion = CFG_MACRO_VERSION
End Function

' 按点分十进制逐段比较版本号（如 3.0.10 > 3.0.9 > 3.0.3）：返回 1 / 0 / -1。
Public Function UPD_CompareVersions(ByVal verA As String, ByVal verB As String) As Long
    Dim a As String, b As String, pa As Variant, pb As Variant
    Dim n As Long, i As Long, va As Long, vb As Long
    a = UCase$(UPD_Trim(verA))
    b = UCase$(UPD_Trim(verB))
    If Left$(a, 1) = "V" Then a = Mid$(a, 2)
    If Left$(b, 1) = "V" Then b = Mid$(b, 2)
    If Len(a) = 0 Then a = "0"
    If Len(b) = 0 Then b = "0"
    pa = Split(a, ".")
    pb = Split(b, ".")
    n = UBound(pa)
    If UBound(pb) > n Then n = UBound(pb)
    For i = 0 To n
        va = 0
        vb = 0
        If i <= UBound(pa) Then va = UPD_LeadingInt(CStr(pa(i)))
        If i <= UBound(pb) Then vb = UPD_LeadingInt(CStr(pb(i)))
        If va > vb Then
            UPD_CompareVersions = 1
            Exit Function
        ElseIf va < vb Then
            UPD_CompareVersions = -1
            Exit Function
        End If
    Next i
    UPD_CompareVersions = 0
End Function

Private Function UPD_Trim(ByVal s As String) As String
    Dim st As Long, en As Long, ch As Long
    st = 1
    en = Len(s)
    Do While st <= en
        ch = AscW(Mid$(s, st, 1))
        If ch = 32 Or ch = 9 Or ch = 10 Or ch = 13 Or ch = 160 Or ch = 12288 Then
            st = st + 1
        Else
            Exit Do
        End If
    Loop
    Do While en >= st
        ch = AscW(Mid$(s, en, 1))
        If ch = 32 Or ch = 9 Or ch = 10 Or ch = 13 Or ch = 160 Or ch = 12288 Then
            en = en - 1
        Else
            Exit Do
        End If
    Loop
    If st <= en Then UPD_Trim = Mid$(s, st, en - st + 1)
End Function

Private Function UPD_LeadingInt(ByVal seg As String) As Long
    Dim s As String, i As Long, ch As Integer, buf As String
    s = UPD_Trim(seg)
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch >= 48 And ch <= 57 Then
            buf = buf & Mid$(s, i, 1)
        Else
            Exit For
        End If
    Next i
    If Len(buf) > 0 Then
        Dim dvSeg As Double
        dvSeg = Val(buf)
        If dvSeg >= 0# And dvSeg <= 2147483647# Then
            UPD_LeadingInt = CLng(dvSeg)
        ElseIf dvSeg > 2147483647# Then
            UPD_LeadingInt = 2147483647&
        End If
    End If
End Function

' 创建 HTTP 请求对象（优先 WinHttp，兼容回退 MSXML2.ServerXMLHTTP.6.0）。
Private Function UPD_CreateHttp(ByRef isWinHttp As Boolean) As Object
    Dim obj As Object
    isWinHttp = False
    On Error Resume Next
    Set obj = CreateObject("WinHttp.WinHttpRequest.5.1")
    If Not obj Is Nothing Then
        isWinHttp = True
        Set UPD_CreateHttp = obj
        Exit Function
    End If
    Err.Clear
    Set obj = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    On Error GoTo 0
    Set UPD_CreateHttp = obj
End Function

' 发起同步 GET 请求（带短超时），成功返回 True 并输出 status 与对象引用。
Private Function UPD_HttpGet(ByVal url As String, ByRef httpObj As Object, ByRef statusCode As Long, ByRef errText As String, Optional ByVal recvTimeoutMs As Long = 15000&) As Boolean
    Dim isWinHttp As Boolean
    statusCode = 0
    errText = ""
    Set httpObj = UPD_CreateHttp(isWinHttp)
    If httpObj Is Nothing Then
        errText = "系统不支持 HTTP 组件（WinHttp / MSXML2）"
        Exit Function
    End If
    On Error GoTo ReqFail
    httpObj.setTimeouts 4000&, 4000&, 6000&, recvTimeoutMs
    httpObj.Open "GET", url, False
    httpObj.setRequestHeader "User-Agent", "ebom-requisition-updater/1.0"
    httpObj.setRequestHeader "Cache-Control", "no-cache"
    httpObj.Send
    statusCode = CLng(httpObj.Status)
    If statusCode = 200 Then
        UPD_HttpGet = True
    Else
        errText = "HTTP " & CStr(statusCode)
    End If
    Exit Function
ReqFail:
    errText = Err.Description
    If Len(errText) = 0 Then errText = "网络请求异常"
End Function

' 将 HTTP 响应字节按 UTF-8 解码为文本（避免中文乱码）。
Private Function UPD_ResponseTextUtf8(ByVal httpObj As Object) As String
    Dim stm As Object
    On Error GoTo FallbackText
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write httpObj.ResponseBody
    stm.Position = 0
    stm.Type = 2
    stm.Charset = "utf-8"
    UPD_ResponseTextUtf8 = stm.ReadText
    stm.Close
    Exit Function
FallbackText:
    On Error Resume Next
    UPD_ResponseTextUtf8 = CStr(httpObj.ResponseText)
    Err.Clear
    On Error GoTo 0
End Function

' 极简 JSON 字符串字段读取（处理 \" / \\ / \/ / \n / \r / \t / \uXXXX 转义）。
Public Function UPD_JsonStr(ByVal jsonText As String, ByVal keyName As String) As String
    Dim needle As String, pos As Long, colon As Long, p As Long, n As Long
    Dim ch As String, nxt As String, hexCode As String, out As String
    needle = """" & keyName & """"
    pos = InStr(1, jsonText, needle, vbBinaryCompare)
    If pos = 0 Then Exit Function
    colon = InStr(pos + Len(needle), jsonText, ":", vbBinaryCompare)
    If colon = 0 Then Exit Function
    p = colon + 1
    n = Len(jsonText)
    Do While p <= n
        ch = Mid$(jsonText, p, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then Exit Do
        p = p + 1
    Loop
    If p > n Then Exit Function
    If Mid$(jsonText, p, 1) <> """" Then Exit Function
    p = p + 1
    Do While p <= n
        ch = Mid$(jsonText, p, 1)
        If ch = """" Then Exit Do
        If ch = "\" And p < n Then
            nxt = Mid$(jsonText, p + 1, 1)
            Select Case nxt
                Case """": out = out & """": p = p + 2
                Case "\": out = out & "\": p = p + 2
                Case "/": out = out & "/": p = p + 2
                Case "n": out = out & vbCrLf: p = p + 2
                Case "r": p = p + 2
                Case "t": out = out & vbTab: p = p + 2
                Case "u"
                    If p + 5 <= n Then
                        hexCode = Mid$(jsonText, p + 2, 4)
                        On Error Resume Next
                        out = out & ChrW$(CLng("&H" & hexCode))
                        Err.Clear
                        On Error GoTo 0
                        p = p + 6
                    Else
                        p = p + 2
                    End If
                Case Else
                    out = out & nxt
                    p = p + 2
            End Select
        Else
            out = out & ch
            p = p + 1
        End If
    Loop
    UPD_JsonStr = out
End Function

' 极简 JSON 整数字段读取（找不到或非法时返回默认值）。
Private Function UPD_JsonLong(ByVal jsonText As String, ByVal keyName As String, ByVal defaultVal As Long) As Long
    Dim needle As String, pos As Long, colon As Long, p As Long, n As Long
    Dim ch As String, buf As String
    UPD_JsonLong = defaultVal
    needle = """" & keyName & """"
    pos = InStr(1, jsonText, needle, vbBinaryCompare)
    If pos = 0 Then Exit Function
    colon = InStr(pos + Len(needle), jsonText, ":", vbBinaryCompare)
    If colon = 0 Then Exit Function
    p = colon + 1
    n = Len(jsonText)
    Do While p <= n
        ch = Mid$(jsonText, p, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then Exit Do
        p = p + 1
    Loop
    Do While p <= n
        ch = Mid$(jsonText, p, 1)
        If ch >= "0" And ch <= "9" Then
            buf = buf & ch
            p = p + 1
        Else
            Exit Do
        End If
    Loop
    If Len(buf) > 0 Then
        On Error Resume Next
        UPD_JsonLong = CLng(Val(buf))
        If Err.Number <> 0 Then UPD_JsonLong = defaultVal: Err.Clear
        On Error GoTo 0
    End If
End Function

' 读取远程 latest.json 清单（带时间戳防 CDN 缓存）。
Private Function UPD_FetchManifest(ByVal manifestOverrideUrl As String, ByRef jsonText As String, ByRef usedSource As String, ByRef errSummary As String) As Boolean
    Dim urls As Variant, names As Variant, i As Long
    Dim httpObj As Object, code As Long, errTxt As String, sep As String, fullUrl As String
    If Len(manifestOverrideUrl) > 0 Then
        urls = Array(manifestOverrideUrl)
        names = Array("Override")
    Else
        urls = Array(UPD_MANIFEST_GITEE, UPD_MANIFEST_GITHUB)
        names = Array("Gitee", "GitHub")
    End If
    errSummary = ""
    For i = LBound(urls) To UBound(urls)
        If InStr(1, CStr(urls(i)), "?", vbBinaryCompare) > 0 Then sep = "&" Else sep = "?"
        fullUrl = CStr(urls(i)) & sep & "t=" & CStr(CLng(Timer * 100))
        Set httpObj = Nothing
        If UPD_HttpGet(fullUrl, httpObj, code, errTxt, 8000&) Then
            jsonText = UPD_ResponseTextUtf8(httpObj)
            If Len(UPD_JsonStr(jsonText, "macro_version")) > 0 Then
                usedSource = CStr(names(i))
                UPD_FetchManifest = True
                Exit Function
            Else
                errTxt = "清单格式异常（缺少 macro_version）"
            End If
        End If
        If Len(errSummary) > 0 Then errSummary = errSummary & "；"
        errSummary = errSummary & CStr(names(i)) & ": " & errTxt
    Next i
End Function

' 校验文件字节数与 OOXML/ZIP 魔数头 "PK"（&H50 &H4B），防止把 HTML 404/登录页存成 .xlsm。
Public Function UPD_IsValidXlsmFile(ByVal filePath As String, ByVal minBytes As Long, ByRef reason As String) As Boolean
    Dim fso As Object, flen As Long, stm As Object, hdr As Variant, b0 As Long, b1 As Long
    reason = ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(filePath) Then
        reason = "文件未落盘"
        Exit Function
    End If
    flen = CLng(fso.GetFile(filePath).Size)
    If flen < minBytes Then
        reason = "文件过小（" & CStr(flen) & " 字节，可能被拦截或为错误页）"
        Exit Function
    End If
    On Error GoTo BadHdr
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.LoadFromFile filePath
    hdr = stm.Read(2)
    stm.Close
    b0 = CLng(AscB(MidB(hdr, 1, 1)))
    b1 = CLng(AscB(MidB(hdr, 2, 1)))
    If b0 = &H50 And b1 = &H4B Then
        UPD_IsValidXlsmFile = True
    Else
        reason = "文件头非有效 ZIP/XLSM（PK 校验失败，可能返回了网页）"
    End If
    Exit Function
BadHdr:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    On Error GoTo 0
    reason = "读取文件头失败"
End Function

' 从指定 URL 下载 .xlsm 到目标路径并校验 PK 头，失败自动删除无效临时文件。
Private Function UPD_DownloadAndVerify(ByVal url As String, ByVal destPath As String, ByVal minBytes As Long, ByRef errText As String) As Boolean
    Dim httpObj As Object, code As Long, stm As Object, fso As Object, tmpPath As String
    errText = ""
    If Len(UPD_Trim(url)) = 0 Then
        errText = "下载地址为空"
        Exit Function
    End If
    If Not UPD_HttpGet(url, httpObj, code, errText, 60000) Then Exit Function

    tmpPath = destPath & ".downloading"
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    If fso.FileExists(tmpPath) Then fso.DeleteFile tmpPath, True
    On Error GoTo DlFail

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write httpObj.ResponseBody
    stm.SaveToFile tmpPath, 2
    stm.Close
    Set stm = Nothing

    If Not UPD_IsValidXlsmFile(tmpPath, minBytes, errText) Then
        On Error Resume Next
        If fso.FileExists(tmpPath) Then fso.DeleteFile tmpPath, True
        On Error GoTo 0
        Exit Function
    End If

    On Error Resume Next
    If fso.FileExists(destPath) Then fso.DeleteFile destPath, True
    On Error GoTo DlFail
    fso.MoveFile tmpPath, destPath
    UPD_DownloadAndVerify = True
    Exit Function

DlFail:
    errText = Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    If fso.FileExists(tmpPath) Then fso.DeleteFile tmpPath, True
    On Error GoTo 0
End Function

Private Function UPD_CanWriteFolder(ByVal folderPath As String) As Boolean
    Dim fso As Object, probe As String, ts As Object
    If Len(folderPath) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then Exit Function
    probe = fso.BuildPath(folderPath, ".ebom_write_probe")
    On Error GoTo NoWrite
    Set ts = fso.CreateTextFile(probe, True)
    ts.WriteLine "ok"
    ts.Close
    fso.DeleteFile probe, True
    UPD_CanWriteFolder = True
    Exit Function
NoWrite:
    On Error Resume Next
    If fso.FileExists(probe) Then fso.DeleteFile probe, True
    On Error GoTo 0
End Function

Private Function UPD_PickSaveFolder(ByVal folderOverride As String, ByVal silent As Boolean) As String
    Dim curDir As String, sh As Object, fld As Object
    If Len(folderOverride) > 0 Then
        UPD_PickSaveFolder = folderOverride
        Exit Function
    End If
    curDir = ThisWorkbook.Path
    If UPD_CanWriteFolder(curDir) Then
        UPD_PickSaveFolder = curDir
        Exit Function
    End If
    If silent Then
        UPD_PickSaveFolder = Environ$("TEMP")
        Exit Function
    End If
    On Error Resume Next
    Set sh = CreateObject("Shell.Application")
    Set fld = sh.BrowseForFolder(0, "选择新版表格宏保存目录：", 0)
    If Not fld Is Nothing Then
        Dim pickedDir As String
        pickedDir = CStr(fld.Self.Path)
        If UPD_CanWriteFolder(pickedDir) Then
            UPD_PickSaveFolder = pickedDir
        Else
            MsgBox "所选目录不可写，请重新选择其他本地目录（如桌面或文档）。" & vbCrLf & pickedDir, vbExclamation, "检查更新"
        End If
    End If
    On Error GoTo 0
End Function

' 使用宿主原生 FollowHyperlink 打开 Release 页面（不调用 WScript.Shell）。
Private Sub UPD_OpenInBrowser(ByVal url As String)
    If Len(url) = 0 Then Exit Sub
    On Error Resume Next
    ThisWorkbook.FollowHyperlink Address:=url, NewWindow:=True
    Err.Clear
    On Error GoTo 0
End Sub

' 主流程：检测最新 -> 弹窗确认 -> 旁路下载并校验 PK 头 -> 打开新版，失败自动打开 Release 页。
Public Function UPD_CheckForUpdates(Optional ByVal silent As Boolean = False, _
        Optional ByVal manifestOverrideUrl As String = "", _
        Optional ByVal targetFolderOverride As String = "", _
        Optional ByVal autoOpen As Boolean = False, _
        Optional ByVal allowBrowser As Boolean = True) As String
    Dim curVer As String, jsonText As String, usedSrc As String, fetchErr As String
    Dim latestVer As String, relDate As String, summary As String
    Dim dlGitee As String, dlGitHub As String, pageGitee As String, pageGitHub As String
    Dim minBytes As Long, cmp As Long, askRes As VbMsgBoxResult
    Dim saveFolder As String, destPath As String, fileName As String, fso As Object
    Dim dlOk As Boolean, dlErr As String, dlErrAll As String, dlSrc As String
    Dim fallbackPage As String, sizeKb As Long, openRes As VbMsgBoxResult
    Dim oldStatus As Variant

    curVer = UPD_CurrentVersion()
    oldStatus = Application.StatusBar
    Application.StatusBar = "EBOM生成领料单  |  正在检查最新版本（Gitee / GitHub）..."
    If Not UPD_FetchManifest(manifestOverrideUrl, jsonText, usedSrc, fetchErr) Then
        Application.StatusBar = oldStatus
        If Not silent Then
            MsgBox "检查更新失败，无法访问 Gitee / GitHub 版本清单：" & vbCrLf & fetchErr & vbCrLf & vbCrLf & _
                   IIf(InStr(1, fetchErr, "404", vbBinaryCompare) > 0, _
                       "提示：远端仓库尚未发布 latest.json，请先提交推送该文件与 Release。" & vbCrLf, "") & _
                   "可稍后重试，或点击操作台开源仓库链接手动下载。", vbExclamation, "检查更新"
        End If
        If allowBrowser Then UPD_OpenInBrowser UPD_RELEASE_GITEE
        UPD_CheckForUpdates = "NET_ERR: " & fetchErr
        Exit Function
    End If
    Application.StatusBar = oldStatus

    latestVer = UPD_JsonStr(jsonText, "macro_version")
    relDate = UPD_JsonStr(jsonText, "release_date")
    summary = UPD_JsonStr(jsonText, "summary")
    dlGitee = UPD_JsonStr(jsonText, "download_gitee")
    dlGitHub = UPD_JsonStr(jsonText, "download_github")
    pageGitee = UPD_JsonStr(jsonText, "release_page_gitee")
    pageGitHub = UPD_JsonStr(jsonText, "release_page_github")
    If Len(pageGitee) = 0 Then pageGitee = UPD_RELEASE_GITEE
    If Len(pageGitHub) = 0 Then pageGitHub = UPD_RELEASE_GITHUB
    minBytes = UPD_JsonLong(jsonText, "min_bytes", UPD_DEFAULT_MIN_BYTES)
    If minBytes < 1000& Then minBytes = UPD_DEFAULT_MIN_BYTES

    cmp = UPD_CompareVersions(latestVer, curVer)
    If cmp <= 0 Then
        If Not silent Then
            MsgBox "当前已是最新版本：v" & curVer & vbCrLf & "（检查源：" & usedSrc & "，远端版本：v" & latestVer & "）", _
                   vbInformation, "检查更新"
        End If
        UPD_CheckForUpdates = "UP_TO_DATE: " & curVer & " (" & usedSrc & ")"
        Exit Function
    End If

    If Not silent Then
        askRes = MsgBox( _
            "发现新版本表格宏！" & vbCrLf & vbCrLf & _
            "当前版本：v" & curVer & vbCrLf & _
            "最新版本：v" & latestVer & IIf(Len(relDate) > 0, "（" & relDate & "）", "") & vbCrLf & _
            "检查来源：" & usedSrc & vbCrLf & vbCrLf & _
            "更新说明：" & vbCrLf & summary & vbCrLf & vbCrLf & _
            "· 选「是」：旁路下载新版 .xlsm 到当前目录并校验 PK 头（不覆盖本文件）" & vbCrLf & _
            "· 选「否」：仅打开 Release 页面手动下载" & vbCrLf & _
            "· 选「取消」：暂不更新", _
            vbYesNoCancel + vbInformation + vbDefaultButton1, "发现新版本")
        If askRes = vbCancel Then
            UPD_CheckForUpdates = "CANCELLED"
            Exit Function
        ElseIf askRes = vbNo Then
            fallbackPage = pageGitee
            If usedSrc = "GitHub" Then fallbackPage = pageGitHub
            If allowBrowser Then UPD_OpenInBrowser fallbackPage
            UPD_CheckForUpdates = "OPEN_PAGE: " & fallbackPage
            Exit Function
        End If
    End If

    saveFolder = UPD_PickSaveFolder(targetFolderOverride, silent)
    If Len(saveFolder) = 0 Then
        UPD_CheckForUpdates = "CANCELLED_FOLDER"
        Exit Function
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim cleanVer As String
    cleanVer = UPD_Trim(latestVer)
    If LCase$(Left$(cleanVer, 1)) = "v" Then cleanVer = UPD_Trim(Mid$(cleanVer, 2))
    fileName = UPD_FILE_PREFIX & cleanVer & ".xlsm"
    destPath = fso.BuildPath(saveFolder, fileName)
    If StrComp(destPath, ThisWorkbook.FullName, vbTextCompare) = 0 Then
        fileName = UPD_FILE_PREFIX & cleanVer & "_new.xlsm"
        destPath = fso.BuildPath(saveFolder, fileName)
    End If

    Application.StatusBar = "EBOM生成领料单  |  正在下载 v" & latestVer & "..."
    dlOk = False
    dlErrAll = ""
    dlSrc = ""

    ' 优先 Gitee 下载，失败回退 GitHub
    If Len(dlGitee) > 0 Then
        If UPD_DownloadAndVerify(dlGitee, destPath, minBytes, dlErr) Then
            dlOk = True
            dlSrc = "Gitee"
        Else
            dlErrAll = "Gitee: " & dlErr
        End If
    End If
    If (Not dlOk) And Len(dlGitHub) > 0 Then
        If UPD_DownloadAndVerify(dlGitHub, destPath, minBytes, dlErr) Then
            dlOk = True
            dlSrc = "GitHub"
        Else
            If Len(dlErrAll) > 0 Then dlErrAll = dlErrAll & "；"
            dlErrAll = dlErrAll & "GitHub: " & dlErr
        End If
    End If
    Application.StatusBar = oldStatus

    If Not dlOk Then
        fallbackPage = pageGitee
        If usedSrc = "GitHub" Then fallbackPage = pageGitHub
        If allowBrowser Then UPD_OpenInBrowser fallbackPage
        If Not silent Then
            MsgBox "自动下载或 PK 校验未通过，已尝试在浏览器打开 Release 页面供手动下载。" & vbCrLf & vbCrLf & _
                   "原因：" & dlErrAll & vbCrLf & _
                   "Release 页：" & fallbackPage, vbExclamation, "自动下载失败"
        End If
        UPD_CheckForUpdates = "FALLBACK_PAGE: " & fallbackPage & " | " & dlErrAll
        Exit Function
    End If

    sizeKb = CLng(fso.GetFile(destPath).Size / 1024#)
    If autoOpen Then
        On Error Resume Next
        Application.Workbooks.Open destPath
        On Error GoTo 0
    ElseIf Not silent Then
        openRes = MsgBox( _
            "新版表格宏已下载并校验通过（PK 文件头正常）！" & vbCrLf & vbCrLf & _
            "来源：" & dlSrc & vbCrLf & _
            "大小：" & CStr(sizeKb) & " KB" & vbCrLf & _
            "路径：" & destPath & vbCrLf & vbCrLf & _
            "是否立即打开新版？（当前旧版保持打开，请保存数据后再手动关闭）", _
            vbYesNo + vbInformation + vbDefaultButton1, "下载完成")
        If openRes = vbYes Then
            On Error Resume Next
            Application.Workbooks.Open destPath
            On Error GoTo 0
        End If
    End If

    UPD_CheckForUpdates = "DOWNLOADED: " & destPath & " | src=" & dlSrc & " | bytes=" & CStr(fso.GetFile(destPath).Size)
End Function

' 操作台「检查更新」按钮入口（手动点击后触发）。
Public Sub CheckForUpdate()
    UPD_CheckForUpdates False
End Sub
