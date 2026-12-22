Option Explicit

' SOLIDWORKS VBA7 (64-bit) | 1.0.0
' Export PDF and DXF; never save native CAD documents or modify STEP files.
Private Declare PtrSafe Function GetForegroundWindow Lib "user32.dll" () As LongPtr
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32.dll" (ByVal key As Long) As Integer
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef pid As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef dest As Any, ByRef source As Any, ByVal bytes As LongPtr)

Private Type NativeGUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type
Private Declare PtrSafe Function CLSIDFromString Lib "ole32.dll" (ByVal value As LongPtr, ByRef guid As NativeGUID) As Long
Private Declare PtrSafe Function CoCreateInstance Lib "ole32.dll" (ByRef clsid As NativeGUID, ByVal outer As LongPtr, ByVal context As Long, ByRef iid As NativeGUID, ByRef obj As LongPtr) As Long
Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32.dll" (ByVal ptr As LongPtr)
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32.dll" (ByVal instance As LongPtr, ByVal offset As LongPtr, ByVal convention As Long, ByVal returnType As Integer, ByVal argc As Long, ByVal argTypes As LongPtr, ByVal argPointers As LongPtr, ByRef result As Variant) As Long
Private Declare PtrSafe Function lstrlenW Lib "kernel32.dll" (ByVal value As LongPtr) As Long
Private Declare PtrSafe Function DialogBoxIndirectParamW Lib "user32" (ByVal hInst As LongPtr, ByRef tpl As Integer, ByVal owner As LongPtr, ByVal callback As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function EndDialog Lib "user32" (ByVal h As LongPtr, ByVal result As LongPtr) As Long
Private Declare PtrSafe Function SetWindowTextW Lib "user32" (ByVal h As LongPtr, ByVal txt As LongPtr) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal h As LongPtr, ByRef rect As Long) As Long
Private Declare PtrSafe Function CreateWindowExW Lib "user32" (ByVal ex As Long, ByVal cls As LongPtr, ByVal txt As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal parent As LongPtr, ByVal id As LongPtr, ByVal inst As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function GetDlgItem Lib "user32" (ByVal h As LongPtr, ByVal id As Long) As LongPtr
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal h As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal fmt As Long, ByVal mem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal flags As Long, ByVal bytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal mem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal mem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal mem As LongPtr) As LongPtr
Private Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)
Private Const PDF_RETRIES As Long = 3
Private Const MAX_PDF_REEXPORTS As Long = 2
Private Const PDF_RETRY_DELAY_MS As Long = 1000
Private retainPdfStage As Boolean
Private Declare PtrSafe Function LoadLibraryExW Lib "kernel32" (ByVal fileNamePtr As LongPtr, ByVal reservedFile As LongPtr, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal libraryHandle As LongPtr) As Long
Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wp As LongPtr, ByVal lp As LongPtr) As LongPtr
Private Const LOAD_LIBRARY_SEARCH_SYSTEM32 As Long = &H800
Private Const EM_SETSEL As Long = &HB1
Private Const EM_SETREADONLY As Long = &HCF
Private Const EM_SCROLLCARET As Long = &HB7
Private Const EM_SETCHARFORMAT As Long = &H444
Private Const EM_EXLIMITTEXT As Long = &H435
Private Const SCF_SELECTION As Long = 1
Private Const CFM_COLOR As Long = &H40000000
Private Const CFM_BOLD As Long = 1
Private Const CFE_BOLD As Long = 1
Private Const WM_INITDIALOG As Long = &H110
Private Const WM_COMMAND As Long = &H111
Private Const WM_CLOSE As Long = &H10
Private Const LOG_OUTER_BOM As Boolean = False
Private Const MISSING_TITLE As String = "MISSING DRAWINGS"
Private Const BROKEN_TITLE As String = "DRAWINGS WITH BROKEN DIMENSIONS"
Private Const FAILED_TITLE As String = "FAILED EXPORTS"
Private failedExports As Collection, failedClipboardText As String
Private richModule As LongPtr, logIssue As String
Private pickerIssue As String
Private missingParts As Collection, missingAssemblies As Collection
Private reportDisplayText As String, missingClipboardText As String, brokenClipboardText As String
Private brokenSheets As Collection, dimensionCheckIssues As Collection
Private brokenDrawingCount As Long, brokenDimensionCount As Long, dimensionCheckedCount As Long, dimensionIncompleteCount As Long
Private toolboxSkipped As Long, excludedSkipped As Long, envelopeSkipped As Long, promotedSkipped As Long
Private virtualPartsSkipped As Long, virtualAssembliesSkipped As Long, unsavedSkipped As Long

Private Const SUPPORT_NOTE As String = "Please notify Kasey Groen of any issues with this macro."
Private app As SldWorks.SldWorks
Private fs As Object, seenModels As Object, seenDrawings As Object, report As Object
Private queue As Collection
Private destination As String, stage As String, reportPath As String, stamp As String
Private cancelRequested As Boolean
Private exported As Long, dxfExported As Long, failed As Long, missing As Long, duplicates As Long
Private suppressed As Long, warnings As Long, collisions As Long

Public Sub main()
    Dim root As SldWorks.ModelDoc2, assembly As SldWorks.AssemblyDoc
    Dim cfg As SldWorks.Configuration, rootComp As SldWorks.Component2
    Dim item As Variant, folderName As Variant, e As Long
    Dim summary As String, detail As String, p As String
    Dim startedAt As LongLong, elapsed As String, remaining As Long, preflightNote As String
    Dim summaryWarnings As Long, stageCreated As Boolean
    Dim preflightCount As Long, preflightList As String, missingReport As String, brokenReport As String, line As Variant
    Dim failedReport As String
    On Error GoTo Fatal
    Set report = Nothing: stage = "": reportPath = "": logIssue = ""
    retainPdfStage = False
    exported = 0: dxfExported = 0: failed = 0: missing = 0: duplicates = 0
    suppressed = 0: virtualPartsSkipped = 0: virtualAssembliesSkipped = 0: unsavedSkipped = 0
    toolboxSkipped = 0: excludedSkipped = 0: envelopeSkipped = 0: promotedSkipped = 0: warnings = 0: collisions = 0
    Set missingParts = New Collection: Set missingAssemblies = New Collection
    Set failedExports = New Collection
    Set brokenSheets = New Collection: Set dimensionCheckIssues = New Collection
    brokenDrawingCount = 0: brokenDimensionCount = 0: dimensionCheckedCount = 0: dimensionIncompleteCount = 0
    cancelRequested = False
    Set app = Application.SldWorks
    Set root = app.ActiveDoc
    If root Is Nothing Then GoTo NeedAssembly
    If root.GetType <> swDocASSEMBLY Then GoTo NeedAssembly
    If root.IsOpenedViewOnly Then
        MsgBox "Open the assembly in normal editing mode (not Large Design Review).", vbExclamation, "Recursive PDF and DXF Export"
        Exit Sub
    End If
    If Len(root.GetPathName) = 0 Then
        MsgBox "Save the top-level assembly before running the macro.", vbExclamation, "Recursive PDF and DXF Export"
        Exit Sub
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    pickerIssue = ""
    destination = SelectDestination()
    If Len(destination) = 0 Then Exit Sub
    startedAt = GetTickCount64()
    e = GetAsyncKeyState(vbKeyEscape)
    stamp = Format$(Date, "yyyymmdd")
    p = fs.BuildPath(destination, "PDF and DXF Export Log - " & Format$(Now, "yyyymmdd_hhnnss") & ".txt")
    reportPath = AvailablePath(p)
    Set report = fs.CreateTextFile(reportPath, False, True)
    LogLine "START", "Version 1.0.0 | " & root.GetPathName & " | destination=" & destination
    If Len(pickerIssue) > 0 Then LogLine "FOLDER PICKER FALLBACK", pickerIssue
    LogLine "OPTIONS", "Weld symbols=always | Broken dimensions=always | High Quality views | PDF=all sheets | DXF=one file per sheet"
    LogLine "SUPPORT", SUPPORT_NOTE

    Set assembly = root
    e = assembly.ResolveAllLightWeightComponents(False)
    remaining = assembly.GetLightWeightComponentCount
    LogLine "RESOLVE", "result=" & e & " | remaining=" & remaining
    If remaining > 0 Then Err.Raise 5, , "Lightweight components remain unresolved."
    Set cfg = root.ConfigurationManager.ActiveConfiguration
    Set rootComp = cfg.GetRootComponent3(True)
    If rootComp Is Nothing Then Err.Raise 5, , "Unable to read the active assembly tree."
    Set queue = New Collection
    Set seenModels = CreateObject("Scripting.Dictionary"): seenModels.CompareMode = vbTextCompare
    Set seenDrawings = CreateObject("Scripting.Dictionary"): seenDrawings.CompareMode = vbTextCompare
    AddModel root.GetPathName, root
    CollectChildren rootComp, cfg.Name, root
    LogLine "QUEUE", CStr(queue.Count) & " unique associated drawing(s)."
    If CancelPending() Then GoTo Finish
    preflightCount = PreflightOpenDrawings(preflightList)
    If CancelPending() Then GoTo Finish
    If preflightCount > 0 Then
        LogLine "PREFLIGHT STOP", CStr(preflightCount) & " open drawing(s) require closure. No exports started."
        GoTo Finish
    End If
    LogLine "PREFLIGHT PASSED", "No open drawings requiring closure."
    For Each folderName In Array("Parts", "Assemblies", "Weldments")
        p = fs.BuildPath(destination, CStr(folderName))
        If Not fs.FolderExists(p) Then fs.CreateFolder p
    Next
    If queue.Count > 0 Then
        stage = fs.BuildPath(destination, "DRAWING_TEMP_" & fs.GetTempName)
        fs.CreateFolder stage
        stageCreated = True
        For Each item In queue
            If CancelPending() Then Exit For
            ExportDrawing CStr(item(0)), CStr(item(1)), CStr(item(2))
        Next
    End If
    GoTo Finish
NeedAssembly:
    MsgBox "Open an assembly first.", vbExclamation, "Recursive PDF and DXF Export"
    Exit Sub
Fatal:
    detail = "VBA " & Err.Number & ": " & Err.Description
    failed = failed + 1
    On Error Resume Next
    LogLine "FATAL", detail
    On Error GoTo 0
Finish:
    On Error Resume Next
    If Not root Is Nothing Then RestoreOriginalAssembly root
    If stageCreated Then CleanStage
    elapsed = "Unavailable"
    If startedAt <> 0 Then elapsed = FormatDuration(startedAt)
    summaryWarnings = warnings
    summary = "Total export time: " & elapsed & vbCrLf & _
        "Verified PDFs: " & exported & vbCrLf & _
        "Verified DXFs: " & dxfExported & vbCrLf & _
        MISSING_TITLE & ": " & missing & vbCrLf & _
        BROKEN_TITLE & ": " & brokenDrawingCount & " (" & brokenDimensionCount & " dimensions)" & vbCrLf & _
        "Dimension checks complete: " & dimensionCheckedCount & " | incomplete: " & dimensionIncompleteCount & vbCrLf & _
        "Failures: " & failed & vbCrLf & "Warnings: " & warnings & vbCrLf & _
        "Duplicate occurrences/drawings: " & duplicates & vbCrLf & _
        "Suppressed occurrences: " & suppressed & vbCrLf & _
        "Toolbox occurrences: " & toolboxSkipped & vbCrLf & _
        "BOM-excluded part occurrences: " & excludedSkipped & vbCrLf & _
        "Promoted assembly occurrences: " & promotedSkipped & vbCrLf & _
        "Envelope occurrences: " & envelopeSkipped & vbCrLf & _
        "Virtual parts: " & virtualPartsSkipped & vbCrLf & _
        "Virtual assemblies: " & virtualAssembliesSkipped & vbCrLf & _
        "Unsaved occurrences: " & unsavedSkipped & vbCrLf & _
        "Renamed to preserve prior exports: " & collisions
    If cancelRequested Then
        summary = "CANCELLED - previously published files retained." & vbCrLf & summary
    ElseIf preflightCount > 0 Then
        summary = "PREFLIGHT STOPPED - no exports started. " & preflightCount & " open drawing(s) require closure." & vbCrLf & summary
    End If
    If Len(detail) > 0 Then summary = summary & vbCrLf & detail
    If failedExports.Count > 0 Then
        failedReport = BuildFailedReport()
        For Each line In Split(failedReport, vbCrLf)
            If Len(CStr(line)) > 0 Then LogLine "FAILED REPORT", CStr(line)
        Next line
    End If
    If missing > 0 Then
        missingReport = BuildMissingReport()
        For Each line In Split(missingReport, vbCrLf)
            If Len(CStr(line)) > 0 Then LogLine "MISSING REPORT", CStr(line)
        Next line
    End If
    If brokenDrawingCount > 0 Or dimensionIncompleteCount > 0 Then
        brokenReport = BuildBrokenDimensionReport()
        For Each line In Split(brokenReport, vbCrLf)
            If Len(CStr(line)) > 0 Then LogLine "DIMENSION REPORT", CStr(line)
        Next line
    End If
    LogLine "SUMMARY", Replace(summary, vbCrLf, " | ")
    CloseExportLog
    If Len(logIssue) > 0 Then
        summary = Replace(summary, "Warnings: " & CStr(summaryWarnings) & vbCrLf, "Warnings: " & warnings & vbCrLf)
        summary = "LOG INCOMPLETE - " & logIssue & vbCrLf & summary
    End If
    If Len(reportPath) > 0 Then summary = summary & vbCrLf & vbCrLf & "Log: " & reportPath
    If preflightCount > 0 And Not cancelRequested Then
        preflightNote = "See the complete list in " & fs.GetFileName(reportPath) & "."
        If Len(logIssue) > 0 Then preflightNote = "Log incomplete. Close all affected drawings before rerunning."
        MsgBox "No PDF or DXF exports have started." & vbCrLf & vbCrLf & _
            "Close the following " & preflightCount & " drawing(s) with draft-quality or unverifiable views and rerun the macro:" & _
            vbCrLf & preflightList & vbCrLf & vbCrLf & _
            "This protects drawings from irreversible in-memory quality changes." & vbCrLf & _
            preflightNote & vbCrLf & SUPPORT_NOTE, _
            vbExclamation, "PDF and DXF Export - Preflight"
    Else
        ShowCompletionReport summary, missingReport, brokenReport, failedReport
    End If
End Sub

Private Function FormatDuration(ByVal startedAt As LongLong) As String
    Dim seconds As Long
    seconds = CLng(Fix((GetTickCount64() - startedAt) / 1000#))
    If seconds >= 3600 Then FormatDuration = CStr(seconds \ 3600) & " hr "
    FormatDuration = FormatDuration & CStr((seconds \ 60) Mod 60) & " min " & CStr(seconds Mod 60) & " sec"
End Function

Private Sub RestoreOriginalAssembly(ByVal root As SldWorks.ModelDoc2)
    Dim restored As SldWorks.ModelDoc2, statusCode As Long, rootPath As String
    On Error GoTo RestoreFailed
    rootPath = root.GetPathName
    Set restored = app.ActivateDoc3(fs.GetFileName(rootPath), False, swDontRebuildActiveDoc, statusCode)
    If restored Is Nothing Then Err.Raise 5, , "Assembly activation failed."
    If StrComp(restored.GetPathName, rootPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Wrong assembly activated."
    RecordActivationStatus rootPath, statusCode
    Exit Sub
RestoreFailed:
    warnings = warnings + 1
    LogLine "RESTORE WARNING", rootPath & " | activation=" & statusCode & " | " & Err.Description
End Sub

Private Sub RecordActivationStatus(ByVal path As String, ByVal statusCode As Long)
    If statusCode = 0 Then Exit Sub
    warnings = warnings + 1
    LogLine "ACTIVATION WARNING", path & " | status=" & statusCode & " | automatic rebuild disabled"
End Sub

Private Sub CleanStage()
    Dim folder As Object
    On Error GoTo CleanupFailed
    If retainPdfStage Then
        LogLine "RECOVERY", stage & " | retained after PDF failure; inspect staged files if present"
        Exit Sub
    End If
    If Not fs.FolderExists(stage) Then Exit Sub
    Set folder = fs.GetFolder(stage)
    If folder.Files.Count = 0 And folder.SubFolders.Count = 0 Then
        Set folder = Nothing
        RmDir stage
    Else
        LogLine "RECOVERY", stage
    End If
    Exit Sub
CleanupFailed:
    warnings = warnings + 1
    LogLine "CLEANUP WARNING", stage & " | " & Err.Description
End Sub

Private Function PreflightOpenDrawings(ByRef shortList As String) As Long
    Dim entry As Variant, path As String, reason As String, nextLine As String
    Dim shown As Long, count As Long
    shortList = ""
    For Each entry In queue
        If CancelPending() Then Exit For
        path = CStr(entry(0))
        reason = OpenDrawingBlockReason(path)
        If Len(reason) > 0 Then
            count = count + 1
            LogLine "PREFLIGHT CLOSE DRAWING", path & " | " & reason
            nextLine = vbCrLf & fs.GetFileName(path)
            ' MsgBox prompts are length-limited. Log every full path, display a bounded list.
            If Len(shortList) + Len(nextLine) <= 490 Then
                shortList = shortList & nextLine
                shown = shown + 1
            End If
        End If
    Next entry
    If count > shown Then shortList = shortList & vbCrLf & "... plus " & (count - shown) & " more (see log)."
    PreflightOpenDrawings = count
End Function

Private Function OpenDrawingBlockReason(ByVal path As String) As String
    Dim doc As SldWorks.ModelDoc2, drawing As SldWorks.DrawingDoc, view As SldWorks.View
    Dim sheets As Variant, views As Variant, i As Long, j As Long
    On Error GoTo Unverified
    Set doc = app.GetOpenDocumentByName(path)
    If doc Is Nothing Then Exit Function
    If doc.GetType <> swDocDRAWING Then Err.Raise 5, , "Unexpected document type."
    If StrComp(doc.GetPathName, path, vbTextCompare) <> 0 Then Err.Raise 5, , "Unexpected document path."
    If doc.IsOpenedViewOnly Then Err.Raise 5, , "Drawing is in view-only mode."
    Set drawing = doc
    ' GetViews returns every sheet and its views without activating or changing the drawing.
    sheets = drawing.GetViews
    If Not IsArray(sheets) Then Err.Raise 5, , "Cannot enumerate drawing sheets."
    For i = LBound(sheets) To UBound(sheets)
        If CancelPending() Then Exit Function
        views = sheets(i)
        If Not IsArray(views) Then Err.Raise 5, , "Cannot enumerate views."
        ' The first entry represents the sheet itself, not a model view.
        For j = LBound(views) + 1 To UBound(views)
            If CancelPending() Then Exit Function
            Set view = views(j)
            If view Is Nothing Then Err.Raise 5, , "Cannot inspect drawing view."
            If IsDraftView(view) Then
                OpenDrawingBlockReason = "Draft-quality view: " & view.Name
                Exit Function
            End If
        Next j
    Next i
    Exit Function
Unverified:
    OpenDrawingBlockReason = "Cannot verify open drawing quality: " & Err.Description
End Function

Private Sub CollectChildren(ByVal parent As SldWorks.Component2, ByVal parentConfig As String, ByVal parentDoc As SldWorks.ModelDoc2)
    Dim children As Variant, c As SldWorks.Component2, i As Long, directIndex As Object
    children = parent.GetChildren
    If Not IsArray(children) Then Exit Sub
    For i = LBound(children) To UBound(children)
        If CancelPending() Then Exit For
        Set c = children(i)
        CollectComponent c, parentConfig, parentDoc, directIndex
    Next i
End Sub

Private Sub CollectComponent(ByVal c As SldWorks.Component2, ByVal parentConfig As String, _
    ByVal parentDoc As SldWorks.ModelDoc2, ByRef directIndex As Object)
    Dim p As String, detail As String, doc As SldWorks.ModelDoc2
    Dim kind As Long, referencedCfg As SldWorks.Configuration, refName As String
    On Error GoTo BadComponent
    detail = c.Name2
    If c.IsSuppressed Then
        suppressed = suppressed + 1
        LogLine "SKIP SUPPRESSED", detail
        Exit Sub
    End If
    If c.IsEnvelope Then
        envelopeSkipped = envelopeSkipped + 1
        LogLine "SKIP ENVELOPE", detail & " | subtree excluded"
        Exit Sub
    End If
    p = c.GetPathName
    Set doc = c.GetModelDoc2
    If doc Is Nothing Then Err.Raise 5, , "Component model unavailable for eligibility checks."
    kind = doc.GetType
    If kind <> swDocPART And kind <> swDocASSEMBLY Then Err.Raise 5, , "Unsupported component type."
    If kind = swDocPART Then
        If doc.Extension.ToolboxPartType <> 0 Then
            toolboxSkipped = toolboxSkipped + 1
            LogLine "SKIP TOOLBOX", detail & " | " & p
            Exit Sub
        End If
    End If
    If c.IsVirtual Then
        If kind = swDocASSEMBLY Then
            virtualAssembliesSkipped = virtualAssembliesSkipped + 1
            LogLine "SKIP VIRTUAL ASSEMBLY", detail & " | traverse children"
            CollectChildren c, c.ReferencedConfiguration, doc
        Else
            virtualPartsSkipped = virtualPartsSkipped + 1
            LogLine "SKIP VIRTUAL PART", detail
        End If
        Exit Sub
    End If
    refName = c.ReferencedConfiguration
    If kind = swDocPART Then
        If ExcludedInParentBOM(c, parentConfig, parentDoc, directIndex, detail, p, refName) Then
            excludedSkipped = excludedSkipped + 1
            LogLine "SKIP BOM EXCLUDED PART", detail & " | parent config=" & parentConfig & " | " & p
            Exit Sub
        End If
    Else
        ' Check each assembly occurrence's children, even if its model was already seen.
        CollectChildren c, refName, doc
        If CancelPending() Then Exit Sub
        Set referencedCfg = doc.GetConfigurationByName(refName)
        If referencedCfg Is Nothing Then Err.Raise 5, , "Cannot inspect referenced assembly BOM display configuration."
        If referencedCfg.ChildComponentDisplayInBOM = swChildComponent_Promote Then
            promotedSkipped = promotedSkipped + 1
            LogLine "SKIP PROMOTED ASSEMBLY", detail & " | configuration=" & refName & " | " & p
            Exit Sub
        End If
    End If
    If Len(p) = 0 Then
        unsavedSkipped = unsavedSkipped + 1
        LogLine "SKIP UNSAVED", detail
        Exit Sub
    End If
    AddModel p, doc
    Exit Sub
BadComponent:
    failed = failed + 1
    LogLine "COLLECT FAILED", detail & " | " & p & " | VBA " & Err.Number & ": " & Err.Description
End Sub

Private Function ComponentLeafName(ByVal instanceName As String) As String
    ComponentLeafName = Mid$(instanceName, InStrRev(instanceName, "/") + 1)
End Function

Private Function DirectComponents(ByVal parentDoc As SldWorks.ModelDoc2, ByVal parentConfig As String) As Object
    Dim cfg As SldWorks.Configuration, root As SldWorks.Component2, directComp As SldWorks.Component2
    Dim children As Variant, i As Long, index As Object, key As String
    If parentDoc Is Nothing Then Err.Raise 5, , "Containing assembly document unavailable."
    If parentDoc.GetType <> swDocASSEMBLY Then Err.Raise 5, , "Containing document is not an assembly."
    If Len(parentConfig) = 0 Then Err.Raise 5, , "Containing assembly configuration unavailable."
    Set cfg = parentDoc.GetConfigurationByName(parentConfig)
    If cfg Is Nothing Then Err.Raise 5, , "Containing configuration does not exist: " & parentConfig
    ' Obtain components owned directly by the containing document, not the outer
    ' assembly's nested component proxy. Do not switch or save configurations.
    Set root = cfg.GetRootComponent3(True)
    If root Is Nothing Then Err.Raise 5, , "Cannot read containing configuration root."
    children = root.GetChildren
    If Not IsArray(children) Then Err.Raise 5, , "Cannot read direct components of containing configuration."
    Set index = CreateObject("Scripting.Dictionary"): index.CompareMode = vbTextCompare
    For i = LBound(children) To UBound(children)
        Set directComp = children(i)
        key = ComponentLeafName(directComp.Name2)
        If index.Exists(key) Then Err.Raise 5, , "Ambiguous direct component name: " & key
        index.Add key, directComp
    Next i
    Set DirectComponents = index
End Function

Private Function ReadBOMFlag(ByVal component As SldWorks.Component2, ByVal parentConfig As String) As Long
    Dim names(0 To 0) As String, configNames As Variant, flags As Variant, value As Variant
    names(0) = parentConfig
    configNames = names
    flags = component.GetExcludeFromBOM2(swSpecifyConfiguration, configNames)
    If Not IsArray(flags) Then Err.Raise 5, , "BOM exclusion status unavailable for " & parentConfig
    If UBound(flags) <> LBound(flags) Then Err.Raise 5, , "Unexpected BOM exclusion result."
    value = flags(LBound(flags))
    If IsNull(value) Or IsEmpty(value) Or IsError(value) Then Err.Raise 5, , "BOM exclusion status is unknown."
    ReadBOMFlag = CLng(value)
End Function

Private Function OuterBOMDiagnostic(ByVal component As SldWorks.Component2, ByVal parentConfig As String) As String
    On Error GoTo Unavailable
    OuterBOMDiagnostic = CStr(ReadBOMFlag(component, parentConfig))
    Exit Function
Unavailable:
    OuterBOMDiagnostic = "unavailable"
End Function

Private Function ExcludedInParentBOM(ByVal c As SldWorks.Component2, ByVal parentConfig As String, _
    ByVal parentDoc As SldWorks.ModelDoc2, ByRef directIndex As Object, _
    ByVal occurrenceName As String, ByVal modelPath As String, ByVal refName As String) As Boolean
    Dim directComp As SldWorks.Component2, key As String, raw As Long, outerRaw As String
    Dim ownerPath As String, info As String, activeCfg As String, detail As String
    On Error GoTo Unverified
    If parentDoc Is Nothing Then Err.Raise 5, , "Containing assembly document unavailable."
    ownerPath = parentDoc.GetPathName
    If Len(ownerPath) = 0 Then ownerPath = parentDoc.GetTitle
    activeCfg = parentDoc.ConfigurationManager.ActiveConfiguration.Name
    info = occurrenceName & " | model=" & modelPath & " | parent=" & ownerPath & _
        " | parent config=" & parentConfig & " | loaded parent config=" & activeCfg & " | part config=" & refName
    If directIndex Is Nothing Then Set directIndex = DirectComponents(parentDoc, parentConfig)
    If directIndex Is Nothing Then Err.Raise 5, , "Containing component lookup was not completed."
    key = ComponentLeafName(occurrenceName)
    If Not directIndex.Exists(key) Then Err.Raise 5, , "Direct component not found: " & key
    Set directComp = directIndex(key)
    If StrComp(directComp.GetPathName, modelPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Direct component model path does not match."
    If StrComp(directComp.ReferencedConfiguration, refName, vbTextCompare) <> 0 Then Err.Raise 5, , "Direct component referenced configuration does not match."
    raw = ReadBOMFlag(directComp, parentConfig)
    outerRaw = "disabled"
    If LOG_OUTER_BOM Then outerRaw = OuterBOMDiagnostic(c, parentConfig)
    ExcludedInParentBOM = (raw <> 0)
    LogLine "BOM CHECK", info & " | local=" & directComp.Name2 & " | local raw=" & raw & _
        " | outer raw=" & outerRaw & " | excluded=" & CStr(ExcludedInParentBOM)
    Exit Function
Unverified:
    detail = "VBA " & Err.Number & ": " & Err.Description
    On Error Resume Next
    LogLine "BOM CHECK FAILED", info & " | " & detail
    On Error GoTo 0
    Err.Raise 5, , "Cannot verify containing-assembly BOM exclusion: " & detail
End Function

Private Sub AddModel(ByVal modelPath As String, ByVal doc As SldWorks.ModelDoc2)
    Dim drawingPath As String, category As String, reason As String
    Dim ext As String
    On Error GoTo BadModel
    If seenModels.Exists(modelPath) Then
        duplicates = duplicates + 1
        Exit Sub
    End If
    seenModels.Add modelPath, True
    ext = LCase$(fs.GetExtensionName(modelPath))
    If ext <> "sldprt" And ext <> "sldasm" Then Err.Raise 5, , "Unsupported model type."
    drawingPath = fs.BuildPath(fs.GetParentFolderName(modelPath), fs.GetBaseName(modelPath) & ".SLDDRW")
    If seenDrawings.Exists(drawingPath) Then
        duplicates = duplicates + 1
        LogLine "DUPLICATE DRAWING", drawingPath & " | " & modelPath & " | first source=" & seenDrawings(drawingPath)
        Exit Sub
    End If
    If Not fs.FileExists(drawingPath) Then
        seenDrawings.Add drawingPath, modelPath
        If ext = "sldprt" Then
            missingParts.Add Array(modelPath, drawingPath)
        Else
            missingAssemblies.Add Array(modelPath, drawingPath)
        End If
        missing = missing + 1
        LogLine "DRAWING MISSING", drawingPath & " | model=" & modelPath
        Exit Sub
    End If
    If ext = "sldprt" Then
        category = "Parts"
    Else
        If doc Is Nothing Then Err.Raise 5, , "Assembly model is not loaded; cannot classify its drawing."
        If StrComp(doc.GetPathName, modelPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Loaded assembly path does not match."
        reason = AssemblyWeldmentReason(doc, doc.ConfigurationManager.ActiveConfiguration.Name)
        If Len(reason) > 0 Then
            category = "Weldments"
        Else
            category = "Assemblies"
        End If
    End If
    queue.Add Array(drawingPath, category, reason)
    seenDrawings.Add drawingPath, modelPath
    LogLine "CANDIDATE", drawingPath & " | category=" & category & " | " & reason
    Exit Sub
BadModel:
    failed = failed + 1
    LogLine "CLASSIFY FAILED", modelPath & " | VBA " & Err.Number & ": " & Err.Description
End Sub

Private Sub ExportDrawing(ByVal drawingPath As String, ByVal category As String, ByVal reason As String)
    Dim doc As SldWorks.ModelDoc2, active As SldWorks.ModelDoc2, drawing As SldWorks.DrawingDoc
    Dim sheetNames As Variant, originalSheet As String, currentSheet As SldWorks.Sheet
    Dim i As Long, outputStem As String, outputFolder As String, sheetSuffix As String
    Dim previousMulti As Long, previousNoMap As Boolean, preferencesCaptured As Boolean
    Dim foundWeld As Boolean, detail As String, viewGroups As Variant
    Dim openedHere As Boolean, title As String, e As Long, w As Long
    Dim formats As String
    On Error GoTo BadDrawing
    formats = "PDF + DXF"
    Set doc = app.GetOpenDocumentByName(drawingPath)
    If doc Is Nothing Then
        Set doc = app.OpenDoc6(drawingPath, swDocDRAWING, swOpenDocOptions_Silent Or swOpenDocOptions_ReadOnly, "", e, w)
        LogLine "OPEN", drawingPath & " | error=" & e & " | warning=" & w
        If doc Is Nothing Then Err.Raise 5, , "Unable to open drawing."
        If StrComp(doc.GetPathName, drawingPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Unexpected drawing returned; not closing it."
        openedHere = True
        title = doc.GetTitle
        If e <> 0 Then Err.Raise 5, , "Drawing open error=" & e
        If w <> 0 Then
            warnings = warnings + 1
            LogLine "OPEN WARNING", drawingPath & " | code=" & w
        End If
    End If
    If doc.GetType <> swDocDRAWING Then Err.Raise 5, , "Not a drawing document."
    If StrComp(doc.GetPathName, drawingPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Drawing path does not match."
    If doc.IsOpenedViewOnly Then Err.Raise 5, , "Drawing is open in view-only mode."
    Set drawing = doc
    e = 0
    Set active = app.ActivateDoc3(fs.GetFileName(drawingPath), False, swDontRebuildActiveDoc, e)
    If active Is Nothing Then Err.Raise 5, , "Unable to activate drawing. Status=" & e
    RecordActivationStatus drawingPath, e
    If StrComp(active.GetPathName, drawingPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Wrong drawing activated."
    If CancelPending() Then GoTo Cleanup
    sheetNames = drawing.GetSheetNames
    If Not IsArray(sheetNames) Then Err.Raise 5, , "Unable to enumerate drawing sheets."
    Set currentSheet = drawing.GetCurrentSheet
    If currentSheet Is Nothing Then Err.Raise 5, , "No active drawing sheet."
    originalSheet = currentSheet.GetName

    ' Share one snapshot only until quality conversion finishes. Sheet activation can invalidate views.
    viewGroups = drawing.GetViews
    If Not IsArray(viewGroups) Then Err.Raise 5, , "Cannot enumerate drawing sheets."
    foundWeld = DrawingHasWeldSymbol(viewGroups)
    If foundWeld And category = "Assemblies" Then
        category = "Weldments"
        reason = "Native weld symbol found"
    End If
    LogLine "CLASSIFY", drawingPath & " | " & category & " | weld symbol=" & CStr(foundWeld) & " | " & reason
    EnsureHighQuality viewGroups, sheetNames, openedHere, drawingPath
    viewGroups = Empty
    If CancelPending() Then GoTo Cleanup
    CheckDrawingDimensions drawing, drawingPath, sheetNames, originalSheet
    If CancelPending() Then GoTo Cleanup
    outputFolder = fs.BuildPath(destination, category)
    outputStem = fs.GetBaseName(drawingPath)
    ' ExportData = Nothing exports every sheet, per SOLIDWORKS SaveAs documentation.
    ExportOutput doc, drawingPath, outputFolder, outputStem, "PDF", "all sheets"
    formats = "DXF"
    If CancelPending() Then GoTo Cleanup

    ' Control only the global settings required for single-sheet DXF output.
    previousMulti = app.GetUserPreferenceIntegerValue(swDxfMultiSheetOption)
    previousNoMap = app.GetUserPreferenceToggle(swDXFDontShowMap)
    preferencesCaptured = True
    If previousMulti <> swDxfActiveSheetOnly Then app.SetUserPreferenceIntegerValue swDxfMultiSheetOption, swDxfActiveSheetOnly
    If app.GetUserPreferenceIntegerValue(swDxfMultiSheetOption) <> swDxfActiveSheetOnly Then Err.Raise 5, , "DXF sheet setting did not apply."
    If Not previousNoMap Then app.SetUserPreferenceToggle swDXFDontShowMap, True
    If CLng(app.GetUserPreferenceToggle(swDXFDontShowMap)) = 0 Then Err.Raise 5, , "DXF mapping dialog setting did not apply."
    For i = LBound(sheetNames) To UBound(sheetNames)
        If CancelPending() Then Exit For
        sheetSuffix = ""
        If UBound(sheetNames) > LBound(sheetNames) Then
            sheetSuffix = " - Sheet " & Format$(i - LBound(sheetNames) + 1, "00")
        End If
        ExportDxfSheet drawing, doc, drawingPath, outputFolder, outputStem, CStr(sheetNames(i)), sheetSuffix
    Next i
    GoTo Cleanup
BadDrawing:
    detail = "VBA " & Err.Number & ": " & Err.Description
    failed = failed + 1
    On Error Resume Next
    failedExports.Add drawingPath & " | " & formats & " | " & detail
    LogLine "EXPORT FAILED", drawingPath & " | " & detail
    On Error GoTo 0
Cleanup:
    If preferencesCaptured Then RestoreDxfPreferences previousMulti, previousNoMap
    If Not openedHere And Len(originalSheet) > 0 Then
        On Error Resume Next
        Err.Clear
        If Not VerifySheet(drawing, drawingPath, originalSheet, "RESTORE") Then
            warnings = warnings + 1
            LogLine "RESTORE WARNING", drawingPath & " | original sheet=" & originalSheet
        End If
        On Error GoTo 0
    End If
    viewGroups = Empty
    Set currentSheet = Nothing: Set drawing = Nothing: Set active = Nothing
    If openedHere And Len(title) > 0 Then
        On Error Resume Next
        Err.Clear
        app.CloseDoc title
        If Err.Number <> 0 Then
            warnings = warnings + 1
            LogLine "CLOSE WARNING", drawingPath & " | " & Err.Description
        End If
        On Error GoTo 0
    End If
    Set doc = Nothing
End Sub

Private Sub CheckDrawingDimensions(ByVal drawing As SldWorks.DrawingDoc, ByVal drawingPath As String, _
    ByVal sheetNames As Variant, ByVal originalSheet As String)
    Dim i As Long, sheetName As String, issue As String, detail As String
    Dim brokenCount As Long, drawingBroken As Long, checkedCount As Long
    Dim incomplete As Boolean, sheetOK As Boolean
    On Error GoTo CheckFailed
    For i = LBound(sheetNames) To UBound(sheetNames)
        If CancelPending() Then
            incomplete = True
            dimensionCheckIssues.Add Array(drawingPath, "Remaining sheets", "Cancelled before checking all sheets.")
            Exit For
        End If
        sheetName = CStr(sheetNames(i))
        brokenCount = 0: checkedCount = 0: issue = ""
        sheetOK = ScanSheetDimensions(drawing, drawingPath, sheetName, brokenCount, checkedCount, issue)
        If brokenCount > 0 Then
            brokenSheets.Add Array(drawingPath, sheetName, brokenCount, sheetOK)
            drawingBroken = drawingBroken + brokenCount
        End If
        If Not sheetOK Then
            incomplete = True
            dimensionCheckIssues.Add Array(drawingPath, sheetName, issue)
            LogLine "DIMENSION CHECK WARNING", drawingPath & " | sheet=" & sheetName & " | " & issue
        End If
        LogLine "DIMENSION SHEET", drawingPath & " | sheet=" & sheetName & " | checked=" & checkedCount & _
            " | broken=" & brokenCount & " | complete=" & CStr(sheetOK)
    Next i
    GoTo ScanFinished
CheckFailed:
    detail = "VBA " & Err.Number & ": " & Err.Description
    On Error Resume Next
    incomplete = True
    dimensionCheckIssues.Add Array(drawingPath, sheetName, detail)
    LogLine "DIMENSION CHECK WARNING", drawingPath & " | sheet=" & sheetName & " | " & detail
ScanFinished:
    On Error Resume Next
    If drawingBroken > 0 Then
        brokenDrawingCount = brokenDrawingCount + 1
        brokenDimensionCount = brokenDimensionCount + drawingBroken
    End If
    If incomplete Then
        dimensionIncompleteCount = dimensionIncompleteCount + 1
        warnings = warnings + 1
    Else
        dimensionCheckedCount = dimensionCheckedCount + 1
    End If
    LogLine "DIMENSION CHECK", drawingPath & " | broken=" & drawingBroken & " | complete=" & CStr(Not incomplete)
    ' Restore the sheet before all-sheet PDF export. The original DXF and cleanup checks remain in place.
    If Not VerifySheet(drawing, drawingPath, originalSheet, "DIMENSION RESTORE") Then
        warnings = warnings + 1
        LogLine "DIMENSION RESTORE WARNING", drawingPath & " | original sheet=" & originalSheet
    End If
End Sub

Private Function ScanSheetDimensions(ByVal drawing As SldWorks.DrawingDoc, ByVal drawingPath As String, _
    ByVal sheetName As String, ByRef brokenCount As Long, ByRef checkedCount As Long, ByRef issue As String) As Boolean
    Dim currentView As SldWorks.View, ann As SldWorks.Annotation, visited As Long
    On Error GoTo ScanFailed
    If Not VerifySheet(drawing, drawingPath, sheetName, "DIMENSION") Then Err.Raise 5, , "Cannot activate and verify sheet."
    ' GetFirstView returns the sheet itself; GetNextView traverses its model views.
    ' GetFirstAnnotation3/GetNext3 include dangling dimensions on the visible sheet.
    Set currentView = drawing.GetFirstView
    If currentView Is Nothing Then Err.Raise 5, , "Cannot enumerate sheet views."
    Do While Not currentView Is Nothing
        Set ann = currentView.GetFirstAnnotation3
        Do While Not ann Is Nothing
            visited = visited + 1
            If (visited Mod 128) = 0 Then
                If CancelPending() Then
                    issue = "Cancelled while scanning annotations."
                    Exit Function
                End If
            End If
            If ann.GetType = swDisplayDimension Then
                If ann.IsDangling() Then
                    brokenCount = brokenCount + 1
                    LogLine "BROKEN DIMENSION", drawingPath & " | sheet=" & sheetName & " | view=" & currentView.Name
                End If
                checkedCount = checkedCount + 1
            End If
            Set ann = ann.GetNext3
        Loop
        Set currentView = currentView.GetNextView
    Loop
    ScanSheetDimensions = True
    Exit Function
ScanFailed:
    issue = "VBA " & Err.Number & ": " & Err.Description
End Function

Private Sub EnsureHighQuality(ByRef sheets As Variant, _
    ByVal sheetNames As Variant, ByVal openedHere As Boolean, ByVal drawingPath As String)
    Dim i As Long, j As Long, view As SldWorks.View, sheetView As SldWorks.View
    Dim mode As Long, edges As Boolean, converted As Long, count As Long, result As Long
    Dim views As Variant, expected As Long
    expected = UBound(sheetNames) - LBound(sheetNames) + 1
    If expected < 1 Or UBound(sheets) - LBound(sheets) + 1 <> expected Then Err.Raise 5, , "Incomplete sheet list during quality check."
    For i = LBound(sheets) To UBound(sheets)
        If CancelPending() Then Exit Sub
        views = sheets(i)
        If Not IsArray(views) Then Err.Raise 5, , "Cannot enumerate views for sheet group " & i
        ' GetViews order can differ from GetSheetNames. Each group starts with its sheet.
        Set sheetView = views(LBound(views))
        If sheetView Is Nothing Then Err.Raise 5, , "Missing sheet view in group " & i
        LogLine "QUALITY SHEET", drawingPath & " | sheet=" & sheetView.Name & " | views=" & (UBound(views) - LBound(views))
        For j = LBound(views) + 1 To UBound(views)
            If CancelPending() Then Exit Sub
            Set view = views(j)
            If view Is Nothing Then Err.Raise 5, , "Unreadable model view on " & sheetView.Name
            count = count + 1
            If IsDraftView(view) Then
                ' Precision conversion cannot be undone in memory. Protect user-owned open drawings.
                If Not openedHere Then Err.Raise 5, , "Open drawing has draft-quality views. Close it and rerun to protect unsaved changes."
                mode = view.GetDisplayMode2
                edges = view.GetDisplayEdgesInShadedMode
                Select Case mode
                    Case swFACETED_WIREFRAME: mode = swWIREFRAME
                    Case swFACETED_HIDDEN_GREYED: mode = swHIDDEN_GREYED
                    Case swFACETED_HIDDEN: mode = swHIDDEN
                    Case swSHADED_EDGES: mode = swSHADED: edges = True
                End Select
                result = CLng(view.SetDisplayMode3(False, mode, False, edges))
                LogLine "QUALITY CHANGE", drawingPath & " | sheet=" & sheetView.Name & " | view=" & view.Name & " | return=" & result
                If result = 0 Then Err.Raise 5, , "Cannot set High Quality: " & view.Name
                If IsDraftView(view) Then Err.Raise 5, , "View remains draft quality: " & view.Name
                converted = converted + 1
            End If
        Next j
    Next i
    LogLine "HIGH QUALITY", drawingPath & " | views=" & count & " | converted=" & converted
End Sub

Private Function IsDraftView(ByVal view As SldWorks.View) As Boolean
    Select Case view.GetDisplayMode2
        Case swFACETED_WIREFRAME, swFACETED_HIDDEN_GREYED, swFACETED_HIDDEN
            IsDraftView = True
        Case Else
            IsDraftView = view.GetFacettedHlrDisplay
    End Select
End Function

Private Function VerifySheet(ByVal drawing As SldWorks.DrawingDoc, ByVal drawingPath As String, _
    ByVal requested As String, ByVal purpose As String) As Boolean
    Dim current As SldWorks.Sheet, priorName As String, actual As String, status As String
    Dim detail As String
    On Error GoTo CheckFailed
    If Len(requested) = 0 Then Err.Raise 5, , "Empty requested sheet name."
    Set current = drawing.GetCurrentSheet
    If current Is Nothing Then Err.Raise 5, , "Cannot read current sheet."
    priorName = current.GetName
    actual = priorName
    status = "already active"
    If StrComp(priorName, requested, vbBinaryCompare) <> 0 Then
        status = "ActivateSheet return=" & CLng(drawing.ActivateSheet(requested))
        Set current = drawing.GetCurrentSheet
        If current Is Nothing Then Err.Raise 5, , "Cannot verify sheet after activation."
        actual = current.GetName
    End If
    LogLine purpose & " SHEET", drawingPath & " | requested=" & requested & " | before=" & priorName & " | " & status & " | actual=" & actual
    VerifySheet = (StrComp(actual, requested, vbBinaryCompare) = 0)
    Exit Function
CheckFailed:
    detail = "VBA " & Err.Number & ": " & Err.Description
    On Error Resume Next
    LogLine purpose & " SHEET ERROR", drawingPath & " | requested=" & requested & " | before=" & priorName & " | " & status & " | " & detail
End Function

Private Sub ExportDxfSheet(ByVal drawing As SldWorks.DrawingDoc, ByVal doc As SldWorks.ModelDoc2, _
    ByVal drawingPath As String, ByVal outputFolder As String, ByVal outputStem As String, ByVal sheetName As String, ByVal sheetSuffix As String)
    Dim detail As String
    On Error GoTo FailedSheet
    If Not VerifySheet(drawing, drawingPath, sheetName, "DXF") Then Err.Raise 5, , "Requested sheet was not confirmed. DXF skipped."
    If CancelPending() Then Exit Sub
    ExportOutput doc, drawingPath, outputFolder, outputStem, "DXF", sheetName, sheetSuffix
    Exit Sub
FailedSheet:
    detail = Err.Description
    failed = failed + 1
    failedExports.Add drawingPath & " | DXF | sheet=" & sheetName & " | " & detail
    LogLine "DXF FAILED", drawingPath & " | sheet=" & sheetName & " | " & detail
End Sub

Private Sub ExportOutput(ByVal doc As SldWorks.ModelDoc2, ByVal drawingPath As String, _
    ByVal outputFolder As String, ByVal outputStem As String, ByVal ext As String, ByVal sheetName As String, Optional ByVal sheetSuffix As String = "")
    Dim target As String, temp As String, datedStem As String, n As Long, e As Long, w As Long, ok As Boolean
    Dim stagedBytes As String
    Dim detail As String
    Dim saveAttempt As Long, stagedMissing As Boolean, tempStem As String
    On Error GoTo FailedOutput
    If CancelPending() Then Exit Sub
    datedStem = outputStem & " - " & stamp & sheetSuffix
    target = fs.BuildPath(outputFolder, datedStem & "." & ext)
    Do While fs.FileExists(target) Or fs.FolderExists(target)
        n = n + 1
        target = fs.BuildPath(outputFolder, datedStem & " - conflict " & Format$(n, "00") & "." & ext)
    Loop
    If n > 0 Then
        collisions = collisions + 1
        LogLine "NAME CONFLICT", drawingPath & " | " & target
    End If
    tempStem = fs.GetTempName
    For saveAttempt = 1 To MAX_PDF_REEXPORTS + 1
        If CancelPending() Then Exit Sub
        If saveAttempt = 1 Then
            temp = fs.BuildPath(stage, tempStem & "." & ext)
        Else
            If fs.FileExists(target) Or fs.FolderExists(target) Then Err.Raise 58, , "Publication blocked: target already exists | target=" & target
            temp = fs.BuildPath(stage, tempStem & "-" & saveAttempt & "." & ext)
            LogLine "PDF RE-EXPORT", drawingPath & " | save attempt=" & saveAttempt & " | staging=" & temp
        End If
        If fs.FileExists(temp) Or fs.FolderExists(temp) Then Err.Raise 58, , "Staging name already exists."
        e = 0: w = 0
        ok = doc.Extension.SaveAs(temp, swSaveAsCurrentVersion, swSaveAsOptions_Silent, Nothing, e, w)
        LogLine "SAVE " & ext, drawingPath & " | sheet=" & sheetName & " | return=" & CStr(ok) & " | raw=" & CLng(ok) & " | error=" & e & " | warning=" & w
        If CLng(ok) = 0 Or e <> 0 Then Err.Raise 5, , "SOLIDWORKS " & ext & " export failed. Return=" & CStr(ok) & " | error=" & e
        If w <> 0 Then
            warnings = warnings + 1
            LogLine "SAVE WARNING", drawingPath & " | " & ext & " | sheet=" & sheetName & " | code=" & w
        End If
        If ext <> "PDF" Then Exit For
        If PublishVerifiedPDF(temp, target, drawingPath, sheetName, stagedBytes, detail, stagedMissing) Then
            If saveAttempt > 1 Then LogLine "PDF RECOVERED", drawingPath & " | save attempt=" & saveAttempt & " | staging=" & temp
            Exit For
        End If
        If CancelPending() Then
            retainPdfStage = True
            LogLine "CANCELLED STAGED", temp
            Exit Sub
        End If
        If Not stagedMissing Or saveAttempt > MAX_PDF_REEXPORTS Then Err.Raise 5, , detail
    Next saveAttempt
    If ext <> "PDF" Then
        If Not ValidDXF(temp) Then Err.Raise 5, , "DXF failed basic structure validation."
        If CancelPending() Then
            LogLine "CANCELLED STAGED", temp
            Exit Sub
        End If
        stagedBytes = FileSizeForLog(temp)
        fs.MoveFile temp, target
    End If
    If ext = "PDF" Then
        exported = exported + 1
    Else
        dxfExported = dxfExported + 1
    End If
    LogLine "PUBLISHED", target & " | source=" & drawingPath & " | sheet=" & sheetName & " | bytes=" & stagedBytes
    Exit Sub
FailedOutput:
    detail = "VBA " & Err.Number & ": " & Err.Description
    If ext = "PDF" And Len(temp) > 0 Then retainPdfStage = True
    failed = failed + 1
    failedExports.Add drawingPath & " | " & ext & " | sheet=" & sheetName & " | " & detail
    LogLine ext & " FAILED", drawingPath & " | sheet=" & sheetName & " | " & detail & " | staging=" & temp
End Sub

Private Function FileSizeForLog(ByVal path As String) As String
    On Error GoTo SizeUnavailable
    FileSizeForLog = CStr(fs.GetFile(path).Size)
    Exit Function
SizeUnavailable:
    FileSizeForLog = "unavailable"
End Function

Private Sub RestoreDxfPreferences(ByVal multi As Long, ByVal noMap As Boolean)
    ' Attempt both restores independently, even after a failed read or write.
    On Error Resume Next
    Dim currentMulti As Long, currentMap As Boolean
    Err.Clear
    currentMulti = app.GetUserPreferenceIntegerValue(swDxfMultiSheetOption)
    If currentMulti <> multi Or Err.Number <> 0 Then
        Err.Clear
        app.SetUserPreferenceIntegerValue swDxfMultiSheetOption, multi
        currentMulti = app.GetUserPreferenceIntegerValue(swDxfMultiSheetOption)
        If currentMulti <> multi Or Err.Number <> 0 Then
            warnings = warnings + 1
            LogLine "RESTORE WARNING", "Unable to restore DXF multi-sheet preference."
        End If
    End If
    Err.Clear
    currentMap = app.GetUserPreferenceToggle(swDXFDontShowMap)
    If currentMap <> noMap Or Err.Number <> 0 Then
        Err.Clear
        app.SetUserPreferenceToggle swDXFDontShowMap, noMap
        currentMap = app.GetUserPreferenceToggle(swDXFDontShowMap)
        If currentMap <> noMap Or Err.Number <> 0 Then
            warnings = warnings + 1
            LogLine "RESTORE WARNING", "Unable to restore DXF mapping-dialog preference."
        End If
    End If
End Sub

Private Function ValidDXF(ByVal p As String) As Boolean
    Dim f As Integer, size As Long, span As Long, head As String, tail As String, opened As Boolean
    On Error GoTo Done
    If Not fs.FileExists(p) Then Exit Function
    f = FreeFile
    Open p For Binary Access Read As #f
    opened = True
    size = LOF(f)
    If size < 20 Then GoTo Done
    span = size
    If span > 4096 Then span = 4096
    head = Space$(span): tail = Space$(span)
    Get #f, 1, head
    Get #f, size - span + 1, tail
    ' Accept ASCII and binary DXF, both have an EOF record.
    If InStr(1, head, "SECTION", vbTextCompare) = 0 And Left$(head, 18) <> "AutoCAD Binary DXF" Then GoTo Done
    ValidDXF = (InStr(1, tail, "EOF", vbTextCompare) > 0)
Done:
    On Error Resume Next
    If opened Then Close #f
End Function

Private Function PublishVerifiedPDF(ByVal temp As String, ByVal target As String, _
    ByVal drawingPath As String, ByVal sheetName As String, ByRef stagedBytes As String, ByRef detail As String, ByRef stagedMissing As Boolean) As Boolean
    Dim attempt As Long, byteCount As Long, moveError As Long, retryable As Boolean
    Dim context As String
    context = drawingPath & " | sheet=" & sheetName & " | staging=" & temp
    For attempt = 1 To PDF_RETRIES + 1
        If CancelPending() Then Exit Function
        detail = ""
        byteCount = 0
        retryable = True
        If ValidPDF(temp, byteCount, detail, stagedMissing) Then
            If CancelPending() Then Exit Function
            moveError = 0
            If MovePDFOnce(temp, target, moveError, detail) Then
                stagedBytes = CStr(byteCount)
                PublishVerifiedPDF = True
                If attempt > 1 Then LogLine "PDF RECOVERED", context & " | attempt=" & attempt & " | bytes=" & stagedBytes
                Exit Function
            End If
            ' Never retry a name collision or an unexpected error.
            retryable = IsTransientPDFMoveError(moveError)
        End If
        LogLine "PDF ATTEMPT FAILED", context & " | attempt=" & attempt & "/" & (PDF_RETRIES + 1) & " | " & detail
        If Not retryable Or attempt > PDF_RETRIES Then Exit Function
        If CancelPending() Then Exit Function
        LogLine "PDF RETRY", context & " | delay_ms=" & PDF_RETRY_DELAY_MS
        Sleep PDF_RETRY_DELAY_MS
    Next attempt
End Function

Private Function IsTransientPDFMoveError(ByVal errorCode As Long) As Boolean
    Select Case errorCode
        Case 53, 57, 70, 71, 75, 76
            IsTransientPDFMoveError = True
    End Select
End Function

Private Function MovePDFOnce(ByVal temp As String, ByVal target As String, _
    ByRef errorCode As Long, ByRef detail As String) As Boolean
    On Error GoTo MoveFailed
    ' FSO MoveFile refuses an existing destination. Recheck before every attempt.
    If fs.FileExists(target) Or fs.FolderExists(target) Then
        errorCode = 58
        detail = "Publication blocked: target already exists | target=" & target
        Exit Function
    End If
    fs.MoveFile temp, target
    MovePDFOnce = True
    Exit Function
MoveFailed:
    errorCode = Err.Number
    detail = "Publication failed: VBA " & errorCode & ": " & Err.Description & " | target=" & target
End Function

Private Function ValidPDF(ByVal p As String, ByRef byteCount As Long, ByRef detail As String, ByRef stagedMissing As Boolean) As Boolean
    Dim f As Integer, tailSize As Long, header As String, tail As String
    Dim opened As Boolean, operation As String, errorCode As Long, errorText As String
    On Error GoTo ReadFailed
    stagedMissing = False
    operation = "check staged file"
    If Not fs.FileExists(p) Then
        stagedMissing = True
        detail = "Validation failed: staged PDF not visible"
        Exit Function
    End If
    f = FreeFile
    operation = "open staged PDF for reading"
    Open p For Binary Access Read As #f
    opened = True
    operation = "read PDF length"
    byteCount = LOF(f)
    If byteCount < 12 Then
        detail = "Validation failed: PDF too short | bytes=" & byteCount
        GoTo Done
    End If
    operation = "read PDF header"
    header = Space$(5)
    Get #f, 1, header
    If header <> "%PDF-" Then
        detail = "Validation failed: missing %PDF- header | bytes=" & byteCount
        GoTo Done
    End If
    tailSize = byteCount
    If tailSize > 2048 Then tailSize = 2048
    operation = "read PDF trailer"
    tail = Space$(tailSize)
    Get #f, byteCount - tailSize + 1, tail
    If InStr(1, tail, "%%EOF", vbBinaryCompare) = 0 Then
        detail = "Validation failed: %%EOF missing in last " & tailSize & " bytes | bytes=" & byteCount
        GoTo Done
    End If
    operation = "close staged PDF read handle"
    Close #f
    opened = False
    ValidPDF = True
    Exit Function
ReadFailed:
    errorCode = Err.Number
    errorText = Err.Description
    detail = "Validation I/O failed: " & operation & " | VBA " & errorCode & ": " & errorText & " | bytes=" & byteCount
Done:
    On Error Resume Next
    If opened Then Close #f
End Function

Private Function AvailablePath(ByVal original As String) As String
    Dim folderName As String, stem As String, ext As String, n As Long
    folderName = fs.GetParentFolderName(original)
    stem = fs.GetBaseName(original)
    ext = fs.GetExtensionName(original)
    AvailablePath = original
    Do While fs.FileExists(AvailablePath) Or fs.FolderExists(AvailablePath)
        n = n + 1
        AvailablePath = fs.BuildPath(folderName, stem & "_" & n & "." & ext)
    Loop
End Function

Private Sub LogLine(ByVal status As String, ByVal message As String)
    If report Is Nothing Then Exit Sub
    If Len(logIssue) > 0 Then Exit Sub
    On Error GoTo WriteFailed
    report.WriteLine Format$(Now, "hh:nn:ss") & " | " & status & " | " & message
    Exit Sub
WriteFailed:
    logIssue = "Log write failed: " & Err.Description
    warnings = warnings + 1
End Sub

Private Sub CloseExportLog()
    If report Is Nothing Then Exit Sub
    On Error Resume Next
    Err.Clear
    report.Close
    If Err.Number <> 0 And Len(logIssue) = 0 Then
        logIssue = "Log close failed: " & Err.Description
        warnings = warnings + 1
    End If
    Set report = Nothing
End Sub

Private Function AssemblyWeldmentReason(ByVal doc As SldWorks.ModelDoc2, ByVal cfg As String) As String
    Dim mgr As SldWorks.CustomPropertyManager

    ' Check file-level properties, then only the captured export configuration.
    Set mgr = doc.Extension.CustomPropertyManager("")
    AssemblyWeldmentReason = WeldmentPropertyReason(mgr, "Custom")
    If Len(AssemblyWeldmentReason) > 0 Then Exit Function

    Set mgr = doc.Extension.CustomPropertyManager(cfg)
    AssemblyWeldmentReason = WeldmentPropertyReason(mgr, "Configuration=" & cfg)
End Function

Private Function DrawingHasWeldSymbol(ByRef sheets As Variant) As Boolean
    Dim views As Variant, i As Long, j As Long
    Dim view As SldWorks.View, count As Long
    For i = LBound(sheets) To UBound(sheets)
        views = sheets(i)
        If Not IsArray(views) Then Err.Raise 5, , "Could not enumerate sheet views."
        ' GetViews includes the sheet itself (index zero) as well as model views.
        For j = LBound(views) To UBound(views)
            Set view = views(j)
            If view Is Nothing Then Err.Raise 5, , "Could not read drawing view."
            count = view.GetWeldSymbolCount()
            If count < 0 Then Err.Raise 5, , "Could not count weld symbols."
            If count > 0 Then
                DrawingHasWeldSymbol = True
                Exit Function
            End If
        Next j
    Next i
End Function

Private Function WeldmentPropertyReason(ByVal mgr As SldWorks.CustomPropertyManager, ByVal scope As String) As String
    Dim propNames As Variant, item As Variant
    Dim field As String, value As String
    Dim isFlag As Boolean

    If mgr Is Nothing Then Err.Raise 5, , "Cannot read custom properties: " & scope
    If mgr.Count = 0 Then Exit Function
    propNames = mgr.GetNames
    If Not IsArray(propNames) Then Err.Raise 5, , "Cannot enumerate custom properties: " & scope

    For Each item In propNames
        field = CStr(item)
        isFlag = (StrComp(field, "IsAssyWeld", vbTextCompare) = 0)
        If isFlag Or InStr(1, field, "Description", vbTextCompare) > 0 Then
            value = ReadClassificationProperty(mgr, field, scope)
            If isFlag Then
                If Trim$(value) = "1" Then
                    WeldmentPropertyReason = scope & " | " & field & "=1"
                    Exit Function
                End If
            ElseIf ContainsWeldmentWord(value) Then
                WeldmentPropertyReason = scope & " | " & field & " contains Weldment"
                Exit Function
            End If
        End If
    Next item
End Function

Private Function ReadClassificationProperty(ByVal mgr As SldWorks.CustomPropertyManager, _
    ByVal field As String, ByVal scope As String) As String
    Dim raw As String, evaluated As String, wasResolved As Boolean, linked As Boolean
    Dim result As Long

    ' The configuration is already loaded. Use cached access to avoid activating other configurations.
    result = mgr.Get6(field, True, raw, evaluated, wasResolved, linked)
    Select Case result
        Case swCustomInfoGetResult_CachedValue, swCustomInfoGetResult_ResolvedValue
            If CLng(wasResolved) <> 0 Or Len(evaluated) > 0 Then
                ReadClassificationProperty = evaluated
            Else
                ReadClassificationProperty = raw
            End If
        Case Else
            Err.Raise 5, , "Cannot read custom property " & field & " | " & scope & " | result=" & result
    End Select
End Function

Private Function ContainsWeldmentWord(ByVal value As String) As Boolean
    Dim pos As Long, afterWord As Long
    Dim leftOK As Boolean, rightOK As Boolean
    Const word As String = "Weldment"

    pos = InStr(1, value, word, vbTextCompare)
    Do While pos > 0
        leftOK = True
        rightOK = True
        If pos > 1 Then leftOK = Not IsAlphaNumeric(Mid$(value, pos - 1, 1))
        afterWord = pos + Len(word)
        If afterWord <= Len(value) Then rightOK = Not IsAlphaNumeric(Mid$(value, afterWord, 1))
        If leftOK And rightOK Then
            ContainsWeldmentWord = True
            Exit Function
        End If
        pos = InStr(afterWord, value, word, vbTextCompare)
    Loop
End Function

Private Function IsAlphaNumeric(ByVal ch As String) As Boolean
    IsAlphaNumeric = (ch Like "[A-Za-z0-9]")
End Function

Private Function CancelPending() As Boolean
    Dim hwnd As LongPtr, pid As Long
    On Error Resume Next
    If Not cancelRequested Then
        hwnd = GetForegroundWindow()
        If hwnd <> 0 Then GetWindowThreadProcessId hwnd, pid
        If pid = GetCurrentProcessId() Then
            If (CLng(GetAsyncKeyState(vbKeyEscape)) And &H8001&) <> 0 Then cancelRequested = True
        End If
    End If
    CancelPending = cancelRequested
End Function

Private Function SelectDestination() As String
    Dim handled As Boolean, candidate As String
    Dim shell As Object, selected As Object
    candidate = NativeFolderPicker(handled)
    If handled Then
        SelectDestination = candidate
        Exit Function
    End If
    ' Fallback for a host that does not support the modern folder picker.
    Set shell = CreateObject("Shell.Application")
    Do
        Set selected = shell.BrowseForFolder(0, "Select a destination. Click OK to run the PDF and DXF export." & vbCrLf & SUPPORT_NOTE, &H51, 0)
        If selected Is Nothing Then Exit Function
        candidate = selected.Self.Path
        If fs.FolderExists(candidate) Then
            SelectDestination = candidate
            Exit Function
        End If
        MsgBox "Select an existing filesystem folder." & vbCrLf & SUPPORT_NOTE, vbExclamation
    Loop
End Function

Private Function NativeFolderPicker(ByRef handled As Boolean) As String
    Dim clsid As NativeGUID, iid As NativeGUID, customIID As NativeGUID
    Dim dialog As LongPtr, customDialog As LongPtr, shellItem As LongPtr, pathPtr As LongPtr
    Dim options As Long, hr As Long, n As Long
    Dim title As String, cancellation As String, path As String, support As String
    On Error GoTo Failed
    handled = False
    RequireHR CLSIDFromString(StrPtr("{DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7}"), clsid), "FileOpenDialog CLSID"
    RequireHR CLSIDFromString(StrPtr("{D57C7288-D4AD-4768-BE02-9D969532D960}"), iid), "IFileOpenDialog IID"
    RequireHR CLSIDFromString(StrPtr("{E6FDD21A-163F-4975-9C8C-A69F1BA37034}"), customIID), "IFileDialogCustomize IID"
    RequireHR CoCreateInstance(clsid, 0, 1, iid, dialog), "Create folder dialog"
    If dialog = 0 Then Err.Raise 5, , "Folder dialog was not created."
    ' IFileDialog (IUnknown: 0-2, IModalWindow::Show: 3).
    RequireHR VTableCall(dialog, 10, CLngPtr(VarPtr(options))), "GetOptions"
    options = (options Or &H20 Or &H40 Or &H800) And Not &H200
    ' FOS_PICKFOLDERS, FOS_FORCEFILESYSTEM, FOS_PATHMUSTEXIST; no multi-select.
    RequireHR VTableCall(dialog, 9, CLng(options)), "SetOptions"
    title = "Select PDF and DXF export destination"
    RequireHR VTableCall(dialog, 17, CLngPtr(StrPtr(title))), "SetTitle"
    RequireHR VTableCall(dialog, 0, CLngPtr(VarPtr(customIID)), CLngPtr(VarPtr(customDialog))), "QueryInterface IFileDialogCustomize"
    If customDialog = 0 Then Err.Raise 5, , "Folder dialog customization unavailable."
    Dim runLabel As String
    runLabel = "Select Folder and Run Export"
    RequireHR VTableCall(dialog, 18, CLngPtr(StrPtr(runLabel))), "SetOkButtonLabel"
    cancellation = "Press Esc during export to stop at a safe point."
    support = SUPPORT_NOTE
    RequireHR VTableCall(customDialog, 11, CLng(1003), CLngPtr(StrPtr(cancellation))), "AddText"
    RequireHR VTableCall(customDialog, 11, CLng(1004), CLngPtr(StrPtr(support))), "Add support text"
    hr = VTableCall(dialog, 3, CLngPtr(GetActiveWindow()))
    If hr = &H800704C7 Then
        handled = True
        GoTo Cleanup
    End If
    RequireHR hr, "Show folder dialog"
    RequireHR VTableCall(dialog, 20, CLngPtr(VarPtr(shellItem))), "GetResult"
    If shellItem = 0 Then Err.Raise 5, , "No folder selected."
    ' IShellItem::GetDisplayName(SIGDN_FILESYSPATH).
    RequireHR VTableCall(shellItem, 5, CLng(&H80058000), CLngPtr(VarPtr(pathPtr))), "Get folder path"
    If pathPtr = 0 Then Err.Raise 5, , "No filesystem path returned."
    n = lstrlenW(pathPtr)
    If n < 1 Then Err.Raise 5, , "Empty folder path."
    path = String$(n, vbNullChar)
    CopyMemory ByVal StrPtr(path), ByVal pathPtr, CLngPtr(n) * 2
    If Not fs.FolderExists(path) Then Err.Raise 5, , "Selected folder does not exist."
    NativeFolderPicker = path
    handled = True
    GoTo Cleanup
Failed:
    pickerIssue = CStr(Err.Number) & " | " & Err.Description
    Debug.Print "Modern folder dialog unavailable: " & pickerIssue & " | " & SUPPORT_NOTE
    handled = False
Cleanup:
    On Error Resume Next
    If pathPtr <> 0 Then CoTaskMemFree pathPtr
    If shellItem <> 0 Then Call VTableCall(shellItem, 2)
    If customDialog <> 0 Then Call VTableCall(customDialog, 2)
    If dialog <> 0 Then Call VTableCall(dialog, 2)
End Function

Private Sub RequireHR(ByVal hr As Long, ByVal operation As String)
    If hr <> 0 Then Err.Raise 5, , operation & " | HRESULT=0x" & Hex$(hr)
End Sub

Private Function VTableCall(ByVal instance As LongPtr, ByVal slot As Long, ParamArray arguments() As Variant) As Long
    Dim types() As Integer, pointers() As LongPtr, values() As Variant, result As Variant
    Dim n As Long, i As Long, hr As Long, typePtr As LongPtr, argPtr As LongPtr
    If instance = 0 Then Err.Raise 5, , "Missing Windows dialog interface."
    If slot = 2 Or slot = 27 Then
        n = 0   ' IUnknown::Release and IFileDialogCustomize::EndVisualGroup take no arguments.
    Else
        n = UBound(arguments) + 1
    End If
    If n > 0 Then
        ReDim types(0 To n - 1)
        ReDim pointers(0 To n - 1)
        ReDim values(0 To n - 1)
        For i = 0 To n - 1
            values(i) = arguments(i)
            types(i) = VarType(values(i))
            pointers(i) = VarPtr(values(i))
        Next i
        typePtr = VarPtr(types(0))
        argPtr = VarPtr(pointers(0))
    End If
    ' CC_STDCALL=4, VT_I4=3. Win64 interface slots are eight bytes.
    hr = DispCallFunc(instance, CLngPtr(slot) * 8, 4, 3, n, typePtr, argPtr, result)
    RequireHR hr, "DispCallFunc"
    VTableCall = CLng(result)
End Function


Private Function BuildFailedReport() As String
    Dim rows() As String, i As Long
    ReDim rows(0 To failedExports.Count)
    rows(0) = FAILED_TITLE & " (" & failedExports.Count & ")"
    For i = 1 To failedExports.Count
        rows(i) = failedExports(i)
    Next i
    BuildFailedReport = Join(rows, vbCrLf)
End Function

Private Function BuildMissingReport() As String
    Dim item As Variant, rows() As String, n As Long
    ReDim rows(0 To missing + 7)
    rows(0) = MISSING_TITLE & " (" & missing & ")"
    rows(2) = "ASSEMBLIES (" & missingAssemblies.Count & ")"
    n = 3
    If missingAssemblies.Count = 0 Then
        rows(n) = "(None)": n = n + 1
    End If
    For Each item In missingAssemblies
        rows(n) = fs.GetFileName(CStr(item(0))): n = n + 1
    Next item
    n = n + 1
    rows(n) = "PARTS (" & missingParts.Count & ")": n = n + 1
    If missingParts.Count = 0 Then
        rows(n) = "(None)": n = n + 1
    End If
    For Each item In missingParts
        rows(n) = fs.GetFileName(CStr(item(0))): n = n + 1
    Next item
    ReDim Preserve rows(0 To n)
    BuildMissingReport = Join(rows, vbCrLf)
End Function

Private Function BuildBrokenDimensionReport() As String
    Dim item As Variant, rows() As String, n As Long, suffix As String
    ReDim rows(0 To brokenSheets.Count + dimensionCheckIssues.Count + 5)
    rows(0) = BROKEN_TITLE & " (" & brokenDrawingCount & ")"
    n = 2
    If brokenSheets.Count = 0 Then
        rows(n) = "(None detected)": n = n + 1
    End If
    For Each item In brokenSheets
        suffix = ""
        If Not CBool(item(3)) Then suffix = " (partial scan)"
        rows(n) = fs.GetFileName(CStr(item(0))) & " - " & CStr(item(1)) & _
            " - " & CStr(item(2)) & " broken dimension(s)" & suffix
        n = n + 1
    Next item
    If dimensionCheckIssues.Count > 0 Then
        n = n + 1
        rows(n) = "INCOMPLETE DIMENSION CHECKS (" & dimensionIncompleteCount & " drawings)": n = n + 1
        For Each item In dimensionCheckIssues
            rows(n) = fs.GetFileName(CStr(item(0))) & " - " & CStr(item(1)) & " - " & CStr(item(2))
            n = n + 1
        Next item
    End If
    ReDim Preserve rows(0 To n)
    BuildBrokenDimensionReport = Join(rows, vbCrLf)
End Function

Private Sub ShowCompletionReport(ByVal summary As String, ByVal missingReport As String, ByVal brokenReport As String, ByVal failedReport As String)
    Dim tpl(0 To 11) As Integer, result As LongPtr
    On Error GoTo Fallback
    tpl(0) = &H801: tpl(1) = &H80C8: tpl(7) = 460: tpl(8) = 300
    missingClipboardText = missingReport
    brokenClipboardText = brokenReport
    failedClipboardText = failedReport
    reportDisplayText = summary & vbCrLf & vbCrLf & SUPPORT_NOTE
    If Len(failedReport) > 0 Then reportDisplayText = reportDisplayText & vbCrLf & vbCrLf & failedReport
    If Len(missingReport) > 0 Then reportDisplayText = reportDisplayText & vbCrLf & vbCrLf & missingReport
    If Len(brokenReport) > 0 Then reportDisplayText = reportDisplayText & vbCrLf & vbCrLf & brokenReport
    richModule = LoadLibraryExW(StrPtr("Msftedit.dll"), 0, LOAD_LIBRARY_SEARCH_SYSTEM32)
    result = DialogBoxIndirectParamW(0, tpl(0), GetActiveWindow(), AddressOf CompletionDialogProc, 0)
Fallback:
    On Error Resume Next
    If richModule <> 0 Then FreeLibrary richModule
    richModule = 0
    If result <> 1 Then
        MsgBox summary & vbCrLf & vbCrLf & SUPPORT_NOTE, vbInformation, "PDF and DXF Export"
        If Len(reportPath) > 0 Then Shell "notepad.exe " & Chr$(34) & reportPath & Chr$(34), vbNormalFocus
    End If
    reportDisplayText = "": missingClipboardText = "": brokenClipboardText = "": failedClipboardText = ""
End Sub

Private Sub HighlightReportTitle(ByVal editor As LongPtr, ByVal body As String, ByVal heading As String)
    ' CHARFORMATW (92 bytes), with only the bold and text-color fields enabled.
    Dim fmt(0 To 22) As Long, pos As Long, afterHeading As String
    fmt(0) = 92: fmt(1) = CFM_COLOR Or CFM_BOLD
    fmt(2) = CFE_BOLD: fmt(5) = RGB(200, 0, 0)
    pos = InStr(1, body, heading, vbBinaryCompare)
    Do While pos > 0
        afterHeading = Mid$(body, pos + Len(heading), 2)
        If pos = 1 Or InStrRev(body, vbCr, pos) = pos - 1 Then
            If afterHeading = ": " Or afterHeading = " (" Then
                SendMessageW editor, EM_SETSEL, pos - 1, pos - 1 + Len(heading)
                SendMessageW editor, EM_SETCHARFORMAT, SCF_SELECTION, VarPtr(fmt(0))
            End If
        End If
        pos = InStr(pos + Len(heading), body, heading, vbBinaryCompare)
    Loop
End Sub

Private Function CreateReportText(ByVal h As LongPtr, ByVal cx As Long, ByVal cy As Long) As LongPtr
    Dim editor As LongPtr, body As String
    If richModule <> 0 Then
        editor = CreateWindowExW(&H200, StrPtr("RICHEDIT50W"), 0, &H50210044, 8, 8, cx, cy, h, 10, 0, 0)
    End If
    If editor = 0 Then
        CreateReportText = CreateWindowExW(&H200, StrPtr("EDIT"), StrPtr(reportDisplayText), &H50210844, 8, 8, cx, cy, h, 10, 0, 0)
        Exit Function
    End If
    ' Rich Edit indexes paragraph breaks as a single carriage return.
    body = Replace(reportDisplayText, vbCrLf, vbCr)
    SendMessageW editor, EM_EXLIMITTEXT, 0, Len(body) + 1
    If SetWindowTextW(editor, StrPtr(body)) = 0 Then Exit Function
    HighlightReportTitle editor, body, MISSING_TITLE
    HighlightReportTitle editor, body, BROKEN_TITLE
    HighlightReportTitle editor, body, FAILED_TITLE
    HighlightReportTitle editor, body, "Failures"
    SendMessageW editor, EM_SETSEL, 0, 0
    SendMessageW editor, EM_SCROLLCARET, 0, 0
    If SendMessageW(editor, EM_SETREADONLY, 1, 0) = 0 Then Exit Function
    CreateReportText = editor
End Function

Public Function CompletionDialogProc(ByVal h As LongPtr, ByVal msg As Long, ByVal wp As LongPtr, ByVal lp As LongPtr) As LongPtr
    Dim bounds(0 To 3) As Long, child As LongPtr, buttonId As Long
    On Error GoTo Unavailable
    Select Case msg
        Case WM_INITDIALOG
            SetWindowTextW h, StrPtr("PDF and DXF Export - Completion Report")
            If GetClientRect(h, bounds(0)) = 0 Then GoTo Unavailable
            child = CreateReportText(h, bounds(2) - 16, bounds(3) - 52)
            If child = 0 Then GoTo Unavailable
            If Len(missingClipboardText) > 0 Then
                child = CreateWindowExW(0, StrPtr("BUTTON"), StrPtr("Copy missing list"), &H50010000, 8, bounds(3) - 38, 160, 30, h, 20, 0, 0)
                If child = 0 Then GoTo Unavailable
            End If
            If Len(brokenClipboardText) > 0 Then
                child = CreateWindowExW(0, StrPtr("BUTTON"), StrPtr("Copy broken dimensions"), &H50010000, 176, bounds(3) - 38, 190, 30, h, 21, 0, 0)
                If child = 0 Then GoTo Unavailable
            End If
            If Len(failedClipboardText) > 0 Then
                child = CreateWindowExW(0, StrPtr("BUTTON"), StrPtr("Copy failed list"), &H50010000, 374, bounds(3) - 38, 160, 30, h, 22, 0, 0)
                If child = 0 Then GoTo Unavailable
            End If
            child = CreateWindowExW(0, StrPtr("BUTTON"), StrPtr("OK"), &H50010001, bounds(2) - 98, bounds(3) - 38, 90, 30, h, 1, 0, 0)
            If child = 0 Then GoTo Unavailable
            CompletionDialogProc = 1
        Case WM_CLOSE
            EndDialog h, 1
            CompletionDialogProc = 1
        Case WM_COMMAND
            buttonId = CLng(wp And &HFFFF&)
            If buttonId = 1 Or buttonId = 2 Then
                EndDialog h, 1
                CompletionDialogProc = 1
            ElseIf buttonId = 20 Then
                child = GetDlgItem(h, 20)
                If CopyUnicodeText(h, missingClipboardText) Then
                    SetWindowTextW child, StrPtr("Copied")
                Else
                    SetWindowTextW child, StrPtr("Copy failed - retry")
                End If
                CompletionDialogProc = 1
            ElseIf buttonId = 21 Then
                child = GetDlgItem(h, 21)
                If CopyUnicodeText(h, brokenClipboardText) Then
                    SetWindowTextW child, StrPtr("Copied")
                Else
                    SetWindowTextW child, StrPtr("Copy failed - retry")
                End If
                CompletionDialogProc = 1
            ElseIf buttonId = 22 Then
                child = GetDlgItem(h, 22)
                If CopyUnicodeText(h, failedClipboardText) Then
                    SetWindowTextW child, StrPtr("Copied")
                Else
                    SetWindowTextW child, StrPtr("Copy failed - retry")
                End If
                CompletionDialogProc = 1
            End If
    End Select
    Exit Function
Unavailable:
    EndDialog h, 0
End Function

Private Function CopyUnicodeText(ByVal owner As LongPtr, ByVal value As String) As Boolean
    Dim mem As LongPtr, ptr As LongPtr, size As LongPtr, opened As Boolean
    On Error GoTo Cleanup
    size = CLngPtr(LenB(value)) + 2
    mem = GlobalAlloc(&H42, size)
    If mem = 0 Then GoTo Cleanup
    ptr = GlobalLock(mem)
    If ptr = 0 Then GoTo Cleanup
    If LenB(value) > 0 Then CopyMemory ByVal ptr, ByVal StrPtr(value), CLngPtr(LenB(value))
    GlobalUnlock mem
    ptr = 0
    If OpenClipboard(owner) = 0 Then GoTo Cleanup
    opened = True
    If EmptyClipboard() = 0 Then GoTo Cleanup
    If SetClipboardData(13, mem) = 0 Then GoTo Cleanup
    mem = 0 ' The clipboard owns the memory after successful transfer.
    CopyUnicodeText = True
Cleanup:
    On Error Resume Next
    If opened Then CloseClipboard
    If ptr <> 0 Then GlobalUnlock mem
    If mem <> 0 Then GlobalFree mem
End Function
