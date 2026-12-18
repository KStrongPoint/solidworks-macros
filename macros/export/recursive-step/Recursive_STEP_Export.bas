Attribute VB_Name = "RecursiveSTEPExportBeta02"
Option Explicit

' SOLIDWORKS VBA7 (64-bit). Run from a resolved/supported assembly mode.
' No native SOLIDWORKS documents are saved.
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal id As LongPtr, ByVal ms As Long, ByVal callback As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal id As LongPtr) As Long
Private Declare PtrSafe Function EnumWindows Lib "user32" (ByVal callback As LongPtr, ByVal param As LongPtr) As Long
Private Declare PtrSafe Function EnumChildWindows Lib "user32" (ByVal hwnd As LongPtr, ByVal callback As LongPtr, ByVal param As LongPtr) As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef pid As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function GetWindowTextA Lib "user32" (ByVal hwnd As LongPtr, ByVal buf As String, ByVal size As Long) As Long
Private Declare PtrSafe Function GetClassNameA Lib "user32" (ByVal hwnd As LongPtr, ByVal buf As String, ByVal size As Long) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowEnabled Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function PostMessageA Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wp As LongPtr, ByVal lp As LongPtr) As Long


Private Declare PtrSafe Function TaskDialogIndirect Lib "comctl32.dll" (ByRef config As Byte, ByRef button As Long, ByRef radio As Long, ByRef checked As Long) As Long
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
Private Declare PtrSafe Function GetForegroundWindow Lib "user32.dll" () As LongPtr
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32.dll" (ByVal key As Long) As Integer

Private app As SldWorks.SldWorks
Private fs As Object, seen As Object, names As Object
Private queue As Collection, visibleDocs As Collection, virtualDocs As Collection
Private folder As String, suffix As String, stage As String, reportPath As String
Private partsFolder As String, assembliesFolder As String, weldmentsFolder As String
Private partsStage As String, assembliesStage As String, weldmentsStage As String
Private report As Object
Private timer As LongPtr, noButton As LongPtr, dialogText As String
Private clicked As LongPtr, busy As Boolean
Private declined As Long, exported As Long, failed As Long, recovered As Long
Private toolboxSkipped As Long, promotedSkipped As Long, virtualSkipped As Long
Private suppressedSkipped As Long, duplicateSkipped As Long, virtualExported As Long
Private Const SUPPORT_NOTE As String = "Please notify Kasey Groen of any issues with this macro."
Private pickerIssue As String
Private checkDrawings As Boolean, cancelRequested As Boolean
Private stagedCount As Long, candidateNumber As Long, conflictGroups As Long, conflictFiles As Long, archivedCount As Long
Private drawingsChecked As Long, drawingsMissing As Long, drawingsFailed As Long, drawingsMatched As Long

Private Declare PtrSafe Function DialogBoxIndirectParamW Lib "user32" (ByVal hInst As LongPtr, ByRef tpl As Integer, ByVal owner As LongPtr, ByVal callback As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function EndDialog Lib "user32" (ByVal h As LongPtr, ByVal result As LongPtr) As Long
Private Declare PtrSafe Function SetWindowTextW Lib "user32" (ByVal h As LongPtr, ByVal txt As LongPtr) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal h As LongPtr, ByRef rect As Long) As Long
Private Declare PtrSafe Function CreateWindowExW Lib "user32" (ByVal ex As Long, ByVal cls As LongPtr, ByVal txt As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal parent As LongPtr, ByVal id As LongPtr, ByVal inst As LongPtr, ByVal param As LongPtr) As LongPtr
Private validationText As String, priorIndex As Object

Public Sub main()
    Dim root As SldWorks.ModelDoc2, cfg As SldWorks.Configuration
    Dim comp As SldWorks.Component2, doc As SldWorks.ModelDoc2
    Dim docs As Variant, item As Variant, i As Long, e As Long
    Dim summary As String, stamp As String, candidate As String
    On Error GoTo Fatal
    ' Clear prior run state even if setup fails before a destination is selected.
    validationText = "": Set priorIndex = Nothing
    pickerIssue = "": stage = "": reportPath = "": Set report = Nothing
    cancelRequested = False: checkDrawings = False
    exported = 0: failed = 0: declined = 0: recovered = 0
    toolboxSkipped = 0: promotedSkipped = 0: virtualSkipped = 0
    suppressedSkipped = 0: duplicateSkipped = 0: virtualExported = 0
    drawingsChecked = 0: drawingsMissing = 0: drawingsFailed = 0: drawingsMatched = 0
    stagedCount = 0: candidateNumber = 0: conflictGroups = 0: conflictFiles = 0: archivedCount = 0
    Set app = Application.SldWorks
    Set root = app.ActiveDoc
    If root Is Nothing Then
        MsgBox "Open an assembly first." & vbCrLf & vbCrLf & SUPPORT_NOTE, vbExclamation, "STEP Export"
        Exit Sub
    End If
    If root.GetType <> swDocASSEMBLY Then
        MsgBox "Open an assembly first." & vbCrLf & vbCrLf & SUPPORT_NOTE, vbExclamation, "STEP Export"
        Exit Sub
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = SelectDestination()
    If folder = "" Then Exit Sub
    ' Discard an Escape keystroke from the folder dialog.
    e = GetAsyncKeyState(vbKeyEscape)
    suffix = " - " & Format$(Date, "yyyymmdd") & ".STEP"
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    Set names = CreateObject("Scripting.Dictionary"): names.CompareMode = vbTextCompare
    Set queue = New Collection
    Set visibleDocs = New Collection
    Set virtualDocs = New Collection
    partsStage = "": assembliesStage = "": weldmentsStage = ""
    stamp = Format$(Now, "yyyymmdd_hhnnss")
    candidate = fs.BuildPath(folder, "STEP Export Log - " & stamp & ".txt")
    i = 1
    Do While fs.FileExists(candidate)
        candidate = fs.BuildPath(folder, "STEP Export Log - " & stamp & "_" & i & ".txt")
        i = i + 1
    Loop
    Set report = fs.CreateTextFile(candidate, False, True)
    reportPath = candidate
    LogLine "START", "Version 0.2.0-beta | " & root.GetTitle & " | destination=" & folder
    LogLine "SUPPORT", SUPPORT_NOTE
    If Len(pickerIssue) > 0 Then LogLine "FOLDER PICKER FALLBACK", pickerIssue
    LogLine "OPTIONS", "Check drawings for weld symbols=" & CStr(checkDrawings)
    ResolveAssembly root
    ValidateTree root
    If Len(validationText) > 0 Or CancelPending() Then GoTo Finish
    partsFolder = fs.BuildPath(folder, "Parts")
    assembliesFolder = fs.BuildPath(folder, "Assemblies")
    weldmentsFolder = fs.BuildPath(folder, "Weldments")
    If Not fs.FolderExists(partsFolder) Then fs.CreateFolder partsFolder
    If Not fs.FolderExists(assembliesFolder) Then fs.CreateFolder assembliesFolder
    If Not fs.FolderExists(weldmentsFolder) Then fs.CreateFolder weldmentsFolder
    LogLine "DESTINATIONS", "Parts=" & partsFolder & " | Assemblies=" & assembliesFolder & " | Weldments=" & weldmentsFolder
    stage = fs.BuildPath(folder, "STEP_TEMP_" & fs.GetTempName)
    fs.CreateFolder stage
    partsStage = fs.BuildPath(stage, "Parts")
    assembliesStage = fs.BuildPath(stage, "Assemblies")
    weldmentsStage = fs.BuildPath(stage, "Weldments")
    fs.CreateFolder partsStage
    fs.CreateFolder assembliesStage
    fs.CreateFolder weldmentsStage
    docs = app.GetDocuments
    If IsArray(docs) Then
        For i = LBound(docs) To UBound(docs)
            Set doc = docs(i)
            If doc.Visible Then visibleDocs.Add doc
        Next
    End If
    Set cfg = root.ConfigurationManager.ActiveConfiguration
    Set comp = cfg.GetRootComponent3(True)
    If comp Is Nothing Then Err.Raise 5, , "Cannot read assembly tree."
    CollectChildren comp
    LogLine "QUEUE", CStr(queue.Count) & " unique component candidates, plus active assembly."
    For Each item In queue
        If CancelPending() Then Exit For
        Set comp = item
        ExportOne comp, root
        If Len(validationText) > 0 Then GoTo Finish
    Next
    If Not CancelPending() Then ExportWithRetry root, False
    If Len(validationText) > 0 Then GoTo Finish
    If Not CancelPending() Then PublishPending
    GoTo Finish
Fatal:
    Dim fatalMessage As String
    fatalMessage = "Macro error " & Err.Number & ": " & Err.Description
    RecordFailure fatalMessage
Finish:
    StopMonitor
    On Error Resume Next
    If Not root Is Nothing Then app.ActivateDoc3 ActivationName(root, False), False, swDontRebuildActiveDoc, e
    summary = "Exported and verified: " & exported & vbCrLf & _
              "  Virtual parts exported: " & virtualExported & vbCrLf & _
              "Recovered by retry: " & recovered & vbCrLf & _
              "Failures: " & failed & vbCrLf & vbCrLf & _
              "Intentionally skipped:" & vbCrLf & _
              "  Toolbox files: " & toolboxSkipped & vbCrLf & _
              "  Virtual assembly occurrences: " & virtualSkipped & vbCrLf & _
              "  Promoted assembly occurrences: " & promotedSkipped & vbCrLf & _
              "  Suppressed occurrences: " & suppressedSkipped & vbCrLf & _
              "  Duplicate occurrences: " & duplicateSkipped & vbCrLf & _
              "Warnings declined: " & declined & vbCrLf & _
              "Previous exports archived: " & archivedCount
    If conflictGroups > 0 Then
        summary = summary & vbCrLf & vbCrLf & "WARNING: " & conflictGroups & " filename conflict group(s), " & _
                  conflictFiles & " source models. See CONFLICT entries in the log."
    End If
    If cancelRequested Then
        summary = "EXPORT CANCELLED" & vbCrLf & vbCrLf & summary & vbCrLf & _
                  "Unpublished verified STEP files: " & (stagedCount - exported)
        LogLine "CANCELLED", "Stopped at a safe point. Unpublished files retained under " & stage
    End If
    If checkDrawings Then
        summary = summary & vbCrLf & vbCrLf & _
                  "Drawing weld-symbol check:" & vbCrLf & _
                  "  Inspected: " & drawingsChecked & vbCrLf & _
                  "  Weld symbol matches: " & drawingsMatched & vbCrLf & _
                  "  Missing drawings: " & drawingsMissing & vbCrLf & _
                  "  Inspection/close errors: " & drawingsFailed
    End If
    If Len(stage) > 0 Then
        RemoveEmptyStageFolder partsStage
        RemoveEmptyStageFolder assembliesStage
        RemoveEmptyStageFolder weldmentsStage
        If fs.FolderExists(stage) Then
            If fs.GetFolder(stage).Files.Count = 0 And fs.GetFolder(stage).SubFolders.Count = 0 Then
                RmDir stage
            Else
                LogLine "NOTICE", "Staging folder retained for inspection/recovery: " & stage
            End If
        End If
    End If
    summary = summary & vbCrLf & vbCrLf & SUPPORT_NOTE
    LogLine "SUMMARY", Replace(summary, vbCrLf, " | ")
    If Not report Is Nothing Then report.Close
    Set report = Nothing
    Set queue = Nothing: Set visibleDocs = Nothing: Set virtualDocs = Nothing
    If Len(fatalMessage) > 0 Then summary = Left$(fatalMessage, 240) & vbCrLf & SUPPORT_NOTE & vbCrLf & summary
    If Len(reportPath) > 0 Then summary = "Log: " & reportPath & vbCrLf & vbCrLf & summary
    Set priorIndex = Nothing
    If Len(validationText) > 0 Then
        ShowValidation
        Exit Sub
    End If
    MsgBox summary, IIf(failed > 0 Or drawingsFailed > 0 Or conflictGroups > 0 Or cancelRequested, vbExclamation, vbInformation), "STEP Export V0.2.0-beta"
End Sub

Private Function PromptDrawingCheck(ByRef enabled As Boolean) As Boolean
    Dim title As String, instruction As String, explanation As String, checkboxText As String
    Dim answer As VbMsgBoxResult
    enabled = False
    title = "STEP Export Options"
    instruction = "Optional weldment classification"
    checkboxText = "Check drawings for weld symbols"
    explanation = "Improves weldment classification accuracy for older designs but significantly increases export time." & vbCrLf & _
                  "Press Esc during export to stop at a safe point." & vbCrLf & SUPPORT_NOTE
#If Win64 Then
    ' TASKDIALOGCONFIG is byte-packed (160 bytes on x64); VBA UDTs insert padding.
    ' Build the native structure explicitly to keep this a single-module macro.
    Dim config(0 To 159) As Byte
    Dim size As Long, flags As Long, buttons As Long, defaultButton As Long
    Dim p As LongPtr, hr As Long, pressed As Long, radio As Long, checked As Long
    On Error GoTo Fallback
    size = 160
    flags = &H8              ' TDF_ALLOW_DIALOG_CANCELLATION
    buttons = &H9            ' TDCBF_OK_BUTTON | TDCBF_CANCEL_BUTTON
    defaultButton = 1        ' IDOK
    CopyMemory config(0), size, 4
    p = GetActiveWindow(): CopyMemory config(4), p, 8
    CopyMemory config(20), flags, 4
    CopyMemory config(24), buttons, 4
    p = StrPtr(title): CopyMemory config(28), p, 8
    p = StrPtr(instruction): CopyMemory config(44), p, 8
    p = StrPtr(explanation): CopyMemory config(52), p, 8
    CopyMemory config(72), defaultButton, 4
    p = StrPtr(checkboxText): CopyMemory config(92), p, 8
    hr = TaskDialogIndirect(config(0), pressed, radio, checked)
    If hr <> 0 Then GoTo Fallback
    If pressed = 1 Then
        enabled = (checked <> 0)
        PromptDrawingCheck = True
    End If
    Exit Function
Fallback:
    ' A host without Common Controls v6 still offers the same explicit opt-in.
    On Error GoTo 0
#End If
    answer = MsgBox(checkboxText & "?" & vbCrLf & vbCrLf & explanation, vbYesNoCancel Or vbQuestion Or vbDefaultButton2, title)
    If answer = vbCancel Then Exit Function
    enabled = (answer = vbYes)
    PromptDrawingCheck = True
End Function

Private Sub RemoveEmptyStageFolder(ByVal path As String)
    On Error Resume Next
    If Len(path) = 0 Then Exit Sub
    If Not fs.FolderExists(path) Then Exit Sub
    If fs.GetFolder(path).Files.Count = 0 And fs.GetFolder(path).SubFolders.Count = 0 Then
        RmDir path
    End If
End Sub

Private Sub CollectChildren(ByVal parent As SldWorks.Component2)
    Dim children As Variant, c As SldWorks.Component2, i As Long
    children = parent.GetChildren
    If Not IsArray(children) Then Exit Sub
    For i = LBound(children) To UBound(children)
        If CancelPending() Then Exit For
        Set c = children(i)
        CollectComponent c
    Next
End Sub

Private Sub CollectComponent(ByVal c As SldWorks.Component2)
    Dim doc As SldWorks.ModelDoc2, cfg As SldWorks.Configuration
    Dim p As String, key As String, isV As Boolean, typ As Long
    Dim detail As String
    On Error GoTo FailedCollect
    detail = c.Name2
    If c.IsSuppressed Then
        suppressedSkipped = suppressedSkipped + 1
        LogLine "SKIP SUPPRESSED", detail
        Exit Sub
    End If
    isV = c.IsVirtual
    p = c.GetPathName
    Set doc = c.GetModelDoc2
    If Not doc Is Nothing Then
        typ = doc.GetType
    ElseIf LCase$(Right$(p, 7)) = ".sldasm" Then
        typ = swDocASSEMBLY
    ElseIf LCase$(Right$(p, 7)) = ".sldprt" Then
        typ = swDocPART
    Else
        Err.Raise 5, , "Cannot identify component type."
    End If
    ' Always walk the children before deciding whether the assembly itself is eligible.
    If typ = swDocASSEMBLY Then
        CollectChildren c
        If isV Then
            virtualSkipped = virtualSkipped + 1
            LogLine "SKIP VIRTUAL ASSEMBLY", detail
            Exit Sub
        End If
        If doc Is Nothing Then Err.Raise 5, , "Cannot inspect BOM setting."
        Set cfg = doc.GetConfigurationByName(c.ReferencedConfiguration)
        If cfg Is Nothing Then Err.Raise 5, , "Cannot inspect referenced BOM configuration."
        If cfg.ChildComponentDisplayInBOM = swChildComponent_Promote Then
            promotedSkipped = promotedSkipped + 1
            LogLine "SKIP PROMOTED ASSEMBLY", detail
            Exit Sub
        End If
    End If
    If typ <> swDocPART And typ <> swDocASSEMBLY Then Err.Raise 5, , "Unsupported document type."
    If isV Or Len(p) = 0 Then
        If doc Is Nothing Then Err.Raise 5, , "Virtual/unsaved part is not loaded."
        If typ <> swDocPART Then Err.Raise 5, , "Unsaved non-virtual assembly has no path."
        ' Identify internal parts by the actual loaded model, not the occurrence name.
        If ContainsDoc(virtualDocs, doc) Then
            duplicateSkipped = duplicateSkipped + 1
            LogLine "SKIP DUPLICATE", detail
            Exit Sub
        End If
        virtualDocs.Add doc
    Else
        key = p
        If seen.Exists(key) Then
            duplicateSkipped = duplicateSkipped + 1
            LogLine "SKIP DUPLICATE", detail & " | " & p
            Exit Sub
        End If
        seen.Add key, True
    End If
    queue.Add c
    Exit Sub
FailedCollect:
    RecordFailure "Collect | " & detail & " | " & p & " | VBA " & Err.Number & ": " & Err.Description
End Sub

Private Function SameDoc(ByVal a As SldWorks.ModelDoc2, ByVal b As SldWorks.ModelDoc2) As Boolean
    If a Is Nothing Or b Is Nothing Then Exit Function
    If a Is b Then
        SameDoc = True
        Exit Function
    End If
    If app.IsSame(a, b) = swObjectSame Then
        SameDoc = True
    ElseIf a.GetType = b.GetType Then
        If Len(a.GetPathName) > 0 Then
            SameDoc = (StrComp(a.GetPathName, b.GetPathName, vbTextCompare) = 0)
        End If
    End If
End Function

Private Function ContainsDoc(ByVal items As Collection, ByVal doc As SldWorks.ModelDoc2) As Boolean
    Dim item As Variant, other As SldWorks.ModelDoc2
    For Each item In items
        Set other = item
        If SameDoc(doc, other) Then ContainsDoc = True: Exit Function
    Next
End Function

Private Sub ExportOne(ByVal c As SldWorks.Component2, ByVal root As SldWorks.ModelDoc2)
    Dim doc As SldWorks.ModelDoc2, active As SldWorks.ModelDoc2
    Dim typ As Long, e As Long, w As Long, isV As Boolean
    Dim closeAfter As Boolean, title As String, p As String, detail As String
    On Error GoTo FailedOne
    detail = c.Name2
    p = c.GetPathName
    isV = c.IsVirtual Or Len(p) = 0
    Set doc = c.GetModelDoc2
    If doc Is Nothing And Not isV Then Set doc = app.GetOpenDocumentByName(p)
    If doc Is Nothing Then
        If isV Then Err.Raise 5, , "Internal part is not loaded."
        If LCase$(Right$(p, 7)) = ".sldasm" Then
            typ = swDocASSEMBLY
        Else
            typ = swDocPART
        End If
        Set doc = app.OpenDoc6(p, typ, swOpenDocOptions_Silent Or swOpenDocOptions_ReadOnly, "", e, w)
        LogLine "OPEN", p & " | error=" & e & " | warning=" & w
    End If
    If doc Is Nothing Then Err.Raise 5, , "Cannot load model. Open error=" & e & ", warning=" & w
    closeAfter = Not ContainsDoc(visibleDocs, doc)
    title = ActivationName(doc, isV)
    If doc.GetType = swDocPART Then
        If doc.Extension.ToolboxPartType <> 0 Then
            toolboxSkipped = toolboxSkipped + 1
            LogLine "SKIP TOOLBOX", detail & " | " & p
            GoTo Cleanup
        End If
    End If
    ExportWithRetry doc, isV
    GoTo Cleanup
FailedOne:
    RecordFailure "Load/check | " & detail & " | " & p & " | VBA " & Err.Number & ": " & Err.Description
Cleanup:
    StopMonitor
    On Error Resume Next
    Set active = app.ActivateDoc3(ActivationName(root, False), False, swDontRebuildActiveDoc, e)
    If closeAfter And Len(title) > 0 Then
        Err.Clear
        If doc.Visible Then app.CloseDoc title
        If Err.Number <> 0 Then LogLine "NOTICE", "Close failed: " & title & " | " & Err.Description
    End If
    Set active = Nothing: Set doc = Nothing
End Sub

Private Sub ExportWithRetry(ByVal doc As SldWorks.ModelDoc2, ByVal isV As Boolean)
    Dim target As String, tempFile As String, detail As String, cfg As String
    Dim outputFolder As String, stagingFolder As String, weldmentReason As String
    Dim attempt As Long, reason As String, stem As String, workDir As String
    Dim exportGroup As Collection, entry As Object
    On Error GoTo FailedSetup
    If CancelPending() Then Exit Sub
    detail = doc.GetPathName
    If Len(detail) = 0 Then detail = doc.GetTitle
    cfg = doc.ConfigurationManager.ActiveConfiguration.Name
    Select Case doc.GetType
        Case swDocPART
            outputFolder = partsFolder
            stagingFolder = partsStage
        Case swDocASSEMBLY
            weldmentReason = AssemblyWeldmentReason(doc, cfg)
            If Len(weldmentReason) = 0 And checkDrawings Then
                weldmentReason = DrawingWeldmentReason(doc)
            End If
            If Len(weldmentReason) > 0 Then
                outputFolder = weldmentsFolder
                stagingFolder = weldmentsStage
                LogLine "CLASSIFY WELDMENT", detail & " | " & weldmentReason
            Else
                outputFolder = assembliesFolder
                stagingFolder = assembliesStage
                LogLine "CLASSIFY ASSEMBLY", detail & " | no qualifying weldment match"
            End If
        Case Else
            Err.Raise 5, , "Unsupported export document type."
    End Select
    stem = OutputStem(doc, isV)
    target = fs.BuildPath(outputFolder, stem & suffix)
    ' Register every candidate before staging; all matching source models share a group.
    If names.Exists(target) Then
        Set exportGroup = names(target)
    Else
        Set exportGroup = New Collection
        names.Add target, exportGroup
    End If
    Set entry = CreateObject("Scripting.Dictionary")
    entry.Add "detail", detail
    entry.Add "folder", outputFolder
    entry.Add "stem", stem
    entry.Add "target", target
    entry.Add "ready", False
    entry.Add "virtual", isV
    entry.Add "attempt", 0
    entry.Add "temp", ""
    entry.Add "workdir", ""
    exportGroup.Add entry
    candidateNumber = candidateNumber + 1
    workDir = fs.BuildPath(stagingFolder, Format$(candidateNumber, "0000"))
    fs.CreateFolder workDir
    tempFile = fs.BuildPath(workDir, fs.GetFileName(target))
    entry("workdir") = workDir
    entry("temp") = tempFile
    If CancelPending() Then
        RemoveEmptyStageFolder workDir
        Exit Sub
    End If
    For attempt = 1 To 2
        reason = ""
        LogLine "ATTEMPT " & attempt, detail & " | configuration=" & cfg & " | target=" & target
        If ExportAttempt(doc, cfg, tempFile, attempt, reason) Then
            entry("ready") = True
            entry("attempt") = attempt
            stagedCount = stagedCount + 1
            LogLine "STAGED", tempFile & " | source=" & detail & " | attempt=" & attempt
            Exit Sub
        End If
        If Len(validationText) > 0 Then Exit Sub
        If cancelRequested And Len(reason) = 0 Then
            RemoveEmptyStageFolder workDir
            Exit Sub
        End If
        LogLine "ATTEMPT FAILED", detail & " | " & reason
        If CancelPending() Then Exit For
    Next
    RecordFailure detail & " | configuration=" & cfg & " | target=" & target & " | " & reason
    On Error Resume Next
    If fs.FileExists(tempFile) Then fs.DeleteFile tempFile, True
    RemoveEmptyStageFolder workDir
    Exit Sub
FailedSetup:
    RecordFailure "Export setup | " & detail & " | VBA " & Err.Number & ": " & Err.Description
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

Private Function DrawingWeldmentReason(ByVal doc As SldWorks.ModelDoc2) As String
    Dim modelPath As String, drawingPath As String, title As String, detail As String
    Dim drawing As SldWorks.ModelDoc2, drawingDoc As SldWorks.DrawingDoc
    Dim e As Long, w As Long, openedHere As Boolean, found As Boolean
    On Error GoTo ScanFailed
    ' Defensive guard; the caller only invokes this for assemblies without property matches.
    If Not checkDrawings Or doc.GetType <> swDocASSEMBLY Then Exit Function
    modelPath = doc.GetPathName
    detail = doc.GetTitle
    If Len(modelPath) = 0 Then
        drawingsMissing = drawingsMissing + 1
        LogLine "DRAWING MISSING", detail & " | model has no saved path"
        Exit Function
    End If
    drawingPath = fs.BuildPath(fs.GetParentFolderName(modelPath), fs.GetBaseName(modelPath) & ".SLDDRW")
    If Not fs.FileExists(drawingPath) Then
        drawingsMissing = drawingsMissing + 1
        LogLine "DRAWING MISSING", drawingPath
        Exit Function
    End If

    LogLine "DRAWING CHECK", drawingPath
    Set drawing = app.GetOpenDocumentByName(drawingPath)
    If drawing Is Nothing Then
        Set drawing = app.OpenDoc6(drawingPath, swDocDRAWING, swOpenDocOptions_Silent Or swOpenDocOptions_ReadOnly, "", e, w)
        LogLine "DRAWING OPEN", drawingPath & " | error=" & e & " | warning=" & w
        If drawing Is Nothing Then Err.Raise 5, , "Cannot open drawing. Error=" & e & ", warning=" & w
        If StrComp(drawing.GetPathName, drawingPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Unexpected drawing returned by OpenDoc6."
        openedHere = True
        title = drawing.GetTitle
        If e <> 0 Then Err.Raise 5, , "Drawing open reported error=" & e
    End If
    If drawing.GetType <> swDocDRAWING Then Err.Raise 5, , "Opened document is not a drawing."
    If StrComp(drawing.GetPathName, drawingPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Drawing path does not match requested file."
    Set drawingDoc = drawing
    found = DrawingHasWeldSymbol(drawingDoc)
    drawingsChecked = drawingsChecked + 1
    If found Then
        drawingsMatched = drawingsMatched + 1
        LogLine "DRAWING WELD SYMBOL", drawingPath
        DrawingWeldmentReason = "Native weld symbol found in " & drawingPath
    Else
        LogLine "DRAWING NO WELD SYMBOL", drawingPath
    End If
    GoTo Cleanup

ScanFailed:
    drawingsFailed = drawingsFailed + 1
    detail = "VBA " & Err.Number & ": " & Err.Description
    On Error Resume Next
    LogLine "DRAWING CHECK FAILED", drawingPath & " | " & detail & " | export as ordinary assembly"
Cleanup:
    On Error Resume Next
    Set drawingDoc = Nothing
    If openedHere And Len(title) > 0 Then
        Err.Clear
        app.CloseDoc title
        If Err.Number <> 0 Then
            drawingsFailed = drawingsFailed + 1
            LogLine "DRAWING CLOSE FAILED", drawingPath & " | " & Err.Description
        End If
    End If
    Set drawing = Nothing
End Function

Private Function DrawingHasWeldSymbol(ByVal drawing As SldWorks.DrawingDoc) As Boolean
    Dim sheets As Variant, views As Variant, i As Long, j As Long
    Dim view As SldWorks.View, count As Long
    sheets = drawing.GetViews
    If Not IsArray(sheets) Then Err.Raise 5, , "Could not enumerate drawing sheets."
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

Private Function ExportAttempt(ByVal doc As SldWorks.ModelDoc2, ByVal cfg As String, _
    ByVal tempFile As String, ByVal attempt As Long, _
    ByRef reason As String) As Boolean
    Dim active As SldWorks.ModelDoc2, activated As SldWorks.ModelDoc2
    Dim e As Long, w As Long, a As Long, saveResult As Long, rebuildOK As Boolean
    Dim phase As String, check As String, beforeDeclined As Long
    Dim restored As Boolean, rebuildResult As Long
    On Error GoTo FailedAttempt
    phase = "Clear staging file"
    If fs.FileExists(tempFile) Then fs.DeleteFile tempFile, True
    phase = "Activate document"
    Set activated = app.ActivateDoc3(ActivationName(doc, Not fs.FileExists(doc.GetPathName)), False, swDontRebuildActiveDoc, a)
    Set active = app.ActiveDoc
    If Not SameDoc(doc, active) Then Err.Raise 5, , "Wrong or missing active document. Activation code=" & a
    LogLine "ACTIVATE", active.GetTitle & " | code=" & a
    phase = "Restore captured configuration"
    restored = RestoreExportConfiguration(active, cfg)
    phase = "Resolve/rebuild"
    If active.GetType = swDocASSEMBLY Then ResolveAssembly active
    If restored Or active.Extension.NeedsRebuild2 <> 0 Then
        ' Rebuild the restored configuration without saving the native model.
        rebuildResult = CLng(active.EditRebuild3())
        LogLine "CONFIGURATION REBUILD", active.GetTitle & " | configuration=" & cfg & " | raw=" & rebuildResult
        If rebuildResult = 0 Then BlockExport active.GetTitle, "Rebuild failed: " & cfg
    End If
    If attempt = 2 Then
        rebuildOK = active.ForceRebuild3(False)
        LogLine "RETRY REBUILD", active.GetTitle & " | result=" & CStr(rebuildOK)
        If CLng(rebuildOK) = 0 Then BlockExport active.GetTitle, "Retry rebuild failed: " & cfg
    End If
    phase = "Final rebuild validation"
    CheckProblems active
    If Len(validationText) > 0 Then Exit Function
    phase = "Verify captured configuration"
    active.ClearSelection2 True
    VerifyExportConfiguration doc, cfg
    If CancelPending() Then Exit Function
    phase = "STEP SaveAs"
    clicked = 0
    beforeDeclined = declined
    timer = SetTimer(0, 0, 200, AddressOf TimerProc)
    If timer = 0 Then Err.Raise 5, , "Cannot start warning monitor."
    ' Accept either 1 or -1 as a successful COM Boolean return.
    ' Do not apply VBA's bitwise Not to a value from the SOLIDWORKS API.
    saveResult = CLng(active.Extension.SaveAs(tempFile, swSaveAsCurrentVersion, swSaveAsOptions_Silent, Nothing, e, w))
    StopMonitor
    check = StepCheck(tempFile)
    LogLine "SAVE RESULT", "return=" & CStr(saveResult <> 0) & " | raw=" & saveResult & " | error=" & e & " (0x" & Hex$(e) & _
            ") | warning=" & w & " (0x" & Hex$(w) & ") | declined dialogs=" & _
            (declined - beforeDeclined) & " | staged output=" & check
    If saveResult = 0 Or e <> 0 Or check <> "OK" Then
        reason = "SaveAs=" & CStr(saveResult <> 0) & "; raw=" & saveResult & "; error=" & e & "; warning=" & w & "; output=" & check
        If saveResult = 0 And e = 0 And w = 0 Then reason = reason & "; SOLIDWORKS supplied no diagnostic code"
        Exit Function
    End If
    ExportAttempt = True
    Exit Function
FailedAttempt:
    If phase = "Final rebuild validation" Or phase = "Resolve/rebuild" Then BlockExport doc.GetTitle, phase & " failed: " & Err.Description
    reason = phase & " | VBA " & Err.Number & ": " & Err.Description & _
             " | activation=" & a & " | save error=" & e & " | save warning=" & w
    StopMonitor
End Function

Private Function RestoreExportConfiguration(ByVal doc As SldWorks.ModelDoc2, ByVal expected As String) As Boolean
    Dim actual As String, result As Long
    actual = doc.ConfigurationManager.ActiveConfiguration.Name
    If StrComp(actual, expected, vbTextCompare) = 0 Then Exit Function

    LogLine "CONFIGURATION CHANGED", doc.GetTitle & " | expected=" & expected & " | actual=" & actual
    ' Only restore the configuration captured before activation; never select a different one.
    result = CLng(doc.ShowConfiguration2(expected))
    actual = doc.ConfigurationManager.ActiveConfiguration.Name
    LogLine "CONFIGURATION RESTORE", doc.GetTitle & " | expected=" & expected & " | actual=" & actual & " | raw=" & result
    If result = 0 Or StrComp(actual, expected, vbTextCompare) <> 0 Then
        Err.Raise 5, , "Could not restore configuration " & expected & "; active configuration=" & actual & "; return=" & result
    End If
    RestoreExportConfiguration = True
End Function

Private Sub VerifyExportConfiguration(ByVal doc As SldWorks.ModelDoc2, ByVal expected As String)
    Dim active As SldWorks.ModelDoc2, actual As String
    Set active = app.ActiveDoc
    If Not SameDoc(doc, active) Then Err.Raise 5, , "Wrong or missing active document before STEP export."
    actual = active.ConfigurationManager.ActiveConfiguration.Name
    If StrComp(actual, expected, vbTextCompare) <> 0 Then
        Err.Raise 5, , "Configuration changed before STEP export; expected=" & expected & "; actual=" & actual
    End If
    LogLine "CONFIGURATION VERIFIED", active.GetTitle & " | configuration=" & actual
End Sub

Private Function StepCheck(ByVal fileName As String) As String
    Dim n As Integer, length As Long, sample As Long, opened As Boolean
    Dim head As String, tail As String
    On Error GoTo CheckFailed
    If Not fs.FileExists(fileName) Then StepCheck = "missing": Exit Function
    n = FreeFile
    Open fileName For Binary Access Read As #n
    opened = True
    length = LOF(n)
    If length < 40 Then
        StepCheck = "empty or too short (" & length & " bytes)"
    Else
        sample = length
        If sample > 4096 Then sample = 4096
        head = Space$(sample): tail = Space$(sample)
        Get #n, 1, head
        Get #n, length - sample + 1, tail
        If InStr(1, head, "ISO-10303-21;", vbTextCompare) = 0 Then
            StepCheck = "missing STEP header"
        ElseIf InStr(1, tail, "END-ISO-10303-21;", vbTextCompare) = 0 Then
            StepCheck = "missing STEP end marker"
        Else
            StepCheck = "OK"
        End If
    End If
    Close #n
    Exit Function
CheckFailed:
    StepCheck = "verification error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If opened Then Close #n
End Function

Private Sub PublishPending()
    Dim key As Variant, exportGroup As Collection, entry As Object, i As Long
    Dim publicationGroups As Object, publicationGroup As Collection, groupKey As String, member As Variant
    Set publicationGroups = CreateObject("Scripting.Dictionary")
    publicationGroups.CompareMode = vbTextCompare
    Set priorIndex = CreateObject("Scripting.Dictionary")
    priorIndex.CompareMode = vbTextCompare
    ' Finalize all names before touching existing exports.
    For Each key In names.Keys
        If CancelPending() Then Exit Sub
        Set exportGroup = names(key)
        If exportGroup.Count > 1 Then
            conflictGroups = conflictGroups + 1
            conflictFiles = conflictFiles + exportGroup.Count
            For i = 1 To exportGroup.Count
                Set entry = exportGroup(i)
                entry("target") = fs.BuildPath(entry("folder"), fs.GetBaseName(CStr(key)) & " - conflict " & Format$(i, "00") & ".STEP")
                LogLine "CONFLICT", entry("detail") & " | assigned=" & entry("target")
            Next i
        End If
        ' Parts have a separate filename namespace. Assemblies and Weldments share
        ' a publication transaction so a same-stem replacement in either folder
        ' cannot archive another newly published member of the same run.
        Set entry = exportGroup(1)
        If StrComp(CStr(entry("folder")), partsFolder, vbTextCompare) = 0 Then
            groupKey = "PART|" & CStr(entry("stem"))
        Else
            groupKey = "ASSEMBLY|" & CStr(entry("stem"))
        End If
        If publicationGroups.Exists(groupKey) Then
            Set publicationGroup = publicationGroups(groupKey)
        Else
            Set publicationGroup = New Collection
            publicationGroups.Add groupKey, publicationGroup
        End If
        For Each member In exportGroup
            publicationGroup.Add member
        Next member
    Next key
    For Each key In publicationGroups.Keys
        If CancelPending() Then Exit For
        Set publicationGroup = publicationGroups(key)
        PublishGroup publicationGroup
    Next key
End Sub

Private Sub PublishGroup(ByVal exportGroup As Collection)
    Dim entry As Object, member As Variant, item As Variant, prior As Collection
    Dim oldMoves As Collection, newMoves As Collection, pair As Object
    Dim first As Object, source As String, dest As String, archive As String
    Dim check As String, reason As String, i As Long, allReady As Boolean
    On Error GoTo Rollback
    Set oldMoves = New Collection
    Set newMoves = New Collection
    Set first = exportGroup(1)
    allReady = True
    For Each member In exportGroup
        Set entry = member
        If Not CBool(entry("ready")) Then allReady = False
    Next member
    If Not allReady Then
        ' Do not replace an ambiguous prior export if any colliding source failed.
        For Each member In exportGroup
            Set entry = member
            If CBool(entry("ready")) Then RecordFailure "Publish withheld; another source in publication group failed | " & entry("detail") & " | verified staging=" & entry("temp")
        Next member
        Exit Sub
    End If
    ' Verify every staged replacement again before making any archive changes.
    For Each member In exportGroup
        Set entry = member
        check = StepCheck(CStr(entry("temp")))
        If check <> "OK" Then Err.Raise 5, , "Staged verification failed: " & entry("temp") & " | " & check
    Next member
    Set prior = PriorPublicationExports(CStr(first("folder")), CStr(first("stem")))
    If CancelPending() Then Exit Sub
    If prior.Count > 0 Then
        For Each item In prior
            source = CStr(item)
            ' Keep prior exports in the Archive belonging to their original category.
            archive = fs.BuildPath(fs.GetParentFolderName(source), "Archive")
            If Not fs.FolderExists(archive) Then fs.CreateFolder archive
            dest = UniqueArchivePath(archive, source)
            Set pair = CreateObject("Scripting.Dictionary")
            pair.Add "source", source
            pair.Add "destination", dest
            pair.Add "moved", False
            oldMoves.Add pair
            fs.MoveFile source, dest
            pair("moved") = True
            LogLine "ARCHIVE", source & " -> " & dest
        Next item
    End If
    For Each member In exportGroup
        Set entry = member
        source = CStr(entry("temp"))
        dest = CStr(entry("target"))
        If fs.FileExists(dest) Or fs.FolderExists(dest) Then Err.Raise 5, , "Output appeared during publication: " & dest
        Set pair = CreateObject("Scripting.Dictionary")
        pair.Add "source", source
        pair.Add "destination", dest
        pair.Add "moved", False
        newMoves.Add pair
        fs.MoveFile source, dest
        pair("moved") = True
        check = StepCheck(dest)
        If check <> "OK" Then Err.Raise 5, , "Final verification failed: " & dest & " | " & check
    Next member
    ' Transaction complete: all new files installed and verified.
    On Error Resume Next
    archivedCount = archivedCount + oldMoves.Count
    For Each member In exportGroup
        Set entry = member
        exported = exported + 1
        If CBool(entry("virtual")) Then virtualExported = virtualExported + 1
        If CLng(entry("attempt")) = 2 Then recovered = recovered + 1
        LogLine "SUCCESS", entry("target") & " | bytes=" & fs.GetFile(entry("target")).Size & " | attempt=" & entry("attempt")
        CleanProcessorHeader CStr(entry("temp"))
        RemoveEmptyStageFolder CStr(entry("workdir"))
    Next member
    Exit Sub
Rollback:
    reason = "Publication | VBA " & Err.Number & ": " & Err.Description
    On Error Resume Next
    ' Undo new publication first, then restore original files from Archive.
    If Not newMoves Is Nothing Then
        For i = newMoves.Count To 1 Step -1
            Set pair = newMoves(i)
            If CBool(pair("moved")) Then
                Err.Clear
                fs.MoveFile pair("destination"), pair("source")
                If Err.Number <> 0 Then LogLine "ROLLBACK FAILED", pair("destination") & " | " & Err.Description
            End If
        Next i
    End If
    If Not oldMoves Is Nothing Then
        For i = oldMoves.Count To 1 Step -1
            Set pair = oldMoves(i)
            If CBool(pair("moved")) Then
                Err.Clear
                fs.MoveFile pair("destination"), pair("source")
                If Err.Number <> 0 Then LogLine "ROLLBACK FAILED", "Previous export retained at " & pair("destination") & " | " & Err.Description
            End If
        Next i
    End If
    For Each member In exportGroup
        Set entry = member
        If CBool(entry("ready")) Then RecordFailure reason & " | " & entry("detail") & " | stage=" & entry("temp")
    Next member
End Sub

Private Function PriorPublicationExports(ByVal outputFolder As String, ByVal stem As String) As Collection
    Dim found As Collection, prior As Collection, item As Variant
    Set found = New Collection
    If StrComp(outputFolder, partsFolder, vbTextCompare) = 0 Then
        Set PriorPublicationExports = PriorExports(partsFolder, stem)
        Exit Function
    End If
    Set prior = PriorExports(assembliesFolder, stem)
    For Each item In prior
        found.Add item
    Next item
    If Not CancelPending() Then
        Set prior = PriorExports(weldmentsFolder, stem)
        For Each item In prior
            found.Add item
        Next item
    End If
    Set PriorPublicationExports = found
End Function

Private Function PriorExports(ByVal outputFolder As String, ByVal stem As String) As Collection
    Dim stepItem As Object, found As Collection, idx As Object, existingName As String, splitAt As Long, candidate As String
    If Not priorIndex.Exists(outputFolder) Then
        Set idx = CreateObject("Scripting.Dictionary")
        idx.CompareMode = vbTextCompare
        For Each stepItem In fs.GetFolder(outputFolder).Files
            If CancelPending() Then
                Set PriorExports = New Collection
                Exit Function
            End If
            existingName = stepItem.Name
            splitAt = InStrRev(existingName, " - ")
            If splitAt > 1 Then
                If LCase$(Mid$(existingName, splitAt + 3, 9)) = "conflict " Then splitAt = InStrRev(existingName, " - ", splitAt - 1)
                If splitAt > 1 Then
                    candidate = Left$(existingName, splitAt - 1)
                    If IsPriorExport(existingName, candidate) Then
                        If Not idx.Exists(candidate) Then
                            Set found = New Collection
                            idx.Add candidate, found
                        End If
                        Set found = idx(candidate)
                        found.Add CStr(stepItem.Path)
                    End If
                End If
            End If
        Next
        priorIndex.Add outputFolder, idx
    End If
    Set idx = priorIndex(outputFolder)
    If idx.Exists(stem) Then
        Set PriorExports = idx(stem)
    Else
        Set PriorExports = New Collection
    End If
End Function

Private Function IsPriorExport(ByVal fileName As String, ByVal stem As String) As Boolean
    Dim fileStem As String, rest As String, prefix As String, sequence As String
    If StrComp(fs.GetExtensionName(fileName), "STEP", vbTextCompare) <> 0 Then Exit Function
    fileStem = fs.GetBaseName(fileName)
    prefix = stem & " - "
    If StrComp(Left$(fileStem, Len(prefix)), prefix, vbTextCompare) <> 0 Then Exit Function
    rest = Mid$(fileStem, Len(prefix) + 1)
    If Len(rest) < 8 Then Exit Function
    If Not IsExportDate(Left$(rest, 8)) Then Exit Function
    If Len(rest) = 8 Then
        IsPriorExport = True
        Exit Function
    End If
    If StrComp(Mid$(rest, 9, 12), " - conflict ", vbTextCompare) <> 0 Then Exit Function
    sequence = Mid$(rest, 21)
    If Len(sequence) < 2 Then Exit Function
    If Not (sequence Like String$(Len(sequence), "#")) Then Exit Function
    If Len(sequence) > 2 And Left$(sequence, 1) = "0" Then Exit Function
    IsPriorExport = (sequence <> "00")
End Function

Private Function IsExportDate(ByVal stamp As String) As Boolean
    Dim stampDate As Date
    On Error GoTo InvalidDate
    If Not (stamp Like "########") Then Exit Function
    stampDate = DateSerial(CInt(Left$(stamp, 4)), CInt(Mid$(stamp, 5, 2)), CInt(Right$(stamp, 2)))
    ' DateSerial normalizes out-of-range months and days. Require an exact round trip.
    IsExportDate = (Format$(stampDate, "yyyymmdd") = stamp)
    Exit Function
InvalidDate:
    IsExportDate = False
End Function

Private Function UniqueArchivePath(ByVal archive As String, ByVal source As String) As String
    Dim fileStem As String, ext As String, candidate As String, i As Long
    fileStem = fs.GetBaseName(source)
    ext = "." & fs.GetExtensionName(source)
    candidate = fs.BuildPath(archive, fileStem & " - OLD" & ext)
    i = 1
    Do While fs.FileExists(candidate) Or fs.FolderExists(candidate)
        candidate = fs.BuildPath(archive, fileStem & " - " & Format$(i, "00") & " - OLD" & ext)
        i = i + 1
    Loop
    UniqueArchivePath = candidate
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

Private Function ActivationName(ByVal doc As SldWorks.ModelDoc2, ByVal isV As Boolean) As String
    ' Include extension for external files to avoid activating a same-named part/assembly.
    ActivationName = doc.GetTitle
    If Not isV Then
        If Len(doc.GetPathName) > 0 Then ActivationName = fs.GetFileName(doc.GetPathName)
    End If
End Function

Private Function OutputStem(ByVal doc As SldWorks.ModelDoc2, ByVal isV As Boolean) As String
    Dim value As String, ch As Variant
    value = doc.GetPathName
    If isV Or Len(value) = 0 Then value = doc.GetTitle
    value = Mid$(value, InStrRev(value, "\") + 1)
    If LCase$(Right$(value, 7)) = ".sldprt" Or LCase$(Right$(value, 7)) = ".sldasm" Then
        value = Left$(value, Len(value) - 7)
    End If
    For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
        value = Replace(value, CStr(ch), "_")
    Next
    If Len(value) = 0 Then Err.Raise 5, , "Empty output filename."
    OutputStem = value
End Function

Private Sub LogLine(ByVal status As String, ByVal message As String)
    Debug.Print status & " | " & message
    If Not report Is Nothing Then report.WriteLine Format$(Now, "hh:nn:ss") & " | " & status & " | " & message
End Sub

Private Sub RecordFailure(ByVal message As String)
    failed = failed + 1
    On Error Resume Next
    LogLine "FAILURE", message & " | " & SUPPORT_NOTE
End Sub

Private Sub StopMonitor()
    If timer <> 0 Then KillTimer 0, timer
    timer = 0: busy = False
End Sub

Public Sub TimerProc(ByVal hwnd As LongPtr, ByVal msg As Long, ByVal id As LongPtr, ByVal tick As Long)
    On Error Resume Next
    If timer = 0 Or busy Then Exit Sub
    busy = True
    Call CancelPending
    EnumWindows AddressOf ScanWindow, 0
    busy = False
End Sub

Public Function ScanWindow(ByVal hwnd As LongPtr, ByVal param As LongPtr) As Long
    Dim pid As Long
    On Error Resume Next
    ScanWindow = 1
    If IsWindowVisible(hwnd) = 0 Then Exit Function
    GetWindowThreadProcessId hwnd, pid
    If pid <> GetCurrentProcessId() Then Exit Function
    If WindowClass(hwnd) <> "#32770" Then Exit Function
    dialogText = "": noButton = 0
    EnumChildWindows hwnd, AddressOf ScanChild, 0
    If noButton = 0 Then Exit Function
    If InStr(dialogText, "hidden") = 0 Or InStr(dialogText, "suppressed") = 0 Or InStr(dialogText, "resolve") = 0 Then Exit Function
    If IsWindowEnabled(noButton) = 0 Then Exit Function
    If clicked = hwnd Then Exit Function
    If PostMessageA(noButton, &HF5, 0, 0) <> 0 Then
        clicked = hwnd
        declined = declined + 1
    End If
End Function

Public Function ScanChild(ByVal hwnd As LongPtr, ByVal param As LongPtr) As Long
    Dim s As String
    On Error Resume Next
    ScanChild = 1
    s = LCase$(Trim$(Replace(WindowText(hwnd), "&", "")))
    If WindowClass(hwnd) = "Button" And s = "no" Then noButton = hwnd
    dialogText = dialogText & " " & s
End Function

Private Function WindowText(ByVal hwnd As LongPtr) As String
    Dim buf As String, n As Long
    buf = String$(4096, vbNullChar)
    n = GetWindowTextA(hwnd, buf, Len(buf))
    WindowText = Left$(buf, n)
End Function

Private Function WindowClass(ByVal hwnd As LongPtr) As String
    Dim buf As String, n As Long
    buf = String$(256, vbNullChar)
    n = GetClassNameA(hwnd, buf, Len(buf))
    WindowClass = Left$(buf, n)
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
    If Not PromptDrawingCheck(checkDrawings) Then Exit Function
    Set shell = CreateObject("Shell.Application")
    Do
        Set selected = shell.BrowseForFolder(0, "Select a destination. Click OK to run the STEP export." & vbCrLf & SUPPORT_NOTE, &H51, 0)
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
    Dim options As Long, checked As Long, hr As Long, n As Long
    Dim title As String, labelText As String, explanation As String, cancellation As String, path As String, support As String
    On Error GoTo Failed
    handled = False
    checkDrawings = False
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
    title = "Select STEP export destination"
    RequireHR VTableCall(dialog, 17, CLngPtr(StrPtr(title))), "SetTitle"
    RequireHR VTableCall(dialog, 0, CLngPtr(VarPtr(customIID)), CLngPtr(VarPtr(customDialog))), "QueryInterface IFileDialogCustomize"
    If customDialog = 0 Then Err.Raise 5, , "Folder dialog customization unavailable."
    labelText = "Check drawings for weld symbols"
    explanation = "Improves weldment classification accuracy for older designs but significantly increases export time."
    Dim runLabel As String
    runLabel = "Select Folder and Run Export"
    RequireHR VTableCall(dialog, 18, CLngPtr(StrPtr(runLabel))), "SetOkButtonLabel"
    cancellation = "Press Esc during export to stop at a safe point."
    support = SUPPORT_NOTE
    ' Group the short checkbox label and visible explanatory text as one layout unit.
    Dim groupLabel As String
    groupLabel = "Weldment classification"
    RequireHR VTableCall(customDialog, 26, CLng(1000), CLngPtr(StrPtr(groupLabel))), "StartVisualGroup"
    RequireHR VTableCall(customDialog, 8, CLng(1001), CLngPtr(StrPtr(labelText)), CLng(0)), "AddCheckButton"
    RequireHR VTableCall(customDialog, 11, CLng(1002), CLngPtr(StrPtr(explanation))), "AddText"
    RequireHR VTableCall(customDialog, 27), "EndVisualGroup"
    RequireHR VTableCall(customDialog, 11, CLng(1003), CLngPtr(StrPtr(cancellation))), "AddText"
    RequireHR VTableCall(customDialog, 11, CLng(1004), CLngPtr(StrPtr(support))), "Add support text"
    hr = VTableCall(dialog, 3, CLngPtr(GetActiveWindow()))
    If hr = &H800704C7 Then
        handled = True
        GoTo Cleanup
    End If
    RequireHR hr, "Show folder dialog"
    RequireHR VTableCall(customDialog, 17, CLng(1001), CLngPtr(VarPtr(checked))), "GetCheckButtonState"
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
    checkDrawings = (checked <> 0)
    NativeFolderPicker = path
    handled = True
    GoTo Cleanup
Failed:
    pickerIssue = CStr(Err.Number) & " | " & Err.Description
    Debug.Print "Modern folder dialog unavailable: " & pickerIssue & " | " & SUPPORT_NOTE
    checkDrawings = False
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

Private Sub ResolveAssembly(ByVal doc As SldWorks.ModelDoc2)
    Dim assembly As SldWorks.AssemblyDoc, result As Long
    Set assembly = doc
    result = assembly.ResolveAllLightWeightComponents(False)
    LogLine "RESOLVE", doc.GetTitle & " | result=" & result & " | remaining=" & assembly.GetLightWeightComponentCount
    If assembly.GetLightWeightComponentCount > 0 Then
        Err.Raise 5, , "Lightweight components remain unresolved in " & doc.GetTitle & " | result=" & result
    End If
End Sub


' Use a modal dialog with a read-only, scrollable edit control. No UserForm dependency.
Public Function ValidationProc(ByVal h As LongPtr, ByVal msg As Long, ByVal wp As LongPtr, ByVal lp As LongPtr) As LongPtr
    Dim bounds(0 To 3) As Long, child As LongPtr
    On Error GoTo Unavailable
    Select Case msg
        Case &H110 ' WM_INITDIALOG
            SetWindowTextW h, StrPtr("STEP Export Cancelled")
            GetClientRect h, bounds(0)
            child = CreateWindowExW(&H200, StrPtr("EDIT"), StrPtr(validationText), &H50210844, 8, 8, bounds(2) - 16, bounds(3) - 52, h, 10, 0, 0)
            If child = 0 Then GoTo Unavailable
            child = CreateWindowExW(0, StrPtr("BUTTON"), StrPtr("OK"), &H50010001, bounds(2) - 98, bounds(3) - 38, 90, 30, h, 1, 0, 0)
            If child = 0 Then GoTo Unavailable
            ValidationProc = 1
        Case &H10, &H111
            If msg = &H10 Or (wp And &HFFFF&) = 1 Or (wp And &HFFFF&) = 2 Then
                EndDialog h, 1
                ValidationProc = 1
            End If
    End Select
    Exit Function
Unavailable:
    EndDialog h, 0
End Function

Private Sub ShowValidation()
    Dim tpl(0 To 11) As Integer, pos As Long
    ' DLGTEMPLATE, caption, system menu, modal frame and DS_CENTER.
    tpl(0) = &H801: tpl(1) = &H80C8: tpl(7) = 340: tpl(8) = 205
    validationText = "Correct these issues before running the export again." & vbCrLf & _
        "No STEP files were published or archived." & vbCrLf & SUPPORT_NOTE & vbCrLf & _
        "Log: " & reportPath & vbCrLf & vbCrLf & validationText
    If DialogBoxIndirectParamW(0, tpl(0), GetActiveWindow(), AddressOf ValidationProc, 0) = 1 Then Exit Sub
    For pos = 1 To Len(validationText) Step 800
        MsgBox Mid$(validationText, pos, 800) & vbCrLf & SUPPORT_NOTE, vbCritical, "STEP Export Cancelled"
    Next
End Sub

Private Sub BlockExport(ByVal model As String, ByVal issue As String)
    validationText = validationText & model & " - " & issue & vbCrLf
    RecordFailure model & " | " & issue
End Sub

Private Sub CheckProblems(ByVal doc As SldWorks.ModelDoc2)
    Dim ext As SldWorks.ModelDocExtension, features As Variant, codes As Variant, warnings As Variant
    Dim feat As SldWorks.Feature, modelLabel As String, kind As String, detail As String, i As Long, count As Long
    Set ext = doc.Extension
    count = ext.GetWhatsWrongCount
    If count = 0 Then Exit Sub
    modelLabel = doc.GetTitle & " [" & doc.ConfigurationManager.ActiveConfiguration.Name & "]"
    If CLng(ext.GetWhatsWrong(features, codes, warnings)) = 0 Then
        BlockExport modelLabel, "Cannot read rebuild diagnostics"
        Exit Sub
    End If
    For i = LBound(codes) To UBound(codes)
        kind = IIf(CBool(warnings(i)), "Warning", "Error")
        detail = "code " & codes(i)
        If IsObject(features(i)) Then
            Set feat = features(i)
            If Not feat Is Nothing Then detail = feat.Name & " (" & detail & ")"
        ElseIf VarType(features(i)) = vbString Then
            detail = features(i) & " (" & detail & ")"
        End If
        BlockExport modelLabel, kind & " - " & detail
    Next
End Sub

Private Sub CheckConfiguration(ByVal doc As SldWorks.ModelDoc2, ByVal wanted As String)
    Dim original As String, switched As Boolean, modelLabel As String
    On Error GoTo Problem
    modelLabel = doc.GetTitle & " [" & wanted & "]"
    original = doc.ConfigurationManager.ActiveConfiguration.Name
    switched = StrComp(original, wanted, vbTextCompare) <> 0
    If switched Then
        If CLng(doc.ShowConfiguration2(wanted)) = 0 Then Err.Raise 5, , "Cannot select configuration"
    End If
    If switched Or doc.Extension.NeedsRebuild2 <> 0 Then
        If CLng(doc.ForceRebuild3(False)) = 0 Then BlockExport modelLabel, "Rebuild failed"
    End If
    CheckProblems doc
Restore:
    If switched Then
        On Error GoTo RestoreFailed
        If CLng(doc.ShowConfiguration2(original)) = 0 Then Err.Raise 5, , "Cannot restore " & original
        If CLng(doc.ForceRebuild3(False)) = 0 Then BlockExport doc.GetTitle, "Restore rebuild failed: " & original
    End If
    Exit Sub
Problem:
    BlockExport modelLabel, "Validation failed: " & Err.Description
    Resume Restore
RestoreFailed:
    BlockExport modelLabel, "Configuration restore failed: " & Err.Description
End Sub

Private Sub ValidateTree(ByVal root As SldWorks.ModelDoc2)
    Dim asmDoc As SldWorks.AssemblyDoc, components As Variant, c As SldWorks.Component2
    Dim doc As SldWorks.ModelDoc2, checks As Object, jobs As New Collection, configs As New Collection
    Dim i As Long, key As String, cfg As Variant, path As String, ok As Long
    Set asmDoc = root
    Set checks = CreateObject("Scripting.Dictionary")
    checks.CompareMode = vbTextCompare
    LogLine "PREFLIGHT", "Rebuilding assembly and checking referenced and active configurations"
    ok = CLng(root.ForceRebuild3(False))
    components = asmDoc.GetComponents(False)
    ' Snapshot before switching any configuration. Never change Component2.ReferencedConfiguration.
    If IsArray(components) Then
        For i = LBound(components) To UBound(components)
            If CancelPending() Then Exit Sub
            Set c = components(i)
            If CLng(c.IsSuppressed) = 0 Then
                Set doc = c.GetModelDoc2
                If doc Is Nothing Then
                    BlockExport c.Name2, "Cannot inspect unloaded component"
                Else
                    path = doc.GetPathName
                    If Len(path) = 0 Then path = c.Name2
                    For Each cfg In Array(c.ReferencedConfiguration, doc.ConfigurationManager.ActiveConfiguration.Name)
                        key = path & "|" & cfg
                        If Not checks.Exists(key) Then
                            checks.Add key, True
                            jobs.Add doc
                            configs.Add CStr(cfg)
                        End If
                    Next
                End If
            End If
        Next
    End If
    components = Empty
    For i = 1 To jobs.Count
        If CancelPending() Then Exit Sub
        CheckConfiguration jobs(i), CStr(configs(i))
    Next
    If root.Extension.NeedsRebuild2 <> 0 Or ok = 0 Then ok = CLng(root.ForceRebuild3(False))
    If ok = 0 Then BlockExport root.GetTitle, "Assembly rebuild failed"
    CheckProblems root
    LogLine "PREFLIGHT", "Component configurations=" & jobs.Count & " | issues=" & failed
End Sub

Private Sub CleanProcessorHeader(ByVal stagedPath As String)
    Dim errPath As String, stream As Object, headerLine As Variant, content As String, expected As String
    On Error GoTo KeepFile
    errPath = Left$(stagedPath, Len(stagedPath) - 5) & ".err"
    If Not fs.FileExists(errPath) Then Exit Sub
    If fs.GetFile(errPath).Size > 8192 Then GoTo KeepFile
    Set stream = fs.OpenTextFile(errPath, 1)
    content = stream.ReadAll
    stream.Close
    For Each headerLine In Split(Replace(content, vbCrLf, vbLf), vbLf)
        If Len(Trim$(headerLine)) > 0 Then expected = expected & Trim$(headerLine) & vbLf
    Next
    If expected <> "SolidWorks Corporation - STEP Processor Error Log" & vbLf & String$(54, "_") & vbLf & _
        "STEP Post Processor" & vbLf & String$(19, "_") & vbLf & "STEP File Name: " & stagedPath & vbLf Then GoTo KeepFile
    fs.DeleteFile errPath, False
    LogLine "CLEANUP", "Removed header-only processor log: " & errPath
    Exit Sub
KeepFile:
    On Error Resume Next
    LogLine "NOTICE", "Retained STEP diagnostics: " & errPath & " | " & SUPPORT_NOTE
End Sub
