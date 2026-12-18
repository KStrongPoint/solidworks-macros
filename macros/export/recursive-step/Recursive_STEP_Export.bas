Attribute VB_Name = "RecursiveSTEPExportV55"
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
Private checkDrawings As Boolean
Private drawingsChecked As Long, drawingsMissing As Long, drawingsFailed As Long, drawingsMatched As Long

Public Sub main()
    Dim root As SldWorks.ModelDoc2, cfg As SldWorks.Configuration
    Dim comp As SldWorks.Component2, doc As SldWorks.ModelDoc2
    Dim docs As Variant, item As Variant, i As Long, e As Long
    Dim summary As String, stamp As String, candidate As String
    On Error GoTo Fatal
    Set app = Application.SldWorks
    Set root = app.ActiveDoc
    If root Is Nothing Then MsgBox "Open an assembly first.": Exit Sub
    If root.GetType <> swDocASSEMBLY Then MsgBox "Open an assembly first.": Exit Sub
    checkDrawings = False
    If Not PromptDrawingCheck(checkDrawings) Then Exit Sub
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = SelectDestination()
    If folder = "" Then Exit Sub
    suffix = " - " & Format$(Date, "yyyymmdd") & ".STEP"
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    Set names = CreateObject("Scripting.Dictionary"): names.CompareMode = vbTextCompare
    Set queue = New Collection
    Set visibleDocs = New Collection
    Set virtualDocs = New Collection
    exported = 0: failed = 0: declined = 0: recovered = 0
    toolboxSkipped = 0: promotedSkipped = 0: virtualSkipped = 0
    suppressedSkipped = 0: duplicateSkipped = 0: virtualExported = 0
    drawingsChecked = 0: drawingsMissing = 0: drawingsFailed = 0: drawingsMatched = 0
    stage = "": reportPath = "": Set report = Nothing
    partsStage = "": assembliesStage = "": weldmentsStage = ""
    stamp = Format$(Now, "yyyymmdd_hhnnss")
    candidate = fs.BuildPath(folder, "STEP Export Log - " & stamp & ".txt")
    i = 1
    Do While fs.FileExists(candidate)
        candidate = fs.BuildPath(folder, "STEP Export Log - " & stamp & "_" & i & ".txt")
        i = i + 1
    Loop
    reportPath = candidate
    Set report = fs.CreateTextFile(reportPath, False, True)
    LogLine "START", "Version 5.5 | " & root.GetTitle & " | destination=" & folder
    LogLine "OPTIONS", "Check drawings for weld symbols=" & CStr(checkDrawings)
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
    ResolveAssembly root
    Set cfg = root.ConfigurationManager.ActiveConfiguration
    Set comp = cfg.GetRootComponent3(True)
    If comp Is Nothing Then Err.Raise 5, , "Cannot read assembly tree."
    CollectChildren comp
    LogLine "QUEUE", CStr(queue.Count) & " unique component candidates, plus active assembly."
    For Each item In queue
        Set comp = item
        ExportOne comp, root
    Next
    ExportWithRetry root, False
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
              "Warnings declined: " & declined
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
                fs.DeleteFolder stage, False
            Else
                LogLine "NOTICE", "Staging folder retained for inspection/recovery: " & stage
            End If
        End If
    End If
    LogLine "SUMMARY", Replace(summary, vbCrLf, " | ")
    If Not report Is Nothing Then report.Close
    Set report = Nothing
    Set queue = Nothing: Set visibleDocs = Nothing: Set virtualDocs = Nothing
    If Len(fatalMessage) > 0 Then summary = summary & vbCrLf & fatalMessage
    If Len(reportPath) > 0 Then summary = summary & vbCrLf & vbCrLf & "Log: " & reportPath
    MsgBox summary, IIf(failed > 0 Or drawingsFailed > 0, vbExclamation, vbInformation), "STEP Export V5.5"
End Sub

Private Function PromptDrawingCheck(ByRef enabled As Boolean) As Boolean
    Dim title As String, instruction As String, explanation As String, checkboxText As String
    Dim answer As VbMsgBoxResult
    enabled = False
    title = "STEP Export Options"
    instruction = "Optional weldment classification"
    checkboxText = "Check drawings for weld symbols"
    explanation = "This significantly increases export time, but improves classification accuracy for older assemblies and weldments." & vbCrLf & _
                  "Only assemblies that do not match the custom-property rules are checked. Part files are never checked."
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
        fs.DeleteFolder path, False
    End If
End Sub

Private Sub CollectChildren(ByVal parent As SldWorks.Component2)
    Dim children As Variant, c As SldWorks.Component2, i As Long
    children = parent.GetChildren
    If Not IsArray(children) Then Exit Sub
    For i = LBound(children) To UBound(children)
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
    Dim attempt As Long, reason As String
    On Error GoTo FailedSetup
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
    target = fs.BuildPath(outputFolder, OutputStem(doc, isV) & suffix)
    If names.Exists(target) Then
        Err.Raise 5, , "Output filename collision with " & names(target) & ": " & target
    End If
    names.Add target, detail
    tempFile = fs.BuildPath(stagingFolder, fs.GetFileName(target))
    For attempt = 1 To 2
        reason = ""
        LogLine "ATTEMPT " & attempt, detail & " | configuration=" & cfg & " | target=" & target
        If ExportAttempt(doc, cfg, tempFile, target, attempt, reason) Then
            exported = exported + 1
            If isV Then virtualExported = virtualExported + 1
            If attempt = 2 Then recovered = recovered + 1
            LogLine "SUCCESS", target & " | bytes=" & fs.GetFile(target).Size & " | attempt=" & attempt
            Exit Sub
        End If
        LogLine "ATTEMPT FAILED", detail & " | " & reason
        ' A rollback failure requires manual intervention; do not risk the backup.
        If fs.FileExists(tempFile & ".backup") Then Exit For
    Next
    RecordFailure detail & " | configuration=" & cfg & " | target=" & target & " | " & reason
    On Error Resume Next
    If Not fs.FileExists(tempFile & ".backup") Then
        If fs.FileExists(tempFile) Then fs.DeleteFile tempFile, True
    End If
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
    ByVal tempFile As String, ByVal target As String, ByVal attempt As Long, _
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
    If restored Then
        ' Rebuild the restored configuration without saving the native model.
        rebuildResult = CLng(active.EditRebuild3())
        LogLine "CONFIGURATION REBUILD", active.GetTitle & " | configuration=" & cfg & " | raw=" & rebuildResult
        If rebuildResult = 0 Then Err.Raise 5, , "Rebuild failed after restoring configuration " & cfg
    End If
    If attempt = 2 Then
        rebuildOK = active.ForceRebuild3(False)
        LogLine "RETRY REBUILD", active.GetTitle & " | result=" & CStr(rebuildOK)
        If CLng(rebuildOK) = 0 Then Err.Raise 5, , "Retry rebuild failed for configuration " & cfg
    End If
    phase = "Verify captured configuration"
    active.ClearSelection2 True
    VerifyExportConfiguration doc, cfg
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
    phase = "Publish verified file"
    If Not PublishStep(tempFile, target, reason) Then Exit Function
    ExportAttempt = True
    Exit Function
FailedAttempt:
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

Private Function PublishStep(ByVal tempFile As String, ByVal target As String, _
    ByRef reason As String) As Boolean
    Dim backup As String, movedOld As Boolean, movedNew As Boolean, check As String
    On Error GoTo PublishFailed
    backup = tempFile & ".backup"
    If fs.FileExists(backup) Then Err.Raise 5, , "Existing recovery backup: " & backup
    If fs.FileExists(target) Then
        ' Preserve the previous export until the new one is installed and checked.
        fs.MoveFile target, backup
        movedOld = True
    End If
    fs.MoveFile tempFile, target
    movedNew = True
    check = StepCheck(target)
    If check <> "OK" Then Err.Raise 5, , "Final verification: " & check
    PublishStep = True
    If movedOld Then
        On Error Resume Next
        fs.DeleteFile backup, True
        If Err.Number <> 0 Then LogLine "NOTICE", "Old STEP backup retained: " & backup
    End If
    Exit Function
PublishFailed:
    reason = "Publish | VBA " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If movedNew Then fs.MoveFile target, tempFile
    If movedOld Then
        Err.Clear
        fs.MoveFile backup, target
        If Err.Number <> 0 Then reason = reason & " | RESTORE FAILED; previous STEP retained at " & backup
    End If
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
    LogLine "FAILURE", message
End Sub

Private Sub StopMonitor()
    If timer <> 0 Then KillTimer 0, timer
    timer = 0: busy = False
End Sub

Public Sub TimerProc(ByVal hwnd As LongPtr, ByVal msg As Long, ByVal id As LongPtr, ByVal tick As Long)
    On Error Resume Next
    If timer = 0 Or busy Then Exit Sub
    busy = True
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
    Dim shell As Object, selected As Object, candidate As String
    Set shell = CreateObject("Shell.Application")
    ' BIF_RETURNONLYFSDIRS + BIF_EDITBOX + BIF_NEWDIALOGSTYLE.
    ' The edit box accepts a pasted full folder path.
    Do
        Set selected = shell.BrowseForFolder(0, "Select a folder or paste its full path into the folder field.", &H51, 0)
        If selected Is Nothing Then Exit Function
        candidate = selected.Self.Path
        If fs.FolderExists(candidate) Then
            SelectDestination = candidate
            Exit Function
        End If
        MsgBox "Select an existing filesystem folder.", vbExclamation
    Loop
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

