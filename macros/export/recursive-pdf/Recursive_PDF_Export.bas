Attribute VB_Name = "RecursivePDFExportV010"
Option Explicit

' SOLIDWORKS VBA7 (64-bit) | 0.1.0-beta
' Export only PDFs; never save native CAD documents or modify STEP files.
Private Declare PtrSafe Function GetForegroundWindow Lib "user32.dll" () As LongPtr
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32.dll" (ByVal key As Long) As Integer
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef pid As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

Private Const SUPPORT_NOTE As String = "Please notify Kasey Groen of any issues with this macro."
Private app As SldWorks.SldWorks
Private fs As Object, seenModels As Object, seenDrawings As Object, report As Object
Private queue As Collection
Private destination As String, stage As String, reportPath As String, stamp As String
Private checkDrawings As Boolean, cancelRequested As Boolean
Private exported As Long, failed As Long, missing As Long, duplicates As Long
Private suppressed As Long, virtualSkipped As Long, warnings As Long, collisions As Long

Public Sub main()
    Dim root As SldWorks.ModelDoc2, assembly As SldWorks.AssemblyDoc
    Dim cfg As SldWorks.Configuration, rootComp As SldWorks.Component2
    Dim answer As VbMsgBoxResult, picked As Object, shell As Object
    Dim item As Variant, folderName As Variant, e As Long, active As SldWorks.ModelDoc2
    Dim summary As String, detail As String, p As String
    On Error GoTo Fatal
    Set report = Nothing: stage = "": reportPath = ""
    exported = 0: failed = 0: missing = 0: duplicates = 0
    suppressed = 0: virtualSkipped = 0: warnings = 0: collisions = 0
    cancelRequested = False: checkDrawings = False
    Set app = Application.SldWorks
    Set root = app.ActiveDoc
    If root Is Nothing Then GoTo NeedAssembly
    If root.GetType <> swDocASSEMBLY Then GoTo NeedAssembly
    If root.IsOpenedViewOnly Then
        MsgBox "Open the assembly in normal editing mode (not Large Design Review).", vbExclamation, "Recursive PDF Export"
        Exit Sub
    End If
    If Len(root.GetPathName) = 0 Then
        MsgBox "Save the top-level assembly before running the macro.", vbExclamation, "Recursive PDF Export"
        Exit Sub
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    answer = MsgBox("Check assembly drawings for native weld symbols?" & vbCrLf & _
        "Use the same setting as the Recursive STEP Export macro to match its folder classification." & vbCrLf & _
        "No (default): classify by model properties only.", vbYesNoCancel Or vbDefaultButton2 Or vbQuestion, "Recursive PDF Export")
    If answer = vbCancel Then Exit Sub
    checkDrawings = (answer = vbYes)
    Set shell = CreateObject("Shell.Application")
    Set picked = shell.BrowseForFolder(0, "Select the STEP/PDF export root folder", &H41)
    If picked Is Nothing Then Exit Sub
    destination = picked.Self.Path
    If Not fs.FolderExists(destination) Then Err.Raise 5, , "Select an existing filesystem folder."
    e = GetAsyncKeyState(vbKeyEscape)
    stamp = Format$(Date, "yyyymmdd")
    p = fs.BuildPath(destination, "PDF Export Log - " & Format$(Now, "yyyymmdd_hhnnss") & ".txt")
    reportPath = AvailablePath(p)
    Set report = fs.CreateTextFile(reportPath, False, True)
    LogLine "START", "Version 0.1.0-beta | " & root.GetPathName & " | destination=" & destination
    LogLine "OPTIONS", "Check drawings for weld symbols=" & CStr(checkDrawings)
    LogLine "SUPPORT", SUPPORT_NOTE

    Set assembly = root
    e = assembly.ResolveAllLightWeightComponents(False)
    LogLine "RESOLVE", "result=" & e & " | remaining=" & assembly.GetLightWeightComponentCount
    If assembly.GetLightWeightComponentCount > 0 Then Err.Raise 5, , "Lightweight components remain unresolved."
    Set cfg = root.ConfigurationManager.ActiveConfiguration
    Set rootComp = cfg.GetRootComponent3(True)
    If rootComp Is Nothing Then Err.Raise 5, , "Unable to read the active assembly tree."
    Set queue = New Collection
    Set seenModels = CreateObject("Scripting.Dictionary"): seenModels.CompareMode = vbTextCompare
    Set seenDrawings = CreateObject("Scripting.Dictionary"): seenDrawings.CompareMode = vbTextCompare
    AddModel root.GetPathName, root
    CollectChildren rootComp
    LogLine "QUEUE", CStr(queue.Count) & " unique associated drawing(s)."
    If CancelPending() Then GoTo Finish
    For Each folderName In Array("Parts", "Assemblies", "Weldments")
        p = fs.BuildPath(destination, CStr(folderName))
        If Not fs.FolderExists(p) Then fs.CreateFolder p
    Next
    If queue.Count > 0 Then
        stage = fs.BuildPath(destination, "PDF_TEMP_" & fs.GetTempName)
        fs.CreateFolder stage
        For Each item In queue
            If CancelPending() Then Exit For
            ExportDrawing CStr(item(0)), CStr(item(1)), CStr(item(2))
        Next
    End If
    GoTo Finish
NeedAssembly:
    MsgBox "Open an assembly first.", vbExclamation, "Recursive PDF Export"
    Exit Sub
Fatal:
    detail = "VBA " & Err.Number & ": " & Err.Description
    failed = failed + 1
    On Error Resume Next
    LogLine "FATAL", detail
    On Error GoTo 0
Finish:
    On Error Resume Next
    If Not root Is Nothing Then
        Set active = app.ActivateDoc3(fs.GetFileName(root.GetPathName), False, swDontRebuildActiveDoc, e)
    End If
    If Len(stage) > 0 Then
        If fs.FolderExists(stage) Then
            If fs.GetFolder(stage).Files.Count = 0 And fs.GetFolder(stage).SubFolders.Count = 0 Then
                fs.DeleteFolder stage
            Else
                LogLine "RECOVERY", stage
            End If
        End If
    End If
    summary = "Verified PDFs: " & exported & vbCrLf & _
        "Missing drawings: " & missing & vbCrLf & _
        "Failures: " & failed & vbCrLf & "Warnings: " & warnings & vbCrLf & _
        "Duplicate occurrences/drawings: " & duplicates & vbCrLf & _
        "Suppressed occurrences: " & suppressed & vbCrLf & _
        "Virtual/unsaved occurrences: " & virtualSkipped & vbCrLf & _
        "Renamed to preserve prior PDFs: " & collisions
    If cancelRequested Then summary = "CANCELLED - previously published PDFs retained." & vbCrLf & summary
    If Len(detail) > 0 Then summary = summary & vbCrLf & detail
    LogLine "SUMMARY", Replace(summary, vbCrLf, " | ")
    If Not report Is Nothing Then report.Close
    Set report = Nothing
    If Len(reportPath) > 0 Then summary = summary & vbCrLf & vbCrLf & "Log: " & reportPath
    MsgBox summary & vbCrLf & vbCrLf & SUPPORT_NOTE, vbInformation, "Recursive PDF Export"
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
    Dim p As String, detail As String, doc As SldWorks.ModelDoc2
    On Error GoTo BadComponent
    detail = c.Name2
    If c.IsSuppressed Then
        suppressed = suppressed + 1
        LogLine "SKIP SUPPRESSED", detail
        Exit Sub
    End If
    ' Always traverse children, even if the parent itself is virtual or duplicated.
    CollectChildren c
    If CancelPending() Then Exit Sub
    p = c.GetPathName
    If c.IsVirtual Or Len(p) = 0 Then
        virtualSkipped = virtualSkipped + 1
        LogLine "SKIP VIRTUAL/UNSAVED", detail
        Exit Sub
    End If
    Set doc = c.GetModelDoc2
    AddModel p, doc
    Exit Sub
BadComponent:
    failed = failed + 1
    LogLine "COLLECT FAILED", detail & " | " & p & " | VBA " & Err.Number & ": " & Err.Description
End Sub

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
    Dim pdf As SldWorks.ExportPdfData, sheetNames As Variant
    Dim openedHere As Boolean, title As String, e As Long, w As Long, ok As Boolean
    Dim target As String, outputStem As String, temp As String, outputFolder As String
    Dim n As Long, detail As String
    On Error GoTo BadDrawing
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
    If category = "Assemblies" And checkDrawings Then
        If DrawingHasWeldSymbol(drawing) Then
            category = "Weldments"
            reason = "Native weld symbol found"
        End If
    End If
    LogLine "CLASSIFY", drawingPath & " | " & category & " | " & reason
    e = 0
    Set active = app.ActivateDoc3(fs.GetFileName(drawingPath), False, swDontRebuildActiveDoc, e)
    If active Is Nothing Then Err.Raise 5, , "Unable to activate drawing."
    If StrComp(active.GetPathName, drawingPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Wrong drawing activated."
    If CancelPending() Then GoTo Cleanup
    Set pdf = app.GetExportFileData(swExportPdfData)
    If pdf Is Nothing Then Err.Raise 5, , "Unable to create PDF export settings."
    sheetNames = drawing.GetSheetNames
    If Not IsArray(sheetNames) Then Err.Raise 5, , "Unable to enumerate drawing sheets."
    If Not pdf.SetSheets(swExportData_ExportAllSheets, sheetNames) Then Err.Raise 5, , "Unable to select all drawing sheets."
    pdf.ViewPdfAfterSaving = False
    outputFolder = fs.BuildPath(destination, category)
    outputStem = fs.GetBaseName(drawingPath) & " - " & stamp
    target = fs.BuildPath(outputFolder, outputStem & ".PDF")
    n = 0
    Do While fs.FileExists(target) Or fs.FolderExists(target)
        n = n + 1
        target = fs.BuildPath(outputFolder, outputStem & " - conflict " & Format$(n, "00") & ".PDF")
    Loop
    If n > 0 Then
        collisions = collisions + 1
        LogLine "NAME CONFLICT", drawingPath & " | " & target
    End If
    temp = fs.BuildPath(stage, fs.GetTempName & ".PDF")
    e = 0: w = 0
    ok = doc.Extension.SaveAs(temp, swSaveAsCurrentVersion, swSaveAsOptions_Silent, pdf, e, w)
    LogLine "SAVE", drawingPath & " | return=" & CStr(ok) & " | error=" & e & " | warning=" & w
    If Not ok Or e <> 0 Then Err.Raise 5, , "SOLIDWORKS PDF export failed."
    If w <> 0 Then
        warnings = warnings + 1
        LogLine "SAVE WARNING", drawingPath & " | code=" & w
    End If
    If Not ValidPDF(temp) Then Err.Raise 5, , "PDF failed basic structure validation."
    If CancelPending() Then
        LogLine "CANCELLED STAGED", temp
        GoTo Cleanup
    End If
    ' MoveFile refuses an existing target. Never overwrite or archive an existing output.
    fs.MoveFile temp, target
    exported = exported + 1
    LogLine "PUBLISHED", target & " | source=" & drawingPath & " | bytes=" & fs.GetFile(target).Size
    GoTo Cleanup
BadDrawing:
    detail = "VBA " & Err.Number & ": " & Err.Description
    failed = failed + 1
    On Error Resume Next
    LogLine "EXPORT FAILED", drawingPath & " | " & detail & " | staging=" & temp
    On Error GoTo 0
Cleanup:
    Set pdf = Nothing: Set drawing = Nothing: Set active = Nothing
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

Private Function ValidPDF(ByVal p As String) As Boolean
    Dim f As Integer, size As Long, tailSize As Long, header As String, tail As String
    Dim opened As Boolean
    On Error GoTo Done
    If Not fs.FileExists(p) Then Exit Function
    f = FreeFile
    Open p For Binary Access Read As #f
    opened = True
    size = LOF(f)
    If size < 12 Then GoTo Done
    header = Space$(5)
    Get #f, 1, header
    If header <> "%PDF-" Then GoTo Done
    tailSize = size
    If tailSize > 2048 Then tailSize = 2048
    tail = Space$(tailSize)
    Get #f, size - tailSize + 1, tail
    ValidPDF = (InStr(1, tail, "%%EOF", vbBinaryCompare) > 0)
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
    If Not report Is Nothing Then report.WriteLine Format$(Now, "hh:nn:ss") & " | " & status & " | " & message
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
