Attribute VB_Name = "modCaseSetup"
Option Explicit
Option Base 1

' --- MODULE CONSTANTS ---
Private Const m_DEBUG_MODE          As Boolean = False
Private Const m_BACKUP_PREFIX       As String = "BU_"
Private Const m_MAX_SHEET_NAME      As Long = 31
Private Const m_MAX_STATUS          As Long = 250   ' Application.StatusBar rejects long strings
' Full Setup Case's working copy: Case.xlsx is saved as Case_Solve.xlsx before anything else runs.
Private Const m_COPY_SUFFIX         As String = "Solve"
' Level markers this close to a neighbouring marker are a Contents list, not level starts.
' Measured over all 152 library cases (crossref\level_gaps.txt, 2026-09-14): marker gaps are
' either 1 row (Contents lists, 9 cases, all 2026 UK) or 15+ rows (real levels). Nothing between.
Private Const m_CONTENTS_MAX_GAP    As Long = 4
' Save From Example: empty columns allowed between helpers in the working. A wider gap ends it, so
' a case table further right on the example row is never copied down (Jaq, 2026-10-08).
Private Const m_SFE_MAX_GAP         As Long = 2
' The fill MarkAsInputCells (modUtilities) gives an input cell, RGB(255, 255, 204): Create Level Sheets
' puts it on every input of a level sheet, and Save From Example reads it back to find where the
' inputs end (GitHub #9, 2026-10-11).
Private Const m_INPUT_FILL          As Long = 13434879
' The words a case may use to label a worked-example row, matched at the LEFT of the cell.
' English, French, Brazilian Portuguese. ADD A LANGUAGE HERE AND NOWHERE ELSE - every example-row
' test in CompBot goes through ExamplePrefixLen, which reads this list.
' Measured in the 152-case library: the 2025/2026 Brazilian cases use "Exemplo1".."Exemplo7" and
' carry no English "Example" anywhere. Note the words happen to share a length today; code must
' still take the offset from the prefix that matched, never a hardcoded 7.
' "Sample" is not a translation - it is a different English word, used by older cases
' (2021 Lumberjack, 2021 Excelopolis, 2022 Square of Fortune). Jaq, 2026-09-22: those are
' unlikely to recur in competition but are worth having for training on past cases.
Private Const m_EXAMPLE_WORDS       As String = "Example|Exemple|Exemplo|Sample"
' Images (GitHub #14, Jaq, 2026-10-16: the 2022 MEWC Euchre case has ~1,700 card images over its inputs
' and Full Setup Case ran out of memory copying them). A level or bonus block with more than
' m_MAX_LEVEL_SHAPES images gets none of them; a sheet with more than m_MAX_BACKUP_SHAPES is backed up
' as cells only.
Private Const m_MAX_LEVEL_SHAPES    As Long = 5
Private Const m_MAX_BACKUP_SHAPES   As Long = 50
' CaseInputs (detailed): the table's header row, with a band of slicers above it (GitHub #39). Level Inputs (LI) finds
' the header as the row above the L##_Inputs names, so files made before 2026.12.1 (header on row 2) still work.
Private Const m_CI_HDR_ROW          As Long = 8
Private Const m_MAX_INPUT_SLICERS   As Long = 4     ' input columns given a slicer, left to right
Private Const m_SLICER_MAX_DISTINCT As Long = 8     ' an input column gets one only with 2 to this many distinct values
Private Const m_ERR_CASE_SHEET      As Long = vbObjectError + 513
Private Const m_ERR_NOT_FOUND       As Long = vbObjectError + 514
Private Const m_DOCK_COMMAND        As String = "Show Bonus Dock"       ' opened by the OpenBonusDock step
Private Const m_ROBOT_PROGID        As String = "OARobot.ExcelAddin"    ' OA Robot's own object: RunCommandByName

' --- MODULE VARIABLES ---
Private m_blnInSetup                As Boolean  ' True while Setup is running its steps
Private m_blnCaseAsked              As Boolean  ' the case sheet has been settled this Setup run (GitHub #30)
Private m_strCaseSheet              As String   ' its name, used by every step of the run
Private m_strCaseNote               As String   ' how it was found when not by name, or why there is none (#30)
Private m_blnNoCase                 As Boolean  ' Setup found no case sheet and changed nothing (#30)
Private m_strStepError              As String   ' last failure recorded by a step, read by Setup
Private m_strStepNote               As String   ' a step that skipped itself on purpose, read by Setup
Private m_blnLogWritten             As Boolean  ' LogError actually wrote a line this Setup run
Private m_strSetupInfo              As String   ' something a step did that the user should know, read by Setup
Private m_blnStepSkipped            As Boolean  ' the step chose not to run (its note says why), for the step log
Private m_blnCancelled              As Boolean  ' Esc was pressed: the remaining steps do not run (GitHub #29)
Private m_strCancelStep             As String   ' the step that was running when it was
Private m_strProtectNote            As String   ' sheets unprotected / still protected this Setup run (GitHub #31)

'general case setup
'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Setup Case
' Description:            Setup.
' Macro Expression:       modCaseSetup.Setup()
' Generated:              11/15/2024 08:41 PM
'----------------------------------------------------------------------------------------------------
'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Setup Case
' Description:            Setup case by running Backup and Level sheet creation
' Macro Expression:       modCaseSetup.Setup()
' Generated:              01/03/2025 08:10 PM
'----------------------------------------------------------------------------------------------------
' Purpose: Run every setup step in turn. A step that fails is logged and reported on the
'          StatusBar, and the remaining steps still run. Setup itself never raises.
'          The first step saves a _Solve working copy (Jaq, 2026-09-24), so the backups, level
'          sheets and the solve all happen in the copy and the original file is never touched.
'          Sheet renaming and unmerging are deliberately NOT part of setup (Jaq, 2026-09-14,
'          2026-09-24). Each step can be switched off per user in Setup Case Settings (SCS);
'          the step names below are the setting keys (modSetupSettings.SettingKeys).
'          The lambdas are imported HERE, in VBA (modLambdas.CaseLambdasReport), then the Dr. Kazza level
'          table is added and the bonus dock opened (GitHub #19), and Setup finishes on L01 (else the case
'          sheet) with the dock beside it. Until 2026.10.7 the lambdas came from Import Case Lambdas, chained
'          after this command (CommandAfter), and the two #19 steps ran ahead of them; a user's own library
'          stopped arriving (Guy Diamant, reported 2026-10-23). Jaq: no chained commands.
'          STEP LOG (GitHub #29, 2026-10-29): every step writes its row of the "Last setup run" block on the Setup
'          Settings sheet as it ends (modSetupLog), with the whole time and the slowest step on the status bar.
'          Esc (EnableCancelKey = xlErrorHandler) stops setup cleanly: the step running is CANCELLED, the rest
'          NOT RUN, and the user's settings are put back as usual. "Calculate manually during setup" (SCS) runs
'          the steps with calculation manual and puts the user's mode back at the end, timed as its own row.
Public Sub Setup()

    Dim wbCase As Workbook
    Dim strFailed As String
    Dim strNotes As String
    Dim strMsg As String
    Dim varCalc As Variant
    Dim blnScreen As Boolean
    Dim blnAlerts As Boolean
    Dim blnEvents As Boolean
    Dim blnLanded As Boolean
    Dim strLambdas As String
    Dim blnManual As Boolean
    Dim dblStart As Double
    Dim dblLandSecs As Double
    Dim strOutcome As String
    Dim strTiming As String
    Dim varBeforeSave As Variant
    Dim wsCase As Worksheet

    On Error GoTo ErrHandler

    ' Setup owns the application state: whatever a failing step leaves behind is put back here.
    Set wbCase = ActiveWorkbook
    varCalc = Application.Calculation
    blnScreen = Application.ScreenUpdating
    blnAlerts = Application.DisplayAlerts
    blnEvents = Application.EnableEvents

    m_blnInSetup = True
    m_blnCaseAsked = False
    m_strCaseSheet = vbNullString
    m_blnLogWritten = False
    m_strSetupInfo = vbNullString
    m_blnCancelled = False
    m_strCancelStep = vbNullString
    m_strCaseNote = vbNullString
    m_blnNoCase = False
    modLog.ResetCancelKey

    blnManual = modSetupSettings.ManualCalcOn()
    modSetupLog.StartRun wbCase, varCalc, blnManual

    ' THE CASE SHEET FIRST (GitHub #30, Jaq, 2026-10-29): by name (any language of LabelWords), else the active
    ' sheet. Settled before any step runs, so a sheet a step makes (BU_, L01) can never be taken for it, and kept
    ' for every step of the run. No prompt: the screen is locked while setup runs, so the user could not see the
    ' tabs to answer one. None (the active sheet is one CompBot makes, or empty): stop, nothing changed.
    Set wsCase = GetCaseSheet(wbCase)
    If wsCase Is Nothing Then
        m_blnNoCase = True
        modSetupLog.AddNote "no case sheet: " & m_strCaseNote
        GoTo Cleanup
    End If
    m_strCaseSheet = wsCase.Name
    m_blnCaseAsked = True
    If Len(m_strCaseNote) > 0 Then modSetupLog.AddNote m_strCaseNote
    Application.EnableCancelKey = xlErrorHandler
    If blnManual Then
        Application.Calculation = xlCalculationManual
        ' Under manual calculation Excel's "recalculate before save" would recalculate every open workbook at the
        ' _Solve save (Jaq, 2026-10-29), so it is off while setup runs and put back after.
        ' Probe: the setting can be unavailable; then it is simply left alone.
        varBeforeSave = Empty
        On Error Resume Next
        varBeforeSave = Application.CalculateBeforeSave
        If Err.Number <> 0 Then varBeforeSave = Empty
        If Not IsEmpty(varBeforeSave) Then Application.CalculateBeforeSave = False
        On Error GoTo ErrHandler
    End If

    RunSetupStep "SaveCopy", strFailed, strNotes
    ' A protected case sheet (no password) made the inputs sheet and the level table fail with 1004 (GitHub #31,
    ' #32, ABC_5_Dasar). Unprotected here, in the working copy, before anything reads or writes it.
    If IsSolveCopyName(ActiveWorkbook.Name) Then
        m_strProtectNote = UnprotectSheets(ActiveWorkbook)
    ElseIf IsSheetProtected(wsCase) Then
        ' Not a _Solve copy (the copy was switched off, skipped or failed): the user's own file, so only the case
        ' sheet the steps write to is unprotected, and said so.
        If EnsureUnprotected(wsCase) Then
            m_strProtectNote = "Unprotected (no password): " & wsCase.Name & "."
        Else
            m_strProtectNote = "Still protected (password): " & wsCase.Name & "."
        End If
    End If
    If Len(m_strProtectNote) > 0 Then modSetupLog.AddNote m_strProtectNote
    RunSetupStep "Backup", strFailed, strNotes
    RunSetupStep "NameAllUsedRanges", strFailed, strNotes
    RunSetupStep "CreateLevelSheets", strFailed, strNotes
    RunSetupStep "CreateBonusSheet", strFailed, strNotes
    RunSetupStep "CreateCaseInputsSheet", strFailed, strNotes
    ' The lambdas, each import only if it is on in SCS. Never raises; the report goes on the status bar.
    ' It logs its own two rows (ImportCompBot, ImportLibrary).
    If Not (m_blnCancelled Or modLog.CancelKeySeen()) Then
        Application.EnableCancelKey = xlErrorHandler
        strLambdas = modLambdas.CaseLambdasReport(wbCase)
        If modLog.CancelKeySeen() Then
            m_blnCancelled = True
            m_strCancelStep = "the lambda import"
        End If
    End If
    ' The library import opens and closes another workbook: put the case back in front before going on.
    dblStart = Timer
    LandAfterSetup wbCase
    dblLandSecs = modSetupLog.SecondsSince(dblStart)
    RunSetupStep "LevelSummary", strFailed, strNotes
    ' Land first, then open the dock: the dock reads the active workbook, and the user starts on this sheet.
    dblStart = Timer
    LandAfterSetup wbCase
    blnLanded = True
    modSetupLog.LogStep "LandCase", "PASS", dblLandSecs + modSetupLog.SecondsSince(dblStart), _
                        "back on L01, else the case sheet"
    RunSetupStep "OpenBonusDock", strFailed, strNotes

Cleanup:
    On Error Resume Next
    Application.EnableCancelKey = xlDisabled      ' no Esc while the user's settings are put back
    If Not blnLanded And Not m_blnNoCase Then LandAfterSetup wbCase
    dblStart = Timer
    Application.Calculation = varCalc
    If Not IsEmpty(varBeforeSave) Then Application.CalculateBeforeSave = varBeforeSave
    If m_blnNoCase Then
        modSetupLog.LogStep "CalcRestore", "SKIPPED", 0, "setup stopped before any step: nothing to put back"
    ElseIf blnManual Then
        modSetupLog.LogStep "CalcRestore", "PASS", modSetupLog.SecondsSince(dblStart), _
                            "calculation put back to how it was; the case recalculates here"
    Else
        modSetupLog.LogStep "CalcRestore", "SKIPPED", modSetupLog.SecondsSince(dblStart), _
                            "unticked above: calculation was left as it was"
    End If
    Application.ScreenUpdating = blnScreen
    Application.DisplayAlerts = blnAlerts
    Application.EnableEvents = blnEvents
    Application.EnableCancelKey = xlInterrupt
    m_blnInSetup = False
    m_blnCaseAsked = False
    m_strCaseSheet = vbNullString
    If m_blnCancelled Then
        strOutcome = "CANCELLED"
    ElseIf m_blnNoCase Then
        strOutcome = "FAIL"
    ElseIf Len(strFailed) > 0 Then
        strOutcome = "FAIL"
    Else
        strOutcome = "PASS"
    End If
    strTiming = modSetupLog.FinishRun(strOutcome)
    If m_blnCancelled Then
        strMsg = "Full Setup Case: CANCELLED (Esc) during " & m_strCancelStep & ". Later steps did not run."
    ElseIf m_blnNoCase Then
        strMsg = "FULL SETUP CASE FAILED: " & m_strCaseNote & " Nothing was changed."
    ElseIf Len(strFailed) = 0 Then
        strMsg = "Full Setup Case: all steps ran."
    ElseIf m_blnLogWritten Then
        ' Step names only - the detail is in the log, and the StatusBar has a length limit.
        strMsg = "Full Setup Case: FAILED" & StepNames(strFailed) & ". Other steps ran. See " & LogLocation()
    Else
        strMsg = "Full Setup Case: FAILED -" & strFailed & " Other steps ran."
    End If
    If Len(m_strCaseNote) > 0 And Not m_blnNoCase Then strMsg = strMsg & " " & m_strCaseNote
    m_strCaseNote = vbNullString
    m_blnNoCase = False
    If Len(m_strSetupInfo) > 0 Then strMsg = strMsg & " " & m_strSetupInfo
    If Len(m_strProtectNote) > 0 Then strMsg = strMsg & " " & m_strProtectNote
    m_strProtectNote = vbNullString
    If Len(strLambdas) > 0 Then strMsg = strMsg & "  |  " & strLambdas & "  |"
    If Len(strNotes) > 0 Then strMsg = strMsg & " Skipped -" & strNotes
    ' The timing first, so the status bar's length limit never cuts it off (GitHub #29).
    If Len(strTiming) > 0 Then strMsg = strTiming & " (step log: SCS)  |  " & strMsg
    Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    m_strSetupInfo = vbNullString
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then                       ' Esc between steps
        m_blnCancelled = True
        If Len(m_strCancelStep) = 0 Then m_strCancelStep = "setup"
    End If
    ' Capture first - LogError's own error handling resets Err.
    strMsg = Err.Number & ": " & Err.Description
    If LogError("Setup", Err.Number, Err.Description) Then m_blnLogWritten = True
    strFailed = strFailed & " Setup (" & strMsg & ");"
    Resume Cleanup
End Sub

' Purpose: Run one setup step, isolated. Errors the step does not handle itself land here;
'          errors it does handle are passed back through m_strStepError.
'          Logs the step as it ends (GitHub #29): PASS / FAIL / SKIPPED / CANCELLED, its seconds and a
'          message. After an Esc it does not run the step at all; the log shows it NOT RUN.
Private Sub RunSetupStep(ByVal strStep As String, ByRef strFailed As String, ByRef strNotes As String)

    Dim dblStart        As Double
    Dim strResult       As String
    Dim strMessage      As String
    Dim varStatus       As Variant
    Dim blnNotRun       As Boolean

    On Error GoTo ErrHandler

    m_strStepError = vbNullString
    m_strStepNote = vbNullString
    m_blnStepSkipped = False
    dblStart = Timer

    If m_blnCancelled Or modLog.CancelKeySeen() Then
        If Not m_blnCancelled Then m_strCancelStep = "setup"
        m_blnCancelled = True
        blnNotRun = True
        GoTo Cleanup
    End If

    ' Switched off in Setup Case Settings (SCS): skipped, and said so (Jaq, 2026-09-24).
    If Not modSetupSettings.SetupStepOn(strStep) Then
        m_strStepNote = "off in SCS"
        m_blnStepSkipped = True
        GoTo Cleanup
    End If

    ' Re-armed for every step: a step that restores xlInterrupt itself must not leave Esc unhandled.
    Application.EnableCancelKey = xlErrorHandler
    ' Cleared so whatever the step leaves on the status bar can be its log message.
    Application.StatusBar = False
    Select Case strStep
        Case "SaveCopy":                SaveSolveCopy
        Case "Backup":                  Backup
        Case "NameAllUsedRanges":       NameAllUsedRanges
        Case "CreateLevelSheets":       CreateLevelSheets
        Case "CreateBonusSheet":        CreateBonusSheet
        Case "CreateCaseInputsSheet":   CreateCaseInputsSheet "detailed"
        Case "LevelSummary":            LevelSummaryStep
        Case "OpenBonusDock":           OpenBonusDockStep
    End Select

Cleanup:
    On Error Resume Next
    If blnNotRun Then Exit Sub                    ' the log's FinishRun marks it NOT RUN
    varStatus = Application.StatusBar
    If Len(m_strStepError) > 0 Then
        strFailed = strFailed & " " & strStep & " (" & m_strStepError & ");"
    End If
    If Len(m_strStepNote) > 0 Then
        strNotes = strNotes & " " & strStep & " (" & m_strStepNote & ");"
    End If

    If modLog.CancelKeySeen() Or Left$(m_strStepError, 3) = "18:" Then
        m_blnCancelled = True
        m_strCancelStep = strStep
        strResult = "CANCELLED"
        strMessage = "Esc pressed"
    ElseIf Len(m_strStepError) > 0 Then
        strResult = "FAIL"
        strMessage = m_strStepError
    ElseIf m_blnStepSkipped Then
        strResult = "SKIPPED"
        strMessage = m_strStepNote
        If strMessage = "off in SCS" Then strMessage = "unticked above, so not run"
    Else
        strResult = "PASS"
        strMessage = m_strStepNote
        ' The Solve-folder fallback note carries a path: the log says what happened, not where.
        If strStep = "SaveCopy" And Len(m_strSetupInfo) > 0 Then strMessage = "Solve folder not found, so the copy is next to the case"
        ' An empty status bar reads back as False (sometimes as the text "False"): that is no message.
        If Len(strMessage) = 0 And VarType(varStatus) = vbString Then
            If StrComp(CStr(varStatus), "False", vbTextCompare) <> 0 Then strMessage = CStr(varStatus)
        End If
    End If
    modSetupLog.LogStep strStep, strResult, modSetupLog.SecondsSince(dblStart), strMessage
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    m_strStepError = Err.Number & ": " & Err.Description
    If LogError(strStep, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: The LevelSummary step (GitHub #19): each level's difficulty, points and bonus points as a table
'          beside the case intro and below the bonuses on sheet B (modLevelSummary).
Private Sub LevelSummaryStep()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "LevelSummary"

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim strNote As String
    Dim blnLogged As Boolean

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    Set ws = GetCaseSheet(wb)
    If ws Is Nothing Then Err.Raise m_ERR_CASE_SHEET, PROC_NAME, CaseSheetMessage()
    If Not EnsureUnprotected(ws) Then Err.Raise m_ERR_NOT_FOUND, PROC_NAME, ProtectedMessage(ws)

    If modLevelSummary.AddLevelSummary(wb, ws, strNote, blnLogged) Then
        m_strStepNote = strNote                 ' "" when written in full, else what was left out and why
    Else
        m_strStepError = strNote
        If blnLogged Then m_blnLogWritten = True
    End If

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    m_strStepError = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: The OpenBonusDock step (Jaq, 2026-10-23): runs Show Bonus Dock (BQ) through OA Robot, so the case
'          opens with its bonuses in view. OA Robot's RunCommandByName is the only way to show a task pane from
'          VBA; it works from inside a running command (tested 2026-10-23).
Private Sub OpenBonusDockStep()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "OpenBonusDock"

    Dim objRobot As Object

    On Error GoTo ErrHandler

    Set objRobot = CreateObject(m_ROBOT_PROGID)
    objRobot.RunCommandByName m_DOCK_COMMAND

Cleanup:
    Set objRobot = Nothing
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    m_strStepError = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: Put the user where the solve starts (Jaq, 2026-10-23): the first level sheet when Create Level Sheets
'          made one, else the case sheet, whatever it is called. Never sheet B or the inputs sheet. Activate is
'          deliberate here - putting the user on a sheet is the purpose. Never raises, never asks.
Private Sub LandAfterSetup(ByVal wbCase As Workbook)

    Dim wsLand As Worksheet

    On Error GoTo ErrHandler

    If wbCase Is Nothing Then GoTo Cleanup
    If SheetNameTaken(wbCase, "L01") Then
        Set wsLand = wbCase.Worksheets("L01")
    Else
        Set wsLand = QuietCaseSheet(wbCase)
    End If
    If wsLand Is Nothing Then GoTo Cleanup

    ' Worksheet.Activate fails if another workbook's window is in front - bring the case forward first.
    wbCase.Activate
    wsLand.Activate

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError("LandAfterSetup", Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: The case sheet without the "What is the case sheet called?" box: the name already given this Setup
'          run, else Case / Case-Varsity / Task, else the sheet with the most level headings. Nothing if none.
Private Function QuietCaseSheet(ByVal wb As Workbook) As Worksheet

    Dim ws As Worksheet
    Dim varName As Variant

    On Error GoTo ErrHandler

    If m_blnCaseAsked And Len(m_strCaseSheet) > 0 Then
        ' Probe: the name was typed by the user.
        On Error Resume Next
        Set ws = wb.Worksheets(m_strCaseSheet)
        On Error GoTo ErrHandler
    End If
    If ws Is Nothing Then
        For Each varName In LabelWords("Case")
            ' Probe: the sheet may simply not exist.
            On Error Resume Next
            Set ws = wb.Worksheets(CStr(varName))
            On Error GoTo ErrHandler
            If Not ws Is Nothing Then Exit For
        Next varName
    End If
    If ws Is Nothing Then Set ws = modLevelSummary.LevelSourceSheet(wb)
    Set QuietCaseSheet = ws

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Set QuietCaseSheet = Nothing
    Resume Cleanup
End Function

' Purpose: Setup's first step. Saves the case as a working copy (Save As, suffix m_COPY_SUFFIX) so
'          every later step, and the solve, happen in the copy and the original file is never
'          touched (Jaq, 2026-09-24). Skipped, with a note, when the workbook has never been saved
'          (no folder to write into) or is already a working copy (Setup run a second time, or a
'          Save Copy of File (SA) copy with the default suffix).
'          The copy goes into the user's Solve folder when one is set with Set Solve Folder (SSF;
'          GitHub #4, Gabe Sotero), else next to the case. A Solve folder that no longer exists (a
'          new machine, a renamed folder) is not created: the copy goes next to the case instead,
'          and Setup's message says where it went.
Private Sub SaveSolveCopy()

    Dim wb As Workbook
    Dim strFolder As String
    Dim strWhy As String
    Dim strSaved As String
    Dim blnFellBack As Boolean

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        m_strStepNote = "no active workbook"
        m_blnStepSkipped = True
        GoTo Cleanup
    End If
    If Len(wb.Path) = 0 Then
        m_strStepNote = "never saved, so no copy made"
        m_blnStepSkipped = True
        GoTo Cleanup
    End If
    If IsWorkingCopyName(wb.Name) Then
        m_strStepNote = "already a working copy"
        m_blnStepSkipped = True
        GoTo Cleanup
    End If

    strFolder = modSetupSettings.SolveFolder()
    If Len(strFolder) > 0 Then
        If Len(Dir$(strFolder, vbDirectory)) = 0 Then
            blnFellBack = True
            strFolder = vbNullString
        End If
    End If

    ' SaveCopyTo hands its reason back rather than writing it to the StatusBar, which Setup's
    ' own message would overwrite: a copy that did not happen is a failure, and says why.
    strWhy = SaveCopyTo(wb, m_COPY_SUFFIX, strFolder, strSaved)
    If Len(strWhy) > 0 Then
        m_strStepError = strWhy
    ElseIf blnFellBack Then
        ' Not a skip and not a failure: the copy was made, just not where the user asked.
        m_strSetupInfo = "Solve folder not found, so the _Solve copy is with the case: " & strSaved
    End If

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    m_strStepError = Err.Number & ": " & Err.Description
    If LogError("SaveSolveCopy", Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: True if a file name is a _Solve copy made by Full Setup Case: its base ends "_Solve", optionally with
'          SaveCopy's "_2".."_99" counter. Case-insensitive. Run Data Table saves such a file before it runs
'          (GitHub #22, Jaq, 2026-10-29); any other file is never saved by it.
Public Function IsSolveCopyName(ByVal strName As String) As Boolean

    Dim strBase As String
    Dim lngDot As Long

    On Error GoTo ErrHandler

    lngDot = InStrRev(strName, ".")
    If lngDot > 0 Then
        strBase = LCase$(Left$(strName, lngDot - 1))
    Else
        strBase = LCase$(strName)
    End If
    IsSolveCopyName = (strBase Like "*_" & LCase$(m_COPY_SUFFIX) Or _
                       strBase Like "*_" & LCase$(m_COPY_SUFFIX) & "_#" Or _
                       strBase Like "*_" & LCase$(m_COPY_SUFFIX) & "_##")

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsSolveCopyName = False
    Resume Cleanup
End Function

' Purpose: True if a file name is already a working copy: its base ends "_Solve" or "_Working",
'          optionally followed by SaveCopy's "_2".."_99" counter. Case-insensitive.
Private Function IsWorkingCopyName(ByVal strName As String) As Boolean

    Dim varSuffix As Variant
    Dim strBase As String
    Dim lngDot As Long

    On Error GoTo ErrHandler

    lngDot = InStrRev(strName, ".")
    If lngDot > 0 Then
        strBase = LCase$(Left$(strName, lngDot - 1))
    Else
        strBase = LCase$(strName)
    End If

    For Each varSuffix In Array(m_COPY_SUFFIX, "Working")
        If strBase Like "*_" & LCase$(varSuffix) Or _
           strBase Like "*_" & LCase$(varSuffix) & "_#" Or _
           strBase Like "*_" & LCase$(varSuffix) & "_##" Then
            IsWorkingCopyName = True
            GoTo Cleanup
        End If
    Next varSuffix

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsWorkingCopyName = False
    Resume Cleanup
End Function

'rename all sheets (to shorter names)
'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Rename Sheets
' Description:            Shortens multi-word sheet names to their initials (Level 1 Data becomes L1D)
' Macro Expression:       modCaseSetup.RenameSht()
' Generated:              01/25/2025 07:41 PM
'----------------------------------------------------------------------------------------------------
' Purpose: shorten every multi-word sheet name to one letter per word, so cross-sheet references
'          need no quotes: 'Level 1 Data'!B4 becomes L1D!B4. Words split on spaces and underscores.
'          Rewritten 2026-09-24 (Jaq):
'            - a word's DIGITS are kept after its first letter, so Level1 Data -> L1D and
'              Level2 Data -> L2D, where both used to want LD;
'            - backup sheets (BU_...) are never renamed, so the original names stay readable;
'            - a name already taken gets _2, _3... on the end rather than the sheet being skipped
'              silently. Case, Case-Varsity and Answers are left alone, as before.
'          Excel updates every formula that refers to a renamed sheet. Reports on the status bar.
Public Sub RenameSht()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "RenameSht"
    Const CMD_TITLE As String = "Rename Sheets"

    Dim wb          As Workbook
    Dim ws          As Worksheet
    Dim strName     As String
    Dim strNewName  As String
    Dim strDone     As String
    Dim lngRenamed  As Long
    Dim strStatus   As String

    On Error GoTo ErrHandler
    VBAInit

    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        strStatus = CMD_TITLE & ": no workbook is active."
        GoTo Cleanup
    End If

    For Each ws In wb.Worksheets
        strName = ws.Name
        If KeepSheetName(strName) Then GoTo NextSheet

        strNewName = ShortSheetName(strName)
        If Len(strNewName) = 0 Or StrComp(strNewName, strName, vbBinaryCompare) = 0 Then GoTo NextSheet
        strNewName = FreeSheetName(wb, strNewName)

        ws.Name = strNewName
        lngRenamed = lngRenamed + 1
        strDone = strDone & ", " & strName & " > " & strNewName
NextSheet:
    Next ws

    If lngRenamed = 0 Then
        strStatus = CMD_TITLE & ": no multi-word sheet names to shorten."
    Else
        strStatus = CMD_TITLE & ": " & lngRenamed & " renamed: " & Mid$(strDone, 3)
    End If

Cleanup:
    VBAFin                                        ' clears the status bar, so report after it
    Application.StatusBar = Left$(strStatus, m_MAX_STATUS)
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError PROC_NAME, Err.Number, Err.Description
    strStatus = CMD_TITLE & " failed at " & strName & ": " & Err.Description & " (see " & LogLocation() & ")."
    Resume Cleanup
End Sub

' Purpose: True for a sheet Rename Sheets must not touch: the case sheet, the answers, a
'          backup, or a name that is already one word. A clash counter of its own (L1D_2) does
'          not count as a second word, so a second run leaves its own names alone.
Private Function KeepSheetName(ByVal strName As String) As Boolean

    Dim lngU As Long

    lngU = InStrRev(strName, "_")
    If lngU > 1 Then
        If Mid$(strName, lngU + 1) Like "#" Or Mid$(strName, lngU + 1) Like "##" Then strName = Left$(strName, lngU - 1)
    End If

    If IsLabel(strName, "Case", True) _
       Or StrComp(strName, "Answers", vbTextCompare) = 0 _
       Or StrComp(Left$(strName, Len(m_BACKUP_PREFIX)), m_BACKUP_PREFIX, vbTextCompare) = 0 Then
        KeepSheetName = True
    Else
        KeepSheetName = (InStr(1, strName, " ") = 0 And InStr(1, strName, "_") = 0)
    End If
End Function

' Purpose: one character per word (upper case), followed by any digits later in that word:
'          "Level 1 Data" -> "L1D", "Level1 Data" -> "L1D", "Level 10 Data" -> "L10D".
Private Function ShortSheetName(ByVal strName As String) As String

    Dim varWord As Variant
    Dim strWord As String
    Dim strOut  As String
    Dim lngI    As Long

    For Each varWord In Split(Replace(strName, "_", " "), " ")
        strWord = CStr(varWord)
        If Len(strWord) > 0 Then
            strOut = strOut & UCase$(Left$(strWord, 1))
            For lngI = 2 To Len(strWord)
                If Mid$(strWord, lngI, 1) Like "#" Then strOut = strOut & Mid$(strWord, lngI, 1)
            Next lngI
        End If
    Next varWord
    ShortSheetName = Left$(strOut, m_MAX_SHEET_NAME)
End Function

' Purpose: strName if no sheet has it yet, otherwise strName_2, strName_3... (sheet names ignore case).
'          The underscore keeps the counter off the name's own digits (L1 twice -> L1_2, not L12,
'          which a Level 12 sheet wants) and stops LD2 reading as a cell address.
Private Function FreeSheetName(ByVal wb As Workbook, ByVal strName As String) As String

    Dim lngN    As Long
    Dim strTry  As String

    strTry = strName
    lngN = 1
    Do While SheetNameTaken(wb, strTry)
        lngN = lngN + 1
        strTry = Left$(strName, m_MAX_SHEET_NAME - Len(CStr(lngN)) - 1) & "_" & lngN
    Loop
    FreeSheetName = strTry
End Function

'backup all sheets (to prevent overwrite errors)
'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Backup sheets in workbook
' Description:            Copy all sheets in workbook
' Macro Expression:       modCaseSetup.Backup()
' Generated:              11/15/2024 08:44 PM
'----------------------------------------------------------------------------------------------------
' Purpose: Copy every worksheet to BU_<name>. The prefix goes at the front so that cropping a
'          long name at Excel's 31-character limit still leaves a distinct, recognisable name.
'          Sheets already starting BU_ are skipped (a second run does not back up backups);
'          very hidden sheets cannot be copied and are skipped. A sheet with more than
'          m_MAX_BACKUP_SHAPES images is backed up as cells only (BackupCellsOnly, GitHub #14).
Public Sub Backup()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "Backup"

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim wsAny As Worksheet
    Dim wsNew As Worksheet
    Dim colSheets As Collection
    Dim dicBefore As Object
    Dim varSheet As Variant
    Dim blnInit As Boolean
    Dim strErr As String

    On Error GoTo ErrHandler

    ' VBAInit turns DisplayAlerts off, so a copied sheet-scoped name clashing with a
    ' workbook name cannot raise Excel's "name already exists" prompt.
    VBAInit
    blnInit = True

    Set wb = ActiveWorkbook

    ' Snapshot the originals first - the copy loop adds sheets as it goes.
    Set colSheets = New Collection
    For Each ws In wb.Worksheets
        If StrComp(Left$(ws.Name, Len(m_BACKUP_PREFIX)), m_BACKUP_PREFIX, vbTextCompare) <> 0 _
        And ws.Visible <> xlSheetVeryHidden Then
            colSheets.Add ws
        End If
    Next ws

    For Each varSheet In colSheets
        Set ws = varSheet

        ' Identify the copy as the one sheet that was not there before, rather than
        ' trusting it to land last (a hidden last sheet can change where it goes).
        Set wsNew = Nothing
        If ws.Shapes.Count > m_MAX_BACKUP_SHAPES Then
            ' Hundreds of images: a whole-sheet copy runs Excel out of memory (GitHub #14).
            Set wsNew = BackupCellsOnly(wb, ws)
            If Not wsNew Is Nothing Then
                m_strSetupInfo = Trim$(m_strSetupInfo & " " & ws.Name & " backed up without its " _
                                 & ws.Shapes.Count & " images.")
            End If
        Else
            Set dicBefore = CreateObject("Scripting.Dictionary")
            dicBefore.CompareMode = vbTextCompare
            For Each wsAny In wb.Worksheets
                dicBefore(wsAny.Name) = True
            Next wsAny

            ws.Copy After:=wb.Worksheets(wb.Worksheets.Count)

            For Each wsAny In wb.Worksheets
                If Not dicBefore.Exists(wsAny.Name) Then
                    Set wsNew = wsAny
                    Exit For
                End If
            Next wsAny
        End If
        If wsNew Is Nothing Then Err.Raise m_ERR_NOT_FOUND, PROC_NAME, "Copy of " & ws.Name & " not found"

        wsNew.Name = BackupSheetName(wb, ws.Name)
    Next varSheet

Cleanup:
    On Error Resume Next
    If blnInit Then VBAFin
    If Len(strErr) > 0 Then
        m_strStepError = strErr
        Application.StatusBar = Left$(PROC_NAME & " failed - " & strErr, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: Back up WS as cells only, for a sheet with so many images that a whole-sheet copy runs
'          Excel out of memory (GitHub #14: 2022 MEWC Euchre, ~1,700 card images). A new sheet at the end
'          gets every row down to the last used one (values, formulas, formats, row heights) and the
'          column widths, with Excel's "copy objects with cells" off for the copy, so no image comes
'          across. Sheet-level names, page setup and the tab colour are not copied: the backup is only
'          read for its cells (Save From Example). Keeps the sheet's visibility. Returns the new sheet,
'          or Nothing on failure (logged). Never raises.
Private Function BackupCellsOnly(ByVal wb As Workbook, ByVal ws As Worksheet) As Worksheet

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "BackupCellsOnly"

    Dim wsNew       As Worksheet
    Dim lngLastRow  As Long
    Dim blnObjects  As Boolean
    Dim blnObjSaved As Boolean

    On Error GoTo ErrHandler

    Set wsNew = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    With ws.UsedRange
        lngLastRow = .Row + .Rows.Count - 1
    End With

    blnObjects = Application.CopyObjectsWithCells
    blnObjSaved = True
    Application.CopyObjectsWithCells = False
    ws.Rows("1:" & lngLastRow).Copy Destination:=wsNew.Rows(1)
    Application.CopyObjectsWithCells = blnObjects
    CopyColumnWidths ws, wsNew
    If ws.Visible <> xlSheetVisible Then wsNew.Visible = ws.Visible

    Set BackupCellsOnly = wsNew

Cleanup:
    On Error Resume Next
    If blnObjSaved Then Application.CopyObjectsWithCells = blnObjects
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError(PROC_NAME, Err.Number, ws.Name & ": " & Err.Description) Then m_blnLogWritten = True
    Set BackupCellsOnly = Nothing
    Resume Cleanup
End Function

' Purpose: BU_ + the name, cropped to 31 characters. If that is already taken (two long names
'          sharing their first 28 characters), shorten further and add ~2, ~3 ...
Private Function BackupSheetName(ByVal wb As Workbook, ByVal strName As String) As String

    ' --- CONSTANTS (local to function) ---
    Const MAX_TRIES As Long = 999

    Dim strBase As String
    Dim strTry As String
    Dim lngN As Long

    On Error GoTo ErrHandler

    strBase = m_BACKUP_PREFIX & Left$(strName, m_MAX_SHEET_NAME - Len(m_BACKUP_PREFIX))
    strTry = strBase
    lngN = 1
    Do While SheetNameTaken(wb, strTry) And lngN < MAX_TRIES
        lngN = lngN + 1
        strTry = Left$(strBase, m_MAX_SHEET_NAME - Len(CStr(lngN)) - 1) & "~" & lngN
    Loop

    BackupSheetName = strTry
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError("BackupSheetName", Err.Number, Err.Description) Then m_blnLogWritten = True
    BackupSheetName = vbNullString
End Function

' Purpose: True if any sheet in WB already has this name (sheet names ignore case).
Private Function SheetNameTaken(ByVal wb As Workbook, ByVal strName As String) As Boolean

    Dim objSheet As Object

    On Error GoTo ErrHandler

    For Each objSheet In wb.Sheets
        If StrComp(objSheet.Name, strName, vbTextCompare) = 0 Then
            SheetNameTaken = True
            Exit Function
        End If
    Next objSheet
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    SheetNameTaken = False
End Function

' Purpose: Give WSTO the same column widths as WSFROM, from column A to WSFROM's last used
'          column. Copying whole rows carries row heights and formats but NOT widths, so a
'          level or bonus sheet opened at the default width and cut off the wrapped question
'          text (Jaq, 2026-09-23). A hidden column (width 0) stays hidden.
'          A failure costs only the widths: it is logged and the sheet build carries on.
Private Sub CopyColumnWidths(ByVal wsFrom As Worksheet, ByVal wsTo As Worksheet)

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "CopyColumnWidths"

    Dim lngLastCol As Long
    Dim lngCol As Long

    On Error GoTo ErrHandler

    With wsFrom.UsedRange
        lngLastCol = .Column + .Columns.Count - 1
    End With
    For lngCol = 1 To lngLastCol
        wsTo.Columns(lngCol).ColumnWidth = wsFrom.Columns(lngCol).ColumnWidth
    Next lngCol
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
End Sub

' Purpose: Copy every shape on wsCase that belongs to the level in rows lngBegRow..lngEndRow (OwnsShape: its
'          vertical midpoint is in those rows; GitHub #37) (an explanatory
'          picture, a drawing, a grouped diagram, a text box) to wsLevel, anchored to the same cell
'          relative to the level's first row (Worksheet.Paste with a destination puts the shape's top-left
'          corner on that cell; the offset inside the cell is not kept, because Shape.Top and .Left read
'          back differently at different zoom levels, so re-placing by points lands a row out - seen on
'          the Table Soccer test, 2026-10-11). A shape starting above the level's first row is anchored on
'          row 1. Until GitHub #37 a shape had to lie WHOLLY in the level's rows, so a picture starting a row
'          or two above its heading belonged to no level and was dropped (Beetle Bust, 13 Dec 2026). Cell
'          comments are not shapes here. Through the clipboard, the
'          only route Excel gives a picture; released at the end. Only ever run during setup, never
'          mid-solve. A shape that will not copy is logged and skipped; the level is still built.
'          GitHub #14: a level with more than m_MAX_LEVEL_SHAPES images gets none of them, and a shape
'          lying over the level's input cells (MarkAsInputCells' fill, already set) is never copied.
'          Returns the number copied; lngSkipped gets the number left behind and strLeft says which and why
'          ("Picture 3 (over inputs)"), for the setup log. blnLast: this is the last level. Never raises.
Private Function CopyLevelShapes(ByVal wsCase As Worksheet, ByVal wsLevel As Worksheet, _
                                 ByVal lngBegRow As Long, ByVal lngEndRow As Long, _
                                 ByVal blnLast As Boolean, ByRef lngSkipped As Long, _
                                 ByRef strLeft As String) As Long

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "CopyLevelShapes"

    Dim shp       As Shape
    Dim rngAnchor As Range
    Dim lngCount  As Long
    Dim lngBefore As Long
    Dim lngFound  As Long
    Dim lngRow    As Long

    On Error GoTo ErrHandler

    lngSkipped = 0
    strLeft = vbNullString

    ' Over the cap, none are copied: they are a game board, not an explanatory picture (GitHub #14).
    For Each shp In wsCase.Shapes
        If OwnsShape(shp, wsCase, lngBegRow, lngEndRow, blnLast) Then lngFound = lngFound + 1
    Next shp
    If lngFound > m_MAX_LEVEL_SHAPES Then
        lngSkipped = lngFound
        strLeft = lngFound & " (over " & m_MAX_LEVEL_SHAPES & ")"
        GoTo Cleanup
    End If

    For Each shp In wsCase.Shapes
        If Not OwnsShape(shp, wsCase, lngBegRow, lngEndRow, blnLast) Then
            ' Not this level's.
        ElseIf OverInputCells(shp, wsLevel, lngBegRow) Then
            ' Covers the level's inputs: it would hide what the solver types (GitHub #14).
            lngSkipped = lngSkipped + 1
            strLeft = strLeft & ", " & shp.Name & " (over inputs)"
        Else
            ' A picture starting above the level's heading (GitHub #37) goes on row 1.
            lngRow = shp.TopLeftCell.Row - lngBegRow + 1
            If lngRow < 1 Then lngRow = 1
            Set rngAnchor = wsLevel.Cells(lngRow, shp.TopLeftCell.Column)
            lngBefore = wsLevel.Shapes.Count
            ' A shape that will not copy (linked to a file, protected) must not stop the level.
            On Error Resume Next
            shp.Copy
            wsLevel.Paste rngAnchor
            If Err.Number = 0 And wsLevel.Shapes.Count = lngBefore + 1 Then
                lngCount = lngCount + 1
            Else
                If LogError(PROC_NAME, Err.Number, shp.Name & " not copied: " & Err.Description) Then m_blnLogWritten = True
                Err.Clear
                lngSkipped = lngSkipped + 1
                strLeft = strLeft & ", " & shp.Name & " (would not copy)"
            End If
            On Error GoTo ErrHandler
        End If
    Next shp
    If Left$(strLeft, 2) = ", " Then strLeft = Mid$(strLeft, 3)

Cleanup:
    On Error Resume Next
    Application.CutCopyMode = False
    CopyLevelShapes = lngCount
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Function

' Purpose: The number of shapes on WS lying wholly within rows lngBegRow..lngEndRow (IsLevelShape),
'          counted without touching the clipboard. Never raises; 0 on failure.
Private Function CountLevelShapes(ByVal ws As Worksheet, ByVal lngBegRow As Long, ByVal lngEndRow As Long) As Long

    Dim shp      As Shape
    Dim lngFound As Long

    On Error GoTo ErrHandler

    For Each shp In ws.Shapes
        If IsLevelShape(shp, lngBegRow, lngEndRow) Then lngFound = lngFound + 1
    Next shp
    CountLevelShapes = lngFound

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    CountLevelShapes = 0
    Resume Cleanup
End Function

' Purpose: True when any cell under the shape, at its place on the level sheet (case row - lngBegRow + 1),
'          carries the input fill (m_INPUT_FILL) that Create Level Sheets has already put on the level's
'          inputs. A shape that cannot say where it sits counts as not over them. Never raises.
Private Function OverInputCells(ByVal shp As Shape, ByVal wsLevel As Worksheet, ByVal lngBegRow As Long) As Boolean

    Dim rngUnder  As Range
    Dim rngCell   As Range
    Dim lngTop    As Long
    Dim lngBottom As Long

    On Error GoTo ErrHandler

    ' A shape starting above the level's first row (GitHub #37) is measured from row 1.
    lngTop = shp.TopLeftCell.Row - lngBegRow + 1
    If lngTop < 1 Then lngTop = 1
    lngBottom = shp.BottomRightCell.Row - lngBegRow + 1
    If lngBottom < lngTop Then lngBottom = lngTop
    Set rngUnder = wsLevel.Range(wsLevel.Cells(lngTop, shp.TopLeftCell.Column), _
                                 wsLevel.Cells(lngBottom, shp.BottomRightCell.Column))
    For Each rngCell In rngUnder.Cells
        If rngCell.Interior.Color = m_INPUT_FILL Then
            OverInputCells = True
            Exit For
        End If
    Next rngCell

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    OverInputCells = False
    Resume Cleanup
End Function

' Purpose: True for a shape whose whole extent lies within rows lngBegRow..lngEndRow: its top-left cell
'          at or below lngBegRow and its bottom-right cell at or above lngEndRow. A cell comment's box
'          (msoComment) is never copied. A shape that cannot say where it sits counts as outside. Never raises.
Private Function IsLevelShape(ByVal shp As Shape, ByVal lngBegRow As Long, ByVal lngEndRow As Long) As Boolean

    ' --- CONSTANTS (local to function) ---
    Const MSO_COMMENT As Long = 4

    On Error GoTo ErrHandler

    If shp.Type = MSO_COMMENT Then GoTo Cleanup
    IsLevelShape = (shp.TopLeftCell.Row >= lngBegRow And shp.BottomRightCell.Row <= lngEndRow)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsLevelShape = False
    Resume Cleanup
End Function

' Purpose: True when the shape belongs to the level in rows lngBegRow..lngEndRow of WS: its vertical midpoint
'          lies in those rows (GitHub #37). Levels are contiguous, so every shape below the first level's
'          heading belongs to exactly one level, and a picture spanning two levels goes to the one holding
'          most of it. blnLast: the last level also owns anything below its last row. A cell comment's box
'          (msoComment) is never copied. A shape that cannot say where it sits belongs to none. Never raises.
Private Function OwnsShape(ByVal shp As Shape, ByVal ws As Worksheet, ByVal lngBegRow As Long, _
                           ByVal lngEndRow As Long, ByVal blnLast As Boolean) As Boolean

    ' --- CONSTANTS (local to function) ---
    Const MSO_COMMENT As Long = 4

    Dim dblMid As Double

    On Error GoTo ErrHandler

    If shp.Type = MSO_COMMENT Then GoTo Cleanup
    dblMid = shp.Top + shp.Height / 2
    If dblMid < ws.Rows(lngBegRow).Top Then GoTo Cleanup
    If blnLast Then
        OwnsShape = True
    Else
        OwnsShape = (dblMid < ws.Rows(lngEndRow + 1).Top)
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    OwnsShape = False
    Resume Cleanup
End Function

' Purpose: The names of the shapes on WS that reach into the first level (row lngFirstRow or below) but whose
'          midpoint is above it, so OwnsShape gives them to no level (GitHub #37: named, not dropped silently).
'          Comma-separated; "" for none. Never raises.
Private Function ShapesAboveFirstLevel(ByVal ws As Worksheet, ByVal lngFirstRow As Long) As String

    ' --- CONSTANTS (local to function) ---
    Const MSO_COMMENT As Long = 4

    Dim shp     As Shape
    Dim strList As String

    On Error GoTo ErrHandler

    For Each shp In ws.Shapes
        If shp.Type <> MSO_COMMENT Then
            If shp.BottomRightCell.Row >= lngFirstRow Then
                If shp.Top + shp.Height / 2 < ws.Rows(lngFirstRow).Top Then strList = strList & ", " & shp.Name
            End If
        End If
    Next shp
    If Len(strList) > 0 Then ShapesAboveFirstLevel = Mid$(strList, 3)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ShapesAboveFirstLevel = vbNullString
    Resume Cleanup
End Function

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Create level sheets
' Description:            Creates a sheet for each level in the Case sheet
' Macro Expression:       modCaseSetup.CreateLevelSheets()
' Generated:              11/15/2024 09:59 PM
'----------------------------------------------------------------------------------------------------
Public Sub CreateLevelSheets()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "CreateLevelSheets"

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim wsNew As Worksheet
    Dim lngLevels As Long
    Dim lngCurr As Long
    Dim lngRow As Long
    Dim lngBegRow As Long
    Dim lngEndRow As Long
    Dim lngLastRow As Long
    Dim colLRows As Collection
    Dim rngColB As Range
    Dim rngAnswers As Range
    Dim rngNumbers As Range
    Dim rngScoreCell As Range
    Dim objCell As Range
    Dim rngScore As Range
    Dim lngACol As Long
    Dim booHdrs As Boolean
    Dim blnLink As Boolean
    Dim colColList As Collection
    Dim lngCol As Long
    Dim lngEndCol As Long
    Dim rngHdrRow As Range
    Dim rngCell As Range
    Dim excludedHeaders As Object
    Dim rngRow As Range
    Dim strHeader As String
    Dim varCol As Variant
    Dim strCurrVal As String
    Dim lngShape As Long
    Dim lngShapes As Long
    Dim lngSkipped As Long
    Dim strSkipped As String
    Dim strLeft As String
    Dim strAbove As String
    Dim blnObjects As Boolean
    Dim blnObjSaved As Boolean
    Dim blnInit As Boolean
    Dim strErr As String
    Dim varLabel As Variant
    Dim varWord As Variant

    On Error GoTo ErrHandler

    'Initialize
    VBAInit
    blnInit = True
    ' Initialize excluded headers as a dictionary: Answer, Level and Points in every language (GitHub #28)
    Set excludedHeaders = CreateObject("Scripting.Dictionary")
    For Each varLabel In Array("Answer", "Level", "Points")
        For Each varWord In LabelWords(CStr(varLabel))
            excludedHeaders(CStr(varWord)) = True
        Next varWord
    Next varLabel
    'set up workbook and worksheet
    Set wb = ActiveWorkbook
    Set ws = GetCaseSheet(wb)
    If ws Is Nothing Then Err.Raise m_ERR_CASE_SHEET, PROC_NAME, CaseSheetMessage()

    '___________________worksheet exists_____________________
    'get current score cell - probe, it is only there in training files
    On Error Resume Next
    Set rngScore = ws.UsedRange.Find(What:="Current Score", LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False).Offset(1, 0)
    On Error GoTo ErrHandler

    'find each level's start row in column B (Contents-list entries already dropped)
    lngLastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    Set colLRows = LevelMarkerRows(ws)
    If colLRows Is Nothing Then Err.Raise m_ERR_NOT_FOUND, PROC_NAME, "Could not read the level headings in column B of " & ws.Name

    'count levels
    lngLevels = colLRows.Count
    If lngLevels = 0 Then Err.Raise m_ERR_NOT_FOUND, PROC_NAME, "No 'Level #' or 'Section #' cells found in column B of " & ws.Name

    ' Refuse before creating anything if level sheets already exist (a re-run) -
    ' otherwise Sheets.Add succeeds, the rename fails, and a blank sheet is left behind.
    For lngCurr = 1 To lngLevels
        If SheetNameTaken(wb, "L" & Format$(lngCurr, "00")) Then
            Err.Raise m_ERR_NOT_FOUND, PROC_NAME, "Sheet L" & Format$(lngCurr, "00") & " already exists - level sheets not created"
        End If
    Next lngCurr
    lngCurr = 0

    'loop through the levels to create new sheets
    For lngCurr = 1 To lngLevels
        'create new worksheet for the level
        Set wsNew = wb.Sheets.Add(After:=wb.Sheets(ws.Index + lngCurr - 1))
        wsNew.Name = "L" & Format$(lngCurr, "00")

        'get row numbers
        lngBegRow = colLRows(lngCurr)
        If lngCurr < lngLevels Then
            lngEndRow = colLRows(lngCurr + 1) - 1
        Else
            lngEndRow = lngLastRow
        End If

        '____________________COPY DATA________________________________________________
        'copy rows to new worksheet - cells only: the level's images are CopyLevelShapes' job below, and
        'a row copy of a case with hundreds of them ran Excel out of memory (GitHub #14)
        blnObjects = Application.CopyObjectsWithCells
        blnObjSaved = True
        Application.CopyObjectsWithCells = False
        ws.Rows(lngBegRow & ":" & lngEndRow).Copy Destination:=wsNew.Rows(1)
        Application.CopyObjectsWithCells = blnObjects
        CopyColumnWidths ws, wsNew
        wsNew.Calculate
        RelinkShiftedFormulas ws, wsNew, lngBegRow

        '____________________COLUMN SETUP WITHIN SHEETS_______________________________
        ' link answer cells to new cells in new sheet and mark input cells
        ' get column numbers for answers and inputs

        ' Find the header row with "Answer", "Level", or "Points" (any language of LabelWords, GitHub #28)
        Set rngHdrRow = FindHeaderCell(wsNew.Rows(1 & ":" & lngEndRow - lngBegRow + 1))

        ' No header row found (e.g. a one-row block from a contents list): no input
        ' columns can be identified, so input marking is skipped for this sheet.
        booHdrs = Not (rngHdrRow Is Nothing)

        ' Identify non-matching columns after column B
        Set colColList = New Collection
        lngACol = 5     'default value of 5 unless overwritten
        lngEndCol = 0
        If booHdrs Then
            For lngCol = 3 To wsNew.UsedRange.Columns.Count + 2 ' Start after column B
                strHeader = SafeText(wsNew.Cells(rngHdrRow.Row, lngCol).Value2)
                If IsLabel(strHeader, "Answer") Then lngACol = lngCol
                If Not excludedHeaders.Exists(strHeader) And strHeader <> "" Then
                    colColList.Add lngCol
                    If lngCol > lngEndCol Then
                        lngEndCol = lngCol
                    End If
                End If
            Next lngCol
        End If
        If lngEndCol = 0 Then lngEndCol = wsNew.UsedRange.Columns.Count + 2

        'loop through rows in level sheet and mark
        For lngRow = lngBegRow To lngEndRow
            'set answer lookups in Case sheet
            Set rngNumbers = ws.Cells(lngRow, 2)
            Set rngAnswers = ws.Cells(lngRow, lngACol)
            If IsError(wsNew.Cells(lngRow - lngBegRow + 1, lngACol).Value2) Then
                wsNew.Cells(lngRow - lngBegRow + 1, lngACol).Formula = ""
            End If

            blnLink = IsError(rngAnswers.Value2)
            If Not blnLink Then
                blnLink = (Not IsEmpty(rngNumbers.Value2) And IsNumeric(rngNumbers.Value2) And IsEmpty(rngAnswers.Value2))
            End If
            If Not blnLink Then
                blnLink = (InStr(rngAnswers.Formula, "#REF") > 0)
            End If
            If blnLink Then
                rngAnswers.Formula = "='" & wsNew.Name & "'!" & rngAnswers.Offset(1 - lngBegRow).Address
            End If

            'set score lookups - assumed this is the column after "Answer"
            'probe: a merged or protected cell here must not stop the level being built
            Set rngScoreCell = wsNew.Cells(lngRow - lngBegRow + 1, lngACol + 1)
            On Error Resume Next
            If IsError(rngScoreCell.Value2) Then
                rngScoreCell.Formula = "='" & ws.Name & "'!" & rngAnswers.Offset(0, 1).Address
            ElseIf Len(CStr(rngScoreCell.Value2)) > 0 Then
                rngScoreCell.Formula = "='" & ws.Name & "'!" & rngAnswers.Offset(0, 1).Address
            End If
            On Error GoTo ErrHandler

            'mark as input cells for non-standard columns with values
            If booHdrs Then
                If lngRow - lngBegRow + 1 > rngHdrRow.Row Then
                    For Each varCol In colColList
                        Set rngCell = wsNew.Cells(lngRow - lngBegRow + 1, varCol)
                        If Not IsEmpty(rngCell.Value2) And rngCell.HasFormula = False Then
                            Call MarkAsInputCells(rngCell, False)
                        End If
                    Next varCol
                End If
            End If

        Next lngRow

        'for workbooks with answers (for training), add the score at the top of each sheet
        If Not rngScore Is Nothing Then
            wsNew.Cells(1, 1).Formula = "='" & ws.Name & "'!" & rngScore.Address
        End If

        ' Shapes (GitHub #10, Jaq, 2026-10-11: every level's explanatory picture was left behind on
        ' the case sheet). The row copy brings no shapes across and anything it did bring is dropped
        ' - counting backwards, because deleting inside For Each skips every other shape - then every
        ' shape the level owns (midpoint in its rows, GitHub #37) is copied over at the same place.
        For lngShape = wsNew.Shapes.Count To 1 Step -1
            wsNew.Shapes(lngShape).Delete
        Next lngShape
        lngShapes = CopyLevelShapes(ws, wsNew, lngBegRow, lngEndRow, (lngCurr = lngLevels), lngSkipped, strLeft)
        If lngShapes > 0 Then
            m_strSetupInfo = Trim$(m_strSetupInfo & " " & wsNew.Name & ": " & lngShapes & " image(s).")
        End If
        If lngSkipped > 0 Then strSkipped = strSkipped & "; " & wsNew.Name & " " & strLeft

    Next lngCurr

    ' A shape reaching into the first level from above it is the intro's, not a level's: named, not dropped silently.
    strAbove = ShapesAboveFirstLevel(ws, colLRows(1))
    If Len(strAbove) > 0 Then strSkipped = strSkipped & "; above L01: " & strAbove
    If Len(strSkipped) > 0 Then
        strSkipped = "Images left on the case sheet: " & Mid$(strSkipped, 3) & "."
        m_strSetupInfo = Trim$(m_strSetupInfo & " " & strSkipped)
    End If

Cleanup:
    On Error Resume Next
    If blnObjSaved Then Application.CopyObjectsWithCells = blnObjects
    If blnInit Then VBAFin
    If Len(strErr) > 0 Then
        m_strStepError = strErr
        Application.StatusBar = Left$(PROC_NAME & " failed - " & strErr, m_MAX_STATUS)
    Else
        Application.Calculate
        If Len(strSkipped) > 0 Then Application.StatusBar = Left$(strSkipped, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If Not wsNew Is Nothing Then strErr = strErr & " (at level " & lngCurr & " of " & lngLevels & ")"
    If LogError(PROC_NAME, Err.Number, strErr) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: After a level block is copied to its level sheet, relink any formula whose value no
'          longer matches the case cell it came from. Copying shifts relative references with the
'          rows, so an input such as ='Wally (L5)'!X5 on Task row 197 became ='Wally (L5)'!#REF!
'          on L05 (2022 MEWC qualification, 2026-09-25), and a smaller shift would land on a valid
'          but WRONG cell with no error to show it. Such a cell becomes a link to the case cell
'          (with # when that cell spills). Formulas that still agree (game numbers =B30+1, Level
'          Total SUMs) are left alone. Never stops the level being built.
Private Sub RelinkShiftedFormulas(ByVal wsCase As Worksheet, ByVal wsLevel As Worksheet, _
                                  ByVal lngBegRow As Long)

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "RelinkShiftedFormulas"

    Dim rngFormulas As Range
    Dim rngCell     As Range
    Dim rngOrig     As Range
    Dim varNew      As Variant
    Dim varOld      As Variant
    Dim blnSame     As Boolean
    Dim blnChild    As Boolean
    Dim strLink     As String

    On Error GoTo ErrHandler

    ' Probe: SpecialCells raises when the sheet holds no formulas.
    On Error Resume Next
    Set rngFormulas = wsLevel.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo ErrHandler
    If rngFormulas Is Nothing Then GoTo Cleanup

    For Each rngCell In rngFormulas.Cells
        ' Probe: SpillParent raises outside a spill. A spilled child is never rewritten.
        blnChild = False
        On Error Resume Next
        blnChild = (rngCell.SpillParent.Address <> rngCell.Address)
        On Error GoTo ErrHandler

        If Not blnChild Then
            Set rngOrig = wsCase.Cells(rngCell.Row + lngBegRow - 1, rngCell.Column)
            varNew = rngCell.Value2
            varOld = rngOrig.Value2
            If IsError(varNew) Or IsError(varOld) Then
                blnSame = IsError(varNew) And IsError(varOld)
                If blnSame Then blnSame = (CStr(varNew) = CStr(varOld))
            Else
                blnSame = (varNew = varOld)
            End If

            If Not blnSame Then
                strLink = "='" & Replace(wsCase.Name, "'", "''") & "'!" & rngOrig.Address(True, True)
                If rngOrig.HasSpill Then strLink = strLink & "#"
                rngCell.Formula2 = strLink
            End If
        End If
    Next rngCell

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

'creates a bonus sheet with just the bonus info on
'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Create Bonus Sheet
' Description:            Creates bonus sheet "B" with bonus questions
' Macro Expression:       modCaseSetup.CreateBonusSheet()
' Generated:              01/08/2025 04:37 PM
'----------------------------------------------------------------------------------------------------
Public Sub CreateBonusSheet()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "CreateBonusSheet"

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim wsNew As Worksheet
    Dim lngRow As Long
    Dim lngBegRow As Long
    Dim lngEndRow As Long
    Dim lngLastRow As Long
    Dim rngColB As Range
    Dim rngAnswers As Range
    Dim rngNumbers As Range
    Dim rngScoreCell As Range
    Dim objCell As Range
    Dim rngScore As Range
    Dim lngACol As Long
    Dim booHdrs As Boolean
    Dim blnLink As Boolean
    Dim lngCol As Long
    Dim rngHdrRow As Range
    Dim rngRow As Range
    Dim strHeader As String
    Dim strCurrVal As String
    Dim strBonusKey As String
    Dim lngShapes As Long
    Dim blnObjects As Boolean
    Dim blnObjSaved As Boolean
    Dim blnInit As Boolean
    Dim strErr As String

    On Error GoTo ErrHandler

    m_strStepNote = vbNullString

    'Initialize
    VBAInit
    blnInit = True
    'set up workbook and worksheet
    Set wb = ActiveWorkbook
    Set ws = GetCaseSheet(wb)
    If ws Is Nothing Then Err.Raise m_ERR_CASE_SHEET, PROC_NAME, CaseSheetMessage()

    '___________________worksheet exists_____________________
    'get current score cell - probe, it is only there in training files
    On Error Resume Next
    Set rngScore = ws.UsedRange.Find(What:="Current Score", LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False).Offset(1, 0)
    On Error GoTo ErrHandler

    'cycle through column B looking for "Bonus Questions" cell
    'cycle through column B of case sheet to find first level
    lngLastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    Set rngColB = ws.Range(ws.Cells(1, 2), ws.Cells(lngLastRow, 2))
    ' Start = the "Bonus Questions" cell. End = the row before the next "Questions" /
    ' "Levels" / "Level #" cell after it, or the last row of column B.
    lngBegRow = 0
    lngEndRow = 0
    For Each objCell In rngColB.Cells
        strCurrVal = Trim$(SafeText(objCell.Value2))
        If Len(strCurrVal) > 0 Then
            If lngBegRow = 0 Then
                ' Was an exact match on "Bonus Questions" alone. The 2026 UK International
                ' Women's Day case heads its bonus block "Bonuses" and so lost all five of its
                ' bonuses - 250 points, the largest single block in that case - silently
                ' (2026-09-23). Now any column-B cell STARTING with "Bonus" also counts,
                ' provided its row carries nothing else. That proviso is what separates a
                ' section HEADING from the two things that also start with "Bonus": the
                ' Contents-table row (difficulty, points and title beside it) and the bonus
                ' rows themselves ("Bonus 1", with level, points and the question beside them).
                ' The exact phrase still matches unconditionally, so no layout that worked
                ' before can stop working now.
                If IsLabel(strCurrVal, "BonusHeading", True) Then
                    lngBegRow = objCell.Row
                ElseIf StrComp(Left$(strCurrVal, 5), "Bonus", vbTextCompare) = 0 Then
                    If Application.WorksheetFunction.CountA(objCell.EntireRow) <= 1 Then
                        lngBegRow = objCell.Row
                    End If
                End If
            ElseIf strCurrVal = "Questions" Or strCurrVal = "Levels" Or IsLevelMarker(strCurrVal) Then
                lngEndRow = objCell.Row - 1
                Exit For
            End If
        End If
    Next objCell

    ' No bonus block is a normal layout, not a fault: skip, and say so.
    If lngBegRow = 0 Then
        m_strStepNote = "no 'Bonus Questions' cell in column B"
        GoTo Cleanup
    End If
    If lngEndRow = 0 Then lngEndRow = lngLastRow

    If SheetNameTaken(wb, "B") Then Err.Raise m_ERR_NOT_FOUND, PROC_NAME, "Sheet B already exists - bonus sheet not created"

    'create new worksheet for bonuses
    Set wsNew = wb.Sheets.Add(After:=wb.Sheets(ws.Index))
    wsNew.Name = "B"
    ' A new sheet shows Excel's gridlines. The copied bonus rows hide them with their white fill, the rows below
    ' (where the Dr. Kazza level table goes) did not (Jaq, 2026-10-23). The new sheet is the active one in its
    ' window right now, which is what HideGridlines needs.
    HideGridlines wsNew

    '____________________COPY DATA________________________________________________
    'copy rows to new worksheet - with their images, unless there are more than the cap (GitHub #14)
    lngShapes = CountLevelShapes(ws, lngBegRow, lngEndRow)
    blnObjects = Application.CopyObjectsWithCells
    blnObjSaved = True
    If lngShapes > m_MAX_LEVEL_SHAPES Then Application.CopyObjectsWithCells = False
    ws.Rows(lngBegRow & ":" & lngEndRow).Copy Destination:=wsNew.Rows(1)
    Application.CopyObjectsWithCells = blnObjects
    If lngShapes > m_MAX_LEVEL_SHAPES Then
        m_strSetupInfo = Trim$(m_strSetupInfo & " " & wsNew.Name & ": " & lngShapes & " image(s) left on the case sheet.")
    End If
    CopyColumnWidths ws, wsNew
    wsNew.Calculate

    '____________________COLUMN SETUP WITHIN SHEETS_______________________________
    ' link answer cells to new cells in new sheet
    ' get column numbers for answers

    ' Find the header row with "Answer", "Level", or "Points" (any language of LabelWords, GitHub #28)
    Set rngHdrRow = FindHeaderCell(wsNew.Rows(1 & ":" & lngEndRow - lngBegRow + 1))

    booHdrs = Not (rngHdrRow Is Nothing)

    'identify answer column
    lngACol = 5     'default value of 5 unless overwritten
    If booHdrs Then
        For lngCol = 3 To wsNew.UsedRange.Columns.Count + 2 ' Start after column B
            strHeader = SafeText(wsNew.Cells(rngHdrRow.Row, lngCol).Value2)
            If IsLabel(strHeader, "Answer") Then lngACol = lngCol
        Next lngCol
    End If

    'loop through rows in bonus sheet and link
    For lngRow = lngBegRow To lngEndRow
        'set answer lookups in Case sheet
        Set rngNumbers = ws.Cells(lngRow, 2)
        Set rngAnswers = ws.Cells(lngRow, lngACol)
        If IsError(wsNew.Cells(lngRow - lngBegRow + 1, lngACol).Value2) Then
            wsNew.Cells(lngRow - lngBegRow + 1, lngACol).Formula = ""
        End If

        blnLink = IsError(rngAnswers.Value2)
        If Not blnLink Then
            ' "Bonus 1" or, since 2026-09-25, "Bonus A" (2025 MEWC qualification rounds): a single
            ' letter after "Bonus" counts as a bonus row too.
            strBonusKey = Trim(Replace(SafeText(rngNumbers.Value2), "Bonus", ""))
            blnLink = (Not IsEmpty(rngNumbers.Value2) And _
                       (IsNumeric(strBonusKey) Or strBonusKey Like "[A-Za-z]") And _
                       IsEmpty(rngAnswers.Value2))
        End If
        If Not blnLink Then
            blnLink = (InStr(rngAnswers.Formula, "#REF") > 0)
        End If
        If blnLink Then
            rngAnswers.Formula = "='" & wsNew.Name & "'!" & rngAnswers.Offset(1 - lngBegRow).Address
        End If

        'set score lookups - assumed this is the column after "Answer"
        'probe: a merged or protected cell here must not stop the sheet being built
        Set rngScoreCell = wsNew.Cells(lngRow - lngBegRow + 1, lngACol + 1)
        On Error Resume Next
        If IsError(rngScoreCell.Value2) Then
            rngScoreCell.Formula = "='" & ws.Name & "'!" & rngAnswers.Offset(0, 1).Address
        ElseIf Len(CStr(rngScoreCell.Value2)) > 0 Then
            rngScoreCell.Formula = "='" & ws.Name & "'!" & rngAnswers.Offset(0, 1).Address
        End If
        On Error GoTo ErrHandler

    Next lngRow

    'for workbooks with answers (for training), add the score at the top of each sheet
    If Not rngScore Is Nothing Then
        wsNew.Cells(1, 1).Formula = "='" & ws.Name & "'!" & rngScore.Address
    End If

Cleanup:
    On Error Resume Next
    If blnObjSaved Then Application.CopyObjectsWithCells = blnObjects
    If blnInit Then VBAFin
    If Len(strErr) > 0 Then
        m_strStepError = strErr
        Application.StatusBar = Left$(PROC_NAME & " failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(m_strStepNote) > 0 Then
        Application.StatusBar = PROC_NAME & " skipped - " & m_strStepNote
    Else
        Application.Calculate
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: Build a data table block at rngTarget for the level in view. Returns the block's input
'          cell, or Nothing on failure (the reason goes to the StatusBar, and to the log for errors).
'          Nothing is left half-built: if an error strikes after writing started, exactly the cells
'          written are cleared again, and answer cells already re-linked get their old formulas back.
'          Level in view:
'            - rngExample, when the caller passes the example-label cell (Create Data Table does);
'            - else on an L## sheet: the example row in column B (a row reading "Example3"/"Example 3"
'              with an Answer header two rows above);
'            - else the active cell, which must hold the "Example#" label.
'          Games: LevelGameRows - the numbers below the example row in the same column, stopping at the
'          next section (another example, a level heading, "Game #", "Level Code", a Bonus heading) or
'          at the first non-number after the games, so bonus questions or a reference list below are
'          never taken for games.
Public Function BuildDataTable(ByVal rngTarget As Range, Optional ByVal rngExample As Range = Nothing) As Range

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "BuildDataTable"
    Const MAX_SCAN_ROWS As Long = 1000

    Dim rngAC As Range
    Dim ws As Worksheet
    Dim strCV As String
    Dim lngQs() As Long
    Dim lngQRows() As Long      ' sheet row of each game, for linking its answer cell
    Dim strLabel As String      ' the example row's own label text, e.g. "Example3" or "Example 3"
    Dim blnLevelSheet As Boolean
    Dim lngGameCol As Long
    Dim lngStopRow As Long
    Dim lngRow As Long
    Dim lngQCnt As Long
    Dim lngCurrQ As Long
    Dim lngCol As Long
    Dim lngRunStart As Long     ' first sheet column of the current run of side-by-side inputs (#24)
    Dim lngRunFirst As Long     ' that column's place among the inputs (1 = the first input)
    Dim lngPrevCol As Long
    Dim lngExRow As Long
    Dim lngHdRow As Long
    Dim lngACol As Long
    Dim lngInCnt As Long
    Dim colIn As Collection
    Dim varCol As Variant
    Dim blnInit As Boolean
    Dim blnWriting As Boolean
    Dim strMsg As String
    Dim strErr As String
    Dim rngExpected As Range
    Dim rngCheck As Range
    Dim strIn As String
    Dim strOut As String
    Dim strExp As String
    Dim objCond As Object
    Dim colGames As Collection
    Dim varGameRow As Variant
    Dim rngWritten As Range     ' every cell written, so a failure clears exactly those
    Dim varOldAns() As Variant  ' answer-cell formulas before linking, restored on failure
    Dim blnLinking As Boolean
    Dim strCalcNote As String
    Dim blnEvents As Boolean

    On Error GoTo ErrHandler

    strCalcNote = modDataTable.CalcOffNote()      ' before VBAInit changes the mode
    If Len(strCalcNote) > 0 Then Application.StatusBar = "Create Data Table:" & strCalcNote
    VBAInit
    blnInit = True
    ' Every copy and lookup is a write, and each would fire any add-in or workbook listening for changes (#24).
    ' Esc raises error 18 into the handler, so events and calculation are put back however the run stops.
    blnEvents = Application.EnableEvents
    Application.EnableEvents = False
    Application.EnableCancelKey = xlErrorHandler

    Set ws = rngTarget.Parent
    If rngExample Is Nothing Then
        If Not ActiveSheet Is ws Then
            strMsg = "Create Data Table: the target cell is not on the active sheet."
            GoTo Cleanup
        End If
        Set rngAC = ActiveCell
    Else
        Set rngAC = rngExample
    End If

    'make sure target row is row 2 or higher
    If rngTarget.Row = 1 Then Set rngTarget = ws.Cells(2, rngTarget.Column)

    ' 1. The example row, and the column the game numbers are in.
    blnLevelSheet = IsLevelSheetName(ws.Name) And (rngExample Is Nothing)
    If blnLevelSheet Then
        lngGameCol = 2
        lngStopRow = ws.Cells(ws.Rows.Count, lngGameCol).End(xlUp).Row
        lngExRow = FindExampleRow(ws, 1, lngStopRow)
        If lngExRow = 0 Then
            strMsg = "Create Data Table: no 'Example#' row found in column B of " & ws.Name & "."
            GoTo Cleanup
        End If
    Else
        If Not IsExampleLabel(rngAC.Value2) Then
            strMsg = "Create Data Table: select an 'Example#' cell or use a level sheet named 'L##'."
            GoTo Cleanup
        End If
        lngGameCol = rngAC.Column
        lngExRow = rngAC.Row
        lngStopRow = ws.Cells(ws.Rows.Count, lngGameCol).End(xlUp).Row
    End If
    If lngStopRow > lngExRow + MAX_SCAN_ROWS Then lngStopRow = lngExRow + MAX_SCAN_ROWS
    strLabel = SafeText(ws.Cells(lngExRow, lngGameCol).Value2)

    ' 2. Game numbers below the example row (the shared rule Create Data Table also uses).
    Set colGames = LevelGameRows(ws, lngGameCol, lngExRow, lngStopRow)
    lngQCnt = 0
    For Each varGameRow In colGames
        lngQCnt = lngQCnt + 1
        ReDim Preserve lngQs(1 To lngQCnt)
        ReDim Preserve lngQRows(1 To lngQCnt)
        lngQs(lngQCnt) = CLng(ws.Cells(varGameRow, lngGameCol).Value2)
        lngQRows(lngQCnt) = varGameRow
    Next varGameRow

    If lngQCnt = 0 Then
        strMsg = "Create Data Table: no game numbers found below " & ws.Cells(lngExRow, lngGameCol).Address(False, False) & "."
        GoTo Cleanup
    End If

    lngHdRow = HeaderRowFor(ws, lngExRow)
    If lngHdRow < 1 Then
        strMsg = "Create Data Table: no header row above the example row."
        GoTo Cleanup
    End If

    ' Refuse before writing anything if an old What-If table sits where the results would go -
    ' Excel will not overwrite part of one.
    If HasTableFormulas(ws.Range(ws.Cells(rngTarget.Row + 4, rngTarget.Column + 1), _
                                 ws.Cells(rngTarget.Row + 3 + lngQCnt, rngTarget.Column + 1))) Then
        strMsg = "Create Data Table: an old What-If data table is at " & _
                 ws.Cells(rngTarget.Row + 4, rngTarget.Column + 1).Address(False, False) & " - clear it first."
        GoTo Cleanup
    End If

    ' The inputs, and the Answer column: the one rule, shared with Create Data Table's placement.
    Set colIn = LevelInputColumns(ws, lngGameCol, lngExRow, lngACol)
    If colIn Is Nothing Then
        strMsg = "Create Data Table: could not read the inputs on the example row - see " & LogLocation()
        GoTo Cleanup
    End If

    ' 3. Write the block. From here on a failure clears what was written.
    blnWriting = True
    ' The input cell holds the example row's exact text, so the XLOOKUPs find it whichever way the
    ' case writes it.
    Set rngWritten = rngTarget
    rngTarget.value = strLabel
    ' Each input: its header and example cell (their look), and an XLOOKUP of the game. Done a run of side-by-side
    ' input columns at a time (WriteInputRun): one Range.Copy per cell made a 200-input level take 12 s and more
    ' (GitHub #24, Chien Chi-He).
    For Each varCol In colIn
        lngCol = varCol
        lngInCnt = lngInCnt + 1
        If lngRunStart = 0 Then
            lngRunStart = lngCol
            lngRunFirst = lngInCnt
        ElseIf lngCol <> lngPrevCol + 1 Then
            WriteInputRun ws, rngTarget, lngHdRow, lngExRow, lngGameCol, lngRunStart, lngPrevCol, lngRunFirst, rngWritten
            lngRunStart = lngCol
            lngRunFirst = lngInCnt
        End If
        lngPrevCol = lngCol
    Next varCol
    If lngRunStart > 0 Then
        WriteInputRun ws, rngTarget, lngHdRow, lngExRow, lngGameCol, lngRunStart, lngPrevCol, lngRunFirst, rngWritten
    End If

    'set up formula cell (and the Expected / Check label and value cells below the input)
    Set rngWritten = AddToRange(rngWritten, ws.Range(ws.Cells(rngTarget.Row + 1, rngTarget.Column), _
                                                     ws.Cells(rngTarget.Row + 2, rngTarget.Column + 1)))
    Set rngWritten = AddToRange(rngWritten, ws.Cells(rngTarget.Row + 3, rngTarget.Column + 1))
    ws.Cells(rngTarget.Row + 3, rngTarget.Column + 1).value = "ANSWER"
    ws.Cells(rngTarget.Row + 3, rngTarget.Column + 1).Interior.Color = modDataTable.g_ANSWER_GREEN

    'example check, in the two free rows just above the table (Jaq, 2026-09-14):
    '   Expected | the example's own answer from the Answer column
    '   Check    | MATCH / DIFFERS between ANSWER and Expected (or which game is loaded)
    Set rngExpected = ws.Cells(rngTarget.Row + 1, rngTarget.Column + 1)
    Set rngCheck = ws.Cells(rngTarget.Row + 2, rngTarget.Column + 1)
    ws.Cells(rngTarget.Row + 1, rngTarget.Column).value = "Expected"
    ws.Cells(rngTarget.Row + 2, rngTarget.Column).value = "Check"
    If lngACol > 2 Then
        ' A blank example answer must stay blank - a bare link would turn it into 0 and give a
        ' false MATCH / DIFFERS.
        strExp = ws.Cells(lngExRow, lngACol).Address(True, True)
        rngExpected.Formula = "=IF(ISBLANK(" & strExp & "),""""," & strExp & ")"
    End If
    strIn = rngTarget.Address(True, True)
    strOut = ws.Cells(rngTarget.Row + 3, rngTarget.Column + 1).Address(False, False)
    strExp = rngExpected.Address(False, False)
    ' Errors are caught first (a half-built solve often returns #N/A); numbers compare within a
    ' small tolerance; text compares as text.
    rngCheck.Formula = "=IF(ISNUMBER(" & strIn & "),""game ""&" & strIn & "&"" loaded""," & _
                       "IF(ISERROR(" & strOut & "),""output is an error""," & _
                       "IF(ISERROR(" & strExp & "),""expected is an error""," & _
                       "IF(" & strExp & "="""",""no expected answer""," & _
                       "IF(" & strOut & "=""ANSWER"",""point ANSWER at output""," & _
                       "IF(IFERROR(ABS(" & strOut & "-" & strExp & ")<0.000001," & strOut & "&""""=" & strExp & "&""""),""MATCH"",""DIFFERS""))))))"
    rngCheck.FormatConditions.Delete
    Set objCond = rngCheck.FormatConditions.Add(Type:=xlTextString, String:="is an error", TextOperator:=xlContains)
    objCond.Interior.Color = RGB(255, 199, 206)
    objCond.Font.Color = RGB(156, 0, 6)
    Set objCond = rngCheck.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""MATCH""")
    objCond.Interior.Color = RGB(198, 239, 206)
    objCond.Font.Color = RGB(0, 97, 0)
    Set objCond = rngCheck.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""DIFFERS""")
    objCond.Interior.Color = RGB(255, 199, 206)
    objCond.Font.Color = RGB(156, 0, 6)

    'game numbers and results
    Set rngWritten = AddToRange(rngWritten, ws.Range(ws.Cells(rngTarget.Row + 4, rngTarget.Column), _
                                                     ws.Cells(rngTarget.Row + 3 + lngQCnt, rngTarget.Column + 1)))
    For lngCurrQ = 1 To lngQCnt
        ws.Cells(rngTarget.Row + 3 + lngCurrQ, rngTarget.Column).value = lngQs(lngCurrQ)
    Next lngCurrQ

    'results column: #N/A until Run Data Table (RDT) fills it with static values.
    'No What-If data table - Excel's TABLE() recalculates on every change and breaks down as the
    'solve formula grows (Jaq, 2026-09-14).
    ws.Range(ws.Cells(rngTarget.Row + 4, rngTarget.Column + 1), _
             ws.Cells(rngTarget.Row + 3 + lngQCnt, rngTarget.Column + 1)).Value2 = CVErr(xlErrNA)

    'points answers at table - on a level sheet or straight on the Case sheet, using the row each
    'game was found on
    If lngACol > 2 Then
        ' Keep the old answer formulas first, so a failure part-way can put them back.
        ReDim varOldAns(1 To lngQCnt)
        For lngCurrQ = 1 To lngQCnt
            varOldAns(lngCurrQ) = ws.Cells(lngQRows(lngCurrQ), lngACol).Formula
        Next lngCurrQ
        blnLinking = True
        For lngCurrQ = 1 To lngQCnt
            ws.Cells(lngQRows(lngCurrQ), lngACol).Formula = "=" & _
                ws.Cells(rngTarget.Row + 3 + lngCurrQ, rngTarget.Column + 1).Address(0, 0)
        Next lngCurrQ
        blnLinking = False
    End If

    blnWriting = False
    Set BuildDataTable = rngTarget
    strMsg = "Create Data Table: block ready at " & rngTarget.Address(False, False) & _
             " - point ANSWER at your output, then run Run Data Table (RDT)."

Cleanup:
    On Error Resume Next
    If blnInit Then Application.EnableCancelKey = xlDisabled   ' no Esc while the block is undone and state put back
    If Len(strErr) > 0 And blnWriting Then
        ' Undo the half-built block: exactly the cells written, and any answer links already changed.
        If blnLinking Then
            For lngCurrQ = 1 To lngQCnt
                ws.Cells(lngQRows(lngCurrQ), lngACol).Formula = varOldAns(lngCurrQ)
            Next lngCurrQ
        End If
        If Not rngWritten Is Nothing Then rngWritten.Clear
        Set BuildDataTable = Nothing
    End If
    If blnInit Then
        Application.EnableEvents = blnEvents
        VBAFin
        Application.EnableCancelKey = xlInterrupt
    End If
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$(PROC_NAME & " failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, Err.Description) Then
        m_blnLogWritten = True
        strErr = strErr & " - see " & LogLocation()
    End If
    Resume Cleanup
End Function

' Purpose: GitHub #24: BuildDataTable's header and input cells for one run of side-by-side input columns
'          (lngFirstCol to lngLastCol, the lngFirstIn-th input onwards). The header and example cells' look in
'          one Range.Copy per row (a Destination copy does not touch the clipboard); cell by cell through
'          CopyCellLook when the run holds a merged cell, which is never copied as a merge (GitHub #27). Then the
'          run's XLOOKUPs in one assignment: the same R1C1 formula, each reading its own input column. Adds the
'          cells to rngWritten. No handler of its own by design: errors propagate to BuildDataTable, which
'          clears what was written.
Private Sub WriteInputRun(ByVal ws As Worksheet, ByVal rngTarget As Range, ByVal lngHdRow As Long, _
                          ByVal lngExRow As Long, ByVal lngGameCol As Long, ByVal lngFirstCol As Long, _
                          ByVal lngLastCol As Long, ByVal lngFirstIn As Long, ByRef rngWritten As Range)

    Dim rngHdSrc As Range
    Dim rngExSrc As Range
    Dim rngDst As Range
    Dim lngWidth As Long
    Dim lngDstCol As Long
    Dim lngOffset As Long
    Dim lngI As Long
    Dim strInCol As String

    lngWidth = lngLastCol - lngFirstCol + 1
    lngDstCol = rngTarget.Column + lngFirstIn
    Set rngHdSrc = ws.Range(ws.Cells(lngHdRow, lngFirstCol), ws.Cells(lngHdRow, lngLastCol))
    Set rngExSrc = ws.Range(ws.Cells(lngExRow, lngFirstCol), ws.Cells(lngExRow, lngLastCol))
    Set rngDst = ws.Range(ws.Cells(rngTarget.Row - 1, lngDstCol), ws.Cells(rngTarget.Row, lngDstCol + lngWidth - 1))
    Set rngWritten = AddToRange(rngWritten, rngDst)

    ' MergeCells is False only when no cell of the range is merged (True or Null otherwise).
    If rngHdSrc.MergeCells = False And rngExSrc.MergeCells = False Then
        rngHdSrc.Copy Destination:=rngDst.Rows(1)
        rngExSrc.Copy Destination:=rngDst.Rows(2)
    Else
        For lngI = 0 To lngWidth - 1
            CopyCellLook ws.Cells(lngHdRow, lngFirstCol + lngI), ws.Cells(rngTarget.Row - 1, lngDstCol + lngI)
            CopyCellLook ws.Cells(lngExRow, lngFirstCol + lngI), ws.Cells(rngTarget.Row, lngDstCol + lngI)
        Next lngI
    End If

    ' The input column, relative to each lookup cell: the same distance for the whole run.
    lngOffset = lngFirstCol - lngDstCol
    If lngOffset = 0 Then
        strInCol = "C"
    Else
        strInCol = "C[" & lngOffset & "]"
    End If
    rngDst.Rows(2).FormulaR1C1 = "=XLOOKUP(R" & rngTarget.Row & "C" & rngTarget.Column & ",C" & lngGameCol & _
                                 "," & strInCol & ",,0)"
End Sub

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Create Case Inputs Sheet
' Description:            Create case inputs sheet listing columns B onwards for question rows in "Case" sheet
' Macro Expression:       modCaseSetup.CreateCaseInputsSheet()
' Generated:              12/03/2024 10:04 AM
'----------------------------------------------------------------------------------------------------
'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Create Case Inputs Sheet
' Description:            Creates a case inputs sheet with the inputs for the current case
' Macro Expression:       modCaseSetup.CreateCaseInputsSheet()
' Generated:              01/03/2025 08:10 PM
'----------------------------------------------------------------------------------------------------
' inputs cell value of active cell when command is run
'if cell is blank, regular method
Public Sub CreateCaseInputsSheet(Optional ByVal strDetailed As String = "")

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "CreateCaseInputsSheet"

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim wsNew As Worksheet
    Dim booDetailed As Boolean
    Dim blnInit As Boolean
    Dim blnWasProtected As Boolean
    Dim strErr As String

    On Error GoTo ErrHandler

    VBAInit
    blnInit = True

    Set wb = ActiveWorkbook
    Set ws = GetCaseSheet(wb)
    If ws Is Nothing Then Err.Raise m_ERR_CASE_SHEET, PROC_NAME, CaseSheetMessage()
    ' A protected sheet refuses .Formula (1004) and its Find returns the wrong last cell (GitHub #31).
    blnWasProtected = IsSheetProtected(ws)
    If Not EnsureUnprotected(ws) Then Err.Raise m_ERR_NOT_FOUND, PROC_NAME, ProtectedMessage(ws)
    booDetailed = (Len(strDetailed) > 0)
    If SheetNameTaken(wb, "CaseInputs") Then Err.Raise m_ERR_NOT_FOUND, PROC_NAME, "Sheet CaseInputs already exists - inputs sheet not created"

    'worksheet exists
    Set wsNew = wb.Sheets.Add(After:=wb.Sheets(ws.Index))
    wsNew.Name = "CaseInputs"
    'freeze panes below header
    With ActiveWindow
        If .FreezePanes Then .FreezePanes = False
        .SplitColumn = 3            ' Game and Level stay in view
        ' The detailed sheet's header sits below the slicer band (GitHub #39): band and header stay in view.
        If booDetailed Then .SplitRow = m_CI_HDR_ROW Else .SplitRow = 2
        .FreezePanes = True
    End With
    If Not booDetailed Then
        wsNew.Cells(2, 2).Formula2 = "=CaseInputs()"
    Else
        Call DetailedInputs(ws, wsNew)
    End If

Cleanup:
    On Error Resume Next
    If blnInit Then VBAFin
    If Len(strErr) > 0 Then
        m_strStepError = strErr
        Application.StatusBar = Left$(PROC_NAME & " failed - " & strErr, m_MAX_STATUS)
    ElseIf blnWasProtected And Not m_blnInSetup Then
        Application.StatusBar = "Create Case Inputs Sheet: done. '" & ws.Name & _
                                "' was protected (no password) and is now unprotected."
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

'more detailed breakdown of inputs for non-standard layouts
'No handler of its own by design: it is only called from CreateCaseInputsSheet, and an error
'here must propagate to that caller's handler so the step is reported as failed.
Private Sub DetailedInputs(ByVal ws As Worksheet, ByVal wsNew As Worksheet)

    ' --- CONSTANTS (local to function) ---
    Const HDR_OUT_ROW   As Long = m_CI_HDR_ROW          ' headers written from column B on this row (#39: below the slicers)
    Const FIRST_OUT_ROW As Long = m_CI_HDR_ROW + 1      ' game rows from here, game # in column B

    Dim rngLast As Range
    Dim varData As Variant
    Dim varFormulas As Variant
    Dim varOut() As Variant
    Dim varHdrOut() As Variant
    Dim lngIncCols() As Long
    Dim strHeaders() As String
    Dim lngInc As Long
    Dim lngEndRow As Long
    Dim lngEndCol As Long
    Dim lngHdrRow As Long
    Dim lngHdr As Long
    Dim lngRowOut As Long
    Dim lngRow As Long
    Dim lngCol As Long
    Dim lngExCont As Long
    Dim lngFirstCol As Long
    Dim lngContLeft As Long
    Dim strCV As String
    Dim strHdr As String
    Dim strHdrCV As String
    Dim strGame As String
    Dim booHdr As Boolean
    Dim booSkip As Boolean
    Dim lngHdrAnsCol As Long
    Dim lngScan As Long
    Dim lngLevelCol As Long         ' this level's "Level" column on the case sheet, 0 if none
    Dim varLevel As Variant         ' the level written for the current game (Empty if none)
    Dim varAllFormulas As Variant   ' the whole block's formulas, one read (GitHub #36)
    Dim blnGameVal() As Boolean     ' per column: one of this level's games has a typed value there
    Dim blnExVal As Boolean         ' the example row has a typed value in this column
    Dim lngExFirst As Long          ' the first column the example has a typed value in
    Dim lngBlankHdr As Long         ' header-less input columns named so far (#39)
    Dim lngGame As Long
    Dim strGameB As String

    ' Last row: column B's last row, or the last cell with content if that is lower (the final
    ' game's extra rows can sit below the last game number). Find, not UsedRange, which
    ' over-reports when formatting runs past the data.
    lngEndRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    Set rngLast = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not rngLast Is Nothing Then
        If rngLast.Row > lngEndRow Then lngEndRow = rngLast.Row
    End If
    ' Last column the same way (+2 as before) - UsedRange stretches to any stray formatted cell.
    Set rngLast = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If rngLast Is Nothing Then
        lngEndCol = 3
    Else
        lngEndCol = rngLast.Column + 2
    End If
    If lngEndCol < 3 Then lngEndCol = 3
    If lngEndCol > ws.Columns.Count Then lngEndCol = ws.Columns.Count

    ' One read of the whole block. .Value, not .Value2, on purpose: this sheet is a human-readable
    ' view of the inputs, so a date should read as a date rather than a serial number.
    varData = ws.Range(ws.Cells(1, 1), ws.Cells(lngEndRow, lngEndCol)).value
    ' A spilled cell's Formula is "", so "typed value" = a formula text that is not empty and not "=...".
    varAllFormulas = ws.Range(ws.Cells(1, 1), ws.Cells(lngEndRow, lngEndCol)).Formula
    ReDim varOut(1 To lngEndRow, 1 To lngEndCol)
    ReDim varHdrOut(1 To 1, 1 To lngEndCol)
    lngInc = 0
    lngRowOut = 0

    ' Cycle through the rows in memory.
    For lngRow = 1 To lngEndRow
        strCV = SafeText(varData(lngRow, 2))
        ' Was Left$(strCV, 7) = "Example" - case-SENSITIVE, and English only. Now goes through the
        ' shared prefix list. The Len cap stays: it is what stops a long prose sentence beginning
        ' "Example 1: The requested character is..." being taken for a label.
        ' Trimmed (ordinary AND non-breaking spaces) before testing: this site reads the left of
        ' the raw string, so a LEADING space used to make " Example3" invisible here. Never seen in
        ' the 152-case library, but it costs nothing to be safe. The Len cap uses the trimmed length
        ' too, or a padded cell would slip past the guard that stops prose matching.
        If ExamplePrefixLen(Trim$(Replace(strCV, Chr$(160), " "))) > 0 _
           And Len(Trim$(Replace(strCV, Chr$(160), " "))) <= 10 Then
            ' Example row: rebuild this level's output-column -> source-column map by header name,
            ' so levels whose input columns are reordered still line up.
            lngContLeft = 0
            ' Header row = nearest non-blank cell in column B above the example, STEPPING OVER any
            ' further example labels on the way up. A level with two worked rows (Example3a and
            ' Example3b) has them adjacent, with the spacer below the pair rather than between
            ' them, so the plain walk stopped on the FIRST example row and took its DATA VALUES
            ' as the header names. Measured 2026-09-23 on the 2026 UK International Women's Day
            ' case, levels 3 and 7: the level's real input column was left empty and its data
            ' landed in junk columns headed "GB144587/31758" and "Possenhofen Castle", while the
            ' Level/Points/check columns - no longer excluded, because their headers now read
            ' "3", "0", "6" - were pulled in as inputs. Silent: no error, nothing in the log.
            ' Same test as the example-row test above, so the two cannot drift apart.
            lngHdrRow = lngRow - 1
            Do While lngHdrRow > 1
                strHdrCV = Trim$(Replace(SafeText(varData(lngHdrRow, 2)), Chr$(160), " "))
                If Len(strHdrCV) > 0 Then
                    If Not (ExamplePrefixLen(strHdrCV) > 0 And Len(strHdrCV) <= 10) Then Exit Do
                End If
                lngHdrRow = lngHdrRow - 1
            Loop
            If lngHdrRow < 1 Then lngHdrRow = 1
            ' Where the preamble ends: the Answer column in THIS level's header row. Everything
            ' from the game number across to it is the fixed Game/Level/Points/Answer block;
            ' anything right of it is an input, whatever it happens to be called.
            lngHdrAnsCol = 0
            For lngScan = 3 To lngEndCol
                If IsLabel(SafeText(varData(lngHdrRow, lngScan)), "Answer") Then
                    lngHdrAnsCol = lngScan
                    Exit For
                End If
            Next lngScan
            ' THE LEVEL OF EACH GAME (GitHub #3, Ben de Leon / Jaq, 2026-10-08): CaseInputs carries
            ' it in column C so a level can be filtered, named (L06_Inputs) and loaded (Level Inputs).
            ' Read from the case's own "Level" column in the preamble (left of Answer). A case with
            ' no Level column gets no level at all - not a guess (Jaq): Level Inputs then says so.
            lngLevelCol = 0
            For lngScan = 3 To lngHdrAnsCol - 1
                If IsLabel(SafeText(varData(lngHdrRow, lngScan)), "Level") Then
                    lngLevelCol = lngScan
                    Exit For
                End If
            Next lngScan
            ' reset current column numbers
            If lngInc > 0 Then ReDim lngIncCols(1 To lngInc)
            ' formulas for this one row only - example inputs that are formulas are not inputs
            varFormulas = ws.Range(ws.Cells(lngRow, 1), ws.Cells(lngRow, lngEndCol)).Formula
            ' GitHub #36 (Fabian Sjoblom, It's Probably a Crab L5): an example can leave an input blank that the
            ' games use, and the column was dropped for every game. As in Create Data Table (#15): a column is an
            ' input when the example OR any of this level's games has a typed value in it. The games are the
            ' numbered rows below the example, up to the next example label or other text in column B.
            ReDim blnGameVal(1 To lngEndCol)
            For lngGame = lngRow + 1 To lngEndRow
                strGameB = Trim$(Replace(SafeText(varData(lngGame, 2)), Chr$(160), " "))
                If Len(strGameB) > 0 Then
                    If Not IsNumeric(strGameB) Then Exit For
                    ' Right of the Answer column and the Score column after it only (as LevelInputColumns): the
                    ' preamble and an answer file's check marks are typed values on every game row.
                    For lngScan = lngHdrAnsCol + 2 To lngEndCol
                        If TypedValue(varData(lngGame, lngScan), varAllFormulas(lngGame, lngScan)) Then
                            blnGameVal(lngScan) = True
                        End If
                    Next lngScan
                End If
            Next lngGame
            lngExFirst = 0
            For lngCol = 3 To lngEndCol
                strHdr = SafeText(varData(lngHdrRow, lngCol))
                strCV = SafeText(varData(lngRow, lngCol))
                ' Was a plain name test - ANY column headed Level/Points/Answer was excluded,
                ' wherever it sat. Airplane Battleship's level 2 takes the MAP LEVEL as a real
                ' per-game input and heads that column "Level", so the input was dropped and the
                ' level arrived in CaseInputs with half its data (2026-09-23). Its level 5 asks
                ' for the same quantity under the header "Map Level" and survived - the same
                ' input kept or lost on the author's choice of word. Now only the REAL preamble
                ' columns are excluded: those at or left of this level's Answer column.
                booSkip = False
                If IsLabel(strHdr, "Level") Or IsLabel(strHdr, "Points") Or IsLabel(strHdr, "Answer") Then
                    If lngHdrAnsCol = 0 Or lngCol <= lngHdrAnsCol Then booSkip = True
                End If
                blnExVal = (strCV <> "" And Left$(SafeText(varFormulas(1, lngCol)), 1) <> "=")
                If blnExVal And Not booSkip And lngExFirst = 0 Then lngExFirst = lngCol
                If (blnExVal Or blnGameVal(lngCol)) And Not booSkip Then
                    ' find the current header match and update the column to output from
                    booHdr = False
                    For lngHdr = 1 To lngInc
                        If strHeaders(lngHdr) = strHdr And lngIncCols(lngHdr) = 0 Then
                            lngIncCols(lngHdr) = lngCol
                            booHdr = True
                            Exit For
                        End If
                    Next lngHdr
                    If Not booHdr Then
                        lngInc = lngInc + 1
                        ' headers accumulate across levels, so the output can be wider than the
                        ' source - grow the output arrays only when a new slot is needed
                        If lngInc + 2 > UBound(varOut, 2) Then
                            ReDim Preserve varOut(1 To lngEndRow, 1 To lngInc + 2)
                            ReDim Preserve varHdrOut(1 To 1, 1 To lngInc + 2)
                        End If
                        If lngInc = 1 Then
                            ReDim strHeaders(1 To 1)
                            ReDim lngIncCols(1 To 1)
                        Else
                            ReDim Preserve strHeaders(1 To lngInc)
                            ReDim Preserve lngIncCols(1 To lngInc)
                        End If
                        strHeaders(lngInc) = strHdr
                        lngIncCols(lngInc) = lngCol
                        If strHdr <> "" Then varHdrOut(1, lngInc) = strHdr
                    End If
                End If
            Next lngCol
            ' Multi-row games: count the example's extra rows - blank game #, with a value in the
            ' level's FIRST input column (leftmost mapped source column). Only that column is
            ' tested, so text further right that happens to share the rows (a legend or board
            ' table) cannot make a single-row level look multi-row. Games of this level may then
            ' carry up to that many extra rows. Single-row levels stop on the first check.
            ' The first column THE EXAMPLE fills, as before #36: a column only a game fills is blank on the
            ' example's extra rows too, so it would make every multi-row level look single-row.
            lngFirstCol = lngExFirst
            lngExCont = 0
            If lngFirstCol > 0 Then
                Do While lngRow + lngExCont < lngEndRow
                    If Len(SafeText(varData(lngRow + lngExCont + 1, 2))) > 0 Then Exit Do
                    If Len(SafeText(varData(lngRow + lngExCont + 1, lngFirstCol))) = 0 Then Exit Do
                    lngExCont = lngExCont + 1
                Loop
            End If

        ElseIf Len(strCV) > 0 And IsNumeric(strCV) Then
            ' game row
            strGame = strCV
            lngContLeft = lngExCont
            lngRowOut = lngRowOut + 1
            varLevel = Empty
            If lngLevelCol > 0 Then
                If IsNumeric(SafeText(varData(lngRow, lngLevelCol))) And _
                   Len(SafeText(varData(lngRow, lngLevelCol))) > 0 Then varLevel = CLng(varData(lngRow, lngLevelCol))
            End If
            LoadGameRow varData, varOut, lngRow, lngRowOut, strGame, varLevel, lngIncCols, lngInc

        ElseIf Len(strCV) = 0 And lngContLeft > 0 Then
            ' extra row of a multi-row game (e.g. Player 2), capped at the example's count; it
            ' carries its game's number and level
            lngContLeft = lngContLeft - 1
            lngRowOut = lngRowOut + 1
            LoadGameRow varData, varOut, lngRow, lngRowOut, strGame, varLevel, lngIncCols, lngInc

        Else
            lngContLeft = 0
        End If
    Next lngRow

    ' One write each for the headers and the game rows: Game in B, Level in C, inputs from D.
    wsNew.Cells(HDR_OUT_ROW, 2).Resize(1, 2).value = Array("Game", "Level")
    ' A header-less input column reads "Input 1", "Input 2"... across the sheet (Jaq, 13 Dec): an Excel table needs a
    ' header in every column (#39), and what a case leaves blank (cards 2 to 52 under one "Card", say) cannot be named
    ' better without guessing.
    For lngHdr = 1 To lngInc
        If Len(SafeText(varHdrOut(1, lngHdr))) = 0 Then
            lngBlankHdr = lngBlankHdr + 1
            varHdrOut(1, lngHdr) = "Input " & lngBlankHdr
        End If
    Next lngHdr
    If lngInc > 0 Then wsNew.Cells(HDR_OUT_ROW, 4).Resize(1, lngInc).value = varHdrOut
    If lngRowOut > 0 Then
        wsNew.Cells(FIRST_OUT_ROW, 2).Resize(lngRowOut, lngInc + 2).value = varOut
        NameLevelInputs wsNew, varOut, lngRowOut, FIRST_OUT_ROW, lngInc + 2
        ' A Games column: each game's block of ten (1-10, 11-20, ...), so a slicer picks a question range in two clicks
        ' (Jaq, 13 Dec: bonuses ask about "questions 101 to 140", nearly always in tens). Right of the inputs and
        ' outside the level names, so Level Inputs never sees it.
        wsNew.Cells(HDR_OUT_ROW, lngInc + 4).value = "Games"
        wsNew.Cells(FIRST_OUT_ROW, lngInc + 4).Resize(lngRowOut, 1).value = GameBlocks(varOut, lngRowOut)
        ' An Excel table with slicers above it, in place of the plain AutoFilter (GitHub #39).
        MakeInputsTable wsNew.Cells(HDR_OUT_ROW, 2).Resize(lngRowOut + 1, lngInc + 3)
        ' The slicers can be switched off in Setup Case Settings (Jaq, 13 Dec); the table and its filters stay.
        If modSetupSettings.SetupStepOn("CaseInputsSlicers") Then AddInputSlicers wsNew
    End If
    wsNew.UsedRange.Columns.AutoFit

End Sub

' Purpose: GitHub #39 (Jaq, after Jeremy Freelove's stream): the CaseInputs block becomes an Excel table with slicers in
'          the band above it: Level, Games (the block-of-ten column, its last column: one button per ten questions, so
'          "questions 101 to 140" is a click and a Shift+click), and each input column with 2 to m_SLICER_MAX_DISTINCT distinct values
'          (counted from the values just written: a rule, nothing guessed), at most m_MAX_INPUT_SLICERS, left to
'          right. A slicer Excel refuses (an old file format, say) is logged and skipped; the table and the level
'          names stand whatever happens, and CaseInputs never fails for a slicer. An input column with no header of
'          its own ("Input 1", "Input 2"... as DetailedInputs names it) gets no slicer: its caption would say
'          nothing. Never raises.
Private Sub AddInputSlicers(ByVal ws As Worksheet)

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "AddInputSlicers"
    Const GAP       As Double = 6
    Const BUTTON_W   As Double = 44
    Const BLOCK_COLS As Long = 20      ' buttons in a row: 200 questions in blocks of ten

    Dim lo          As ListObject
    Dim rngBlock    As Range
    Dim varOut      As Variant
    Dim lngRows     As Long
    Dim lngWidth    As Long
    Dim varOrder    As Variant
    Dim varCol      As Variant
    Dim lngCol      As Long
    Dim lngCols     As Long
    Dim lngDistinct As Long
    Dim lngInputs   As Long
    Dim dblLeft     As Double
    Dim dblTop      As Double
    Dim dblHeight   As Double
    Dim dblWidth    As Double

    On Error GoTo ErrHandler

    If ws.ListObjects.Count = 0 Then GoTo Cleanup
    Set lo = ws.ListObjects(1)
    If lo.DataBodyRange Is Nothing Then GoTo Cleanup
    Set rngBlock = lo.Range
    varOut = lo.DataBodyRange.Value2
    lngRows = lo.ListRows.Count
    lngWidth = lo.ListColumns.Count
    If lngRows = 1 Or lngWidth = 1 Then GoTo Cleanup       ' a single cell is no array: not worth slicing
    dblTop = ws.Rows(1).Top + GAP
    dblHeight = ws.Rows(rngBlock.Row).Top - dblTop - GAP
    dblLeft = ws.Columns(2).Left

    ' Level first, then Games (the last column), each one row of buttons; then the inputs left to right. No slicer on
    ' Game itself: a button per question was too many to pick a range from (Jaq).
    varOrder = Array(2, lngWidth)
    For Each varCol In varOrder
        lngCol = CLng(varCol)
        lngCols = DistinctCount(varOut, lngRows, lngCol)
        If lngCols > BLOCK_COLS Then lngCols = BLOCK_COLS
        If lngCols < 1 Then lngCols = 1
        dblWidth = BUTTON_W * lngCols + 20
        If AddSlicer(ws, lo, lngCol, dblLeft, dblTop, dblWidth, dblHeight, lngCols) Then dblLeft = dblLeft + dblWidth + GAP
    Next varCol
    For lngCol = 3 To lngWidth - 1
        If lngInputs >= m_MAX_INPUT_SLICERS Then Exit For
        lngDistinct = DistinctCount(varOut, lngRows, lngCol)
        If lo.ListColumns(lngCol).Name Like "Input #*" Or lo.ListColumns(lngCol).Name Like "Column#*" Then lngDistinct = 0
        If lngDistinct >= 2 And lngDistinct <= m_SLICER_MAX_DISTINCT Then
            dblWidth = BUTTON_W * lngDistinct + 20
            If AddSlicer(ws, lo, lngCol, dblLeft, dblTop, dblWidth, dblHeight, lngDistinct) Then
                dblLeft = dblLeft + dblWidth + GAP
                lngInputs = lngInputs + 1
            End If
        End If
    Next lngCol

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    If LogError(PROC_NAME, Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Sub

' Purpose: Each game's block of ten for CaseInputs' Games column (#39): with up to 199 games, game 7 -> "001-010" and 101 ->
'          "101-110"; padded to the width of the largest block end, because a table slicer sorts its buttons as text
'          (and refuses the table's own order), so "11-20" would come after "101-110". Text with a leading apostrophe,
'          or Excel reads "1-10" as a date. "" for a row with no game number. lngRows x 1.
'          Part of DetailedInputs; no handler of its own, errors propagate to CreateCaseInputsSheet.
Private Function GameBlocks(ByRef varOut() As Variant, ByVal lngRows As Long) As Variant

    Dim varBlocks() As Variant
    Dim lngStarts() As Long
    Dim strGame     As String
    Dim strPad      As String
    Dim lngR        As Long
    Dim lngMaxEnd   As Long

    ReDim varBlocks(1 To lngRows, 1 To 1)
    ReDim lngStarts(1 To lngRows)
    For lngR = 1 To lngRows
        strGame = SafeText(varOut(lngR, 1))
        If Left$(strGame, 1) = "'" Then strGame = Mid$(strGame, 2)
        If Len(strGame) > 0 And IsNumeric(strGame) Then
            lngStarts(lngR) = Int((CDbl(strGame) - 1) / 10) * 10 + 1
            If lngStarts(lngR) + 9 > lngMaxEnd Then lngMaxEnd = lngStarts(lngR) + 9
        End If
    Next lngR
    strPad = String$(Len(CStr(lngMaxEnd)), "0")
    For lngR = 1 To lngRows
        If lngStarts(lngR) > 0 Then
            varBlocks(lngR, 1) = "'" & Format$(lngStarts(lngR), strPad) & "-" & Format$(lngStarts(lngR) + 9, strPad)
        Else
            varBlocks(lngR, 1) = vbNullString
        End If
    Next lngR
    GameBlocks = varBlocks
End Function

' Purpose: The CaseInputs block as an Excel table (GitHub #39), light style; its slicers come later (AddInputSlicers).
'          Part of DetailedInputs; no handler of its own, errors propagate to CreateCaseInputsSheet.
Private Sub MakeInputsTable(ByVal rngBlock As Range)

    Dim lo As ListObject

    Set lo = rngBlock.Worksheet.ListObjects.Add(xlSrcRange, rngBlock, , xlYes)
    lo.TableStyle = "TableStyleLight1"
End Sub

' Purpose: One slicer on column lngCol of lo, placed at dblLeft / dblTop, lngCols buttons across. False (logged) when
'          Excel refuses it. Never raises.
Private Function AddSlicer(ByVal ws As Worksheet, ByVal lo As ListObject, ByVal lngCol As Long, ByVal dblLeft As Double, _
                           ByVal dblTop As Double, ByVal dblWidth As Double, ByVal dblHeight As Double, _
                           ByVal lngCols As Long) As Boolean

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "AddSlicer"

    Dim wbCase  As Workbook
    Dim scNew   As SlicerCache
    Dim slNew   As Slicer
    Dim strStep As String

    On Error GoTo ErrHandler

    ' Through a TYPED Workbook: ws.Parent is late-bound, and SlicerCaches.Add2 called late-bound fails with error 5
    ' (pywin32 too); early-bound it works (13 Dec).
    Set wbCase = ws.Parent
    strStep = "cache"
    Set scNew = wbCase.SlicerCaches.Add2(lo, lo.ListColumns(lngCol).Name)
    strStep = "slicer"
    Set slNew = scNew.Slicers.Add(ws, , , lo.ListColumns(lngCol).Name, dblTop, dblLeft, dblWidth, dblHeight)
    strStep = "columns"
    slNew.NumberOfColumns = lngCols
    AddSlicer = True

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    If LogError(PROC_NAME, Err.Number, "slicer on " & lo.ListColumns(lngCol).Name & " (" & strStep & "): " & _
                Err.Description) Then _
        m_blnLogWritten = True
    AddSlicer = False
    Resume Cleanup
End Function

' Purpose: How many distinct values column lngCol of varOut holds over rows 1..lngRows, a blank counting as one
'          value and a leading apostrophe ignored. Never raises: 0 on failure.
Private Function DistinctCount(ByVal varOut As Variant, ByVal lngRows As Long, ByVal lngCol As Long) As Long

    Dim dicSeen As Object
    Dim lngR    As Long
    Dim strVal  As String

    On Error GoTo ErrHandler

    Set dicSeen = CreateObject("Scripting.Dictionary")
    For lngR = 1 To lngRows
        strVal = SafeText(varOut(lngR, lngCol))
        If Left$(strVal, 1) = "'" Then strVal = Mid$(strVal, 2)
        dicSeen(strVal) = True
    Next lngR
    DistinctCount = dicSeen.Count

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    DistinctCount = 0
    Resume Cleanup
End Function

' Purpose: True for a cell holding a typed value: not empty, not an error, and its formula text neither empty
'          (a spilled cell) nor a formula ("=..."). GitHub #36. Part of DetailedInputs; never raises.
Private Function TypedValue(ByVal varValue As Variant, ByVal varFormula As Variant) As Boolean
    If IsError(varValue) Then Exit Function
    If Len(SafeText(varValue)) = 0 Then Exit Function
    If IsError(varFormula) Then Exit Function
    If Len(CStr(varFormula)) = 0 Then Exit Function
    TypedValue = (Left$(CStr(varFormula), 1) <> "=")
End Function

' Purpose: One workbook-level name per level on the CaseInputs sheet - L01_Inputs, L02_Inputs, ... -
'          covering that level's rows from Game (column B) to the last column THAT LEVEL uses, so a
'          level with one input is three columns wide, not the width of the whole sheet (headers
'          accumulate across levels). Level Inputs (LI) stacks several with IFNA(VSTACK(...),"")
'          (GitHub #3, 2026-10-08). "L1" alone would be a cell address, hence the two digits and
'          the suffix. A level whose rows are not all together gets its first to last row. Part of
'          DetailedInputs; errors propagate to CreateCaseInputsSheet.
Private Sub NameLevelInputs(ByVal wsNew As Worksheet, ByRef varOut() As Variant, ByVal lngRows As Long, _
                            ByVal lngFirstRow As Long, ByVal lngWidth As Long)

    Dim dicFirst As Object
    Dim dicLast  As Object
    Dim dicCols  As Object
    Dim varKey   As Variant
    Dim lngR     As Long
    Dim lngC     As Long
    Dim lngLevel As Long

    Set dicFirst = CreateObject("Scripting.Dictionary")
    Set dicLast = CreateObject("Scripting.Dictionary")
    Set dicCols = CreateObject("Scripting.Dictionary")
    For lngR = 1 To lngRows
        If IsNumeric(varOut(lngR, 2)) And Not IsEmpty(varOut(lngR, 2)) Then
            lngLevel = CLng(varOut(lngR, 2))
            If lngLevel > 0 Then
                If Not dicFirst.Exists(lngLevel) Then
                    dicFirst(lngLevel) = lngR
                    dicCols(lngLevel) = 2                 ' Game and Level at least
                End If
                dicLast(lngLevel) = lngR
                For lngC = lngWidth To dicCols(lngLevel) + 1 Step -1
                    If Not IsEmpty(varOut(lngR, lngC)) Then
                        dicCols(lngLevel) = lngC
                        Exit For
                    End If
                Next lngC
            End If
        End If
    Next lngR

    For Each varKey In dicFirst.Keys
        wsNew.Parent.Names.Add Name:=LevelInputsName(CLng(varKey)), _
            RefersTo:="='" & wsNew.Name & "'!" & _
                      wsNew.Cells(lngFirstRow + dicFirst(varKey) - 1, 2).Resize( _
                          dicLast(varKey) - dicFirst(varKey) + 1, dicCols(varKey)).Address
    Next varKey
End Sub

' Purpose: The name of a level's inputs on CaseInputs: 6 -> "L06_Inputs". Shared with Level Inputs (LI).
Public Function LevelInputsName(ByVal lngLevel As Long) As String
    LevelInputsName = "L" & Format$(lngLevel, "00") & "_Inputs"
End Function

' Purpose: Copy one game row from the source array into the output array: game # first, its level
'          second, then each mapped input as text ("'" keeps "1/2", "007" and the like as typed).
'          Part of DetailedInputs; no handler of its own, errors propagate to CreateCaseInputsSheet.
Private Sub LoadGameRow(ByRef varData As Variant, ByRef varOut() As Variant, ByVal lngSrcRow As Long, _
                        ByVal lngOutRow As Long, ByVal strGame As String, ByVal varLevel As Variant, _
                        ByRef lngIncCols() As Long, ByVal lngInc As Long)
    Dim lngHdr As Long

    varOut(lngOutRow, 1) = strGame
    varOut(lngOutRow, 2) = varLevel
    For lngHdr = 1 To lngInc
        If lngIncCols(lngHdr) <> 0 Then
            varOut(lngOutRow, lngHdr + 2) = "'" & SafeText(varData(lngSrcRow, lngIncCols(lngHdr)))
        End If
    Next lngHdr
End Sub



'--------------------------------------------< OA Robot >--------------------------------------------
' Function:             SaveAnswersToLeft
' Description:          Saves references to the selected cells in the green answer cells to the left on the same row.
' Created By:           Erik Oehm
' Source:               https://github.com/ExcelRobot/MEWC-Robot/blob/main/MEWC%20Robot.xlsm
'----------------------------------------------------------------------------------------------------
'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Save Answers To Left
' Description:            Saves references to the selected cells in the green answer cells to the left on the same row.
' Macro Expression:       modCaseSetup.SaveAnswersToLeft()
' Generated:              01/08/2025 01:34 PM
'----------------------------------------------------------------------------------------------------
Sub SaveAnswersToLeft(Optional ByVal lngAnswerCol As Long = 0)
    Dim cell As Range
    Dim greenCol As Long
    Dim dest As Range

    ' SELF-CALIBRATING ANSWER COLOUR, added 2026-09-22.
    ' This used to match one hardcoded constant - MEWC's green, 3631104. Local chapter cases
    ' are known to use a different green, and against one of those this command found nothing
    ' and did nothing, silently. Now the case tells us its own colour.
    Dim lngAnswerColour As Long
    Dim lngSelCol As Long

    lngSelCol = Selection.Cells(1, 1).Column

    ' THE COLUMN, IF THE CALLER ALREADY KNOWS IT. Save From Example works it out from the
    ' "Answer" HEADER, which is the reliable route, and then used to throw it away so this
    ' could rediscover it by colour. Deriving the same column twice by two different rules
    ' is what let them disagree. When it is handed over, no colour matching happens at all.
    greenCol = lngAnswerCol

    ' THE HEADER ROUTE, added 2026-09-23 - the same route Save From Example uses, now taken by
    ' this command when it is run ON ITS OWN and nothing was handed to it. Before this, a
    ' standalone run went straight to colour, and colour takes the first NON-WHITE fill to the
    ' left: on the 2026 Airplane Battleship case that is the pale-yellow #FFFFCC INPUT column,
    ' so the command wrote "=H16".."=H20" over the games' own guess cells and left the green
    ' answer column untouched. Silent - nothing in the log, nothing on the status bar. The
    ' 2026-09-22 fix taught the scan to skip white; it had no way to know about any other
    ' non-answer fill. The header is the reliable route, so try it first and keep colour as
    ' the fallback for a sheet that genuinely has no "Answer" header.
    If greenCol = 0 Then
        greenCol = AnswerColumnAbove(ActiveSheet, ActiveCell.Row, lngSelCol)
    End If

    If greenCol = 0 Then
        lngAnswerColour = AnswerFillColour(Selection)

        ' Find the answer cell on this row. LEFT of the selection only - the command is
        ' "save answers to LEFT", and without that bound the first matching cell anywhere
        ' in the row wins, which is how the answers ended up in column A.
        For Each cell In Intersect(ActiveCell.EntireRow, ActiveSheet.UsedRange)
            If cell.Column < lngSelCol Then
                If cell.Interior.Color = lngAnswerColour Then
                    greenCol = cell.Column
                    Exit For
                End If
            End If
        Next
    End If

    If greenCol <> 0 Then
        Dim calcMode As Integer
        On Error Resume Next
        calcMode = Application.Calculation
        Application.Calculation = xlCalculationManual
        For Each cell In Selection
            ' When the caller handed the column over, lngAnswerColour was never worked out.
            ' Testing the target cell against 0 would match nothing and the command would
            ' write no answers at all - so only colour-test when colour is how we got here.
            If lngAnswerColour = 0 _
               Or ActiveSheet.Cells(cell.Row, greenCol).Interior.Color = lngAnswerColour Then
                ActiveSheet.Cells(cell.Row, greenCol).Formula = "=" & cell.Address(False, False)
                If dest Is Nothing Then
                    Set dest = ActiveSheet.Cells(cell.Row, greenCol)
                Else
                    Set dest = Union(dest, ActiveSheet.Cells(cell.Row, greenCol))
                End If
            End If
        Next
        Application.Calculation = calcMode
        On Error GoTo 0

        ' if some green cells were saved to, select them and copy either those answers or the formula below.
        If Not dest Is Nothing Then
            dest.Select
            If Left(dest(1).Offset(dest.Rows.Count + 1).Formula, 1) = "=" Then
                dest(1).Offset(dest.Rows.Count + 1).Select
            Else
                dest.Select
            End If
            ShowRange Selection
            Selection.Copy
        End If
    End If
End Sub

' Purpose: True if row lngRow carries anything at all between column B and the solve column - which is
'          what separates a real question row from the BLANK SPACER that sits between a level's worked
'          example and its questions. Every case has that spacer (Jaq, 2026-09-22: "there's never no
'          spacer between an example and the questions"), and it is the one row whose answer cell is
'          empty for a reason that has nothing to do with the question being unanswered.
Private Function RowHasContent(ByVal ws As Worksheet, ByVal lngRow As Long, _
                               ByVal lngSolveCol As Long) As Boolean

    Dim varRow  As Variant
    Dim lngLast As Long
    Dim lngCol  As Long

    On Error GoTo ErrHandler

    lngLast = lngSolveCol
    If lngLast < 2 Then lngLast = 2
    ' One read for the row rather than a cell at a time - this runs once per row scanned.
    varRow = ws.Range(ws.Cells(lngRow, 2), ws.Cells(lngRow, lngLast)).Value2
    If Not IsArray(varRow) Then
        RowHasContent = (Len(SafeText(varRow)) > 0)
        GoTo Cleanup
    End If
    For lngCol = 1 To UBound(varRow, 2)
        If Len(SafeText(varRow(1, lngCol))) > 0 Then
            RowHasContent = True
            GoTo Cleanup
        End If
    Next lngCol

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ' Fail CLOSED: an unreadable row is not treated as a question row, so the worst case is
    ' that the command does nothing rather than writing into the wrong place.
    RowHasContent = False
    Resume Cleanup
End Function

' Purpose: The answer column for the level a row sits in, found by walking UP to that level's header
'          row and reading its "Answer" header - the route Save From Example already uses, made
'          available to a standalone Save Answers To Left, which has no example row to work from.
'          Returns 0 when there is no header above, or when the header's Answer column is not LEFT
'          of the selection (this serves "Save Answers to LEFT"); the caller then falls back to
'          colour. Never raises.
Private Function AnswerColumnAbove(ByVal ws As Worksheet, ByVal lngRow As Long, _
                                   ByVal lngSelCol As Long) As Long

    ' --- CONSTANTS (local to function) ---
    Const MAX_LOOK_UP As Long = 200   ' a level's own header is never further above than this

    Dim lngScan As Long
    Dim lngCol  As Long
    Dim lngTop  As Long

    On Error GoTo ErrHandler

    lngTop = lngRow - MAX_LOOK_UP
    If lngTop < 1 Then lngTop = 1

    ' Nearest header wins - stop at the first row that has an "Answer" header, so a level takes
    ' its OWN header and not the one belonging to the level above it.
    For lngScan = lngRow To lngTop Step -1
        lngCol = AnswerColumn(ws, lngScan)
        If lngCol > 0 Then
            If lngCol < lngSelCol Then AnswerColumnAbove = lngCol
            Exit For
        End If
    Next lngScan

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    AnswerColumnAbove = 0
    Resume Cleanup
End Function

' Purpose: The fill colour this sheet uses for answer cells, worked out from the sheet itself rather
'          than assumed. Scans LEFT from the selection along the active row and takes the first cell
'          that has any fill - the answer column is left of the working area by definition of
'          Save Answers To Left. Falls back to MEWC's green only when the row carries no fill at all.
'          WHY: the hardcoded green breaks on local chapter cases that use a different colour, and it
'          breaks silently, which is the worst way for a command to fail mid-case.
Public Function AnswerFillColour(ByVal rngSel As Range) As Long

    ' --- CONSTANTS (local to function) ---
    Const MEWC_GREEN As Long = 3631104
    Const PLAIN_WHITE As Long = 16777215

    Dim lngCol  As Long
    Dim lngLeft As Long
    Dim rngCell As Range

    On Error GoTo ErrHandler

    lngLeft = rngSel.Cells(1, 1).Column
    For lngCol = lngLeft - 1 To 1 Step -1
        ' rngSel's OWN row, not ActiveCell's. They are the same when the command is run by
        ' hand and they are not when it is called from Save From Example, which selects the
        ' filled block first.
        Set rngCell = rngSel.Worksheet.Cells(rngSel.Cells(1, 1).Row, lngCol)
        If rngCell.Interior.ColorIndex <> xlColorIndexNone Then
            ' WHITE IS NOT AN ANSWER COLOUR. Cases routinely carry a white fill across the
            ' sheet, and taking that as the answer colour made EVERY cell in the row match
            ' - so the answers were written into column A. Reported by Jaq, 2026-09-22:
            ' "it didn't identify the colour of the example answer cell properly because it
            ' was putting it in column A, not looking for the colour green." Skip white and
            ' keep looking left.
            If rngCell.Interior.Color <> PLAIN_WHITE Then
                AnswerFillColour = rngCell.Interior.Color
                GoTo Cleanup
            End If
        End If
    Next lngCol

    AnswerFillColour = MEWC_GREEN

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    AnswerFillColour = MEWC_GREEN
    Resume Cleanup
End Function

' Purpose: Solve once on the worked-example row, then apply it to every game in the level and save the
'          answers - in one command.
'
'          Select your answer formula ON THE EXAMPLE ROW (one cell), then run this. Every calculation
'          column around it on that row - left back to the case's inputs, right out to the last
'          formula - comes with it. It copies that working to every question row of the level, then
'          saves references to the answer column into the answer cells and leaves them on the
'          clipboard to paste.
'
'          HOW IT DIFFERS FROM MEWC ROBOT'S "Save From Example", which it is modelled on:
'            1. MEWC's copies to Offset(2) - exactly two rows down. That assumes one example row and
'               one blank row. Cases with two or three worked examples land in the wrong place. This
'               one finds the first row whose ANSWER CELL IS EMPTY, because examples always have their
'               answer filled in and real questions never do. That skips any number of example rows,
'               and it never reads the word "Example" in any language.
'            2. The answer column is found by its "Answer" HEADER TEXT where possible, falling back to
'               the sheet's own answer fill colour - not a hardcoded green.
'          Auto Fill Down does the rest: it works out how far the level runs, so 10 questions or 20
'          makes no difference.
Public Sub SaveFromExample()

    ' --- CONSTANTS (local to function) ---
    Const MAX_SCAN_ROWS As Long = 200
    Const FAILED_PREFIX As String = "SAVE FROM EXAMPLE FAILED: "

    Dim ws          As Worksheet
    Dim rngSel      As Range
    Dim rngBlock    As Range
    Dim lngExRow    As Long
    Dim lngAnsCol   As Long
    Dim lngSolveCol As Long
    Dim lngFirstRow As Long
    Dim lngLastRow  As Long
    Dim lngRow      As Long
    Dim lngColour   As Long
    Dim strCell     As String
    Dim rngSrc      As Range
    Dim lngLastCol  As Long
    Dim lngStartCol As Long
    Dim lngAnsOffset As Long
    Dim strClash    As String
    Dim strStatus   As String

    On Error GoTo ErrHandler

    ' EVERY OUTCOME GOES TO THE STATUS BAR (Jaq, 2026-10-08): never a dialog, but a run that did
    ' nothing must say so, in capitals, with what happened. It used to stop silently on several
    ' of these, which mid-case looks exactly like success.
    If TypeName(Selection) <> "Range" Then
        strStatus = FAILED_PREFIX & "select your answer formula - one cell on the example row."
        GoTo Cleanup
    End If
    Set rngSel = Selection
    ' ONE cell. The old command took the LAST selected column as the answer; a user who learned
    ' it that way and selects the whole working must be told, not silently given the active cell.
    If rngSel.Cells.CountLarge <> 1 Then
        strStatus = FAILED_PREFIX & "select your answer formula - one cell on the example row."
        GoTo Cleanup
    End If

    Set ws = rngSel.Worksheet
    lngExRow = rngSel.Row

    ' The answer column: by header text on the level's header row (HeaderRowFor), else by the
    ' sheet's own answer fill colour.
    lngAnsCol = AnswerColumn(ws, HeaderRowFor(ws, lngExRow))
    If lngAnsCol = 0 Then
        lngColour = AnswerFillColour(rngSel)
        For lngRow = rngSel.Cells(1, 1).Column - 1 To 1 Step -1
            If ws.Cells(lngExRow, lngRow).Interior.ColorIndex <> xlColorIndexNone Then
                If ws.Cells(lngExRow, lngRow).Interior.Color = lngColour Then
                    lngAnsCol = lngRow
                    Exit For
                End If
            End If
        Next lngRow
    End If
    If lngAnsCol = 0 Then
        strStatus = FAILED_PREFIX & "no Answer column found for this level (no ""Answer"" header above, no answer colour on the row)."
        GoTo Cleanup
    End If

    ' The answer is the ACTIVE cell (Jaq, 2026-10-08): one cell selected on the example row.
    lngSolveCol = ActiveCell.Column
    If ActiveCell.Row <> lngExRow Or Left$(ActiveCell.Formula, 1) <> "=" Then
        strStatus = FAILED_PREFIX & "the answer cell selected (" & ActiveCell.Address(False, False) & _
                    ") is not a formula. Select your answer formula on the example row."
        GoTo Cleanup
    End If
    If lngSolveCol <= lngAnsCol + 1 Then
        strStatus = FAILED_PREFIX & "the answer formula must be right of the case's Answer column."
        GoTo Cleanup
    End If

    ' First real question row = the first row below the example that HAS CONTENT and whose
    ' ANSWER CELL IS EMPTY. Worked examples always carry their answer; questions do not, so
    ' this skips any number of worked rows and never reads the word "Example" in any
    ' language.
    '
    ' A WHOLLY BLANK ROW IS THE SPACER, and it is stepped over rather than taken as the
    ' first question. Jaq, 2026-09-22: "there's never no spacer between an example and the
    ' questions" - so the blank row is part of the layout, not a question with no answer
    ' yet. The old loop accepted it and then stopped scanning, which put the solve on the
    ' blank row and left the level untouched. Measured on a three-level case the same day.
    For lngRow = lngExRow + 1 To lngExRow + MAX_SCAN_ROWS
        If lngRow >= ws.Rows.Count Then Exit For
        If RowHasContent(ws, lngRow, lngSolveCol) Then
            ' The next level's heading or the bonus block: the level is over and there was
            ' no question row in it. A FURTHER WORKED ROW (Example3b) is NOT the end - it is
            ' still the header, so step over it and keep looking.
            strCell = SafeText(ws.Cells(lngRow, 2).Value2)
            If IsSectionBreak(strCell) And Not IsExampleLabel(strCell) Then Exit For
            ' RE-RUNNABLE (Jaq, 2026-10-08): an answer cell that only links to its own row
            ' (=M14, what this command writes) is a previous run, not an answer - so after
            ' correcting the example, running again overwrites the working and the links.
            If Len(SafeText(ws.Cells(lngRow, lngAnsCol).Value2)) = 0 _
               Or IsSameRowLink(ws.Cells(lngRow, lngAnsCol)) Then
                lngFirstRow = lngRow
                Exit For
            End If
        End If
    Next lngRow
    If lngFirstRow = 0 Then
        strStatus = FAILED_PREFIX & "no question row below the example whose answer cell is empty (or holds an earlier Save From Example link)."
        GoTo Cleanup
    End If

    ' The level's last question row: keep going while the rows carry content and none of
    ' them starts a new section. The blank spacer before the next level ends it, and so
    ' does a level heading with no spacer before it.
    lngLastRow = lngFirstRow
    For lngRow = lngFirstRow + 1 To lngFirstRow + MAX_SCAN_ROWS
        If lngRow >= ws.Rows.Count Then Exit For
        If Not RowHasContent(ws, lngRow, lngSolveCol) Then Exit For
        If IsSectionBreak(SafeText(ws.Cells(lngRow, 2).Value2)) Then Exit For
        lngLastRow = lngRow
    Next lngRow

    ' Copy the solve row over the whole level in one hit.
    '
    ' This used to copy one row and then call Formula Robot's Auto Fill Down through
    ' CreateObject("OARobot.ExcelAddin").RunCommandByName to find the level's end. Two
    ' things were wrong with that. It was an undeclared dependency on another collection,
    ' in the command whose selling point is that it is self-contained; and the call fails
    ' outright in an automated session ("OA Robot formula processing has not been
    ' initialized"), which took the fill-down AND the answer-saving with it, silently,
    ' because both live after it. The level's extent is the case's own structure and this
    ' module already knows how to read it.
    '
    ' THE INTERIM CALCULATIONS COME TOO (GitHub #2, Jaq, 2026-10-08). Most examples build up to
    ' the answer through helper columns on either side of it. This used to copy the selected
    ' cells only, so the helpers stayed behind and every copied answer was an error or wrong.
    ' The working is now everything on the example row right of the LAST INPUT (Jaq, 2026-10-08):
    '   LEFT  - from the first cell after the last input (ExampleWorkingStart: A-Z's Select Last
    '           Input rule, plus any column that holds its own content on the question rows).
    '   RIGHT - out to the last non-empty cell before a gap of m_SFE_MAX_GAP+1 empty columns, so a
    '           case table further right on the row is never taken. Typed values are allowed.
    ' Blank columns (up to the gap) and the cells a spill fills are allowed on both sides.
    lngStartCol = ExampleWorkingStart(ws, lngExRow, lngSolveCol, lngAnsCol, lngFirstRow, lngLastRow)
    lngLastCol = ExampleWorkingEnd(ws, lngExRow, lngSolveCol, lngFirstRow, lngLastRow)
    lngAnsOffset = lngSolveCol - lngStartCol + 1

    Set rngSrc = ws.Range(ws.Cells(lngExRow, lngStartCol), ws.Cells(lngExRow, lngLastCol))
    Set rngBlock = ws.Range(ws.Cells(lngFirstRow, lngStartCol), ws.Cells(lngLastRow, lngLastCol))

    ' Never overwrite typed case content: the block may only land on empty cells or on formulas
    ' (an earlier run of this command). Refuse rather than guess.
    strClash = FirstConstantIn(rngBlock)
    If Len(strClash) > 0 Then
        strStatus = FAILED_PREFIX & "nothing changed - the working " & rngSrc.Address(False, False) & _
                    " would overwrite case content in " & strClash & ". Move the working to empty columns."
        GoTo Cleanup
    End If

    rngSrc.Copy rngBlock
    Application.CutCopyMode = False

    rngBlock.Columns(lngAnsOffset).Select

    ' Hand the answer column straight over rather than letting it be rediscovered by fill
    ' colour. It was worked out from the "Answer" header above, which is the reliable
    ' route; the colour scan is only the fallback for a sheet that has no header.
    SaveAnswersToLeft lngAnsCol

    strStatus = "Save From Example: copied " & rngSrc.Address(False, False) & " to rows " & lngFirstRow & "-" & _
                lngLastRow & "; answers linked to column " & _
                Replace(ws.Cells(1, lngSolveCol).Address(False, False), "1", vbNullString) & "."

Cleanup:
    If Len(strStatus) > 0 Then Application.StatusBar = Left$(strStatus, m_MAX_STATUS)
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strStatus = FAILED_PREFIX & Err.Number & ": " & Err.Description & " (see " & LogLocation() & ")"
    LogError "SaveFromExample", Err.Number, Err.Description
    Resume Cleanup
End Sub

' Purpose: The first column of the worked example's working on row lngRow: the first non-empty
'          column after the LAST INPUT, and never right of the answer cell lngFromCol.
'          WHERE THE INPUTS END (Jaq, 2026-10-11, GitHub #9). Everything right of the inputs is the
'          working, and a solve that starts in the very next column, with no gap, must still be copied
'          whole. The old rule took the unbroken run of non-empty cells after Answer as the inputs, so
'          with no gap the first helper column was taken as an input and only the answer column was
'          copied down - hit in competition on 10 Oct. Three rules; the first that applies wins:
'            1. a level sheet: the last cell on the example row carrying the input fill that Create
'               Level Sheets puts on every input (m_INPUT_FILL, from MarkAsInputCells);
'            2. the case sheet, when Full Setup Case's backup sheet BU_<sheet> exists: the last cell
'               the backup holds on this row - anything not in the backup is the solver's;
'            3. otherwise the run of non-empty cells after Answer, ending at the first FORMULA cell
'               whose question rows hold no typed content of their own (an input is typed, or has
'               its own values below; a helper is a formula with nothing of its own below).
'          Then, in every case, a later column (left of the answer cell) whose question rows
'          (lngFirstRow..lngLastRow) already hold their OWN content - anything other than the example's
'          formula - is an input too (one with a blank example cell), so the boundary moves past it.
'          A column holding the SAME formula (R1C1) is working from an earlier run of this command.
'          Typed values in the working are allowed. Public so CompBot Insider's Alves commands share
'          the one rule. Returns lngFromCol on error. Never raises.
Public Function ExampleWorkingStart(ByVal ws As Worksheet, ByVal lngRow As Long, ByVal lngFromCol As Long, _
                                    ByVal lngAnsCol As Long, ByVal lngFirstRow As Long, _
                                    ByVal lngLastRow As Long) As Long

    Dim lngCol       As Long
    Dim lngLastInput As Long

    On Error GoTo ErrHandler

    ExampleWorkingStart = lngFromCol

    ' Rules 1 and 2: the marked inputs of a level sheet, else the backup of the case sheet.
    lngLastInput = MarkedInputsEnd(ws, lngRow, lngAnsCol + 2, lngFromCol - 1)
    If lngLastInput = 0 Then lngLastInput = BackupInputsEnd(ws, lngRow, lngAnsCol + 2, lngFromCol - 1)

    ' Rule 3: the unbroken run of inputs from two columns right of Answer, ending at a helper.
    If lngLastInput = 0 Then
        lngLastInput = lngAnsCol + 1
        For lngCol = lngAnsCol + 2 To lngFromCol - 1
            If Len(CStr(ws.Cells(lngRow, lngCol).Formula)) = 0 Then Exit For
            If ws.Cells(lngRow, lngCol).HasFormula Then
                If Not HasOwnContentBelow(ws, lngRow, lngCol, lngFirstRow, lngLastRow) Then Exit For
            End If
            lngLastInput = lngCol
        Next lngCol
    End If
    If lngLastInput < lngAnsCol + 1 Then lngLastInput = lngAnsCol + 1

    ' Any later column (left of the answer cell) with its own content on the question rows is an input.
    For lngCol = lngLastInput + 1 To lngFromCol - 1
        If HasOwnContentBelow(ws, lngRow, lngCol, lngFirstRow, lngLastRow) Then lngLastInput = lngCol
    Next lngCol

    ' The working starts at the first non-empty example cell after the last input.
    For lngCol = lngLastInput + 1 To lngFromCol
        If Len(CStr(ws.Cells(lngRow, lngCol).Formula)) > 0 Then
            ExampleWorkingStart = lngCol
            Exit For
        End If
    Next lngCol

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ExampleWorkingStart = lngFromCol
    Resume Cleanup
End Function

' Purpose: Rule 1 of ExampleWorkingStart. On a level sheet, the last column in lngStart..lngEnd of row
'          lngRow that carries the input fill MarkAsInputCells gives (m_INPUT_FILL). 0 when the sheet is
'          not a level sheet, or no cell in the span carries the fill, so the caller moves on to the next
'          rule. Never raises.
Private Function MarkedInputsEnd(ByVal ws As Worksheet, ByVal lngRow As Long, ByVal lngStart As Long, _
                                 ByVal lngEnd As Long) As Long

    Dim lngCol As Long

    On Error GoTo ErrHandler

    If Not IsLevelSheetName(ws.Name) Then GoTo Cleanup
    For lngCol = lngEnd To lngStart Step -1
        If ws.Cells(lngRow, lngCol).Interior.Pattern <> xlNone Then
            If ws.Cells(lngRow, lngCol).Interior.Color = m_INPUT_FILL Then
                MarkedInputsEnd = lngCol
                Exit For
            End If
        End If
    Next lngCol

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    MarkedInputsEnd = 0
    Resume Cleanup
End Function

' Purpose: Rule 2 of ExampleWorkingStart. When Full Setup Case's backup of this sheet exists
'          (m_BACKUP_PREFIX & the sheet name: the FIRST copy, never a ~2 re-run), the last column in
'          lngStart..lngEnd that the backup holds on row lngRow, or lngStart - 1 when the backup holds
'          nothing there. 0 when there is no backup (a level sheet, a case set up by hand, the backup
'          sheet itself), so the caller moves on to the next rule. Never raises.
Private Function BackupInputsEnd(ByVal ws As Worksheet, ByVal lngRow As Long, ByVal lngStart As Long, _
                                 ByVal lngEnd As Long) As Long

    Dim wsBackup As Worksheet
    Dim strName  As String
    Dim lngCol   As Long

    On Error GoTo ErrHandler

    strName = m_BACKUP_PREFIX & Left$(ws.Name, m_MAX_SHEET_NAME - Len(m_BACKUP_PREFIX))
    ' Probe: there may be no backup sheet of that name.
    On Error Resume Next
    Set wsBackup = ws.Parent.Worksheets(strName)
    On Error GoTo ErrHandler
    If wsBackup Is Nothing Then GoTo Cleanup
    If wsBackup Is ws Then GoTo Cleanup

    BackupInputsEnd = lngStart - 1
    For lngCol = lngEnd To lngStart Step -1
        If Len(CStr(wsBackup.Cells(lngRow, lngCol).Formula)) > 0 Then
            BackupInputsEnd = lngCol
            Exit For
        End If
    Next lngCol

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    BackupInputsEnd = 0
    Resume Cleanup
End Function

' Purpose: The last column of the worked example's working on row lngRow: lngFromCol, or the last
'          non-empty cell to its right, whichever is further. Everything right of the last input is
'          working (Jaq, 2026-10-08), typed values included; up to m_SFE_MAX_GAP empty columns between
'          helpers are allowed, and a wider gap ends the working - whatever lies beyond it is case
'          content (a reference table), never copied. A cell a spill fills counts as filled.
'          One read of the row. Never raises; returns lngFromCol on error.
Private Function ExampleWorkingEnd(ByVal ws As Worksheet, ByVal lngRow As Long, ByVal lngFromCol As Long, _
                                   ByVal lngFirstRow As Long, ByVal lngLastRow As Long) As Long

    Dim varFormulas As Variant
    Dim varValues   As Variant
    Dim lngEnd      As Long
    Dim lngCol      As Long
    Dim lngGap      As Long
    Dim strF        As String

    On Error GoTo ErrHandler

    ExampleWorkingEnd = lngFromCol
    lngEnd = ws.Cells(lngRow, ws.Columns.Count).End(xlToLeft).Column
    If lngEnd <= lngFromCol Then GoTo Cleanup

    ' The row's last used cell is at most a few hundred columns away; one read of formulas and
    ' one of values (a spill-filled cell has a value but no formula of its own).
    varFormulas = ws.Range(ws.Cells(lngRow, lngFromCol), ws.Cells(lngRow, lngEnd)).Formula
    varValues = ws.Range(ws.Cells(lngRow, lngFromCol), ws.Cells(lngRow, lngEnd)).Value2

    ' Column 1 of the arrays is the answer cell itself. The block ends at the last cell with a
    ' formula or a typed value: a spill-filled cell keeps the gap closed but is not copied, so
    ' the copy spills again.
    For lngCol = 2 To UBound(varFormulas, 2)
        strF = CStr(varFormulas(1, lngCol))
        ' A case table off to the right usually starts above the example and runs down through
        ' the question rows (Jaq, 2026-10-08): a column that already holds its own content there
        ' is the case's, and the working ended before it.
        ' But if the example cell there is one of YOUR formulas, the working runs into the case's
        ' content: include it, so the overwrite check refuses rather than leaving a helper behind.
        If HasOwnContentBelow(ws, lngRow, lngFromCol + lngCol - 1, lngFirstRow, lngLastRow) Then
            If Left$(strF, 1) = "=" Then ExampleWorkingEnd = lngFromCol + lngCol - 1
            Exit For
        End If
        If Len(strF) > 0 Then
            ExampleWorkingEnd = lngFromCol + lngCol - 1
            lngGap = 0
        ElseIf Not IsEmpty(varValues(1, lngCol)) Then
            lngGap = 0                            ' filled by a spill
        Else
            lngGap = lngGap + 1
            If lngGap > m_SFE_MAX_GAP Then Exit For
        End If
    Next lngCol

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ExampleWorkingEnd = lngFromCol
    Resume Cleanup
End Function

' Purpose: True if column lngCol holds a TYPED value on any question row lngFirstRow..lngLastRow.
'          Typed values there are the case's - an input, a reference table - never Save From Example
'          working. Formulas there are an earlier run of the command (possibly before the example
'          was corrected) and are overwritten, so they do not count; nor does a cell a spill fills.
'          lngExRow is unused, kept so callers read naturally. On error, True: treat it as the case's.
Private Function HasOwnContentBelow(ByVal ws As Worksheet, ByVal lngExRow As Long, ByVal lngCol As Long, _
                                    ByVal lngFirstRow As Long, ByVal lngLastRow As Long) As Boolean

    On Error GoTo ErrHandler

    HasOwnContentBelow = (Len(FirstConstantIn(ws.Range(ws.Cells(lngFirstRow, lngCol), _
                                                        ws.Cells(lngLastRow, lngCol)))) > 0)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    HasOwnContentBelow = True
    Resume Cleanup
End Function

' Purpose: True if rngCell's formula is nothing but a reference to another cell on its own row
'          (R1C1 "=RC[n]"), which is what Save Answers To Left writes. Never raises.
Private Function IsSameRowLink(ByVal rngCell As Range) As Boolean

    Dim strF As String
    Dim strN As String

    On Error GoTo ErrHandler

    strF = CStr(rngCell.FormulaR1C1)
    If Left$(strF, 4) <> "=RC[" Or Right$(strF, 1) <> "]" Then GoTo Cleanup
    strN = Mid$(strF, 5, Len(strF) - 5)
    IsSameRowLink = (Len(strN) > 0 And IsNumeric(strN))

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsSameRowLink = False
    Resume Cleanup
End Function

' Purpose: The address of the first non-empty, non-formula cell in rngTest, or "" if every cell is
'          empty or a formula. One read. Never raises: an unreadable range counts as a clash.
Private Function FirstConstantIn(ByVal rngTest As Range) As String

    Dim varFormulas As Variant
    Dim lngR        As Long
    Dim lngC        As Long
    Dim strF        As String

    On Error GoTo ErrHandler

    varFormulas = rngTest.Formula
    If Not IsArray(varFormulas) Then
        strF = CStr(varFormulas)
        If Len(strF) > 0 And Left$(strF, 1) <> "=" Then FirstConstantIn = rngTest.Address(False, False)
        GoTo Cleanup
    End If

    For lngR = 1 To UBound(varFormulas, 1)
        For lngC = 1 To UBound(varFormulas, 2)
            strF = CStr(varFormulas(lngR, lngC))
            If Len(strF) > 0 And Left$(strF, 1) <> "=" Then
                FirstConstantIn = rngTest.Cells(lngR, lngC).Address(False, False)
                GoTo Cleanup
            End If
        Next lngC
    Next lngR

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    FirstConstantIn = rngTest.Address(False, False)
    Resume Cleanup
End Function

'sub to allow editing and save a working copy of the active workbook
'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Enable Editing And Save Copy
' Description:            Enable editing and save copy of file with suffix based on active cell (otherwise Working)
' Macro Expression:       modCaseSetup.EnableEditingAndSaveCopy([[ActiveCell]])
' Generated:              01/08/2025 05:11 PM
'----------------------------------------------------------------------------------------------------
' Purpose: Save Copy of File (SA). Saves the active workbook as name_<suffix> next to itself and
'          carries on in the copy. The outcome goes to the StatusBar; no MsgBox, ever.
Sub SaveCopy(Optional strSuff As String = "Working")

    Dim wb As Workbook
    Dim strWhy As String
    Dim strSaved As String

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    If wb Is Nothing Then GoTo Cleanup

    strWhy = SaveCopyTo(wb, strSuff, vbNullString, strSaved)
    If Len(strWhy) > 0 Then
        Application.StatusBar = Left$("Save Copy: " & strWhy, m_MAX_STATUS)
    Else
        ' The local path, not wb.FullName: on OneDrive that is the https:// URL.
        Application.StatusBar = Left$("Save Copy: now working in " & strSaved, m_MAX_STATUS)
    End If

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "SaveCopy", Err.Number, Err.Description
    Application.StatusBar = Left$("Save Copy failed: " & Err.Description & " (see " & LogLocation() & ")", m_MAX_STATUS)
    Resume Cleanup
End Sub

' Purpose: Save wb as name_<suffix> and carry on in the copy. The copy goes in strFolder when one is
'          given, else next to wb. Returns "" when the copy was saved, else the reason it was not;
'          strSaved is set to the local path the copy was saved to. Never raises: an error is
'          logged and returned as the reason.
'          ONEDRIVE / SHAREPOINT (GitHub #1, Ashleigh Roberts): a workbook opened from a synced
'          folder reports wb.Path as an https:// URL. Dir$ cannot test a URL, so the free-name
'          check failed and the copy was never made. The folder is now resolved to its local
'          synced path first (ResolveLocalPath), and the copy is saved there; OneDrive syncs it.
Private Function SaveCopyTo(ByVal wb As Workbook, ByVal strSuff As String, _
                            ByVal strFolder As String, ByRef strSaved As String) As String

    Dim strDir  As String
    Dim strPath As String
    Dim strBase As String
    Dim strExt  As String
    Dim lngDot  As Long
    Dim lngTry  As Long
    Dim lngErr  As Long
    Dim strErr  As String
    Dim blnAlerts As Boolean

    On Error GoTo ErrHandler
    blnAlerts = Application.DisplayAlerts

    If Len(strSuff) = 0 Then strSuff = "Working"

    ' An unsaved workbook has no folder to write the copy into.
    If Len(wb.Path) = 0 Then
        SaveCopyTo = "save the workbook first."
        GoTo Cleanup
    End If

    If Len(strFolder) > 0 Then
        strDir = ResolveLocalPath(strFolder)
    Else
        strDir = ResolveLocalPath(wb.Path)
    End If
    If Len(strDir) = 0 Then
        SaveCopyTo = "can't find this file's local folder (OneDrive/SharePoint not synced?). " & _
                     "Save the case to a local or synced folder, or set one with SSF."
        GoTo Cleanup
    End If

    ' Allow editing if the workbook is protected
    If wb.ProtectStructure Then
        wb.Unprotect ' Unprotect the workbook (password may be required if protected with one)
    End If

    ' Split on the LAST dot so any extension survives - .xlsm, .xlsb, .xltm.
    ' The old code matched the literal ".xlsx", so on any other extension the
    ' replace did nothing and SaveAs wrote straight over the original.
    lngDot = InStrRev(wb.Name, ".")
    If lngDot > 0 Then
        strBase = Left$(wb.Name, lngDot - 1)
        strExt = Mid$(wb.Name, lngDot)      ' includes the dot
    Else
        strBase = wb.Name
        strExt = vbNullString
    End If

    strPath = JoinPath(strDir, strBase & "_" & strSuff & strExt)

    ' Do not overwrite an existing copy, but never block either - bump a counter
    ' until the name is free. A slightly different file name beats a popup.
    lngTry = 1
    Do While Len(Dir$(strPath)) > 0 And lngTry < 100
        lngTry = lngTry + 1
        strPath = JoinPath(strDir, strBase & "_" & strSuff & "_" & lngTry & strExt)
    Loop

    If Len(Dir$(strPath)) > 0 Then
        SaveCopyTo = "no free file name found in " & strDir & "."
        GoTo Cleanup
    End If

    ' Keep the workbook's own format, so macros survive an .xlsm.
    ' OneDrive can raise 1004 on a SaveAs that DID happen (seen 2026-10-08, saving over a name OneDrive
    ' was still syncing a delete of): the workbook is renamed and the file is there. That is a saved
    ' copy - log it and carry on. Anything else is a real failure.
    ' NO PROMPTS (Jaq, 2026-10-08): a case whose author set "remove personal information on save"
    ' makes Excel stop on a "Be careful! ... personal information" warning (seen on the 2026 UK
    ' International Women's Day case, whose data is names). Alerts are off for the SaveAs alone;
    ' the free-name check above means nothing can be overwritten without asking.
    blnAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next                          ' narrow: the SaveAs only
    wb.SaveAs Filename:=strPath, FileFormat:=wb.FileFormat
    lngErr = Err.Number
    strErr = Err.Description
    On Error GoTo ErrHandler
    Application.DisplayAlerts = blnAlerts
    If lngErr <> 0 Then
        If StrComp(wb.Name, Mid$(strPath, InStrRev(strPath, "\") + 1), vbTextCompare) = 0 _
           And Len(Dir$(strPath)) > 0 Then
            LogError "SaveCopyTo (copy saved anyway)", lngErr, strErr
        Else
            Err.Raise lngErr, "SaveCopyTo", strErr
        End If
    End If
    strSaved = strPath

Cleanup:
    Application.DisplayAlerts = blnAlerts         ' never left off, whatever happened
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError("SaveCopyTo", Err.Number, Err.Description) Then m_blnLogWritten = True
    SaveCopyTo = Err.Number & ": " & Err.Description
    Resume Cleanup
End Function

' ====================================================================================================
'  Private helpers
' ====================================================================================================

' Purpose: Unprotect a worksheet that is protected WITHOUT a password, so CompBot can read and write it (GitHub #31,
'          #32: ABC_5_Dasar's case sheet is protected; .Formula then raises 1004, Find returns the wrong last
'          cell and Font.Bold raises "Unable to set the Bold property"). True when the sheet is unprotected
'          afterwards; False when it has a password, which is left alone. Never raises.
Public Function EnsureUnprotected(ByVal ws As Worksheet) As Boolean

    On Error GoTo ErrHandler

    If Not IsSheetProtected(ws) Then
        EnsureUnprotected = True
        GoTo Cleanup
    End If
    ' Probe: an EMPTY password raises when the sheet has one. Unprotect with no argument at all would show
    ' Excel's password prompt instead (found in testing, 29 Oct), so the "" is essential.
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo ErrHandler
    EnsureUnprotected = Not IsSheetProtected(ws)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    EnsureUnprotected = False
    Resume Cleanup
End Function

' Purpose: True when any part of the sheet's protection is on (contents, objects or scenarios).
Private Function IsSheetProtected(ByVal ws As Worksheet) As Boolean
    IsSheetProtected = (ws.ProtectContents Or ws.ProtectDrawingObjects Or ws.ProtectScenarios)
End Function

' Purpose: The message for a sheet protected with a password, which CompBot does not try to get round.
Private Function ProtectedMessage(ByVal ws As Worksheet) As String
    ProtectedMessage = "sheet '" & ws.Name & "' is protected with a password: unprotect it, then run again"
End Function

' Purpose: Full Setup Case, straight after the _Solve copy (GitHub #31): unprotect every worksheet protected
'          without a password. Returns the status bar note, e.g. "Unprotected (no password): Case." plus any
'          sheet left protected because it has one; "" when nothing was protected. Never raises.
Private Function UnprotectSheets(ByVal wb As Workbook) As String

    Dim ws As Worksheet
    Dim strDone As String
    Dim strLeft As String

    On Error GoTo ErrHandler

    If wb Is Nothing Then GoTo Cleanup
    For Each ws In wb.Worksheets
        If IsSheetProtected(ws) Then
            If EnsureUnprotected(ws) Then
                strDone = strDone & ", " & ws.Name
            Else
                strLeft = strLeft & ", " & ws.Name
            End If
        End If
    Next ws
    If Len(strDone) > 0 Then UnprotectSheets = "Unprotected (no password): " & Mid$(strDone, 3) & "."
    If Len(strLeft) > 0 Then
        UnprotectSheets = Trim$(UnprotectSheets & " Still protected (password): " & Mid$(strLeft, 3) & ".")
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError("UnprotectSheets", Err.Number, Err.Description) Then m_blnLogWritten = True
    Resume Cleanup
End Function

' Purpose: Return the case sheet: during a Setup run, the one Setup settled at its start; else a sheet
'          named as LabelWords("Case") lists (Case, Case-Varsity, Task - the MEWC qualification rounds of
'          2022/2024 -, Cas - French, GitHub #28); else the active sheet, unless it is one CompBot makes or is
'          empty (GitHub #30, Jaq, 2026-10-29). Until 2026.10.8 an InputBox asked for the name, behind a locked
'          screen. Returns Nothing when there is none; m_strCaseNote then says why. Callers raise.
Private Function GetCaseSheet(ByVal wb As Workbook) As Worksheet

    Dim ws As Worksheet
    Dim varName As Variant

    On Error GoTo ErrHandler

    If m_blnInSetup And m_blnCaseAsked And Len(m_strCaseSheet) > 0 Then
        ' Probe: the settled sheet may have been deleted by a step.
        On Error Resume Next
        Set ws = wb.Worksheets(m_strCaseSheet)
        On Error GoTo ErrHandler
    End If

    If ws Is Nothing Then
        For Each varName In LabelWords("Case")
            ' Probe: the sheet may simply not exist.
            On Error Resume Next
            Set ws = wb.Worksheets(CStr(varName))
            On Error GoTo ErrHandler
            If Not ws Is Nothing Then Exit For
        Next varName
    End If

    If ws Is Nothing Then Set ws = ActiveSheetAsCase(wb)
    Set GetCaseSheet = ws
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Set GetCaseSheet = Nothing
End Function

' Purpose: GitHub #30: the active sheet as the case sheet, when no sheet has a case-sheet name. Not a sheet
'          CompBot makes (L01..., B, CaseInputs, a BU_ backup), not an empty one, not a chart. Sets m_strCaseNote
'          either way: which sheet was used, or why none was. Never raises.
Private Function ActiveSheetAsCase(ByVal wb As Workbook) As Worksheet

    Dim ws As Worksheet
    Dim colRows As Collection
    Dim strWhy As String

    On Error GoTo ErrHandler

    If wb Is Nothing Then GoTo Cleanup
    If TypeName(wb.ActiveSheet) <> "Worksheet" Then
        strWhy = "is not a worksheet"
    Else
        Set ws = wb.ActiveSheet
        If IsLevelSheetName(ws.Name) Or StrComp(ws.Name, "B", vbTextCompare) = 0 _
           Or StrComp(ws.Name, "CaseInputs", vbTextCompare) = 0 _
           Or StrComp(Left$(ws.Name, Len(m_BACKUP_PREFIX)), m_BACKUP_PREFIX, vbTextCompare) = 0 Then
            strWhy = "is a sheet CompBot makes"
        ElseIf Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
            strWhy = "is empty"
        ElseIf Not m_blnInSetup Then
            ' A command run on its own takes the active sheet only when it has level headings, so an Instructions
            ' or Answers sheet is never used without a word (Setup says which sheet it took on the status bar).
            Set colRows = LevelMarkerRows(ws)
            If colRows Is Nothing Then
                strWhy = "could not be read"
            ElseIf colRows.Count = 0 Then
                strWhy = "has no level headings"
            End If
        End If
    End If

    If Len(strWhy) = 0 Then
        Set ActiveSheetAsCase = ws
        m_strCaseNote = "Case sheet not found by name: using the active sheet '" & ws.Name & "'."
    ElseIf ws Is Nothing Then
        m_strCaseNote = "no sheet named " & Join(LabelWords("Case"), ", ") & ", and the active sheet " & strWhy & _
                        ". Go to the case sheet and run again."
    Else
        m_strCaseNote = "no sheet named " & Join(LabelWords("Case"), ", ") & ", and the active sheet '" & ws.Name & _
                        "' " & strWhy & ". Go to the case sheet and run again."
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Set ActiveSheetAsCase = Nothing
    m_strCaseNote = "could not read the active sheet (" & Err.Number & ": " & Err.Description & ")."
    Resume Cleanup
End Function

' Purpose: The error text when a command finds no case sheet: why (m_strCaseNote, GitHub #30).
Private Function CaseSheetMessage() As String
    If Len(m_strCaseNote) > 0 Then
        CaseSheetMessage = "Case sheet not found: " & m_strCaseNote
    Else
        CaseSheetMessage = "Case sheet not found"
    End If
End Function

' Purpose: The start row of every level on a case sheet, top to bottom: column B cells reading
'          "Level #" or "Section #", with Contents-list entries removed. Shared by Create Level Sheets
'          and Create Data Table. Returns an empty collection when there are no levels, and Nothing when the
'          read itself failed (logged) - so callers can tell "no levels" from "could not read".
Public Function LevelMarkerRows(ByVal ws As Worksheet) As Collection

    Dim colRows As Collection
    Dim varColB As Variant
    Dim lngLastRow As Long
    Dim lngRow As Long

    On Error GoTo ErrHandler

    Set colRows = New Collection
    lngLastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If lngLastRow >= 2 Then
        varColB = ws.Range(ws.Cells(1, 2), ws.Cells(lngLastRow, 2)).Value2
        For lngRow = 1 To lngLastRow
            If IsLevelMarker(varColB(lngRow, 1)) Then colRows.Add lngRow
        Next lngRow
    End If

    ' Drop Contents-list entries: a marker within m_CONTENTS_MAX_GAP rows of the marker before
    ' or after it. Real levels are never that close.
    Set LevelMarkerRows = DropContentsMarkers(colRows)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError("LevelMarkerRows", Err.Number, Err.Description) Then m_blnLogWritten = True
    Set LevelMarkerRows = Nothing
    Resume Cleanup
End Function

' Purpose: True for a level heading: "Level 3", "LEVEL 3", "Section 3", "Level 3:", "Niveau 3" (not "Level Code").
Public Function IsLevelMarker(ByVal varValue As Variant) As Boolean

    Dim strText As String
    Dim varWord As Variant

    On Error GoTo ErrHandler

    If VarType(varValue) <> vbString Then GoTo Cleanup
    strText = UCase$(Trim$(Replace(varValue, Chr$(160), " ")))
    If Right$(strText, 1) = ":" Then strText = Left$(strText, Len(strText) - 1)
    If strText = "LEVEL CODE" Then GoTo Cleanup
    ' The heading words of LabelWords("LevelWord"): Level, Section, Niveau (GitHub #28).
    For Each varWord In LabelWords("LevelWord")
        If strText Like CStr(varWord) & " *" Then
            IsLevelMarker = IsNumeric(Trim$(Mid$(strText, Len(varWord) + 1)))
            GoTo Cleanup
        End If
    Next varWord

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsLevelMarker = False
    Resume Cleanup
End Function

' Purpose: True for a level sheet name made by Create Level Sheets: "L" then digits only.
'          The one definition used by Create Data Table and Solve Level.
Public Function IsLevelSheetName(ByVal strName As String) As Boolean

    On Error GoTo ErrHandler

    If Len(strName) < 2 Then GoTo Cleanup
    If UCase$(Left$(strName, 1)) <> "L" Then GoTo Cleanup
    IsLevelSheetName = Not (Mid$(strName, 2) Like "*[!0-9]*")

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsLevelSheetName = False
    Resume Cleanup
End Function

' Purpose: Length of the example word this text STARTS with, or 0 when it starts with none.
'          English, French and Brazilian Portuguese. Case-insensitive.
'          Callers strip spaces first if they want "Example 3" to match.
'
'          ADD A LANGUAGE BY EDITING m_EXAMPLE_WORDS AND NOTHING ELSE. Every place in CompBot that
'          recognises a worked-example row goes through this one function, so the list is the only
'          thing that needs to change.
'
'          The caller must NEVER assume the prefix is 7 characters, even though all three words
'          happen to be. Use the returned length - the next language added will break a hardcoded 7.
' Purpose: The words a case may use for one of its labels, English first (GitHub #28: a French case, "Cas").
'          ADD A LANGUAGE HERE AND NOWHERE ELSE, as for m_EXAMPLE_WORDS: every label test in CompBot goes
'          through LabelWords / IsLabel / ContainsLabel. Accented letters are built with ChrW$ so the module
'          source stays ASCII (CompBot is opened on machines with other code pages).
'            "Case"          the case sheet's name           "Answer"   the answer column's header
'            "Level"         the level column's header       "Points"   the points column's header
'            "Game"          the game-number column header   "BonusHeading"  the bonus section's heading
'            "LevelWord"     the word of a level heading ("Level 3", "Niveau 3"), upper case
'          French from the 2023 U-Excel Belote case (Belote_FR): Cas, Partie #, Niveau, Points, Reponse with an
'          e acute, "Questions bonus", "Niveau 1". Unknown names give an empty list.
Public Function LabelWords(ByVal strLabel As String) As Variant

    Dim strEAcute As String

    strEAcute = ChrW$(&HE9)
    Select Case strLabel
        Case "Case":            LabelWords = Array("Case", "Case-Varsity", "Task", "Cas")
        Case "Answer":          LabelWords = Array("Answer", "R" & strEAcute & "ponse")
        Case "Level":           LabelWords = Array("Level", "Niveau")
        Case "Points":          LabelWords = Array("Points")
        Case "Game":            LabelWords = Array("Game #", "Partie #")
        Case "BonusHeading":    LabelWords = Array("Bonus Questions", "Questions bonus")
        Case "LevelWord":       LabelWords = Array("LEVEL", "SECTION", "NIVEAU")
        Case Else:              LabelWords = Split(vbNullString)
    End Select
End Function

' Purpose: True when varText is exactly one of LabelWords(strLabel), spaces (and non-breaking spaces) trimmed.
'          Case-sensitive, like the English tests it replaced ("Answer" as the cases write it), unless
'          blnAnyCase. Not text: False. Never raises.
Public Function IsLabel(ByVal varText As Variant, ByVal strLabel As String, _
                        Optional ByVal blnAnyCase As Boolean = False) As Boolean

    Dim varWord As Variant
    Dim strText As String
    Dim lngCompare As Long

    On Error GoTo ErrHandler

    If VarType(varText) <> vbString Then GoTo Cleanup
    strText = Trim$(Replace(varText, Chr$(160), " "))
    If blnAnyCase Then lngCompare = vbTextCompare Else lngCompare = vbBinaryCompare
    For Each varWord In LabelWords(strLabel)
        If StrComp(strText, CStr(varWord), lngCompare) = 0 Then
            IsLabel = True
            GoTo Cleanup
        End If
    Next varWord

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsLabel = False
    Resume Cleanup
End Function

' Purpose: True when strText CONTAINS one of LabelWords(strLabel), any case (for header cells such as
'          "Your Answer"). Never raises.
Public Function ContainsLabel(ByVal strText As String, ByVal strLabel As String) As Boolean

    Dim varWord As Variant

    On Error GoTo ErrHandler

    For Each varWord In LabelWords(strLabel)
        If InStr(1, strText, CStr(varWord), vbTextCompare) > 0 Then
            ContainsLabel = True
            GoTo Cleanup
        End If
    Next varWord

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ContainsLabel = False
    Resume Cleanup
End Function

' Purpose: The first cell, row by row, reading exactly a header word: Answer, else Level, else Points, in any
'          language of LabelWords (GitHub #28). Nothing when no row has one. Shared by Create Level Sheets and
'          Create Bonus Sheet. No handler of its own by design: a failed Find propagates to the caller's handler.
Private Function FindHeaderCell(ByVal rngRows As Range) As Range

    Dim rngRow As Range
    Dim rngHit As Range
    Dim varLabel As Variant
    Dim varWord As Variant

    For Each rngRow In rngRows.Rows
        For Each varLabel In Array("Answer", "Level", "Points")
            For Each varWord In LabelWords(CStr(varLabel))
                Set rngHit = rngRow.Find(What:=CStr(varWord), LookIn:=xlValues, LookAt:=xlWhole)
                If Not rngHit Is Nothing Then
                    Set FindHeaderCell = rngHit
                    Exit Function
                End If
            Next varWord
        Next varLabel
    Next rngRow
End Function

' Purpose: The accepted example words as an array, for code that must SEARCH for them (Range.Find)
'          rather than test a string it already has. Same single list as ExamplePrefixLen.
Public Function ExampleWords() As Variant
    ExampleWords = Split(m_EXAMPLE_WORDS, "|")
End Function

Public Function ExamplePrefixLen(ByVal strText As String) As Long

    Dim varWord As Variant
    Dim lngLen  As Long

    On Error GoTo ErrHandler

    ' Trim here, once, rather than at each call site: a LEADING space would otherwise make
    ' " Example3" invisible to any caller that tests the raw string. Callers that already
    ' strip spaces entirely are unaffected - this is a no-op for them.
    strText = Trim$(Replace(strText, Chr$(160), " "))

    For Each varWord In Split(m_EXAMPLE_WORDS, "|")
        lngLen = Len(varWord)
        If Len(strText) >= lngLen Then
            If StrComp(Left$(strText, lngLen), CStr(varWord), vbTextCompare) = 0 Then
                ExamplePrefixLen = lngLen
                GoTo Cleanup
            End If
        End If
    Next varWord

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ExamplePrefixLen = 0
    Resume Cleanup
End Function

' Purpose: True for an example-row label: "Example3", "Example 3", or "Example3a" - an example word,
'          then a number, then an OPTIONAL short letter suffix. All spaces ignored (leading and
'          non-breaking ones too). "Example3:" (the worked example in the instructions) is not a
'          label, nor is "Examples". Also accepts "Exemple3" (fr) and "Exemplo3" (pt-BR).
Public Function IsExampleLabel(ByVal varValue As Variant) As Boolean

    ' --- CONSTANTS (local to function) ---
    Const MAX_SUFFIX As Long = 2

    Dim strText   As String
    Dim strTail   As String
    Dim strSuffix As String
    Dim lngPfx    As Long
    Dim lngDigits As Long

    On Error GoTo ErrHandler

    If VarType(varValue) <> vbString Then GoTo Cleanup
    strText = Replace(Replace(varValue, Chr$(160), ""), " ", "")
    lngPfx = ExamplePrefixLen(strText)
    If lngPfx = 0 Then GoTo Cleanup
    ' Offset taken from the prefix that MATCHED, never a fixed 7.
    If Len(strText) <= lngPfx Then GoTo Cleanup
    strTail = Mid$(strText, lngPfx + 1)

    ' DIGITS, THEN AN OPTIONAL SHORT LETTER SUFFIX. "Example3a" and "Example3b" are the two
    ' worked rows of ONE level, which 2026 cases use routinely - and which Create Data Table
    ' and Solve Level refused outright until 2026-09-22, while Exclude Examples and Save
    ' From Example both read them. Jaq: "fix finding D so that it doesn't refuse example 3A."
    '
    ' THE SUFFIX IS CAPPED AT TWO LETTERS ON PURPOSE. The all-digits test this replaces was
    ' there to stop an instruction line that merely MENTIONS the word being read as a label,
    ' and spaces are stripped before this runs - so "Example 3 of the following" arrives as
    ' "Example3ofthefollowing", and letters with no limit would happily accept it.
    lngDigits = 0
    Do While lngDigits < Len(strTail)
        If Not (Mid$(strTail, lngDigits + 1, 1) Like "[0-9]") Then Exit Do
        lngDigits = lngDigits + 1
    Loop
    If lngDigits = 0 Then GoTo Cleanup

    strSuffix = Mid$(strTail, lngDigits + 1)
    If Len(strSuffix) > MAX_SUFFIX Then GoTo Cleanup
    If Len(strSuffix) > 0 Then
        If strSuffix Like "*[!A-Za-z]*" Then GoTo Cleanup
    End If
    IsExampleLabel = True

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsExampleLabel = False
    Resume Cleanup
End Function

' Purpose: True for a column-B cell that ends a level's list of games: another example label, a level
'          heading, a "Game #" or "Level Code" header, or a Bonus heading ("Bonus Questions", "Bonuses").
'          Case-insensitive.
Public Function IsSectionBreak(ByVal strText As String) As Boolean

    Dim strUpper As String

    On Error GoTo ErrHandler

    strUpper = UCase$(Trim$(Replace(strText, Chr$(160), " ")))
    If Len(strUpper) = 0 Then GoTo Cleanup
    IsSectionBreak = IsExampleLabel(strText) Or IsLevelMarker(strText) _
                     Or IsLabel(strText, "Game", True) Or strUpper = "LEVEL CODE" _
                     Or IsBonusHeading(strUpper)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsSectionBreak = False
    Resume Cleanup
End Function

' Purpose: True for a bonus-section heading ("Bonus Questions", "BONUSES") - text starting "Bonus" that is
'          not a bonus game label such as "Bonus 1".
Private Function IsBonusHeading(ByVal strText As String) As Boolean

    Dim strUpper As String

    On Error GoTo ErrHandler

    ' A heading of LabelWords("BonusHeading") in any language ("Questions bonus", GitHub #28).
    If IsLabel(strText, "BonusHeading", True) Then
        IsBonusHeading = True
        GoTo Cleanup
    End If
    strUpper = UCase$(Trim$(strText))
    If Not (strUpper Like "BONUS*") Then GoTo Cleanup
    IsBonusHeading = Not IsNumeric(Mid$(strUpper, 6))

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsBonusHeading = False
    Resume Cleanup
End Function

' Purpose: The rows of a level's games: numbers in lngGameCol below lngExRow, up to lngStopRow. The list
'          ends at a section break, or at the first non-blank non-number once games have started (so a
'          reference list further down is never taken for games). The one rule used by Create Data
'          Table and Solve Level. Returns an empty collection on failure (logged).
Public Function LevelGameRows(ByVal ws As Worksheet, ByVal lngGameCol As Long, ByVal lngExRow As Long, _
                              ByVal lngStopRow As Long) As Collection

    Dim colRows As Collection
    Dim varCol As Variant
    Dim lngRow As Long
    Dim strText As String

    On Error GoTo ErrHandler

    Set colRows = New Collection
    Set LevelGameRows = colRows
    If lngStopRow <= lngExRow Then GoTo Cleanup

    varCol = ws.Range(ws.Cells(lngExRow + 1, lngGameCol), ws.Cells(lngStopRow, lngGameCol)).Value2
    If Not IsArray(varCol) Then
        ReDim varCol(1 To 1, 1 To 1)
        varCol(1, 1) = ws.Cells(lngStopRow, lngGameCol).Value2
    End If

    For lngRow = 1 To UBound(varCol, 1)
        If IsError(varCol(lngRow, 1)) Then
            strText = "#error"
        Else
            strText = Trim$(CStr(varCol(lngRow, 1)))
        End If
        If Len(strText) > 0 Then
            If IsSectionBreak(strText) Then
                ' A SECOND OR THIRD WORKED ROW IS NOT THE END OF THE LEVEL. Example3a and
                ' Example3b are both part of its header and the games start below them.
                ' Once games HAVE started an example label means the next level, and does
                ' end it. Without this, loosening IsExampleLabel to accept "Example3a"
                ' would make a two-worked-row level report no games at all.
                If colRows.Count > 0 Or Not IsExampleLabel(strText) Then Exit For
            End If
            If IsNumeric(strText) Then
                colRows.Add lngExRow + lngRow
            ElseIf colRows.Count > 0 Then
                Exit For
            End If
        End If
    Next lngRow

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "LevelGameRows", Err.Number, Err.Description
    Set LevelGameRows = New Collection
    Resume Cleanup
End Function

' Purpose: The columns of a level's inputs, left to right: every column right of the game column with a
'          value on the example row OR a hard-coded value on any of the level's game rows (#15: an example can
'          leave an input blank - a bowling frame's second roll after a strike - while games use it; formulas
'          and spills on game rows are the user's working, never inputs), except Level / Points /
'          Answer / Game # headers (on the level's header row, HeaderRowFor) and the Score column straight
'          after Answer (a check mark in answer files, never an input - Jaq, 2026-09-14). Five columns in a
'          row empty on the example and every game end the run: anything further right is calculation, not
'          input. An Example# label on the example row also ends it: that is a data table block's input cell.
'          lngACol returns the Answer column, or 2 when there
'          is none within the run. The ONE input rule: BuildDataTable copies these columns into the
'          block, and Create Data Table places the block two columns right of the last of them.
'          Returns Nothing when the read fails (logged).
Public Function LevelInputColumns(ByVal ws As Worksheet, ByVal lngGameCol As Long, ByVal lngExRow As Long, _
                                  ByRef lngACol As Long) As Collection

    ' --- CONSTANTS (local to function) ---
    Const MAX_SCAN_ROWS As Long = 1000

    Dim colCols As Collection
    Dim colGames As Collection
    Dim dicGameRows As Object
    Dim varGameRow As Variant
    Dim rngConst As Range
    Dim rngArea As Range
    Dim rngCell As Range
    Dim blnGameCol() As Boolean      ' per column: a game row holds a hard-coded value there
    Dim lngHdRow As Long
    Dim lngEndCol As Long
    Dim lngCol As Long
    Dim lngBlnk As Long
    Dim lngStop As Long
    Dim strHdr As String
    Dim strVal As String

    On Error GoTo ErrHandler

    Set colCols = New Collection
    lngACol = 2
    lngHdRow = HeaderRowFor(ws, lngExRow)
    If lngHdRow >= 1 Then
        ' The last used column of the row, to the END of a merged cell (GitHub #27: End(xlToLeft) stops on a
        ' merge's first cell, while SpecialCells below returns the whole merged area).
        lngEndCol = RowEndColumn(ws, lngExRow)
        ' The games, and the furthest column any of them uses: a game can reach past the example (#15).
        lngStop = ws.Cells(ws.Rows.Count, lngGameCol).End(xlUp).Row
        If lngStop > lngExRow + MAX_SCAN_ROWS Then lngStop = lngExRow + MAX_SCAN_ROWS
        Set colGames = LevelGameRows(ws, lngGameCol, lngExRow, lngStop)
        Set dicGameRows = CreateObject("Scripting.Dictionary")
        For Each varGameRow In colGames
            dicGameRows(CLng(varGameRow)) = True
            lngCol = RowEndColumn(ws, CLng(varGameRow))
            If lngCol > lngEndCol Then lngEndCol = lngCol
        Next varGameRow
        ReDim blnGameCol(1 To lngEndCol)
        ' Hard-coded values only: SpecialCells(constants) leaves out formulas AND spilled cells, which are the
        ' user's working. The range is always 2+ columns wide (a single cell would search the whole sheet).
        If colGames.Count > 0 And lngEndCol > lngGameCol Then
            Set rngConst = Nothing
            ' Probe: SpecialCells raises when the rows hold no constants at all.
            On Error Resume Next
            Set rngConst = ws.Range(ws.Cells(colGames(1), lngGameCol + 1), _
                                    ws.Cells(colGames(colGames.Count), lngEndCol)).SpecialCells(xlCellTypeConstants)
            On Error GoTo ErrHandler
            If Not rngConst Is Nothing Then
                For Each rngArea In rngConst.Areas
                    For Each rngCell In rngArea.Cells
                        ' An error value is never an input (the example row reads errors as blank, SafeText).
                        If dicGameRows.Exists(rngCell.Row) And rngCell.Column <= lngEndCol Then
                            If Not IsError(rngCell.Value2) Then blnGameCol(rngCell.Column) = True
                        End If
                    Next rngCell
                Next rngArea
            End If
        End If
        For lngCol = lngGameCol + 1 To lngEndCol
            strHdr = SafeText(ws.Cells(lngHdRow, lngCol).Value2)
            strVal = SafeText(ws.Cells(lngExRow, lngCol).Value2)
            ' A data table block's input cell holds the Example# label: the block is never an input.
            If IsExampleLabel(strVal) Then Exit For
            If IsLabel(strHdr, "Answer") Then lngACol = lngCol
            If lngACol > 2 And lngCol = lngACol + 1 Then
                ' the Score column
            ElseIf IsMergeTail(ws.Cells(lngExRow, lngCol)) Then
                ' the rest of a merged input: one input, in the merge's first column (GitHub #27, G:N on Clock
                ' Solitaire L4). Neither an input of its own nor a blank column.
            ElseIf Not (IsLabel(strHdr, "Level") Or IsLabel(strHdr, "Points") Or IsLabel(strHdr, "Answer") _
                        Or IsLabel(strHdr, "Game")) Then
                If strVal <> "" Or blnGameCol(lngCol) Then
                    lngBlnk = 0
                    colCols.Add lngCol
                Else
                    lngBlnk = lngBlnk + 1
                    If lngBlnk >= 5 Then Exit For
                End If
            End If
        Next lngCol
    End If
    Set LevelInputColumns = colCols

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If LogError("LevelInputColumns", Err.Number, Err.Description) Then m_blnLogWritten = True
    Set LevelInputColumns = Nothing
    Resume Cleanup
End Function

' Purpose: True for a cell inside a merged area other than its first column (GitHub #27).
Private Function IsMergeTail(ByVal rngCell As Range) As Boolean
    If rngCell.MergeCells Then IsMergeTail = (rngCell.MergeArea.Column <> rngCell.Column)
End Function

' Purpose: The last used column of row lngRow, to the end of a merged cell there (GitHub #27). 1 when the row
'          is empty. No handler of its own by design: errors propagate to the caller's handler.
Private Function RowEndColumn(ByVal ws As Worksheet, ByVal lngRow As Long) As Long

    Dim rngEnd As Range

    Set rngEnd = ws.Cells(lngRow, ws.Columns.Count).End(xlToLeft)
    RowEndColumn = rngEnd.MergeArea.Column + rngEnd.MergeArea.Columns.Count - 1
End Function

' Purpose: Copy a header or example cell into the data table block: value and formatting with Range.Copy, unless the
'          source is part of a merged cell (GitHub #27). Then only its value and look go across - number format,
'          font, fill, alignment - so the block cell stays a single cell and the block's other columns are never
'          overwritten by the merge. No handler of its own by design: errors propagate to BuildDataTable, which
'          clears the half-built block.
Private Sub CopyCellLook(ByVal rngSrc As Range, ByVal rngDst As Range)

    Dim rngTop As Range

    If Not rngSrc.MergeCells Then
        rngSrc.Copy Destination:=rngDst
        Exit Sub
    End If
    Set rngTop = rngSrc.MergeArea.Cells(1, 1)
    rngDst.Value2 = rngTop.Value2
    rngDst.NumberFormat = rngTop.NumberFormat
    rngDst.HorizontalAlignment = rngTop.HorizontalAlignment
    rngDst.VerticalAlignment = rngTop.VerticalAlignment
    With rngDst.Font
        .Name = rngTop.Font.Name
        .Size = rngTop.Font.Size
        .Bold = rngTop.Font.Bold
        .Italic = rngTop.Font.Italic
        .Color = rngTop.Font.Color
    End With
    If rngTop.Interior.ColorIndex = xlColorIndexNone Then
        rngDst.Interior.ColorIndex = xlColorIndexNone
    Else
        rngDst.Interior.Color = rngTop.Interior.Color
    End If
End Sub

' Purpose: True if row lngRow holds a cell reading exactly "Answer" (case as the cases write it).
'          Reads the row as an array - no Range.Find, so the user's Find dialog settings are untouched.
Public Function HasAnswerHeader(ByVal ws As Worksheet, ByVal lngRow As Long) As Boolean
    On Error GoTo ErrHandler
    HasAnswerHeader = (AnswerColumn(ws, lngRow) > 0)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    HasAnswerHeader = False
    Resume Cleanup
End Function

' Purpose: The column of the "Answer" header in row lngRow, or 0. Array read, exact text.
Public Function AnswerColumn(ByVal ws As Worksheet, ByVal lngRow As Long) As Long

    Dim varRow As Variant
    Dim lngLastCol As Long
    Dim lngCol As Long

    On Error GoTo ErrHandler

    If lngRow < 1 Then GoTo Cleanup
    lngLastCol = ws.Cells(lngRow, ws.Columns.Count).End(xlToLeft).Column
    If lngLastCol < 2 Then GoTo Cleanup
    varRow = ws.Range(ws.Cells(lngRow, 1), ws.Cells(lngRow, lngLastCol)).Value2
    For lngCol = 1 To lngLastCol
        If IsLabel(varRow(1, lngCol), "Answer") Then
            AnswerColumn = lngCol
            GoTo Cleanup
        End If
    Next lngCol

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    AnswerColumn = 0
    Resume Cleanup
End Function

' Purpose: The header row of the level whose example label is on lngExRow: the nearest row above it,
'          at most four rows up and never past a "Level #" heading, holding an exact "Answer" header.
'          Real cases put a blank row between the header and the example (header two rows up); the
'          tutorial's demo puts it straight above; a second worked row (Example3b) sits one row lower
'          still. The Game # label varies and inputs may have no header at all, so "Answer" is the
'          one header every case has (Jaq, 2026-09-24). Falls back to two rows above, the old rule,
'          when none is found (so callers still see a row number, possibly < 1).
Public Function HeaderRowFor(ByVal ws As Worksheet, ByVal lngExRow As Long) As Long

    ' --- CONSTANTS (local to function) ---
    Const MAX_ROWS_UP As Long = 4

    Dim lngRow As Long
    Dim lngStop As Long

    On Error GoTo ErrHandler

    HeaderRowFor = lngExRow - 2
    lngStop = lngExRow - MAX_ROWS_UP
    If lngStop < 1 Then lngStop = 1
    For lngRow = lngExRow - 1 To lngStop Step -1
        If IsLevelMarker(ws.Cells(lngRow, 2).Value2) Then Exit For
        If AnswerColumn(ws, lngRow) > 0 Then
            HeaderRowFor = lngRow
            Exit For
        End If
    Next lngRow

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    HeaderRowFor = lngExRow - 2
    Resume Cleanup
End Function

' Purpose: The row of a level's example label in column B between lngTop and lngBottom, or 0.
'          A label with an "Answer" header just above it (HeaderRowFor) wins (so an instruction line that happens to
'          read "Example 3" is passed over); otherwise the first label found.
Public Function FindExampleRow(ByVal ws As Worksheet, ByVal lngTop As Long, ByVal lngBottom As Long) As Long

    Dim varColB As Variant
    Dim lngRow As Long
    Dim lngFirst As Long

    On Error GoTo ErrHandler

    If lngTop < 1 Then lngTop = 1
    If lngBottom < 2 Or lngBottom < lngTop Then GoTo Cleanup
    varColB = ws.Range(ws.Cells(1, 2), ws.Cells(lngBottom, 2)).Value2

    For lngRow = lngTop To lngBottom
        If IsExampleLabel(varColB(lngRow, 1)) Then
            If lngFirst = 0 Then lngFirst = lngRow
            If lngRow > 1 Then
                If HasAnswerHeader(ws, HeaderRowFor(ws, lngRow)) Then
                    FindExampleRow = lngRow
                    GoTo Cleanup
                End If
            End If
        End If
    Next lngRow

    FindExampleRow = lngFirst

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    FindExampleRow = 0
    Resume Cleanup
End Function

' Purpose: The first Bonus heading ("Bonus Questions", "Bonuses", any case) in column B below lngAfterRow, or 0.
Public Function BonusStartRow(ByVal ws As Worksheet, ByVal lngAfterRow As Long) As Long

    Dim varColB As Variant
    Dim lngLastRow As Long
    Dim lngRow As Long

    On Error GoTo ErrHandler

    lngLastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If lngLastRow <= lngAfterRow Or lngLastRow < 2 Then GoTo Cleanup
    varColB = ws.Range(ws.Cells(1, 2), ws.Cells(lngLastRow, 2)).Value2
    For lngRow = lngAfterRow + 1 To lngLastRow
        If VarType(varColB(lngRow, 1)) = vbString Then
            If IsBonusHeading(Replace(varColB(lngRow, 1), Chr$(160), " ")) Then
                BonusStartRow = lngRow
                GoTo Cleanup
            End If
        End If
    Next lngRow

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    BonusStartRow = 0
    Resume Cleanup
End Function

' Purpose: Scroll the active window so the top-left cell of rngShow is on screen, for commands that
'          finish by landing on a cell (Save Answers To Left, Save From Example, Save Answer To Bonus).
'          .Select and Application.Goto do NOT scroll while ScreenUpdating is off (tested 2026-09-28),
'          so the user could not see the answer they had just saved and copied. Only scrolls when the
'          cell is out of view. The sheet must already be active. Cosmetic: a failure is logged only.
Public Sub ShowRange(ByVal rngShow As Range)

    Dim rngSeen As Range

    On Error GoTo ErrHandler

    If rngShow Is Nothing Then GoTo Cleanup
    If Not ActiveSheet Is rngShow.Worksheet Then GoTo Cleanup

    With ActiveWindow
        Set rngSeen = Intersect(.VisibleRange, rngShow.Cells(1, 1))
        If rngSeen Is Nothing Then
            ' A few rows of context above and columns to the left, as ShowBlock does.
            .ScrollRow = Application.WorksheetFunction.Max(1, rngShow.Row - 3)
            .ScrollColumn = Application.WorksheetFunction.Max(1, rngShow.Column - 2)
        End If
    End With

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "ShowRange", Err.Number, Err.Description
    Resume Cleanup
End Sub

' Purpose: rngAdd joined onto rngBase (rngBase may be Nothing). Both on the same sheet.
Private Function AddToRange(ByVal rngBase As Range, ByVal rngAdd As Range) As Range

    On Error GoTo ErrHandler

    If rngBase Is Nothing Then
        Set AddToRange = rngAdd
    Else
        Set AddToRange = Application.Union(rngBase, rngAdd)
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Set AddToRange = rngBase
    Resume Cleanup
End Function

' Purpose: The case sheet of the active workbook (for Solve Level). Public wrapper over the
'          private lookup: by name, else the active sheet (GitHub #30; no InputBox since 2026.10.8).
Public Function CaseSheetOf(ByVal wb As Workbook) As Worksheet

    On Error GoTo ErrHandler

    Set CaseSheetOf = GetCaseSheet(wb)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Set CaseSheetOf = Nothing
    Resume Cleanup
End Function

' Purpose: Return the marker rows with Contents-list entries removed. A row is a Contents
'          entry when the previous or next marker row is within m_CONTENTS_MAX_GAP rows.
'          Input rows are in ascending order (column B scanned top to bottom).
Private Function DropContentsMarkers(ByVal colRows As Collection) As Collection

    Dim colKeep As Collection
    Dim lngCount As Long
    Dim lngI As Long
    Dim blnNearPrev As Boolean
    Dim blnNearNext As Boolean

    On Error GoTo ErrHandler

    Set colKeep = New Collection
    lngCount = colRows.Count
    For lngI = 1 To lngCount
        blnNearPrev = False
        blnNearNext = False
        If lngI > 1 Then blnNearPrev = (colRows(lngI) - colRows(lngI - 1) <= m_CONTENTS_MAX_GAP)
        If lngI < lngCount Then blnNearNext = (colRows(lngI + 1) - colRows(lngI) <= m_CONTENTS_MAX_GAP)
        If Not (blnNearPrev Or blnNearNext) Then colKeep.Add colRows(lngI)
    Next lngI

    Set DropContentsMarkers = colKeep
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ' Fall back to the unfiltered list rather than losing every level.
    Set DropContentsMarkers = colRows
End Function

' Purpose: Turn " StepA (91: ...); StepB (1004: ...);" into " StepA, StepB".
Private Function StepNames(ByVal strFailed As String) As String

    Dim varParts As Variant
    Dim varPart As Variant
    Dim strName As String
    Dim strOut As String

    On Error GoTo ErrHandler

    varParts = Split(strFailed, ";")
    For Each varPart In varParts
        strName = Trim$(CStr(varPart))
        If InStr(1, strName, " (") > 0 Then strName = Left$(strName, InStr(1, strName, " (") - 1)
        If Len(strName) > 0 Then
            If Len(strOut) > 0 Then strOut = strOut & ","
            strOut = strOut & " " & strName
        End If
    Next varPart

    StepNames = strOut
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    StepNames = strFailed
End Function

' Purpose: A cell value as text, with error values (#N/A, #REF! ...) read as "".
Private Function SafeText(ByVal varValue As Variant) As String
    On Error GoTo ErrHandler
    If IsError(varValue) Then
        SafeText = vbNullString
    Else
        SafeText = CStr(varValue)
    End If
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    SafeText = vbNullString
End Function

