Attribute VB_Name = "modSetupSettings"
Option Explicit

'==============================================================================
' SETUP CASE SETTINGS (SCS) - what Full Setup Case (SC) does, per user. Jaq, 2026-09-24:
' "some people don't like splitting out the levels but may just want to save as and
' import their own lambda library", plus a toggle for whose lambda wins a name clash.
'
' THE SHEET IS THE STORE (Jaq, 2026-09-28). The choices are the yellow cells on this copy of
' CompBot's Setup Settings sheet, so they travel with the user's own CompBot to any machine.
' They used to live in the registry (HKCU, per Windows user), which on a shared arena login
' meant the previous competitor's choices silently applied to the next one.
' Changing a cell saves CompBot at once when it is open for editing; a read-only CompBot
' (OA Robot's normal on-demand open) keeps the change for this session only, and the status
' bar says so. A GitHub update replaces CompBot, so choices go back to the defaults: re-tick.
'
' An unreadable or missing choice reads as the default: every step Yes, CompBot wins, and
' "Calculate manually during setup" No (GitHub #29, Jaq, 2026-10-29: a test switch for #26).
' Setup (modCaseSetup) and the lambda imports (modLambdas) read the sheet through
' SetupStepOn / CompBotLambdasWin. The lambda library's location stays in the registry
' (modLambdas): it is a path on this machine, not a preference. So does the Solve folder
' (Set Solve Folder, SSF; GitHub #4, 2026-10-08), for the same reason.
'==============================================================================

' --- MODULE CONSTANTS ---
Private Const m_DEBUG_MODE          As Boolean = False
Private Const m_SHEET_CODENAME      As String = "shtSetupSettings"   ' tab: Setup Settings
' Every cell this module reads or writes has a workbook-level name, m_NAME_PREFIX & its key: SCS_SaveCopy ...
' SCS_LambdaWinner for the choices, SCS_LibraryFile / SCS_LibraryPath / SCS_SolveFolder / SCS_SolvePath for the
' paths. Rows can be inserted or moved on the sheet without touching the code (Jaq, 2026-10-23; until 2026.10.6
' the cells were found by row number, and every new step meant moving constants).
Private Const m_NAME_PREFIX         As String = "SCS_"
Private Const m_LIBRARY_FILE        As String = "LibraryFile"
Private Const m_LIBRARY_PATH        As String = "LibraryPath"
Private Const m_SOLVE_FOLDER        As String = "SolveFolder"
Private Const m_SOLVE_PATH          As String = "SolvePath"
' The Solve folder is a path on this machine, so like the lambda library it lives in the registry
' (HKCU\...\VB and VBA Program Settings\CompBot\Setup), not on the sheet: it survives every CompBot update.
Private Const m_REG_APP             As String = "CompBot"
Private Const m_REG_SECTION         As String = "Setup"
Private Const m_REG_SOLVE_KEY       As String = "SolveFolder"
' Run Data Table's save first (Toggle Save Before Run). In the registry so the toggle never has to save CompBot, works
' on a read-only CompBot and survives an update.
Private Const m_REG_SAVE_KEY        As String = "SaveBeforeRun"
' Save Answer To Bonus 1-5 writes the answer's value instead of a link (Toggle Bonus As Value, GitHub #34), kept the
' same way. Not set = link, as before.
Private Const m_REG_BONUS_KEY       As String = "BonusAsValue"
' The bonus dock's line length (Grow / Shrink Bonus Dock, GitHub #23), kept the same way.
Private Const m_REG_DOCK_KEY        As String = "DockWidth"
Private Const m_DOCK_WIDTH_DEFAULT  As Long = 60     ' fits the width the dock opens at
Private Const m_DOCK_WIDTH_MIN      As Long = 25
Private Const m_DOCK_WIDTH_MAX      As Long = 80
Private Const m_YES                 As String = "Yes"
Private Const m_NO                  As String = "No"
Private Const m_WINNER_KEY          As String = "LambdaWinner"
Private Const m_WINNER_COMPBOT      As String = "CompBot"
Private Const m_WINNER_LIBRARY      As String = "Your library"
' Not a step: Full Setup Case switches calculation to manual while it runs and puts it back at the end.
' Off unless ticked, so a missing cell (an older sheet) keeps the old behaviour.
Private Const m_MANUAL_KEY          As String = "ManualCalc"
Private Const m_MAX_STATUS          As Long = 250    ' Application.StatusBar rejects long strings

' --- MODULE VARIABLES ---
Private m_blnLoading                As Boolean       ' the sheet is being filled from the store: ignore its Change events


' Purpose: the settings. The step keys are Setup's own step names (modCaseSetup.RunSetupStep), so a step and
'          its setting cannot drift apart; the last is the lambda winner. Each one's cell is the name
'          m_NAME_PREFIX & key, so the order here is not the sheet's order. A new setting = a new key here + a
'          new named cell on the sheet.
Private Function SettingKeys() As Variant
    SettingKeys = Array("SaveCopy", "Backup", "NameAllUsedRanges", "CreateLevelSheets", "CreateBonusSheet", _
                        "CreateCaseInputsSheet", "CaseInputsSlicers", "LevelSummary", "OpenBonusDock", "ImportLibrary", _
                        "ImportCompBot", m_WINNER_KEY, m_MANUAL_KEY)
End Function


' Purpose: True unless the user has switched this step off. Never raises: a missing or unreadable
'          setting is the default, Yes. Also "CaseInputsSlicers" (GitHub #39), not a step of its own: the slicers
'          Create Case Inputs Sheet adds above its table.
Public Function SetupStepOn(ByVal strKey As String) As Boolean
    SetupStepOn = (StrComp(ReadSetting(strKey), m_NO, vbTextCompare) <> 0)
End Function


' Purpose: True when CompBot's lambdas win a name clash (the default); False when the user's own
'          library wins. The winner's import replaces a same-named lambda; the other never does.
Public Function CompBotLambdasWin() As Boolean
    CompBotLambdasWin = (StrComp(ReadSetting(m_WINNER_KEY), m_WINNER_LIBRARY, vbTextCompare) <> 0)
End Function


' Purpose: True only when the user has ticked "Calculate manually during setup". Never raises: a missing
'          or unreadable setting is No.
Public Function ManualCalcOn() As Boolean
    ManualCalcOn = (StrComp(ReadSetting(m_MANUAL_KEY), m_YES, vbTextCompare) = 0)
End Function


' Purpose: the folder Full Setup Case saves the _Solve copy into, or "" if none is set (the copy then
'          goes next to the case). A local path. Never raises.
Public Function SolveFolder() As String
    On Error Resume Next                          ' narrow: a missing registry key is simply "not set"
    SolveFolder = GetSetting(m_REG_APP, m_REG_SECTION, m_REG_SOLVE_KEY, vbNullString)
    On Error GoTo 0
End Function


'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Set Solve Folder
' Macro Expression:       modSetupSettings.SetSolveFolder()
'----------------------------------------------------------------------------------------------------
' Purpose: ask once for the folder Full Setup Case saves the _Solve copy into, and remember it
'          (GitHub #4, Gabe Sotero: Downloads is not backed up, OneDrive is). A setup-time command:
'          the folder picker is its only dialog, and the user asked for it.
Public Sub SetSolveFolder()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME         As String = "SetSolveFolder"
    Const FOLDER_PICKER     As Long = 4       ' msoFileDialogFolderPicker; late-bound, no Office reference

    Dim objPicker   As Object
    Dim strPath     As String
    Dim strStatus   As String

    On Error GoTo ErrHandler

    Set objPicker = Application.FileDialog(FOLDER_PICKER)
    objPicker.Title = "Choose the folder Full Setup Case saves your _Solve copies into"
    objPicker.AllowMultiSelect = False
    If objPicker.Show <> -1 Then
        strStatus = "Set Solve Folder: cancelled, nothing changed. " & SolveFolderStatus()
        GoTo Cleanup
    End If

    ' The picker returns a local path; an https:// one (typed by hand) is resolved to its synced folder.
    strPath = ResolveLocalPath(CStr(objPicker.SelectedItems(1)))
    If Len(strPath) = 0 Then
        strStatus = "Set Solve Folder: that folder has no local path (not synced?). Choose a local or synced folder."
        GoTo Cleanup
    End If

    SaveSetting m_REG_APP, m_REG_SECTION, m_REG_SOLVE_KEY, strPath
    RefreshSetupSettings
    strStatus = "Set Solve Folder: " & strPath & ". Full Setup Case now saves the _Solve copy there."

Cleanup:
    Application.StatusBar = Left$(strStatus, m_MAX_STATUS)
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError PROC_NAME, Err.Number, Err.Description
    strStatus = "Set Solve Folder failed: " & Err.Description & " (see " & LogLocation() & ")."
    Resume Cleanup
End Sub


'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Clear Solve Folder
' Macro Expression:       modSetupSettings.ClearSolveFolder()
'----------------------------------------------------------------------------------------------------
' Purpose: forget the Solve folder, so Full Setup Case saves the _Solve copy next to the case again.
'          Touches only the setting: no folder or file is changed.
Public Sub ClearSolveFolder()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "ClearSolveFolder"

    Dim strWas      As String
    Dim strStatus   As String

    On Error GoTo ErrHandler

    strWas = SolveFolder()
    If Len(strWas) = 0 Then
        strStatus = "Clear Solve Folder: no Solve folder was set, nothing to clear."
        GoTo Cleanup
    End If

    DeleteSetting m_REG_APP, m_REG_SECTION, m_REG_SOLVE_KEY
    RefreshSetupSettings
    strStatus = "Clear Solve Folder: forgot " & strWas & ". Full Setup Case now saves the _Solve copy next to the case."

Cleanup:
    Application.StatusBar = Left$(strStatus, m_MAX_STATUS)
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError PROC_NAME, Err.Number, Err.Description
    strStatus = "Clear Solve Folder failed: " & Err.Description & " (see " & LogLocation() & ")."
    Resume Cleanup
End Sub


' Purpose: the bonus dock's line length in characters. Never raises: not set, or a stored value outside the limits,
'          is the default.
Public Function DockWidth() As Long

    Dim dblValue As Double

    On Error Resume Next                          ' narrow: a missing registry key is simply "not set"
    dblValue = Val(GetSetting(m_REG_APP, m_REG_SECTION, m_REG_DOCK_KEY, vbNullString))
    On Error GoTo 0
    If dblValue >= m_DOCK_WIDTH_MIN And dblValue <= m_DOCK_WIDTH_MAX Then
        DockWidth = CLng(dblValue)
    Else
        DockWidth = m_DOCK_WIDTH_DEFAULT
    End If
End Function


' Purpose: store the dock's line length, held to the limits, and return what was stored. A failed write raises, for
'          the caller's handler.
Public Function SetDockWidth(ByVal lngWidth As Long) As Long
    If lngWidth < m_DOCK_WIDTH_MIN Then lngWidth = m_DOCK_WIDTH_MIN
    If lngWidth > m_DOCK_WIDTH_MAX Then lngWidth = m_DOCK_WIDTH_MAX
    SaveSetting m_REG_APP, m_REG_SECTION, m_REG_DOCK_KEY, CStr(lngWidth)
    SetDockWidth = lngWidth
End Function


' Purpose: True only when the user has switched Run Data Table's save first on. Never raises: not set is No.
Public Function SaveBeforeRunOn() As Boolean
    On Error Resume Next                          ' narrow: a missing registry key is simply "not set"
    SaveBeforeRunOn = (StrComp(GetSetting(m_REG_APP, m_REG_SECTION, m_REG_SAVE_KEY, m_NO), m_YES, vbTextCompare) = 0)
    On Error GoTo 0
End Function


'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Toggle Save Before Run
' Description:            Switches Run Data Table's save of the _Solve copy on or off
' Macro Expression:       modSetupSettings.ToggleSaveBeforeRun()
' Generated:              2026-10-30 (Jaq)
'----------------------------------------------------------------------------------------------------
' Purpose: Run Data Table can save a _Solve copy before it runs (GitHub #22). That can be slow on a heavy workbook
'          or a slow OneDrive, so it is off until the user switches it on. The status bar says which it now is.
Public Sub ToggleSaveBeforeRun()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "ToggleSaveBeforeRun"

    Dim strStatus   As String

    On Error GoTo ErrHandler

    If SaveBeforeRunOn() Then
        SaveSetting m_REG_APP, m_REG_SECTION, m_REG_SAVE_KEY, m_NO
        strStatus = "Toggle Save Before Run: OFF. Run Data Table no longer saves the _Solve copy first."
    Else
        SaveSetting m_REG_APP, m_REG_SECTION, m_REG_SAVE_KEY, m_YES
        strStatus = "Toggle Save Before Run: ON. Run Data Table saves the _Solve copy first."
    End If

Cleanup:
    Application.StatusBar = Left$(strStatus, m_MAX_STATUS)
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError PROC_NAME, Err.Number, Err.Description
    strStatus = "TOGGLE SAVE BEFORE RUN FAILED: " & Err.Description & " (see " & LogLocation() & ")."
    Resume Cleanup
End Sub


' Purpose: True only when the user has switched Save Answer To Bonus 1-5 to values (GitHub #34). Never raises: not
'          set is No, the link.
Public Function BonusAsValueOn() As Boolean
    On Error Resume Next                          ' narrow: a missing registry key is simply "not set"
    BonusAsValueOn = (StrComp(GetSetting(m_REG_APP, m_REG_SECTION, m_REG_BONUS_KEY, m_NO), m_YES, vbTextCompare) = 0)
    On Error GoTo 0
End Function


'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Toggle Bonus As Value
' Description:            Switches Save Answer To Bonus 1-5 between a link to the answer cell and its value
' Macro Expression:       modSetupSettings.ToggleBonusAsValue()
' Generated:              2026-12-13 (GitHub #34)
'----------------------------------------------------------------------------------------------------
' Purpose: Save Answer To Bonus 1-5 (B1-B5) links the bonus answer cell to the active cell. A link changes or breaks when
'          the working changes or the cell is deleted (Chien Chi-He, GitHub #34), so this switches them to write the
'          value instead. Off (link) until the user switches it on. The status bar says which it now is.
Public Sub ToggleBonusAsValue()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "ToggleBonusAsValue"

    Dim strStatus   As String

    On Error GoTo ErrHandler

    If BonusAsValueOn() Then
        SaveSetting m_REG_APP, m_REG_SECTION, m_REG_BONUS_KEY, m_NO
        strStatus = "Toggle Bonus As Value: OFF. Save Answer To Bonus 1-5 links the bonus to the answer cell."
    Else
        SaveSetting m_REG_APP, m_REG_SECTION, m_REG_BONUS_KEY, m_YES
        strStatus = "Toggle Bonus As Value: ON. Save Answer To Bonus 1-5 writes the answer's value, not a link."
    End If

Cleanup:
    Application.StatusBar = Left$(strStatus, m_MAX_STATUS)
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError PROC_NAME, Err.Number, Err.Description
    strStatus = "TOGGLE BONUS AS VALUE FAILED: " & Err.Description & " (see " & LogLocation() & ")."
    Resume Cleanup
End Sub


' Purpose: one phrase saying where the _Solve copy currently goes.
Private Function SolveFolderStatus() As String
    If Len(SolveFolder()) = 0 Then
        SolveFolderStatus = "The _Solve copy goes next to the case."
    Else
        SolveFolderStatus = "Solve folder is still " & SolveFolder() & "."
    End If
End Function


'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Setup Case Settings
' Description:            Shows CompBot's Setup Settings sheet: choose what Full Setup Case does
' Macro Expression:       modSetupSettings.ShowSetupSettings()
'----------------------------------------------------------------------------------------------------
' Purpose: reload the sheet from the store and put the user on it. Activate is deliberate here -
'          showing the sheet is the whole point. A hidden CompBot window is made visible, and the
'          status bar says how to hide it again.
Public Sub ShowSetupSettings()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "ShowSetupSettings"

    Dim wsSettings  As Worksheet
    Dim rngFirst    As Range
    Dim blnWasHidden As Boolean
    Dim blnWasSaved As Boolean
    Dim strStatus   As String

    On Error GoTo ErrHandler

    Set wsSettings = SettingsSheet()
    If wsSettings Is Nothing Then
        strStatus = "Setup Case Settings: this CompBot has no Setup Settings sheet. Update CompBot."
        GoTo Cleanup
    End If

    RefreshSetupSettings
    ' Showing a hidden window marks the workbook changed; CompBot must not ask to be saved over it.
    blnWasSaved = ThisWorkbook.Saved
    blnWasHidden = Not ThisWorkbook.Windows(1).Visible
    If blnWasHidden Then ThisWorkbook.Windows(1).Visible = True
    If blnWasSaved Then ThisWorkbook.Saved = True
    ThisWorkbook.Activate
    wsSettings.Activate
    Set rngFirst = ChoiceCell(CStr(SettingKeys()(0)))
    If Not rngFirst Is Nothing Then rngFirst.Select

    If ThisWorkbook.ReadOnly Then
        strStatus = "Setup Case Settings: CompBot is read-only, so a change lasts this session only; open " & _
                    "CompBot for editing to keep it."
    Else
        strStatus = "Setup Case Settings: tick a box or pick a winner and it is saved in this CompBot at once."
    End If
    If blnWasHidden Then strStatus = strStatus & " CompBot was hidden: View > Hide puts it back."

Cleanup:
    Application.StatusBar = Left$(strStatus, m_MAX_STATUS)
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError PROC_NAME, Err.Number, Err.Description
    strStatus = "Setup Case Settings failed: " & Err.Description & " (see " & LogLocation() & ")."
    Resume Cleanup
End Sub


' Purpose: fill the sheet from the store: every choice, and the lambda library set with SLL.
'          Called by SCS, by the sheet's Worksheet_Activate, and by SLL / CLL. Never raises.
Public Sub RefreshSetupSettings()

    Dim wsSettings  As Worksheet
    Dim varKeys     As Variant
    Dim varOut      As Variant
    Dim strLibrary  As String
    Dim strSolve    As String
    Dim lngI        As Long
    Dim rngCell     As Range
    Dim blnEvents   As Boolean
    Dim blnWasSaved As Boolean

    On Error GoTo ErrHandler
    blnEvents = Application.EnableEvents
    ' The sheet is a view of the registry: filling it is not a change to CompBot, so a CompBot that
    ' was saved stays "saved" and never asks (a read-only collection must never be saved).
    blnWasSaved = ThisWorkbook.Saved

    Set wsSettings = SettingsSheet()
    If wsSettings Is Nothing Then GoTo Cleanup

    ' Every value is read before any is written: DisplayValue reads the cells being refreshed.
    varKeys = SettingKeys()
    ReDim varOut(LBound(varKeys) To UBound(varKeys))
    For lngI = LBound(varKeys) To UBound(varKeys)
        varOut(lngI) = DisplayValue(CStr(varKeys(lngI)))
    Next lngI

    strLibrary = modLambdas.CurrentLambdaLibrary()
    strSolve = SolveFolder()

    m_blnLoading = True
    Application.EnableEvents = False
    For lngI = LBound(varKeys) To UBound(varKeys)
        Set rngCell = ChoiceCell(CStr(varKeys(lngI)))
        If Not rngCell Is Nothing Then rngCell.Value2 = varOut(lngI)
    Next lngI
    If Len(strLibrary) = 0 Then
        WriteNamedCell m_LIBRARY_FILE, "none set"
        WriteNamedCell m_LIBRARY_PATH, "Run Set Lambda Library (SLL) to choose one"
    Else
        WriteNamedCell m_LIBRARY_FILE, Mid$(strLibrary, InStrRev(strLibrary, "\") + 1)
        WriteNamedCell m_LIBRARY_PATH, strLibrary
    End If
    If Len(strSolve) = 0 Then
        WriteNamedCell m_SOLVE_FOLDER, "none set"
        WriteNamedCell m_SOLVE_PATH, "Run Set Solve Folder (SSF) to choose one"
    Else
        WriteNamedCell m_SOLVE_FOLDER, Mid$(strSolve, InStrRev(strSolve, "\") + 1)
        WriteNamedCell m_SOLVE_PATH, strSolve
    End If

Cleanup:
    On Error Resume Next
    Application.EnableEvents = blnEvents
    If blnWasSaved Then ThisWorkbook.Saved = True
    m_blnLoading = False
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "RefreshSetupSettings", Err.Number, Err.Description
    Resume Cleanup
End Sub


' Purpose: the sheet's Worksheet_Change handler. Saves each changed choice to the store; a value
'          that is not one of the choices is put back to what is saved, and the status bar says so.
Public Sub SetupSettingsChanged(ByVal rngTarget As Range)

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "SetupSettingsChanged"

    Dim rngCell     As Range
    Dim varKeys     As Variant
    Dim varKey      As Variant
    Dim strKey      As String
    Dim strValue    As String
    Dim strStatus   As String
    Dim blnHit      As Boolean
    Dim blnSave     As Boolean

    On Error GoTo ErrHandler
    If m_blnLoading Then Exit Sub

    ' Each choice is checked by its own name, so the cells can sit anywhere on the sheet.
    varKeys = SettingKeys()
    For Each varKey In varKeys
        strKey = CStr(varKey)
        Set rngCell = ChoiceCell(strKey)
        If Not rngCell Is Nothing Then
            If rngCell.Worksheet Is rngTarget.Worksheet Then
                If Not Application.Intersect(rngTarget, rngCell) Is Nothing Then
                    blnHit = True
                    strValue = CellChoice(strKey, rngCell.Value2)
                    If Len(strValue) = 0 Then
                        strStatus = strStatus & " not a choice for " & rngCell.Offset(0, -1).Value2 & ", set to the default."
                    Else
                        strStatus = strStatus & " " & rngCell.Offset(0, -1).Value2 & ": " & strValue & "."
                    End If
                End If
            End If
        End If
    Next varKey
    If Not blnHit Then Exit Sub

    ' The sheet IS the store, so keeping a choice means saving CompBot.
    If ThisWorkbook.ReadOnly Then
        strStatus = "Setup Case Settings, THIS SESSION ONLY (CompBot is read-only; open it for editing and " & _
                    "change it there to keep it):" & strStatus
    Else
        blnSave = True
        strStatus = "Setup Case Settings, saved in this CompBot:" & strStatus
    End If

Cleanup:
    ' Show every choice in its canonical form; a value that is not a choice becomes the default.
    ' Runs on the error path too, so a bad value never stays on the sheet.
    RefreshSetupSettings
    If blnSave Then
        On Error Resume Next                      ' narrow: a failed save is reported, never raised
        ThisWorkbook.Save
        If Err.Number <> 0 Then strStatus = "Setup Case Settings: NOT saved (" & Err.Description & ")."
        On Error GoTo 0
    ElseIf ThisWorkbook.ReadOnly Then
        ThisWorkbook.Saved = True                 ' a read-only collection must never ask to be saved
    End If
    Application.StatusBar = Left$(strStatus, m_MAX_STATUS)
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError PROC_NAME, Err.Number, Err.Description
    strStatus = "Setup Case Settings: not saved, " & Err.Description & " (see " & LogLocation() & ")."
    Resume Cleanup
End Sub


' Purpose: the stored value, as the sheet shows it: TRUE/FALSE for a step (the cells are in-cell
'          checkboxes; an older Excel shows the words), the winner's name for the winner.
Private Function DisplayValue(ByVal strKey As String) As Variant
    If strKey = m_WINNER_KEY Then
        If CompBotLambdasWin() Then DisplayValue = m_WINNER_COMPBOT Else DisplayValue = m_WINNER_LIBRARY
    ElseIf strKey = m_MANUAL_KEY Then
        DisplayValue = ManualCalcOn()
    Else
        DisplayValue = SetupStepOn(strKey)
    End If
End Function


' Purpose: a typed value in its stored spelling, or "" if it is not a choice for this setting.
'          Accepts y/n and TRUE/FALSE for the steps, and "library" / "yours" for the winner.
Private Function CanonicalValue(ByVal strKey As String, ByVal strTyped As String) As String

    Dim strLow As String

    strLow = LCase$(strTyped)
    If strKey = m_WINNER_KEY Then
        If strLow = "compbot" Then
            CanonicalValue = m_WINNER_COMPBOT
        ElseIf strLow = "your library" Or strLow = "library" Or strLow = "yours" Then
            CanonicalValue = m_WINNER_LIBRARY
        End If
    Else
        Select Case strLow
            Case "yes", "y", "true":    CanonicalValue = m_YES
            Case "no", "n", "false":    CanonicalValue = m_NO
        End Select
    End If
End Function


' Purpose: one setting in its stored spelling (Yes/No, CompBot/Your library), read from this copy
'          of CompBot's Setup Settings sheet; "" when the sheet or a valid value is missing, so the
'          default applies. Never raises.
Private Function ReadSetting(ByVal strKey As String) As String

    Dim rngCell     As Range

    On Error GoTo ErrHandler

    Set rngCell = ChoiceCell(strKey)
    If rngCell Is Nothing Then GoTo Cleanup
    ReadSetting = CellChoice(strKey, rngCell.Value2)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ReadSetting = vbNullString
    Resume Cleanup
End Function


' Purpose: a choice cell's value in its stored spelling, or "" if it is not a choice. A checkbox
'          holds a real Boolean, handled directly: CStr(True) is locale-dependent.
Private Function CellChoice(ByVal strKey As String, ByVal varCell As Variant) As String
    If IsError(varCell) Then Exit Function
    If VarType(varCell) = vbBoolean And strKey <> m_WINNER_KEY Then
        If varCell Then CellChoice = m_YES Else CellChoice = m_NO
    Else
        CellChoice = CanonicalValue(strKey, Trim$(CStr(varCell)))
    End If
End Function


' Purpose: the cell named m_NAME_PREFIX & strKey in this CompBot, or Nothing when the name is missing or
'          does not point at a cell (an older CompBot, a deleted name). Never raises.
Private Function ChoiceCell(ByVal strKey As String) As Range

    Dim nmItem As Name

    ' Probe: the name may simply not exist.
    On Error Resume Next
    Set nmItem = ThisWorkbook.Names(m_NAME_PREFIX & strKey)
    If Not nmItem Is Nothing Then Set ChoiceCell = nmItem.RefersToRange
    On Error GoTo 0
End Function


' Purpose: write a value to the cell named m_NAME_PREFIX & strKey; a missing name is skipped.
Private Sub WriteNamedCell(ByVal strKey As String, ByVal varValue As Variant)

    Dim rngCell As Range

    Set rngCell = ChoiceCell(strKey)
    If Not rngCell Is Nothing Then rngCell.Value2 = varValue
End Sub


' Purpose: CompBot's Setup Settings sheet, found by CodeName (the tab name can be edited), or Nothing.
Private Function SettingsSheet() As Worksheet

    Dim wsItem As Worksheet

    For Each wsItem In ThisWorkbook.Worksheets
        If StrComp(wsItem.CodeName, m_SHEET_CODENAME, vbTextCompare) = 0 Then
            Set SettingsSheet = wsItem
            Exit Function
        End If
    Next wsItem
End Function















