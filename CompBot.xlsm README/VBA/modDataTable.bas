Attribute VB_Name = "modDataTable"
Option Explicit

' High-resolution counter, for timing single recalculations (Run Data Table's recalc-scope check).
#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

' --- MODULE CONSTANTS ---
Private Const m_DEBUG_MODE          As Boolean = False
Private Const m_MAX_STATUS          As Long = 250   ' Application.StatusBar rejects long strings
Private Const m_BODY_OFFSET_ROWS    As Long = 4     ' first game row, below the input cell
Private Const m_FORMULA_OFFSET_ROWS As Long = 3     ' the "ANSWER" formula cell, below the input cell
Private Const m_MAX_MERGE_TRIES     As Long = 20    ' Create Data Table: times to move past a merged cell (#27)
Private Const m_PROGRESS_SECS       As Double = 0.5 ' Run Data Table: status bar progress at most this often (#22)
Private Const m_SCOPE_FULL          As Long = 0     ' Run Data Table recalc scopes
Private Const m_SCOPE_SHEET         As Long = 1
Private Const m_LABEL_PREFIX        As String = "RDT_Label_"   ' hidden names remembering Example# labels
Private Const m_SCAN_CELL_LIMIT     As Double = 1000000#   ' recalc check: most cells read from one block
Private Const m_KEY_INDIRECT        As String = "*INDIRECT" ' recalc check: marker key (* is never in a sheet name)
' Functions that force wider recalculation. Matched against formula text, so each ends in "(".
Private Const m_VOLATILE_LIST     As String = "INDIRECT(|OFFSET(|TODAY(|NOW(|RAND(|RANDBETWEEN(|RANDARRAY(|CELL(|INFO("
' Side columns (Link Side Cell): a second per-game output beside the answer column, for bonuses.
' The ANSWER cell's fill, RGB(1, 254, 1): looks like bright green but is no swatch anyone picks by hand, so it
' marks a Create Data Table block (GitHub #38). modCaseSetup writes it.
Public Const g_ANSWER_GREEN         As Long = 130561
Private Const m_SIDE_PREFIX       As String = "SIDE "          ' label in the Check row: "SIDE 1", "SIDE 2", ...
Private Const m_MAX_SIDES         As Long = 5
Private Const m_NOTE_PREFIX       As String = "No room for SIDE "   ' Link Side Cell's refusal note
Private Const m_SIDE_FILL         As Long = 15652797            ' RGB(189, 215, 238): light blue, never ANSWER's green
Private Const m_NOTE_COLOUR       As Long = 1667760             ' RGB(176, 114, 25): burnt orange B07219
' The clear value an input is parked on: the recalc-scope probes, and the settled check (#20).
Private Const m_CLEAR_VALUE       As Double = -987654321#
' TEST ONLY (#20): True makes CalculateToDone report "not finished" every time, as on the reporter's machine.
' Always False in a release.
Private Const m_SIM_NEVER_DONE    As Boolean = False

' Run Data Table, per run (#20): once Excel has failed to report a calculation finished, every later game goes
' straight to the settled check instead of waiting through CalculateToDone's passes again.
Private m_blnNeverDone   As Boolean
Private m_strNeverState  As String     ' Excel's calculation state when that first happened

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Run Data Table
' Description:            Fills a Create Data Table block with static results, recalculating only when run
' Macro Expression:       modDataTable.RunDataTable()
' Generated:              2026-09-14
'----------------------------------------------------------------------------------------------------
' Purpose: Replacement for Excel's What-If data table, which recalculates unpredictably. Works on the
'          block Create Data Table builds:
'              input cell      "Example#" - the XLOOKUP input row beside it reads the game from it
'              formula cell    3 rows below, 1 column right - point it at the calc output
'              game numbers    from 4 rows below the input cell, down
'              results         the column to the right of the game numbers (answer cells link here)
'          For each game it writes the game number into the input cell, recalculates, and reads the
'          formula cell. Results are written as STATIC values in one hit, any What-If TABLE() formulas
'          are replaced, and the input cell is restored so the example check value stays visible.
'          A game that could not be calculated is written as #N/A, never left blank (a blank would
'          show as 0 in the linked answer cell and look like a real answer).
'          SIDE columns (Link Side Cell, 2026-09-24): the block's output row is ANSWER plus any SIDE
'          heads to its right. Each game is recalculated ONCE and the whole output row read together,
'          so every column comes from the same pass (Jaq: "calculate for each row and then both values
'          can be loaded in, row by row"). Every run refills every column whose head is a live formula;
'          a column whose head is not a formula is left untouched and named on the StatusBar, so a
'          constant is never written down every game.
Public Sub RunDataTable()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "RunDataTable"
    Const COPIED_NOTE As String = ", answers copied"

    Dim wsCalc As Worksheet
    Dim rngInput As Range
    Dim rngFormula As Range          ' the output row: ANSWER, then any SIDE heads
    Dim rngGames As Range
    Dim rngResults As Range          ' every result column, answer column first
    Dim varGames As Variant
    Dim varOut() As Variant
    Dim varRow As Variant
    Dim varOriginal As Variant
    Dim blnLive() As Boolean         ' per output column: its head is a formula, so it is filled
    Dim blnClearedCol() As Boolean   ' per output column: What-If TABLE() formulas were cleared
    Dim lngErrors() As Long
    Dim lngFirstError() As Long
    Dim lngSides As Long
    Dim lngCols As Long
    Dim lngLive As Long
    Dim lngJ As Long
    Dim lngGames As Long
    Dim lngI As Long
    Dim lngInterruptKey As Long
    Dim blnDone As Boolean
    Dim blnWriting As Boolean        ' the per-column write has started (Cleanup finishes it)
    Dim strSkipped As String
    Dim strFilled As String
    Dim dblStart As Double
    Dim dblSecs As Double
    Dim blnInit As Boolean
    Dim blnEvents As Boolean
    Dim blnKeysSet As Boolean
    Dim blnRestore As Boolean
    Dim blnCleared As Boolean
    Dim blnWritten As Boolean
    Dim blnSheetOnly As Boolean
    Dim blnTouched As Boolean
    Dim lngRechecked As Long         ' games whose sheet-only result was an error, redone in full
    Dim dblCheckStart As Double
    Dim dblCheckSecs As Double
    Dim strScope As String
    Dim strSlow As String
    Dim strMsg As String
    Dim strErr As String
    Dim varPrev As Variant           ' the previous game's output row, as read (#17)
    Dim varFirst As Variant          ' the first game's output row, for the every-game-the-same warning
    Dim blnDirty As Boolean          ' stale cells found: mark the sheet's formulas dirty before every recalc
    Dim blnRestart As Boolean
    Dim blnAllSame As Boolean
    Dim strStale As String           ' where stale cells were found, for the StatusBar
    Dim blnSettledGame As Boolean    ' this game was kept on the settled check (#20)
    Dim lngSettled As Long           ' games kept on the settled check: Excel never said the calculation finished
    Dim lngUnsettled As Long         ' games the settled check refused (written #N/A)
    Dim strUserMode As String        ' the user's calculation mode, for the CALC NEVER DONE note
    Dim strSaveNote As String        ' whether the _Solve copy was saved before the run (#22)
    Dim strCalcNote As String        ' the "calculation is off" note, shown while the run lasts
    Dim dblShown As Double           ' Timer when the progress was last shown (#22)
    Dim blnCopy As Boolean           ' a clean run: copy the answers at the very end (#35)
    Dim strCopyNote As String
    Dim rngCopy As Range             ' what is copied: as Save Answers To Left would (#35)

    On Error GoTo ErrHandler

    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = "Run Data Table: select a cell on a worksheet first."
        GoTo Cleanup
    End If
    Set wsCalc = ActiveSheet

    Set rngInput = FindInputCell(wsCalc, ActiveCell, "Run Data Table", strMsg)
    If rngInput Is Nothing Then GoTo Cleanup

    ' The output row: ANSWER plus the SIDE heads. Only columns whose head is a formula are filled.
    lngSides = SideColumnCount(rngInput)
    lngCols = 1 + lngSides
    Set rngFormula = rngInput.Offset(m_FORMULA_OFFSET_ROWS, 1).Resize(1, lngCols)
    ReDim blnLive(1 To lngCols)
    ReDim blnClearedCol(1 To lngCols)
    ReDim lngErrors(1 To lngCols)
    ReDim lngFirstError(1 To lngCols)
    For lngJ = 1 To lngCols
        blnLive(lngJ) = rngFormula.Cells(1, lngJ).HasFormula
        If blnLive(lngJ) Then
            lngLive = lngLive + 1
            strFilled = strFilled & IIf(Len(strFilled) > 0, ", ", "") & OutputTitle(lngJ)
        Else
            strSkipped = strSkipped & IIf(Len(strSkipped) > 0, ", ", "") & OutputTitle(lngJ)
        End If
    Next lngJ
    If lngLive = 0 Then
        strMsg = "Run Data Table: point " & rngFormula.Cells(1, 1).Address(False, False) & " (ANSWER) at your example's output first."
        GoTo Cleanup
    End If

    lngGames = CountGames(rngInput.Offset(m_BODY_OFFSET_ROWS, 0))
    If lngGames = 0 Then
        strMsg = "Run Data Table: no game numbers below " & rngInput.Address(False, False) & "."
        GoTo Cleanup
    End If

    Set rngGames = rngInput.Offset(m_BODY_OFFSET_ROWS, 0).Resize(lngGames, 1)
    Set rngResults = rngGames.Offset(0, 1).Resize(lngGames, lngCols)

    ' Refuse up front rather than after a full run.
    If wsCalc.ProtectContents Then
        strMsg = "Run Data Table: " & wsCalc.Name & " is protected - unprotect it first."
        GoTo Cleanup
    End If
    For lngJ = 1 To lngCols
        If blnLive(lngJ) Then
            If IsNull(rngResults.Columns(lngJ).MergeCells) Then
                strMsg = "Run Data Table: the " & OutputTitle(lngJ) & " results column has merged cells."
                GoTo Cleanup
            ElseIf rngResults.Columns(lngJ).MergeCells Then
                strMsg = "Run Data Table: the " & OutputTitle(lngJ) & " results column has merged cells."
                GoTo Cleanup
            End If
            ' A What-If table over SIDE columns (Convert to What-If Data Table builds one) is cleared whole below,
            ' which is only safe when RDT refills every column. With a column it does not fill, refuse.
            If lngSides > 0 And lngLive < lngCols Then
                If HasTableFormulas(rngResults.Columns(lngJ)) Then
                    strMsg = "Run Data Table: the What-If data table covers " & strSkipped & _
                             ", which RDT does not fill - run HDT on it first."
                    GoTo Cleanup
                End If
            End If
            ' A What-If table longer than the counted games cannot be partly cleared.
            If HasTableFormulas(rngResults.Columns(lngJ).Offset(lngGames, 0).Resize(1, 1)) Then
                strMsg = "Run Data Table: game numbers stop at row " & rngGames.Row + lngGames - 1 & _
                         " but the data table carries on - check " & _
                         rngResults.Columns(lngJ).Offset(lngGames, 0).Resize(1, 1).Address(False, False) & "."
                GoTo Cleanup
            End If
        End If
    Next lngJ

    ' GitHub #22 (Danny Whittaker; Jaq, 2026-10-29): a _Solve copy made by Full Setup Case is saved before the run,
    ' so a crash or a lock-up part-way loses nothing. Any other workbook is never saved by Run Data Table.
    strSaveNote = SaveSolveCopyFirst(wsCalc.Parent)

    ' One read for all game numbers. A single cell comes back as a scalar, not an array.
    If lngGames = 1 Then
        ReDim varGames(1 To 1, 1 To 1)
        varGames(1, 1) = rngGames.Value2
    Else
        varGames = rngGames.Value2
    End If

    ' Every result starts as #N/A, so a game that never completes is visibly wrong.
    ReDim varOut(1 To lngGames, 1 To lngCols)
    For lngI = 1 To lngGames
        For lngJ = 1 To lngCols
            varOut(lngI, lngJ) = CVErr(xlErrNA)
        Next lngJ
    Next lngI
    lngI = 0

    strUserMode = CalcModeText()      ' the user's own mode, before VBAInit changes it
    strCalcNote = CalcOffNote()
    If Len(strCalcNote) > 0 Then Application.StatusBar = "Run Data Table:" & strCalcNote
    VBAInit
    blnInit = True
    blnEvents = Application.EnableEvents
    Application.EnableEvents = False
    ' Esc / Ctrl+Break raise error 18 into the handler (no dialog, cleanup still runs), and a key
    ' press cannot silently interrupt a recalculation mid-game.
    lngInterruptKey = Application.CalculationInterruptKey
    Application.CalculationInterruptKey = xlNoKey
    Application.EnableCancelKey = xlErrorHandler
    blnKeysSet = True

    ' What-If TABLE() formulas recalculate on every pass and slow the loop badly - remove them
    ' first. The results range is the whole table body, so Excel allows the clear. With SIDE columns
    ' the table spans them all and Excel refuses a one-column clear, so the body goes in one hit
    ' (every column is refilled: the refusal above made sure of that).
    For lngJ = 1 To lngCols
        If blnLive(lngJ) Then
            If HasTableFormulas(rngResults.Columns(lngJ)) Then
                If lngSides > 0 Then
                    rngResults.ClearContents
                    For lngI = 1 To lngCols
                        blnClearedCol(lngI) = True
                    Next lngI
                    lngI = 0
                    blnCleared = True
                    Exit For
                End If
                rngResults.Columns(lngJ).ClearContents
                blnClearedCol(lngJ) = True
                blnCleared = True
            End If
        End If
    Next lngJ

    ' Restore to the example label, even if a game was loaded with Load Game Into Calculation.
    ' A formula in the input cell is kept as a formula.
    If rngInput.HasFormula Then
        varOriginal = rngInput.Formula
    Else
        varOriginal = ExampleLabel(rngInput)
        If Len(varOriginal) = 0 Then varOriginal = rngInput.Formula
    End If
    blnRestore = True

    ' Recalc scope: the sheet only is ~5x faster than Application.Calculate (benchmarked on Bushland
    ' Level 6, 2026-09-14) but is only correct when the whole solve chain sits on this sheet.
    ' ChooseRecalcScope proves it (structural scan + sentinel probes) or picks the full recalc.
    ' Timed separately, so the games figure is comparable between the two scopes.
    blnTouched = True     ' from here the input cell and other sheets hold probe states
    m_blnNeverDone = False
    m_strNeverState = vbNullString
    dblCheckStart = Timer
    blnSheetOnly = (ChooseRecalcScope(wsCalc, rngInput, rngFormula, varGames, strScope) = m_SCOPE_SHEET)
    ' Stale cells (#17): a formula fed by INDIRECT inside a named LAMBDA can stay on an old value through any
    ' number of recalculations while Excel reports the calculation done. Only marking it dirty brings it back.
    blnDirty = StaleOnRecalc(wsCalc, rngInput, rngFormula, varGames, blnLive, blnSheetOnly, strStale)
    dblCheckSecs = Timer - dblCheckStart
    If dblCheckSecs < 0 Then dblCheckSecs = dblCheckSecs + 86400#

    dblStart = Timer
    blnAllSame = True
    lngI = 1
    Do While lngI <= lngGames
        ' Progress (GitHub #22): a long run must not look like a hang. At most every m_PROGRESS_SECS.
        If Timer - dblShown >= m_PROGRESS_SECS Or Timer < dblShown Then
            Application.StatusBar = "Run Data Table: game " & lngI & " of " & lngGames & " (Esc stops)." & strCalcNote
            dblShown = Timer
        End If
        rngInput.Value2 = varGames(lngI, 1)
        blnSettledGame = False
        blnDone = RecalcGame(wsCalc, rngInput, rngFormula, blnLive, blnSheetOnly, blnDirty, lngRechecked, blnSettledGame)
        ' One read of the whole output row: every column from the same recalculation.
        varRow = rngFormula.Value2

        ' The same answer as the game before is the sign of a stale cell the check above missed. Recalculate
        ' with the sheet marked dirty; if the answer moves, earlier games may be stale too, so start again
        ' from the first game with every recalc marked dirty. Happens at most once per run.
        blnRestart = False
        If blnDone And lngI > 1 And Not blnDirty Then
            If SameValues(varRow, varPrev) Then
                blnSettledGame = False
                blnDone = RecalcGame(wsCalc, rngInput, rngFormula, blnLive, blnSheetOnly, True, lngRechecked, blnSettledGame)
                If Not SameValues(rngFormula.Value2, varRow) Then
                    blnDirty = True
                    blnRestart = True
                    strStale = "game " & SafeText(varGames(lngI, 1)) & " repeated an old answer"
                End If
                varRow = rngFormula.Value2
            End If
        End If

        If blnRestart Then
            For lngJ = 1 To lngCols
                For lngI = 1 To lngGames
                    varOut(lngI, lngJ) = CVErr(xlErrNA)
                Next lngI
                lngErrors(lngJ) = 0
                lngFirstError(lngJ) = 0
            Next lngJ
            blnAllSame = True
            lngSettled = 0
            lngUnsettled = 0
            lngI = 1
        Else
            If blnDone And blnSettledGame Then lngSettled = lngSettled + 1
            If Not blnDone And m_blnNeverDone Then lngUnsettled = lngUnsettled + 1
            If blnDone Then
                For lngJ = 1 To lngCols
                    If blnLive(lngJ) Then
                        If lngCols = 1 Then
                            varOut(lngI, 1) = AsStored(varRow)
                        Else
                            varOut(lngI, lngJ) = AsStored(varRow(1, lngJ))
                        End If
                    End If
                Next lngJ
                If lngI = 1 Then
                    varFirst = varRow
                ElseIf blnAllSame Then
                    If Not SameValues(varRow, varFirst) Then blnAllSame = False
                End If
            Else
                blnAllSame = False
            End If
            For lngJ = 1 To lngCols
                If blnLive(lngJ) Then
                    If IsError(varOut(lngI, lngJ)) Then
                        lngErrors(lngJ) = lngErrors(lngJ) + 1
                        If lngFirstError(lngJ) = 0 Then lngFirstError(lngJ) = CLng(varGames(lngI, 1))
                    End If
                End If
            Next lngJ
            varPrev = varRow
            lngI = lngI + 1
        End If
    Loop

    rngInput.Formula = varOriginal
    blnRestore = False
    If VarType(rngInput.Value2) = vbString Then ForgetLabel rngInput

    ' Write the results BEFORE the final recalculation, so the linked answer cells pick them up
    ' even when the user's calculation mode is manual. All in one hit when every column is live;
    ' otherwise column by column, so a column that is not filled keeps what it holds.
    If lngLive = lngCols Then
        rngResults.Value2 = varOut
    Else
        blnWriting = True
        For lngJ = 1 To lngCols
            If blnLive(lngJ) Then rngResults.Columns(lngJ).Value2 = OutputColumn(varOut, lngJ)
        Next lngJ
    End If
    blnWritten = True
    If blnDirty Then wsCalc.UsedRange.Dirty
    Application.Calculate

    dblSecs = Timer - dblStart
    If dblSecs < 0 Then dblSecs = dblSecs + 86400#     ' Timer wraps at midnight

    ' GitHub #35 (Guy Diamant): a clean run puts the answers on the clipboard, ready to paste into the competition
    ' platform, exactly as Save Answers To Left / Save From Example hand them over: the level's answer cells, formats and
    ' all, or the formula cell below them when the case has one (Jaq, 13 Dec). Clean = every game gave an ANSWER (no #N/A,
    ' nothing unsettled); a run where every game gave the same answer still copies, with its warning (Jaq: a last-second
    ' guess can be the same for every game). The copy is the last thing Cleanup does: putting calculation and events back
    ' can end Excel's copy.
    If blnLive(1) Then
        If lngErrors(1) = 0 And lngUnsettled = 0 Then
            Set rngCopy = AnswerCopyRange(wsCalc, rngInput, rngResults)
            blnCopy = True
            strCopyNote = COPIED_NOTE
        Else
            strCopyNote = ", answers NOT copied (" & lngErrors(1) & " game(s) without an answer)"
        End If
    End If
    strMsg = "Run Data Table (" & wsCalc.Name & "): " & lngGames & " games in " & Format$(dblSecs, "0.00") & "s"
    If lngSides > 0 Then strMsg = strMsg & " (" & strFilled & ")"
    strMsg = strMsg & strCopyNote
    strMsg = strMsg & " - last run " & Format$(Now, "hh:nn:ss") & "." & ExampleCheckText(rngInput)
    If lngSides = 0 Then
        If lngErrors(1) > 0 Then
            strMsg = strMsg & " " & lngErrors(1) & " game(s) returned errors (first: game " & lngFirstError(1) & ")."
        End If
    Else
        For lngJ = 1 To lngCols
            If blnLive(lngJ) And lngErrors(lngJ) > 0 Then
                strMsg = strMsg & " " & OutputTitle(lngJ) & ": " & lngErrors(lngJ) & " error(s) (first: game " & _
                         lngFirstError(lngJ) & ")."
            End If
        Next lngJ
    End If
    If Len(strSkipped) > 0 Then
        strMsg = strMsg & " Not filled, not a formula: " & strSkipped & "."
    End If
    If lngRechecked > 0 Then
        strMsg = strMsg & " " & lngRechecked & " game(s) rechecked with a full recalc."
    End If
    ' Every game giving one answer almost always means the working did not recalculate (#17).
    If blnAllSame And lngGames >= 3 Then
        strMsg = strMsg & " WARNING: EVERY GAME GAVE THE SAME ANSWER - check the working changes when a game is loaded (LDT)."
    End If
    If blnDirty Then strScope = strScope & ", sheet marked dirty every game (" & strStale & ")"
    strSlow = SlowdownsIn(wsCalc.Parent)
    If Len(strSlow) > 0 Then
        strMsg = strMsg & " WARNING slow: " & strSlow
        If Right$(strMsg, 1) <> "." Then strMsg = strMsg & "."
    End If
    ' #20: Excel never said the calculation finished; these games were kept because their output settled. After the
    ' warnings, so it never pushes them off the StatusBar.
    ' Everything a screenshot needs to diagnose it: Excel's state when it first failed, the calculation mode,
    ' the build, and how many games the settled check kept or refused (refused = #N/A).
    If m_blnNeverDone Then
        strMsg = strMsg & " CALC NEVER DONE (" & m_strNeverState & ", " & strUserMode & ", build " & _
                 Application.Build & "): " & lngSettled & " kept settled, " & lngUnsettled & " unsettled = #N/A."
    End If
    If Len(strSaveNote) > 0 Then strMsg = strMsg & " " & strSaveNote
    ' Scope last, so it is what gets cut if the StatusBar text is too long - never the warnings.
    strMsg = strMsg & " Recalc: " & strScope & " (check " & Format$(dblCheckSecs, "0.00") & "s)."

Cleanup:
    On Error Resume Next
    If blnRestore Then rngInput.Formula = varOriginal
    ' Put back what a failure left half-done: cleared What-If columns, and, if Esc or an error hit
    ' part-way through the per-column write, every live column - so no column is left from an older run
    ' beside newer ones.
    If (blnCleared Or blnWriting) And Not blnWritten Then
        For lngJ = 1 To lngCols
            If blnClearedCol(lngJ) Or (blnWriting And blnLive(lngJ)) Then
                rngResults.Columns(lngJ).Value2 = OutputColumn(varOut, lngJ)
            End If
        Next lngJ
    End If
    ' Esc or a failure after the check started: other sheets may still be calculated on the probe
    ' sentinel. Recalculate before the keys are handed back, so it cannot be interrupted.
    If blnTouched And Not blnWritten Then Application.Calculate
    If blnKeysSet Then
        Application.CalculationInterruptKey = lngInterruptKey
        Application.EnableCancelKey = xlInterrupt
    End If
    If blnInit Then
        Application.EnableEvents = blnEvents
        VBAFin
    End If
    ' #35: last, so nothing after it can end the copy. Only after a clean run that reached its end (Esc or an error
    ' leaves strErr set). Range.Copy hands over each answer as shown, so a text answer pastes as text.
    If blnCopy And Len(strErr) = 0 Then
        Err.Clear
        rngCopy.Copy
        If Err.Number <> 0 Then
            strMsg = Replace(strMsg, COPIED_NOTE, ", answers NOT copied (the copy failed: " & Err.Description & ")")
            Err.Clear
        End If
    End If
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$("Run Data Table failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If lngI > 0 And lngI <= lngGames Then strErr = strErr & " (game " & lngI & " of " & lngGames & ")"
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub

' Purpose: What a clean Run Data Table copies (GitHub #35): what Save Answers To Left (and so Save From Example) copies.
'          The level's answer cells: its game rows (LevelGameRows) in its Answer column (AnswerColumn on HeaderRowFor),
'          on the block's sheet, used only when they are one unbroken run, all formulas (linked to the results) and not
'          the block itself. Then, as Save Answers To Left: the formula cell one row below them when there is one (a
'          case's combined answer), else the answer cells. The level is the one holding the block's input cell (on an
'          L## sheet, the sheet's), never the active cell, which may be the Example# label. Anything else, or a failure:
'          the block's ANSWER results column, as before. Never raises.
Private Function AnswerCopyRange(ByVal wsCalc As Worksheet, ByVal rngInput As Range, ByVal rngResults As Range) As Range

    Dim colMarks  As Collection
    Dim colGames  As Collection
    Dim rngAns    As Range
    Dim rngCell   As Range
    Dim rngBelow  As Range
    Dim lngTop    As Long
    Dim lngBottom As Long
    Dim lngExRow  As Long
    Dim lngACol   As Long
    Dim lngFirst  As Long
    Dim lngLast   As Long
    Dim lngI      As Long

    On Error GoTo ErrHandler

    Set AnswerCopyRange = rngResults.Columns(1)

    lngBottom = wsCalc.Cells(wsCalc.Rows.Count, 2).End(xlUp).Row
    If IsLevelSheetName(wsCalc.Name) Then
        lngTop = 1
    Else
        Set colMarks = LevelMarkerRows(wsCalc)
        If colMarks Is Nothing Then GoTo Cleanup
        For lngI = 1 To colMarks.Count
            If colMarks(lngI) <= rngInput.Row Then
                lngTop = colMarks(lngI)
                If lngI < colMarks.Count Then lngBottom = colMarks(lngI + 1) - 1 Else lngBottom = wsCalc.Cells(wsCalc.Rows.Count, 2).End(xlUp).Row
            End If
        Next lngI
        If lngTop = 0 Then GoTo Cleanup
    End If

    lngExRow = FindExampleRow(wsCalc, lngTop, lngBottom)
    If lngExRow = 0 Then GoTo Cleanup
    lngACol = AnswerColumn(wsCalc, HeaderRowFor(wsCalc, lngExRow))
    If lngACol = 0 Then GoTo Cleanup
    Set colGames = LevelGameRows(wsCalc, 2, lngExRow, lngBottom)
    If colGames Is Nothing Then GoTo Cleanup
    If colGames.Count = 0 Then GoTo Cleanup
    lngFirst = colGames(1)
    lngLast = colGames(colGames.Count)
    If lngLast - lngFirst + 1 <> colGames.Count Then GoTo Cleanup

    Set rngAns = wsCalc.Range(wsCalc.Cells(lngFirst, lngACol), wsCalc.Cells(lngLast, lngACol))
    If Not Application.Intersect(rngAns, rngResults) Is Nothing Then GoTo Cleanup
    For Each rngCell In rngAns.Cells
        If Not rngCell.HasFormula Then GoTo Cleanup
    Next rngCell

    ' Save Answers To Left's rule, as it stands: the cell one row below the answers, if it holds a formula.
    Set rngBelow = rngAns.Cells(1, 1).Offset(rngAns.Rows.Count + 1)
    If Left$(CStr(rngBelow.Formula), 1) = "=" Then
        Set AnswerCopyRange = rngBelow
    Else
        Set AnswerCopyRange = rngAns
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    Set AnswerCopyRange = rngResults.Columns(1)
    Resume Cleanup
End Function

' Purpose: The status bar note for a command that switches calculation off while it runs (Jaq, 2026-10-30): if the
'          run is interrupted, this says how to get calculation back. "" when calculation is not automatic, as the
'          user's own mode is then not being changed. Call it BEFORE VBAInit. Never raises.
Public Function CalcOffNote() As String
    On Error Resume Next                          ' narrow: the mode can be unavailable with no workbook open
    If Application.Calculation = xlCalculationAutomatic Then
        CalcOffNote = " Calculation is off while this runs; if it is interrupted, turn it back on with Toggle " & _
                      "Calculation Mode."
    End If
    On Error GoTo 0
End Function

' Purpose: GitHub #22: save the workbook before Run Data Table runs, when it is a _Solve copy made by Full Setup
'          Case (modCaseSetup.IsSolveCopyName). Returns the status bar note: "Saved first." / "NOT SAVED FIRST: ..."
'          for a _Solve copy, "" for any other workbook (never saved). Alerts are off for the save alone, as Full
'          Setup Case's own save does. Never raises: a failed save is reported, and the run still goes ahead.
Private Function SaveSolveCopyFirst(ByVal wb As Workbook) As String

    Dim blnAlerts As Boolean
    Dim varBeforeSave As Variant
    Dim lngErr As Long
    Dim strErr As String

    On Error GoTo ErrHandler

    blnAlerts = Application.DisplayAlerts
    varBeforeSave = Empty
    If wb Is Nothing Then GoTo Cleanup
    If Not modCaseSetup.IsSolveCopyName(wb.Name) Then GoTo Cleanup
    ' A save can be slow on a heavy workbook or a slow OneDrive, so it is off until asked for (Jaq, 2026-10-30).
    If Not modSetupSettings.SaveBeforeRunOn() Then GoTo Cleanup
    If wb.ReadOnly Or Len(wb.Path) = 0 Then
        SaveSolveCopyFirst = "NOT SAVED FIRST: the _Solve copy is read-only or has no folder."
        GoTo Cleanup
    End If

    Application.DisplayAlerts = False
    ' Under manual calculation "recalculate before save" would recalculate every open workbook first (as Full Setup
    ' Case guards): off for the save alone. Probe: the setting can be unavailable; then it is left alone.
    On Error Resume Next
    varBeforeSave = Application.CalculateBeforeSave
    If Err.Number <> 0 Then varBeforeSave = Empty
    Err.Clear
    If Not IsEmpty(varBeforeSave) Then Application.CalculateBeforeSave = False
    ' Probe: the save alone; a failure is reported, not raised.
    Err.Clear
    wb.Save
    lngErr = Err.Number
    strErr = Err.Description
    On Error GoTo ErrHandler
    Application.DisplayAlerts = blnAlerts
    If lngErr = 0 Then
        SaveSolveCopyFirst = "Saved first."
    Else
        LogError "SaveSolveCopyFirst", lngErr, strErr
        SaveSolveCopyFirst = "NOT SAVED FIRST: " & lngErr & " " & strErr
    End If

Cleanup:
    On Error Resume Next
    Application.DisplayAlerts = blnAlerts
    If Not IsEmpty(varBeforeSave) Then Application.CalculateBeforeSave = varBeforeSave
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "SaveSolveCopyFirst", Err.Number, Err.Description
    SaveSolveCopyFirst = "NOT SAVED FIRST: " & Err.Number & " " & Err.Description
    Resume Cleanup
End Function

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Load Game Into Calculation
' Description:            Loads the selected data table game into the example calculation, or restores the example
' Macro Expression:       modDataTable.LoadGameIntoCalculation()
' Generated:              2026-09-14
'----------------------------------------------------------------------------------------------------
' Purpose: For edge-case testing and troubleshooting. With a game row of the data table selected
'          (its game number or its result), put that game number into the input cell and recalculate,
'          so the whole calc block shows that game. With the input cell or ANSWER row selected, put
'          the "Example#" label back. The label is remembered in a hidden sheet-level name, so Run Data
'          Table also restores it after a game was loaded.
Public Sub LoadGameIntoCalculation()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "LoadGameIntoCalculation"

    Dim ws As Worksheet
    Dim rngInput As Range
    Dim rngFormula As Range
    Dim rngGames As Range
    Dim varGame As Variant
    Dim lngGames As Long
    Dim lngRow As Long
    Dim strLabel As String
    Dim strMsg As String
    Dim strErr As String

    On Error GoTo ErrHandler

    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = "Load Game: select a cell in a data table first."
        GoTo Cleanup
    End If
    Set ws = ActiveSheet

    Set rngInput = FindInputCell(ws, ActiveCell, "Load Game", strMsg)
    If rngInput Is Nothing Then GoTo Cleanup

    lngGames = CountGames(rngInput.Offset(m_BODY_OFFSET_ROWS, 0))
    ' The block is the game column, the answer column and any SIDE columns.
    If Intersect(ActiveCell, rngInput.Resize(m_BODY_OFFSET_ROWS + lngGames, 2 + SideColumnCount(rngInput))) Is Nothing Then
        strMsg = "Load Game: select a game row inside the data table (game number or result)."
        GoTo Cleanup
    End If
    If ws.ProtectContents Then
        strMsg = "Load Game: " & ws.Name & " is protected - unprotect it first."
        GoTo Cleanup
    End If

    Set rngFormula = rngInput.Offset(m_FORMULA_OFFSET_ROWS, 1)
    Set rngGames = rngInput.Offset(m_BODY_OFFSET_ROWS, 0).Resize(lngGames, 1)
    strLabel = ExampleLabel(rngInput)
    lngRow = ActiveCell.Row

    If lngRow >= rngGames.Row Then
        varGame = ws.Cells(lngRow, rngGames.Column).Value2
        If Not RememberLabel(rngInput) Then
            strMsg = "Load Game: could not remember the example label - nothing changed."
            GoTo Cleanup
        End If
        rngInput.Value2 = varGame
        Application.Calculate
        strMsg = "Load Game (" & ws.Name & "): game " & varGame & " is in the calculation - output " & _
                 SafeText(rngFormula.Value2) & ". Select the input cell and run again to restore " & strLabel & "."
    Else
        If Len(strLabel) = 0 Then
            strMsg = "Load Game: the example label is not known - type it back into " & rngInput.Address(False, False) & "."
            GoTo Cleanup
        End If
        rngInput.Value2 = strLabel
        ForgetLabel rngInput
        Application.Calculate
        strMsg = "Load Game (" & ws.Name & "): " & strLabel & " restored - output " & SafeText(rngFormula.Value2) & "." & _
                 ExampleCheckText(rngInput)
    End If

Cleanup:
    On Error Resume Next
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$("Load Game failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Convert to What-If Data Table
' Description:            Backup for RDT: turns the level's data table block into an Excel What-If data table
' Macro Expression:       modDataTable.ConvertToWhatIfTable()
' Generated:              2026-10-23 (GitHub #20, Jaq: WDT)
'----------------------------------------------------------------------------------------------------
' Purpose: A fallback for when Run Data Table misbehaves on a machine. The block Create Data Table builds already
'          has an Excel column data table's layout: the ANSWER formula (and any SIDE heads) sits directly above the
'          results, the game numbers run down the left, and the Example# cell is the block's input. This makes
'          the range from the ANSWER row down to the last game a real What-If data table, =TABLE(,input cell), so
'          Excel calculates every game itself. Every head must be a formula (a constant head would fill its whole
'          column with that constant). A game loaded with Load Game Into Calculation is put back to its Example#
'          label first. Run Hardcode Data Table (HDT) afterwards to fix the results as values.
Public Sub ConvertToWhatIfTable()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "ConvertToWhatIfTable"
    Const CMD_TITLE As String = "Convert to What-If Data Table"

    Dim wsCalc     As Worksheet
    Dim rngInput   As Range
    Dim rngFormula As Range
    Dim rngResults As Range
    Dim rngTable   As Range
    Dim varVals    As Variant
    Dim lngSides   As Long
    Dim lngCols    As Long
    Dim lngGames   As Long
    Dim lngJ       As Long
    Dim lngR       As Long
    Dim lngErrors  As Long
    Dim lngInterruptKey As Long
    Dim blnKeysSet As Boolean
    Dim strLabel   As String
    Dim strMsg     As String
    Dim strErr     As String

    On Error GoTo ErrHandler

    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = CMD_TITLE & ": select a cell in a data table block first."
        GoTo Cleanup
    End If
    Set wsCalc = ActiveSheet
    Set rngInput = FindInputCell(wsCalc, ActiveCell, CMD_TITLE, strMsg)
    If rngInput Is Nothing Then GoTo Cleanup

    lngSides = SideColumnCount(rngInput)
    lngCols = 1 + lngSides
    Set rngFormula = rngInput.Offset(m_FORMULA_OFFSET_ROWS, 1).Resize(1, lngCols)
    For lngJ = 1 To lngCols
        If Not rngFormula.Cells(1, lngJ).HasFormula Then
            strMsg = CMD_TITLE & ": " & OutputTitle(lngJ) & " (" & rngFormula.Cells(1, lngJ).Address(False, False) & _
                     ") is not a formula - point it at your output first."
            GoTo Cleanup
        End If
    Next lngJ

    lngGames = CountGames(rngInput.Offset(m_BODY_OFFSET_ROWS, 0))
    If lngGames = 0 Then
        strMsg = CMD_TITLE & ": no game numbers below " & rngInput.Address(False, False) & "."
        GoTo Cleanup
    End If
    Set rngResults = rngInput.Offset(m_BODY_OFFSET_ROWS, 1).Resize(lngGames, lngCols)
    Set rngTable = rngInput.Offset(m_FORMULA_OFFSET_ROWS, 0).Resize(lngGames + 1, lngCols + 1)

    If wsCalc.ProtectContents Then
        strMsg = CMD_TITLE & ": " & wsCalc.Name & " is protected - unprotect it first."
        GoTo Cleanup
    End If
    If IsNull(rngTable.MergeCells) Then
        strMsg = CMD_TITLE & ": " & rngTable.Address(False, False) & " has merged cells."
        GoTo Cleanup
    ElseIf rngTable.MergeCells Then
        strMsg = CMD_TITLE & ": " & rngTable.Address(False, False) & " has merged cells."
        GoTo Cleanup
    End If
    For lngJ = 1 To lngCols
        If HasTableFormulas(rngResults.Columns(lngJ)) Then
            strMsg = CMD_TITLE & ": " & rngResults.Address(False, False) & " is already a What-If data table. " & _
                     "Run HDT to fix it as values."
            GoTo Cleanup
        End If
        ' An old What-If table running on below the last game would make Excel refuse the new one.
        If HasTableFormulas(rngResults.Columns(lngJ).Offset(lngGames, 0).Resize(1, 1)) Then
            strMsg = CMD_TITLE & ": a What-If data table carries on below the last game at " & _
                     rngResults.Columns(lngJ).Offset(lngGames, 0).Resize(1, 1).Address(False, False) & " - run HDT on it first."
            GoTo Cleanup
        End If
    Next lngJ
    ' A What-If table substitutes each game into its input cell; a formula there is not a safe input.
    If rngInput.HasFormula Then
        strMsg = CMD_TITLE & ": the input cell " & rngInput.Address(False, False) & " holds a formula - type the " & _
                 "Example# label back into it first."
        GoTo Cleanup
    End If

    ' A loaded game goes back to its Example# label, so the example check shows the example again.
    If VarType(rngInput.Value2) <> vbString Then
        strLabel = ExampleLabel(rngInput)
        If Len(strLabel) > 0 Then
            rngInput.Value2 = strLabel
            ForgetLabel rngInput
        End If
    End If

    ' No key may cut the calculation short; Esc raises error 18 into the handler instead.
    lngInterruptKey = Application.CalculationInterruptKey
    Application.CalculationInterruptKey = xlNoKey
    Application.EnableCancelKey = xlErrorHandler
    blnKeysSet = True

    rngTable.Table ColumnInput:=rngInput
    Application.Calculate

    varVals = rngResults.Value2
    If IsArray(varVals) Then
        For lngR = 1 To UBound(varVals, 1)
            For lngJ = 1 To UBound(varVals, 2)
                If IsError(varVals(lngR, lngJ)) Then lngErrors = lngErrors + 1
            Next lngJ
        Next lngR
    ElseIf IsError(varVals) Then
        lngErrors = 1
    End If

    strMsg = CMD_TITLE & " (" & wsCalc.Name & "): " & rngResults.Address(False, False) & " is now =TABLE(," & _
             rngInput.Address(False, False) & "), " & lngGames & " games."
    If lngErrors > 0 Then strMsg = strMsg & " " & lngErrors & " result(s) are errors."
    If Application.Calculation <> xlCalculationAutomatic Then
        strMsg = strMsg & " Calculation is not Automatic: press F9 after changes."
    End If
    strMsg = strMsg & " Run HDT to fix the results as values." & ExampleCheckText(rngInput)

Cleanup:
    On Error Resume Next
    If blnKeysSet Then
        Application.CalculationInterruptKey = lngInterruptKey
        Application.EnableCancelKey = xlInterrupt
    End If
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$(CMD_TITLE & " failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Hardcode Data Table
' Description:            Replaces a What-If data table's results with their values, so the workbook stops recalculating it
' Macro Expression:       modDataTable.HardcodeDataTable()
' Generated:              2026-10-23 (GitHub #20, Jaq: HDT)
'----------------------------------------------------------------------------------------------------
' Purpose: Fix a What-If data table's results as static values once the answers are in, so the workbook no longer
'          recalculates it. Works on the What-If table holding the active cell (any Excel data table), else on the
'          results of the data table block the active cell is in (after Convert to What-If Data Table). The workbook
'          is calculated first, the results read in one hit, the TABLE() body cleared as a whole (Excel refuses to
'          change part of one) and the values written back in one hit. Text is stored exactly as read (#16).
Public Sub HardcodeDataTable()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "HardcodeDataTable"
    Const CMD_TITLE As String = "Hardcode Data Table"

    Dim wsCalc    As Worksheet
    Dim rngInput  As Range
    Dim rngBody   As Range
    Dim varVals   As Variant
    Dim varOne    As Variant
    Dim blnTable  As Boolean
    Dim blnArray  As Boolean
    Dim blnKeysSet As Boolean
    Dim blnCleared As Boolean
    Dim blnWritten As Boolean
    Dim lngInterruptKey As Long
    Dim lngJ      As Long
    Dim lngR      As Long
    Dim lngGames  As Long
    Dim lngErrors As Long
    Dim strMsg    As String
    Dim strErr    As String

    On Error GoTo ErrHandler

    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = CMD_TITLE & ": select a cell in a data table first."
        GoTo Cleanup
    End If
    Set wsCalc = ActiveSheet

    ' 1. The active cell is in a What-If table body: that table.
    If HasTableFormulas(ActiveCell) Then
        ' Probe: CurrentArray raises when the cell is not part of an array.
        On Error Resume Next
        blnArray = ActiveCell.HasArray
        If blnArray Then Set rngBody = TableBody(ActiveCell.CurrentArray)
        On Error GoTo ErrHandler
    End If
    ' 2. Otherwise the results of the block the active cell is in.
    If rngBody Is Nothing Then
        Set rngInput = FindInputCell(wsCalc, ActiveCell, CMD_TITLE, strMsg)
        If rngInput Is Nothing Then GoTo Cleanup
        lngGames = CountGames(rngInput.Offset(m_BODY_OFFSET_ROWS, 0))
        If lngGames = 0 Then
            strMsg = CMD_TITLE & ": no game numbers below " & rngInput.Address(False, False) & "."
            GoTo Cleanup
        End If
        Set rngBody = rngInput.Offset(m_BODY_OFFSET_ROWS, 1).Resize(lngGames, 1 + SideColumnCount(rngInput))
        ' A What-If table built over the block covers the whole body; take its full extent.
        If HasTableFormulas(rngBody.Cells(1, 1)) Then
            On Error Resume Next
            Set rngBody = TableBody(rngBody.Cells(1, 1).CurrentArray)
            On Error GoTo ErrHandler
        End If
    End If
    If rngBody Is Nothing Then
        strMsg = CMD_TITLE & ": could not find the data table's results - select a result cell inside it."
        GoTo Cleanup
    End If

    For lngJ = 1 To rngBody.Columns.Count
        If HasTableFormulas(rngBody.Columns(lngJ)) Then blnTable = True
    Next lngJ
    If Not blnTable Then
        strMsg = CMD_TITLE & ": " & rngBody.Address(False, False) & " holds no What-If data table - nothing to do."
        GoTo Cleanup
    End If
    If wsCalc.ProtectContents Then
        strMsg = CMD_TITLE & ": " & wsCalc.Name & " is protected - unprotect it first."
        GoTo Cleanup
    End If

    ' A key press must not cut the calculation short (an interrupted calculation raises nothing and would be
    ' fixed as values); Esc raises error 18 into the handler instead, so Cleanup always runs.
    lngInterruptKey = Application.CalculationInterruptKey
    Application.CalculationInterruptKey = xlNoKey
    Application.EnableCancelKey = xlErrorHandler
    blnKeysSet = True

    ' Calculate first: under "Automatic except for data tables" the table may be out of date.
    Application.Calculate
    If rngBody.Cells.Count = 1 Then
        ReDim varVals(1 To 1, 1 To 1)
        varVals(1, 1) = rngBody.Value2
    Else
        varVals = rngBody.Value2
    End If
    For lngR = 1 To UBound(varVals, 1)
        For lngJ = 1 To UBound(varVals, 2)
            varOne = varVals(lngR, lngJ)
            If IsError(varOne) Then lngErrors = lngErrors + 1
            varVals(lngR, lngJ) = AsStored(varOne)
        Next lngJ
    Next lngR

    rngBody.ClearContents
    blnCleared = True
    rngBody.Value2 = varVals
    blnWritten = True
    Application.Calculate

    strMsg = CMD_TITLE & " (" & wsCalc.Name & "): " & rngBody.Address(False, False) & " is now values (" & _
             rngBody.Cells.Count & " cells)."
    If lngErrors > 0 Then strMsg = strMsg & " " & lngErrors & " of them are errors."
    If Not rngInput Is Nothing Then strMsg = strMsg & ExampleCheckText(rngInput)

Cleanup:
    On Error Resume Next
    ' Cleared but not written: put the values back, so linked answers never read an empty body as 0.
    If blnCleared And Not blnWritten Then rngBody.Value2 = varVals
    If blnKeysSet Then
        Application.CalculationInterruptKey = lngInterruptKey
        Application.EnableCancelKey = xlInterrupt
    End If
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$(CMD_TITLE & " failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub

' Purpose: The results body of a What-If data table. CurrentArray on a TABLE() cell returns the WHOLE table: the
'          formula row and the input-value column as well as the results. The body is everything below the first
'          row and right of the first column. Nothing when the range is too small to have a body. Never raises.
Private Function TableBody(ByVal rngWhole As Range) As Range
    On Error GoTo ErrHandler
    If rngWhole.Rows.Count > 1 And rngWhole.Columns.Count > 1 Then
        Set TableBody = rngWhole.Offset(1, 1).Resize(rngWhole.Rows.Count - 1, rngWhole.Columns.Count - 1)
    End If
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Set TableBody = Nothing
End Function

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Create Data Table
' Description:            Builds (or finds) the data table block for the level you are in, beside its inputs
' Macro Expression:       modDataTable.CreateDataTable()
' Generated:              2026-09-24 (Solve Level and the old Create Data Table merged)
'----------------------------------------------------------------------------------------------------
' Purpose: Build the level's data table block, or find the one it already has, and land on the block's
'          LAST INPUT CELL, ready to build the example calculation beside it. Works on the sheet the
'          user is on - never moves them to another sheet and never creates level sheets (Jaq,
'          2026-09-14: some people solve on the Case sheet, some on the L## sheets).
'          Which level (first match wins):
'            - the active cell is the level's "Example#" label: that level, on any sheet, in any column
'              (the old Create Data Table rule);
'            - an L## sheet: the level on that sheet (any block on it is that level's);
'            - any other sheet: the level whose "Level #" heading in column B is the last one at or
'              above the active row (Contents lists ignored; the bonus section is refused).
'          Existing block: nothing is built; the block's last input is selected.
'          Level answers linking to another sheet that already has a block: refused, rather than
'          re-point the answers away from the sheet the level is being solved on.
'          New block: level with the example row, as close as possible to two columns right of the
'          level's last input, moved right only as far as it takes to overlap nothing (BlockTarget).
'          The view scrolls to the block if it is off screen.
'          The level finding is LocateLevel, shared with Go To Example.
'          Merged 2026-09-24 (Jaq): Solve Level's finding and placement, the old command's name, launch
'          code and end state. Recorded A-ZTraining replays (sheet B, Levels 6-7) start from the last
'          input cell, which is why the end state is that cell and not ANSWER.
Public Sub CreateDataTable()
    BuildLevelBlock False
End Sub

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Create Data Table Here
' Description:            Builds the level's data table block at the selected cell, else beside the inputs
' Macro Expression:       modDataTable.CreateDataTableHere()
' Generated:              2026-10-11 (GitHub #6, Laza; Jaq's naming: CDTH)
'----------------------------------------------------------------------------------------------------
' Purpose: Create Data Table, except that the block's input cell is the ACTIVE cell when that cell is
'          suitable: empty, not the Example# label, on row 2 or lower, with its whole footprint free.
'          When it is not, the block goes where Create Data Table would have put it, and the status
'          bar says why the selected cell was not used. Everything else (finding the level, an
'          existing block, the linked-sheet refusal, the end state on the last input) is shared.
Public Sub CreateDataTableHere()
    BuildLevelBlock True
End Sub

' Purpose: The work of Create Data Table and Create Data Table Here. blnHere: try the active cell as the
'          block's input cell before the automatic placement (HereRefusal says when it cannot be).
'          strCmd heads every status-bar message so the user sees the command they ran.
'          For Create Data Table From Last Level (GitHub #33): rngBuilt returns the block's input cell (built or
'          found; Nothing when neither), blnExisted True when the block was already there, lngLevelNo the
'          level's number in the case's order (L03 = 3; on the case sheet, its heading's place), 0 if unknown.
Private Sub BuildLevelBlock(ByVal blnHere As Boolean, Optional ByRef rngBuilt As Range = Nothing, _
                            Optional ByRef blnExisted As Boolean = False, Optional ByRef lngLevelNo As Long = 0)

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "BuildLevelBlock"

    Dim strCmd As String
    Dim strHere As String
    Dim strBuilt As String
    Dim wbCase As Workbook
    Dim wsWork As Worksheet
    Dim wsLinked As Worksheet
    Dim colGames As Collection
    Dim colIn As Collection
    Dim rngInput As Range
    Dim rngZone As Range
    Dim rngTarget As Range
    Dim rngLand As Range
    Dim varGameRow As Variant
    Dim blnLevelSheet As Boolean
    Dim blnOnLabel As Boolean
    Dim blnFailed As Boolean
    Dim lngTop As Long
    Dim lngBottom As Long
    Dim lngExRow As Long
    Dim lngGameCol As Long
    Dim lngHdRow As Long
    Dim lngACol As Long
    Dim lngAnsCol As Long
    Dim lngFirstCol As Long
    Dim lngWidth As Long
    Dim strLinked As String
    Dim strWhere As String
    Dim strFound As String
    Dim strMsg As String
    Dim strErr As String
    Dim lngMergeEnd As Long
    Dim lngTries As Long

    On Error GoTo ErrHandler

    ' Esc would give Excel's Continue / End / Debug box here: it is live only inside BuildDataTable, whose handler
    ' puts everything back.
    Application.EnableCancelKey = xlDisabled
    If blnHere Then strCmd = "Create Data Table Here" Else strCmd = "Create Data Table"
    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = strCmd & ": select a cell in a level first."
        GoTo Cleanup
    End If
    Set wsWork = ActiveSheet
    Set wbCase = wsWork.Parent
    blnLevelSheet = IsLevelSheetName(wsWork.Name)
    blnOnLabel = IsExampleLabel(ActiveCell.Value2)

    ' 1. Which level, and which rows belong to it? (the rule Go To Example shares)
    If Not LocateLevel(wsWork, strCmd, lngGameCol, lngExRow, lngTop, lngBottom, strWhere, strMsg) Then
        GoTo Cleanup
    End If
    lngLevelNo = LevelNumberOf(wsWork, blnLevelSheet, lngTop)

    ' The level's games - the same rule BuildDataTable uses.
    Set colGames = LevelGameRows(wsWork, lngGameCol, lngExRow, lngBottom)
    ' From the label, the level ends with its games: a later level's block must not be taken for this one.
    If blnOnLabel And colGames.Count > 0 Then lngBottom = colGames(colGames.Count)

    ' 2. This level already has a block: use it. On a level sheet any block is this level's; elsewhere
    '    only a block whose input cell lies in this level's rows.
    If blnLevelSheet Then
        Set rngZone = wsWork.Cells
    Else
        Set rngZone = wsWork.Range(wsWork.Cells(lngTop, 1), wsWork.Cells(lngBottom, wsWork.Columns.Count))
    End If
    Set rngInput = FindInputCell(wsWork, ActiveCell, strCmd, strFound, rngZone, blnFailed)
    If blnFailed Then
        ' The search itself failed - do not build blind next to a block that may already exist.
        strMsg = strFound
        GoTo Cleanup
    End If
    If Not rngInput Is Nothing Then
        Set rngBuilt = rngInput
        blnExisted = True
        Set rngLand = LastInputCell(rngInput)
        ' Putting the user on the block is the purpose of the command, so Select is deliberate.
        rngLand.Select
        ShowBlock rngInput, rngLand
        strMsg = strCmd & " (" & strWhere & "): block already at " & rngInput.Address(False, False) & _
                 ", ANSWER is " & rngInput.Offset(m_FORMULA_OFFSET_ROWS, 1).Address(False, False)
        If SideColumnCount(rngInput) > 0 Then strMsg = strMsg & ", " & SideColumnCount(rngInput) & " SIDE column(s)"
        strMsg = strMsg & "; run RDT after changing the solve." & ExampleCheckText(rngInput)
        GoTo Cleanup
    End If

    ' 3. If this level's answers link to another sheet that already has a block, the level is being
    '    solved there - building here would re-point its answers to an empty table.
    lngHdRow = HeaderRowFor(wsWork, lngExRow)
    If lngHdRow < lngTop Then lngHdRow = lngTop
    If Not blnLevelSheet And colGames.Count > 0 And lngHdRow >= 1 Then
        lngACol = AnswerColumn(wsWork, lngHdRow)
        If lngACol > 0 Then
            For Each varGameRow In colGames
                strLinked = LinkedSheetName(CStr(wsWork.Cells(varGameRow, lngACol).Formula))
                If Len(strLinked) > 0 Then Exit For
            Next varGameRow
            If Len(strLinked) > 0 Then
                Set wsLinked = Nothing
                ' Probe: the linked sheet may have been deleted.
                On Error Resume Next
                Set wsLinked = wbCase.Worksheets(strLinked)
                On Error GoTo ErrHandler
                If Not wsLinked Is Nothing Then
                    Set rngInput = FindInputCell(wsLinked, wsLinked.Cells(1, 1), strCmd, strFound, wsLinked.Cells, blnFailed)
                    If Not rngInput Is Nothing Then
                        strMsg = strCmd & ": " & strWhere & " is being solved on " & wsLinked.Name & _
                                 " (data table at " & rngInput.Address(False, False) & ") - solve it there, " & _
                                 "or clear that block to solve on " & wsWork.Name & "."
                        GoTo Cleanup
                    End If
                End If
            End If
        End If
    End If

    ' 4. Place the block. Create Data Table Here (GitHub #6, Laza, 2026-10-11) tries the active cell as
    '    the block's input cell first: empty, not the Example# label, on row 2 or lower, and its footprint
    '    (the header row above it down to the last game, lngWidth columns) free. Otherwise, and always
    '    for Create Data Table, the block goes beside the level's inputs (the same input rule
    '    BuildDataTable copies from), and the status bar says why the selected cell was not used.
    Set colIn = LevelInputColumns(wsWork, lngGameCol, lngExRow, lngAnsCol)
    If colIn Is Nothing Then
        strMsg = strCmd & ": could not read the inputs on the example row - see " & LogLocation()
        GoTo Cleanup
    End If
    If colIn.Count > 0 Then
        ' Two columns right of the END of the last input: a merged input (G:N, GitHub #27) ends at N.
        With wsWork.Cells(lngExRow, colIn(colIn.Count)).MergeArea
            lngFirstCol = .Column + .Columns.Count - 1 + 2
        End With
    Else
        lngFirstCol = lngGameCol + 2
    End If
    lngWidth = colIn.Count + 1
    If lngWidth < 2 Then lngWidth = 2
    If blnHere Then
        strHere = HereRefusal(ActiveCell, blnOnLabel, lngWidth, colGames.Count)
        If Len(strHere) = 0 Then Set rngTarget = ActiveCell
    End If
    If rngTarget Is Nothing Then
        Set rngTarget = BlockTarget(wsWork, lngExRow, lngFirstCol, lngWidth, colGames.Count)
        ' A merged cell in the footprint (a merged blank row, GitHub #27) cannot take the block, and an empty
        ' merged cell does not count as used to BlockTarget: move past the merge and look again.
        Do While Not rngTarget Is Nothing And lngTries < m_MAX_MERGE_TRIES
            lngMergeEnd = FootprintMergeEnd(wsWork, rngTarget.Row - 1, rngTarget.Column - 1, _
                                            m_BODY_OFFSET_ROWS + colGames.Count + 1, lngWidth + 1)
            If lngMergeEnd = 0 Then Exit Do
            lngTries = lngTries + 1
            Set rngTarget = BlockTarget(wsWork, lngExRow, lngMergeEnd + 2, lngWidth, colGames.Count)
        Loop
        If lngTries >= m_MAX_MERGE_TRIES And Not rngTarget Is Nothing Then
            If FootprintMergeEnd(wsWork, rngTarget.Row - 1, rngTarget.Column - 1, _
                                 m_BODY_OFFSET_ROWS + colGames.Count + 1, lngWidth + 1) > 0 Then Set rngTarget = Nothing
        End If
    End If
    If rngTarget Is Nothing Then
        strMsg = strCmd & ": found no free space for the block to the right of the inputs on " & wsWork.Name & "."
        GoTo Cleanup
    End If

    ' 5. Build it. BuildDataTable reports its own reason when it fails.
    Set rngInput = BuildDataTable(rngTarget, wsWork.Cells(lngExRow, lngGameCol))
    Application.EnableCancelKey = xlDisabled      ' BuildDataTable hands Esc back as it ends
    If rngInput Is Nothing Then GoTo Cleanup
    Set rngBuilt = rngInput
    Set rngLand = LastInputCell(rngInput)
    rngLand.Select
    ShowBlock rngInput, rngLand
    strBuilt = "block built at " & rngInput.Address(False, False) & _
               "; build the example calc beside " & rngLand.Address(False, False) & _
               ", point ANSWER (" & rngInput.Offset(m_FORMULA_OFFSET_ROWS, 1).Address(False, False) & _
               ") at your output, then run RDT."
    If Len(strHere) > 0 Then strBuilt = strHere & ", so " & strBuilt
    strMsg = strCmd & " (" & strWhere & "): " & strBuilt

Cleanup:
    On Error Resume Next
    Application.EnableCancelKey = xlInterrupt
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$(strCmd & " failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub


'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Create Data Table From Last Level
' Description:            Builds this level's data table and copies the last level's calculation beside it
' Macro Expression:       modDataTable.CreateDataTableFromLast()
' Generated:              2026-10-29 (GitHub #33, Jaq)
'----------------------------------------------------------------------------------------------------
' Purpose: GitHub #33 (Jaq, 2026-10-29): cases build from one level to the next on the same model, so carry the
'          working forward. Builds (or finds) this level's block exactly as Create Data Table does, then finds the
'          PREVIOUS level's block - on its L## sheet or in its rows on the case sheet, the kind of sheet the user is
'          on first - and copies that block's calculation beside the new one (CopyLevelCalc). The new block's
'          inputs are this level's own, never copied. No previous block: the new block only, and the status bar
'          says so. This level already has a block: nothing is copied (the working there is the user's).
'          Status bar for every outcome; a failure starts CREATE DATA TABLE FROM LAST LEVEL FAILED.
Public Sub CreateDataTableFromLast()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "CreateDataTableFromLast"
    Const CMD_TITLE As String = "Create Data Table From Last Level"
    Const FAILED_PREFIX As String = "CREATE DATA TABLE FROM LAST LEVEL FAILED: "
    Const CDT_FAILED As String = "Create Data Table failed - "     ' BuildLevelBlock's error prefix
    Const BUILD_FAILED As String = "BuildDataTable failed - "      ' BuildDataTable's error prefix

    Dim wsWork As Worksheet
    Dim rngNew As Range
    Dim rngPrev As Range
    Dim blnExisted As Boolean
    Dim lngLevel As Long
    Dim varStatus As Variant
    Dim strBuilt As String
    Dim strMsg As String
    Dim strErr As String
    Dim strCalcNote As String
    Dim blnInit As Boolean
    Dim blnEvents As Boolean

    On Error GoTo ErrHandler

    Application.EnableCancelKey = xlDisabled      ' live only around the writes, where the handler puts everything back
    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = FAILED_PREFIX & "select a cell in a level first."
        GoTo Cleanup
    End If
    Set wsWork = ActiveSheet

    ' 1. This level's block, as Create Data Table builds it. Its own status message is kept.
    BuildLevelBlock False, rngNew, blnExisted, lngLevel
    Application.EnableCancelKey = xlDisabled      ' BuildLevelBlock hands Esc back as it ends
    varStatus = Application.StatusBar
    If VarType(varStatus) = vbString Then strBuilt = CStr(varStatus)
    If rngNew Is Nothing Then
        ' Create Data Table's own message says why. Only its error is a failure; a refusal (the level is solved
        ' on another sheet, no room) is passed on as it is.
        If Left$(strBuilt, Len(CDT_FAILED)) = CDT_FAILED Then
            strMsg = FAILED_PREFIX & Mid$(strBuilt, Len(CDT_FAILED) + 1)
        ElseIf Left$(strBuilt, Len(BUILD_FAILED)) = BUILD_FAILED Then
            strMsg = FAILED_PREFIX & Mid$(strBuilt, Len(BUILD_FAILED) + 1)
        Else
            strMsg = CMD_TITLE & ": no table built. " & strBuilt
        End If
        GoTo Cleanup
    End If
    If blnExisted Then
        strMsg = CMD_TITLE & ": this level already has a data table at " & rngNew.Address(False, False) & _
                 ", so nothing was copied (the working there is yours)."
        GoTo Cleanup
    End If

    ' 2. The previous level's block.
    If lngLevel = 0 Then
        strMsg = CMD_TITLE & ": could not tell which level this is, so a plain table was made at " & _
                 rngNew.Address(False, False) & "."
        GoTo Cleanup
    End If
    If lngLevel = 1 Then
        strMsg = CMD_TITLE & ": no level before this one, so a plain table was made at " & _
                 rngNew.Address(False, False) & "."
        GoTo Cleanup
    End If
    Set rngPrev = PreviousLevelBlock(wsWork, lngLevel - 1)
    If rngPrev Is Nothing Then
        strMsg = CMD_TITLE & ": level " & lngLevel - 1 & " has no data table (looked on L" & _
                 Format$(lngLevel - 1, "00") & " and the case sheet), so a plain table was made at " & _
                 rngNew.Address(False, False) & "."
        GoTo Cleanup
    End If

    ' 3. Its calculation beside the new block, calculation off as in Create Data Table: every write would otherwise
    '    recalculate the workbook, and the copy is several writes.
    strCalcNote = CalcOffNote()
    If Len(strCalcNote) > 0 Then Application.StatusBar = CMD_TITLE & ":" & strCalcNote
    VBAInit
    blnInit = True
    ' As Create Data Table: no events on the writes, and Esc goes to the handler so everything is put back (#24).
    blnEvents = Application.EnableEvents
    Application.EnableEvents = False
    Application.EnableCancelKey = xlErrorHandler
    strMsg = CMD_TITLE & ": " & CopyLevelCalc(rngPrev, rngNew, lngLevel - 1)

Cleanup:
    On Error Resume Next
    Application.EnableCancelKey = xlDisabled      ' no Esc while state is put back
    If blnInit Then
        Application.EnableEvents = blnEvents
        VBAFin
    End If
    Application.EnableCancelKey = xlInterrupt
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$(FAILED_PREFIX & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub

' Purpose: GitHub #33: a level's number in the case's order, the numbering Create Level Sheets gives its sheets:
'          on an L## sheet its number; on the case sheet, the place of the level heading at lngTop among the
'          sheet's level headings (Contents lists ignored); else the place of the last heading above lngTop.
'          0 when there is none. No handler of its own by design: errors propagate to BuildLevelBlock.
Private Function LevelNumberOf(ByVal ws As Worksheet, ByVal blnLevelSheet As Boolean, ByVal lngTop As Long) As Long

    Dim colRows As Collection
    Dim lngI As Long

    If blnLevelSheet Then
        LevelNumberOf = CLng(Mid$(ws.Name, 2))
        Exit Function
    End If
    Set colRows = LevelMarkerRows(ws)
    If colRows Is Nothing Then Exit Function
    For lngI = 1 To colRows.Count
        If colRows(lngI) <= lngTop Then LevelNumberOf = lngI
    Next lngI
End Function

' Purpose: GitHub #33: the input cell of level lngLevel's block, or Nothing: on its sheet L## (any block there),
'          and in its rows on the case sheet (the lngLevel-th level heading down to the next). The kind of sheet
'          wsWork is goes first. Never raises (a failure is logged and reads as no block).
Private Function PreviousLevelBlock(ByVal wsWork As Worksheet, ByVal lngLevel As Long) As Range

    ' --- CONSTANTS (local to function) ---
    Const CMD_TITLE As String = "Create Data Table From Last Level"

    Dim wb As Workbook
    Dim wsSheet As Worksheet
    Dim wsCase As Worksheet
    Dim colRows As Collection
    Dim rngFound As Range
    Dim rngZone As Range
    Dim varTry As Variant
    Dim lngBottom As Long
    Dim strFound As String
    Dim blnFailed As Boolean

    On Error GoTo ErrHandler

    Set wb = wsWork.Parent
    ' Probe: the level sheet may not exist.
    On Error Resume Next
    Set wsSheet = wb.Worksheets("L" & Format$(lngLevel, "00"))
    On Error GoTo ErrHandler
    Set wsCase = modCaseSetup.CaseSheetOf(wb)
    If Not wsCase Is Nothing Then
        If IsLevelSheetName(wsCase.Name) Then Set wsCase = Nothing      ' only a real case sheet
    End If

    For Each varTry In IIf(IsLevelSheetName(wsWork.Name), Array("sheet", "case"), Array("case", "sheet"))
        Set rngFound = Nothing
        If varTry = "sheet" And Not wsSheet Is Nothing Then
            Set rngFound = FindInputCell(wsSheet, wsSheet.Cells(1, 1), CMD_TITLE, strFound, wsSheet.Cells, blnFailed)
        ElseIf varTry = "case" And Not wsCase Is Nothing Then
            Set colRows = LevelMarkerRows(wsCase)
            If Not colRows Is Nothing Then
                If colRows.Count >= lngLevel Then
                    If colRows.Count > lngLevel Then
                        lngBottom = colRows(lngLevel + 1) - 1
                    Else
                        lngBottom = wsCase.Cells(wsCase.Rows.Count, 2).End(xlUp).Row
                    End If
                    Set rngZone = wsCase.Range(wsCase.Cells(colRows(lngLevel), 1), _
                                               wsCase.Cells(lngBottom, wsCase.Columns.Count))
                    Set rngFound = FindInputCell(wsCase, wsCase.Cells(1, 1), CMD_TITLE, strFound, rngZone, blnFailed)
                End If
            End If
        End If
        If Not rngFound Is Nothing Then
            Set PreviousLevelBlock = rngFound
            GoTo Cleanup
        End If
    Next varTry

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "PreviousLevelBlock", Err.Number, Err.Description
    Set PreviousLevelBlock = Nothing
    Resume Cleanup
End Function

' Purpose: GitHub #33: copy the calculation beside the previous level's block (rngPrev) to the same place beside the
'          new block (rngNew) and point the new ANSWER at the same output. The calculation is every cell right of
'          the previous block's last input, on the block's rows (its header row down to its last game), up to a
'          gap of CALC_GAP empty columns. Range.Copy, so formats come too and relative references move with the
'          copy (to the new block's inputs, at the same place). It goes after the new block's last input. When the
'          two levels have a different number of inputs it is still copied (Jaq, 2026-10-29), and a red note above
'          it (or beside it) says so: the references may point at the wrong inputs. Not copied, and said why, when
'          the place it would go holds anything. Returns the status text. No handler of its own by design: errors
'          propagate to CreateDataTableFromLast, which reports them.
Private Function CopyLevelCalc(ByVal rngPrev As Range, ByVal rngNew As Range, ByVal lngPrevLevel As Long) As String

    ' --- CONSTANTS (local to function) ---
    Const CALC_GAP As Long = 3          ' empty columns that end the calculation (as Save From Example)
    Const MAX_CALC_COLS As Long = 300
    Const NOTE_RED As Long = 192        ' RGB(192, 0, 0): the inputs-changed note

    Dim wsPrev As Worksheet
    Dim wsNew As Worksheet
    Dim rngPrevLast As Range
    Dim rngNewLast As Range
    Dim rngBand As Range
    Dim rngSrc As Range
    Dim rngDst As Range
    Dim rngPrevAns As Range
    Dim rngNewAns As Range
    Dim rngTarget As Range
    Dim rngNote As Range
    Dim varVals As Variant
    Dim varForm As Variant
    Dim lngPrevIn As Long
    Dim lngNewIn As Long
    Dim lngGames As Long
    Dim lngTop As Long
    Dim lngBottom As Long
    Dim lngFirst As Long
    Dim lngLastUsed As Long
    Dim lngGap As Long
    Dim lngR As Long
    Dim lngC As Long
    Dim blnUsed As Boolean
    Dim strBlocker As String
    Dim strAns As String
    Dim strHead As String
    Dim strChanged As String

    Set wsPrev = rngPrev.Worksheet
    Set wsNew = rngNew.Worksheet
    strHead = "table built at " & rngNew.Address(False, False) & "; "
    Set rngPrevLast = LastInputCell(rngPrev)
    Set rngNewLast = LastInputCell(rngNew)
    lngPrevIn = rngPrevLast.Column - rngPrev.Column
    lngNewIn = rngNewLast.Column - rngNew.Column
    If lngPrevIn <> lngNewIn Then
        strChanged = "Inputs changed: level " & lngPrevLevel & " had " & lngPrevIn & ", this level has " & _
                     lngNewIn & ". Check the references."
    End If

    ' The previous block's rows: its header row down to its last game.
    lngGames = CountGames(rngPrev.Offset(m_BODY_OFFSET_ROWS, 0))
    lngTop = rngPrev.Row - 1
    lngBottom = rngPrev.Row + m_BODY_OFFSET_ROWS - 1 + lngGames
    lngFirst = rngPrevLast.Column + 1
    If lngFirst + MAX_CALC_COLS - 1 > wsPrev.Columns.Count Then
        Set rngBand = wsPrev.Range(wsPrev.Cells(lngTop, lngFirst), wsPrev.Cells(lngBottom, wsPrev.Columns.Count))
    Else
        Set rngBand = wsPrev.Range(wsPrev.Cells(lngTop, lngFirst), wsPrev.Cells(lngBottom, lngFirst + MAX_CALC_COLS - 1))
    End If
    varVals = rngBand.Value2
    varForm = rngBand.Formula
    For lngC = 1 To UBound(varVals, 2)
        blnUsed = False
        For lngR = 1 To UBound(varVals, 1)
            If Not IsEmpty(varVals(lngR, lngC)) Or Len(CStr(varForm(lngR, lngC))) > 0 Then
                blnUsed = True
                Exit For
            End If
        Next lngR
        If blnUsed Then
            lngLastUsed = lngC
            lngGap = 0
        Else
            lngGap = lngGap + 1
            If lngGap >= CALC_GAP Then Exit For
        End If
    Next lngC
    If lngLastUsed = 0 Then
        CopyLevelCalc = strHead & "level " & lngPrevLevel & "'s table has no calculation beside it, so only the table was made."
        Exit Function
    End If

    Set rngSrc = rngBand.Resize(, lngLastUsed)
    Set rngDst = wsNew.Cells(rngNew.Row + lngTop - rngPrev.Row, rngNewLast.Column + 1).Resize(rngSrc.Rows.Count, _
                                                                                             rngSrc.Columns.Count)
    strBlocker = FootprintBlocker(wsNew, rngDst.Row, rngDst.Column, rngDst.Rows.Count, rngDst.Columns.Count)
    If Len(strBlocker) > 0 Then
        CopyLevelCalc = strHead & "level " & lngPrevLevel & "'s calculation NOT copied: " & strBlocker & _
                        " is in the way of " & rngDst.Address(False, False) & "."
        Exit Function
    End If
    rngSrc.Copy Destination:=rngDst

    ' ANSWER: the same output cell of the copied calculation. A plain link (Link Answer Cell writes =$X$10) is
    ' moved to the matching cell; any other formula is copied with its relative references.
    Set rngPrevAns = rngPrev.Offset(m_FORMULA_OFFSET_ROWS, 1)
    Set rngNewAns = rngNew.Offset(m_FORMULA_OFFSET_ROWS, 1)
    If rngPrevAns.HasFormula Then
        Set rngTarget = Nothing
        ' Probe: the formula is a plain cell link on the same sheet, or it is not.
        On Error Resume Next
        Set rngTarget = wsPrev.Range(Mid$(rngPrevAns.Formula, 2))
        On Error GoTo 0
        If Not rngTarget Is Nothing Then
            If rngTarget.Cells.Count = 1 And Not Intersect(rngTarget, rngSrc) Is Nothing Then
                rngNewAns.Formula = "=" & rngDst.Cells(rngTarget.Row - rngSrc.Row + 1, _
                                                       rngTarget.Column - rngSrc.Column + 1).Address(True, True)
            Else
                Set rngTarget = Nothing
            End If
        End If
        If rngTarget Is Nothing Then rngNewAns.FormulaR1C1 = rngPrevAns.FormulaR1C1
        strAns = ", ANSWER is " & rngNewAns.Formula
    Else
        strAns = ", ANSWER not pointed yet (it was not on level " & lngPrevLevel & ")"
    End If
    ' Inputs changed: a red note above the copy, else beside its top row, wherever the cell is empty.
    If Len(strChanged) > 0 Then
        Set rngNote = Nothing
        If rngDst.Row > 1 Then
            If IsEmpty(rngDst.Cells(1, 1).Offset(-1, 0).Value2) And _
               Not rngDst.Cells(1, 1).Offset(-1, 0).HasFormula Then Set rngNote = rngDst.Cells(1, 1).Offset(-1, 0)
        End If
        If rngNote Is Nothing And rngDst.Column + rngDst.Columns.Count < wsNew.Columns.Count Then
            If IsEmpty(rngDst.Cells(1, rngDst.Columns.Count + 1).Value2) Then _
                Set rngNote = rngDst.Cells(1, rngDst.Columns.Count + 1)
        End If
        If Not rngNote Is Nothing Then
            rngNote.Value2 = strChanged
            rngNote.Font.Color = NOTE_RED
            rngNote.Font.Bold = True
            strChanged = strChanged & " (note at " & rngNote.Address(False, False) & ")"
        End If
        strChanged = " " & strChanged
    End If
    CopyLevelCalc = strHead & "level " & lngPrevLevel & "'s calculation copied from " & wsPrev.Name & "!" & _
                    rngSrc.Address(False, False) & " to " & rngDst.Address(False, False) & strAns & "." & _
                    strChanged & " Check it fits this level, then run RDT."
End Function

' Purpose: Why the active cell cannot be the block's input cell for Create Data Table Here, or "" when
'          it can: not the Example# label, on row 2 or lower (the header row goes above it), empty, and
'          its footprint - the header row above it down to the last game row, lngWidth columns - holding
'          nothing. On error a reason is returned, so the cell is not used. Never raises.
Private Function HereRefusal(ByVal rngCell As Range, ByVal blnOnLabel As Boolean, ByVal lngWidth As Long, _
                             ByVal lngGames As Long) As String

    Dim strBlocker As String

    On Error GoTo ErrHandler

    If blnOnLabel Then
        HereRefusal = "the selected cell is the Example# label"
    ElseIf rngCell.Row < 2 Then
        HereRefusal = "row 1 leaves no room for the header row above the block"
    ElseIf Len(CStr(rngCell.Formula)) > 0 Then
        HereRefusal = rngCell.Address(False, False) & " is not empty"
    Else
        strBlocker = FootprintBlocker(rngCell.Worksheet, rngCell.Row - 1, rngCell.Column, _
                                      m_BODY_OFFSET_ROWS + lngGames + 1, lngWidth)
        If Len(strBlocker) > 0 Then HereRefusal = strBlocker & " is in the way"
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "HereRefusal", Err.Number, Err.Description
    HereRefusal = "the selected cell could not be checked"
    Resume Cleanup
End Function

' Purpose: GitHub #27: the last column of any merged cell in the lngRows x lngCols block whose top-left cell is
'          (lngTopRow, lngLeftCol), or 0 when there is none. One MergeCells test for the common case. No handler of
'          its own by design: errors propagate to the caller's handler.
Private Function FootprintMergeEnd(ByVal ws As Worksheet, ByVal lngTopRow As Long, ByVal lngLeftCol As Long, _
                                   ByVal lngRows As Long, ByVal lngCols As Long) As Long

    Dim rngBlock As Range
    Dim rngCell As Range
    Dim lngEnd As Long

    If lngTopRow < 1 Then lngTopRow = 1
    If lngLeftCol < 1 Then lngLeftCol = 1
    If lngTopRow + lngRows - 1 > ws.Rows.Count Then lngRows = ws.Rows.Count - lngTopRow + 1
    If lngLeftCol + lngCols - 1 > ws.Columns.Count Then lngCols = ws.Columns.Count - lngLeftCol + 1
    Set rngBlock = ws.Cells(lngTopRow, lngLeftCol).Resize(lngRows, lngCols)
    If Not IsNull(rngBlock.MergeCells) Then
        If Not rngBlock.MergeCells Then Exit Function
    End If
    For Each rngCell In rngBlock.Cells
        If rngCell.MergeCells Then
            lngEnd = rngCell.MergeArea.Column + rngCell.MergeArea.Columns.Count - 1
            If lngEnd > FootprintMergeEnd Then FootprintMergeEnd = lngEnd
        End If
    Next rngCell
End Function

' Purpose: The address of the first cell holding a value or a formula in the lngRows x lngCols block
'          whose top-left cell is (lngTopRow, lngLeftCol), or "" when the block is empty. One read. A
'          block that runs off the sheet, or an error, returns the top-left address (treated as blocked).
'          Never raises.
Private Function FootprintBlocker(ByVal ws As Worksheet, ByVal lngTopRow As Long, ByVal lngLeftCol As Long, _
                                  ByVal lngRows As Long, ByVal lngCols As Long) As String

    Dim rngBlock As Range
    Dim varVals  As Variant
    Dim varForm  As Variant
    Dim lngR     As Long
    Dim lngC     As Long

    On Error GoTo ErrHandler

    If lngTopRow < 1 Or lngTopRow + lngRows - 1 > ws.Rows.Count Or lngLeftCol + lngCols - 1 > ws.Columns.Count Then
        FootprintBlocker = ws.Cells(lngTopRow, lngLeftCol).Address(False, False)
        GoTo Cleanup
    End If
    Set rngBlock = ws.Range(ws.Cells(lngTopRow, lngLeftCol), ws.Cells(lngTopRow + lngRows - 1, lngLeftCol + lngCols - 1))
    varVals = rngBlock.Value2
    varForm = rngBlock.Formula
    If Not IsArray(varVals) Then
        If Not IsEmpty(varVals) Or Len(CStr(varForm)) > 0 Then FootprintBlocker = rngBlock.Address(False, False)
        GoTo Cleanup
    End If
    For lngR = 1 To UBound(varVals, 1)
        For lngC = 1 To UBound(varVals, 2)
            If Not IsEmpty(varVals(lngR, lngC)) Or Len(CStr(varForm(lngR, lngC))) > 0 Then
                FootprintBlocker = rngBlock.Cells(lngR, lngC).Address(False, False)
                GoTo Cleanup
            End If
        Next lngC
    Next lngR
    ' An empty merged cell is in the way too (GitHub #27): the block's cells must be single cells.
    If FootprintMergeEnd(ws, lngTopRow, lngLeftCol, lngRows, lngCols) > 0 Then
        FootprintBlocker = "a merged cell"
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "FootprintBlocker", Err.Number, Err.Description
    FootprintBlocker = ws.Cells(lngTopRow, lngLeftCol).Address(False, False)
    Resume Cleanup
End Function

' Purpose: Which level the active cell is in, the shared rule of Create Data Table and Go To Example
'          (first match wins):
'            - the active cell is the level's "Example#" label: that level, on any sheet, in any column;
'            - an L## sheet: the level on that sheet;
'            - any other sheet: the level whose "Level #" heading in column B is the last one at or
'              above the active row (Contents lists ignored; the bonus section is refused).
'          Returns True with the game column, example row, the level's row span and a "sheet, level"
'          description; False with strMsg saying why (strCmd heads the message).
Private Function LocateLevel(ByVal wsWork As Worksheet, ByVal strCmd As String, ByRef lngGameCol As Long, _
                             ByRef lngExRow As Long, ByRef lngTop As Long, ByRef lngBottom As Long, _
                             ByRef strWhere As String, ByRef strMsg As String) As Boolean

    ' --- CONSTANTS (local to function) ---
    Const MAX_SCAN_ROWS As Long = 1000

    Dim colRows As Collection
    Dim lngLevel As Long
    Dim lngI As Long
    Dim lngLastRow As Long
    Dim lngBonusRow As Long

    On Error GoTo ErrHandler

    If IsExampleLabel(ActiveCell.Value2) Then
        lngGameCol = ActiveCell.Column
        lngExRow = ActiveCell.Row
        lngLastRow = wsWork.Cells(wsWork.Rows.Count, lngGameCol).End(xlUp).Row
        If lngLastRow > lngExRow + MAX_SCAN_ROWS Then lngLastRow = lngExRow + MAX_SCAN_ROWS
        lngTop = lngExRow
        lngBottom = lngLastRow
        strWhere = wsWork.Name & ", " & SafeText(ActiveCell.Value2)
        LocateLevel = True
        GoTo Cleanup
    End If

    lngGameCol = 2
    lngLastRow = wsWork.Cells(wsWork.Rows.Count, 2).End(xlUp).Row
    If lngLastRow < 2 Then
        strMsg = strCmd & ": " & wsWork.Name & " has nothing in column B."
        GoTo Cleanup
    End If
    If IsLevelSheetName(wsWork.Name) Then
        lngTop = 1
        lngBottom = lngLastRow
        strWhere = wsWork.Name
    Else
        Set colRows = LevelMarkerRows(wsWork)
        If colRows Is Nothing Then
            strMsg = strCmd & ": could not read the level headings on " & wsWork.Name & " - see " & LogLocation()
            GoTo Cleanup
        End If
        For lngI = 1 To colRows.Count
            If colRows(lngI) <= ActiveCell.Row Then lngLevel = lngI
        Next lngI
        If lngLevel = 0 Then
            strMsg = strCmd & ": select a cell inside a level (at or below its 'Level #' heading), or its 'Example#' cell."
            GoTo Cleanup
        End If
        lngTop = colRows(lngLevel)
        If lngLevel < colRows.Count Then
            lngBottom = colRows(lngLevel + 1) - 1
        Else
            ' The last level ends where a bonus section starts.
            lngBottom = lngLastRow
            lngBonusRow = BonusStartRow(wsWork, lngTop)
            If lngBonusRow > 0 Then
                If ActiveCell.Row >= lngBonusRow Then
                    strMsg = strCmd & ": that is the bonus section - select a cell inside a level."
                    GoTo Cleanup
                End If
                lngBottom = lngBonusRow - 1
            End If
        End If
        strWhere = wsWork.Name & ", " & SafeText(wsWork.Cells(lngTop, 2).Value2)
    End If

    ' The level's example row ("Example3" / "Example 3", preferring one with an Answer header).
    lngExRow = FindExampleRow(wsWork, lngTop, lngBottom)
    If lngExRow = 0 Then
        strMsg = strCmd & ": no 'Example#' row found in column B for " & strWhere & "."
        GoTo Cleanup
    End If
    LocateLevel = True

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strMsg = strCmd & " failed: " & Err.Description
    If LogError("LocateLevel", Err.Number, Err.Description) Then strMsg = strMsg & " - see " & LogLocation()
    LocateLevel = False
    Resume Cleanup
End Function

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Go To Example
' Description:            Goes to the level's example row, two cells right of its last input, ready to solve
' Macro Expression:       modDataTable.GoToExample()
' Generated:              2026-09-24 (replaces Select Example And Questions, Jaq)
'----------------------------------------------------------------------------------------------------
' Purpose: From anywhere in a level, select the cell two columns right of the level's last input on its
'          example row: where Jaq starts a live solve. Finds the level exactly as Create Data Table does
'          (LocateLevel) and the inputs by the one input rule (LevelInputColumns). Scrolls to it if it is
'          off screen. Selecting is the purpose of the command.
Public Sub GoToExample()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "GoToExample"
    Const CMD_TITLE As String = "Go To Example"

    Dim wsWork      As Worksheet
    Dim colIn       As Collection
    Dim rngLand     As Range
    Dim lngGameCol  As Long
    Dim lngExRow    As Long
    Dim lngTop      As Long
    Dim lngBottom   As Long
    Dim lngAnsCol   As Long
    Dim lngCol      As Long
    Dim strWhere    As String
    Dim strMsg      As String
    Dim strErr      As String

    On Error GoTo ErrHandler

    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = CMD_TITLE & ": select a cell in a level first."
        GoTo Cleanup
    End If
    Set wsWork = ActiveSheet
    If Not LocateLevel(wsWork, CMD_TITLE, lngGameCol, lngExRow, lngTop, lngBottom, strWhere, strMsg) Then GoTo Cleanup

    Set colIn = LevelInputColumns(wsWork, lngGameCol, lngExRow, lngAnsCol)
    If colIn Is Nothing Then
        strMsg = CMD_TITLE & ": could not read the inputs on the example row - see " & LogLocation()
        GoTo Cleanup
    End If
    If colIn.Count > 0 Then
        lngCol = colIn(colIn.Count) + 2
    Else
        lngCol = lngGameCol + 2
    End If

    Set rngLand = wsWork.Cells(lngExRow, lngCol)
    rngLand.Select
    ShowBlock rngLand, rngLand
    strMsg = CMD_TITLE & " (" & strWhere & "): " & rngLand.Address(False, False) & ", two right of the last input on " & _
             SafeText(wsWork.Cells(lngExRow, lngGameCol).Value2) & "."

Cleanup:
    On Error Resume Next
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$(CMD_TITLE & " failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Link Answer Cell
' Description:            Points the level's data table ANSWER cell at the active cell (your calculation's output); then run RDT
' Macro Expression:       modDataTable.LinkAnswerCell()
' Generated:              2026-09-24 (CompBot's own take on A-ZTraining's ANS, Jaq)
'----------------------------------------------------------------------------------------------------
' Purpose: The step between Create Data Table and Run Data Table: stand on the cell holding the example
'          calculation's OUTPUT and run this; the ANSWER cell of THIS level's block (3 rows below the
'          block's input cell, 1 column right) becomes =that cell. The level is found exactly as Create
'          Data Table finds it (LocateLevel), so on a Case sheet with several blocks the right one is
'          used; on an L## sheet it is the sheet's block. The active cell stays where it is.
'          A-ZTraining's ANS searched the sheet for the first green ANSWER cell (an Excel What-If table)
'          and left the results copied; this one works on CompBot's own block and copies nothing.
Public Sub LinkAnswerCell()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "LinkAnswerCell"
    Const CMD_TITLE As String = "Link Answer Cell"

    Dim wsWork      As Worksheet
    Dim rngOutput   As Range
    Dim rngZone     As Range
    Dim rngInput    As Range
    Dim rngAnswer   As Range
    Dim blnFailed   As Boolean
    Dim lngGameCol  As Long
    Dim lngExRow    As Long
    Dim lngTop      As Long
    Dim lngBottom   As Long
    Dim strWhere    As String
    Dim strFound    As String
    Dim strMsg      As String
    Dim strErr      As String

    On Error GoTo ErrHandler

    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = CMD_TITLE & ": stand on your calculation's output cell first."
        GoTo Cleanup
    End If
    Set wsWork = ActiveSheet
    Set rngOutput = ActiveCell
    If Not LocateLevel(wsWork, CMD_TITLE, lngGameCol, lngExRow, lngTop, lngBottom, strWhere, strMsg) Then GoTo Cleanup

    ' This level's block: on a level sheet any block is the level's; elsewhere only one whose input
    ' cell lies in the level's rows (the same zone rule as Create Data Table).
    If IsLevelSheetName(wsWork.Name) Then
        Set rngZone = wsWork.Cells
    Else
        Set rngZone = wsWork.Range(wsWork.Cells(lngTop, 1), wsWork.Cells(lngBottom, wsWork.Columns.Count))
    End If
    Set rngInput = FindInputCell(wsWork, rngOutput, CMD_TITLE, strFound, rngZone, blnFailed)
    If blnFailed Then
        strMsg = strFound
        GoTo Cleanup
    End If
    If rngInput Is Nothing Then
        strMsg = CMD_TITLE & " (" & strWhere & "): this level has no data table block yet. Run Create Data Table (CDT) first."
        GoTo Cleanup
    End If

    Set rngAnswer = rngInput.Offset(m_FORMULA_OFFSET_ROWS, 1)
    ' The whole block: input row down to the last game, game, answer and SIDE columns (as Link Side Cell).
    If Not Application.Intersect(rngOutput, rngInput.Resize(m_BODY_OFFSET_ROWS + CountGames(rngInput.Offset(m_BODY_OFFSET_ROWS, 0)), _
                                                            2 + SideColumnCount(rngInput))) Is Nothing Then
        strMsg = CMD_TITLE & ": stand on your calculation's OUTPUT cell, not on the block itself."
        GoTo Cleanup
    End If
    rngAnswer.Formula = "=" & rngOutput.Address(True, True)
    strMsg = CMD_TITLE & " (" & strWhere & "): ANSWER " & rngAnswer.Address(False, False) & " = " & _
             rngOutput.Address(False, False) & ". Now run RDT."

Cleanup:
    On Error Resume Next
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$(CMD_TITLE & " failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub

'--------------------------------------------< OA Robot >--------------------------------------------
' Command Name:           Link Side Cell
' Description:            Adds a SIDE column to the level's data table, pointed at the active cell, so RDT also records a second per-game value for a bonus
' Macro Expression:       modDataTable.LinkSideCell()
' Generated:              2026-09-24 (Jaq; spec commandtools\SPEC-side-bonus-column-260924.md)
'----------------------------------------------------------------------------------------------------
' Purpose: Some bonuses need a DIFFERENT per-game number from the same calculation (a count, a per-player
'          score), then a SUM / MAX / COUNTIF over the games. Stand on the cell holding that number and
'          run this: the next SIDE column of THIS level's block (found as Link Answer Cell finds it) is
'          added in the first column right of the block's last column:
'              Check row (input row + 2)   "SIDE k"
'              ANSWER row (input row + 3)  =the active cell, light blue
'              game rows                   #N/A until Run Data Table fills them, alongside the answer
'          Up to m_MAX_SIDES columns. The column must be empty from the Check row to the last game: if it
'          is not, nothing is written in it; an orange note goes in the nearest empty cell ABOVE it
'          instead, saying which cell is in the way. The next successful run clears that note.
'          Never moves the block, never overwrites. The active cell stays where it is.
Public Sub LinkSideCell()

    ' --- CONSTANTS (local to function) ---
    Const PROC_NAME As String = "LinkSideCell"
    Const CMD_TITLE As String = "Link Side Cell"

    Dim wsWork      As Worksheet
    Dim rngOutput   As Range
    Dim rngZone     As Range
    Dim rngInput    As Range
    Dim rngSide     As Range
    Dim rngHead     As Range
    Dim rngBlocker  As Range
    Dim varVals     As Variant
    Dim varForm     As Variant
    Dim blnFailed   As Boolean
    Dim lngGameCol  As Long
    Dim lngExRow    As Long
    Dim lngTop      As Long
    Dim lngBottom   As Long
    Dim lngGames    As Long
    Dim lngSides    As Long
    Dim lngK        As Long
    Dim lngCol      As Long
    Dim lngR        As Long
    Dim strCol      As String
    Dim strNote     As String
    Dim strWhere    As String
    Dim strFound    As String
    Dim strMsg      As String
    Dim strErr      As String

    On Error GoTo ErrHandler

    If TypeName(ActiveSheet) <> "Worksheet" Then
        strMsg = CMD_TITLE & ": stand on the cell holding the side value first."
        GoTo Cleanup
    End If
    Set wsWork = ActiveSheet
    Set rngOutput = ActiveCell
    If Not LocateLevel(wsWork, CMD_TITLE, lngGameCol, lngExRow, lngTop, lngBottom, strWhere, strMsg) Then GoTo Cleanup

    ' This level's block - the same zone rule as Link Answer Cell.
    If IsLevelSheetName(wsWork.Name) Then
        Set rngZone = wsWork.Cells
    Else
        Set rngZone = wsWork.Range(wsWork.Cells(lngTop, 1), wsWork.Cells(lngBottom, wsWork.Columns.Count))
    End If
    Set rngInput = FindInputCell(wsWork, rngOutput, CMD_TITLE, strFound, rngZone, blnFailed)
    If blnFailed Then
        strMsg = strFound
        GoTo Cleanup
    End If
    If rngInput Is Nothing Then
        strMsg = CMD_TITLE & " (" & strWhere & "): this level has no data table block yet. Run Create Data Table (CDT) first."
        GoTo Cleanup
    End If

    lngGames = CountGames(rngInput.Offset(m_BODY_OFFSET_ROWS, 0))
    If lngGames = 0 Then
        strMsg = CMD_TITLE & ": no game numbers below " & rngInput.Address(False, False) & "."
        GoTo Cleanup
    End If
    lngSides = SideColumnCount(rngInput)

    ' At the cap there is no new column, so say that first.
    If lngSides >= m_MAX_SIDES Then
        strMsg = CMD_TITLE & ": this block already has " & m_MAX_SIDES & " SIDE columns, the most it takes."
        GoTo Cleanup
    End If
    ' The block, INCLUDING the column the new SIDE would take: a head pointing into its own column
    ' would be circular, or overwritten by the label / #N/A body.
    If Not Application.Intersect(rngOutput, rngInput.Resize(m_BODY_OFFSET_ROWS + lngGames, 3 + lngSides)) Is Nothing Then
        strMsg = CMD_TITLE & ": stand on the cell in YOUR calculation that holds the side value, not on the block itself."
        GoTo Cleanup
    End If
    If wsWork.ProtectContents Then
        strMsg = CMD_TITLE & ": " & wsWork.Name & " is protected - unprotect it first."
        GoTo Cleanup
    End If

    lngK = lngSides + 1
    lngCol = rngInput.Column + 1 + lngK
    If lngCol > wsWork.Columns.Count Then
        strMsg = CMD_TITLE & ": no column left on the sheet for SIDE " & lngK & "."
        GoTo Cleanup
    End If
    strCol = ColumnLetters(wsWork, lngCol)

    ' The new column, Check row down to the last game, must be empty: one read of values and formulas.
    Set rngSide = wsWork.Range(wsWork.Cells(rngInput.Row + 2, lngCol), _
                               wsWork.Cells(rngInput.Row + m_FORMULA_OFFSET_ROWS + lngGames, lngCol))
    varVals = rngSide.Value2
    varForm = rngSide.Formula
    For lngR = 1 To UBound(varVals, 1)
        If Not IsEmpty(varVals(lngR, 1)) Or Len(CStr(varForm(lngR, 1))) > 0 Then
            Set rngBlocker = rngSide.Cells(lngR, 1)
            Exit For
        End If
    Next lngR
    If rngBlocker Is Nothing Then
        If IsNull(rngSide.MergeCells) Then
            Set rngBlocker = rngSide.Cells(1, 1)
        ElseIf rngSide.MergeCells Then
            Set rngBlocker = rngSide.Cells(1, 1)
        End If
    End If

    If Not rngBlocker Is Nothing Then
        ' Refuse, and say so on the sheet above the column (Jaq, 2026-09-24).
        strNote = m_NOTE_PREFIX & lngK & ": " & rngBlocker.Address(False, False) & " is in use. Clear " & _
                  rngSide.Address(False, False) & ", or move your calculation, then run LSC again."
        If WriteNoRoomNote(wsWork, lngCol, rngInput.Row + 1, rngInput.Row - 1, strNote) Then
            strMsg = CMD_TITLE & ": no room for SIDE " & lngK & " in column " & strCol & " (" & _
                     rngBlocker.Address(False, False) & " is in use) - nothing linked, see the orange note."
        Else
            strMsg = CMD_TITLE & ": no room for SIDE " & lngK & " in column " & strCol & " (" & _
                     rngBlocker.Address(False, False) & " is in use) - nothing linked. Clear " & _
                     rngSide.Address(False, False) & " or move your calculation."
        End If
        GoTo Cleanup
    End If

    ' Write it: label, head, #N/A body. Then clear any old no-room note above the column.
    rngSide.Cells(1, 1).Value2 = m_SIDE_PREFIX & CStr(lngK)
    Set rngHead = rngSide.Cells(2, 1)
    rngHead.Formula = "=" & rngOutput.Address(True, True)
    rngHead.Interior.Color = m_SIDE_FILL
    rngSide.Offset(2, 0).Resize(lngGames, 1).Value2 = CVErr(xlErrNA)
    ClearSideNotes wsWork, lngCol, rngInput.Row + 1, rngInput.Row - 1

    strMsg = CMD_TITLE & " (" & strWhere & "): SIDE " & lngK & " " & rngHead.Address(False, False) & " = " & _
             rngOutput.Address(False, False) & ". Run RDT: it fills the answer and every SIDE column together."

Cleanup:
    On Error Resume Next
    If Len(strErr) > 0 Then
        Application.StatusBar = Left$(CMD_TITLE & " failed - " & strErr, m_MAX_STATUS)
    ElseIf Len(strMsg) > 0 Then
        Application.StatusBar = Left$(strMsg, m_MAX_STATUS)
    End If
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strErr = Err.Number & ": " & Err.Description
    If LogError(PROC_NAME, Err.Number, strErr) Then strErr = strErr & " - see " & LogLocation()
    Resume Cleanup
End Sub

' Purpose: How many SIDE columns a block has: the run of columns right of the answer column whose Check-row
'          cell (input row + 2) reads "SIDE 1", "SIDE 2", ... in order. 0 if none, or if it cannot be read.
Private Function SideColumnCount(ByVal rngInput As Range) As Long

    Dim ws As Worksheet
    Dim varLabel As Variant
    Dim lngK As Long
    Dim lngCol As Long

    On Error GoTo ErrHandler

    Set ws = rngInput.Parent
    For lngK = 1 To m_MAX_SIDES
        lngCol = rngInput.Column + 1 + lngK
        If lngCol > ws.Columns.Count Then Exit For
        varLabel = ws.Cells(rngInput.Row + 2, lngCol).Value2
        If VarType(varLabel) <> vbString Then Exit For
        If StrComp(Trim$(varLabel), m_SIDE_PREFIX & CStr(lngK), vbTextCompare) <> 0 Then Exit For
        SideColumnCount = lngK
    Next lngK

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    SideColumnCount = 0
    Resume Cleanup
End Function

' Purpose: The name of output column lngJ of a block, for messages: "ANSWER" or "SIDE k".
Private Function OutputTitle(ByVal lngJ As Long) As String
    On Error GoTo ErrHandler
    If lngJ <= 1 Then
        OutputTitle = "ANSWER"
    Else
        OutputTitle = m_SIDE_PREFIX & CStr(lngJ - 1)
    End If
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    OutputTitle = "column " & lngJ
End Function

' Purpose: Column lngJ of a games x columns result array, as a games x 1 array ready to write.
'          The caller's own handler deals with a failure.
Private Function OutputColumn(ByRef varOut() As Variant, ByVal lngJ As Long) As Variant

    Dim varCol() As Variant
    Dim lngI As Long

    On Error GoTo ErrHandler

    ReDim varCol(1 To UBound(varOut, 1), 1 To 1)
    For lngI = 1 To UBound(varOut, 1)
        varCol(lngI, 1) = varOut(lngI, lngJ)
    Next lngI
    OutputColumn = varCol
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Err.Raise Err.Number, "OutputColumn", Err.Description
End Function

' Purpose: A column's letters ("M") from its number.
Private Function ColumnLetters(ByVal ws As Worksheet, ByVal lngCol As Long) As String
    On Error GoTo ErrHandler
    ColumnLetters = Split(ws.Cells(1, lngCol).Address(True, False), "$")(0)
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ColumnLetters = CStr(lngCol)
End Function

' Purpose: Write Link Side Cell's refusal note in burnt orange in the nearest EMPTY, unmerged cell of column
'          lngCol from lngFromRow up to lngFloorRow (the block's own rows above the SIDE range: its Expected,
'          input and header rows), so a note never lands in another level's area. Any older note there is
'          cleared first, so there is only ever one. Returns False if no cell was free or the write failed.
Private Function WriteNoRoomNote(ByVal ws As Worksheet, ByVal lngCol As Long, ByVal lngFromRow As Long, _
                                 ByVal lngFloorRow As Long, ByVal strNote As String) As Boolean

    Dim rngAbove As Range
    Dim varVals As Variant
    Dim varForm As Variant
    Dim lngR As Long

    On Error GoTo ErrHandler

    If lngFloorRow < 1 Then lngFloorRow = 1
    If lngFromRow < lngFloorRow Then GoTo Cleanup
    ClearSideNotes ws, lngCol, lngFromRow, lngFloorRow

    Set rngAbove = ws.Range(ws.Cells(lngFloorRow, lngCol), ws.Cells(lngFromRow, lngCol))
    If lngFromRow = lngFloorRow Then
        ReDim varVals(1 To 1, 1 To 1)
        ReDim varForm(1 To 1, 1 To 1)
        varVals(1, 1) = rngAbove.Value2
        varForm(1, 1) = rngAbove.Formula
    Else
        varVals = rngAbove.Value2
        varForm = rngAbove.Formula
    End If
    For lngR = lngFromRow - lngFloorRow + 1 To 1 Step -1
        If IsEmpty(varVals(lngR, 1)) And Len(CStr(varForm(lngR, 1))) = 0 Then
            If Not ws.Cells(lngFloorRow + lngR - 1, lngCol).MergeCells Then
                With ws.Cells(lngFloorRow + lngR - 1, lngCol)
                    .Value2 = strNote
                    .Font.Color = m_NOTE_COLOUR
                End With
                WriteNoRoomNote = True
                GoTo Cleanup
            End If
        End If
    Next lngR

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "WriteNoRoomNote", Err.Number, Err.Description
    WriteNoRoomNote = False
    Resume Cleanup
End Function

' Purpose: Clear every Link Side Cell refusal note in column lngCol from lngFloorRow to lngToRow (text
'          starting m_NOTE_PREFIX), contents and font colour. Only this block's rows, so another level's
'          note in the same column is left alone. Cosmetic: a failure is logged and otherwise ignored.
Private Sub ClearSideNotes(ByVal ws As Worksheet, ByVal lngCol As Long, ByVal lngToRow As Long, _
                           ByVal lngFloorRow As Long)

    Dim rngAbove As Range
    Dim varVals As Variant
    Dim lngR As Long

    On Error GoTo ErrHandler

    If lngFloorRow < 1 Then lngFloorRow = 1
    If lngToRow < lngFloorRow Then GoTo Cleanup
    Set rngAbove = ws.Range(ws.Cells(lngFloorRow, lngCol), ws.Cells(lngToRow, lngCol))
    If lngToRow = lngFloorRow Then
        ReDim varVals(1 To 1, 1 To 1)
        varVals(1, 1) = rngAbove.Value2
    Else
        varVals = rngAbove.Value2
    End If
    For lngR = 1 To lngToRow - lngFloorRow + 1
        If VarType(varVals(lngR, 1)) = vbString Then
            If Left$(varVals(lngR, 1), Len(m_NOTE_PREFIX)) = m_NOTE_PREFIX Then
                With ws.Cells(lngFloorRow + lngR - 1, lngCol)
                    .ClearContents
                    .Font.ColorIndex = xlColorIndexAutomatic
                End With
            End If
        End If
    Next lngR

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "ClearSideNotes", Err.Number, Err.Description
    Resume Cleanup
End Sub

' Purpose: Where a new data table block goes: level with the example row, at lngFirstCol (two columns
'          right of the last input) if the block's whole footprint is empty there, else the nearest
'          column to the right where it is. The footprint is the block's rows (the header row above the
'          input cell down to the last game) across its lngWidth columns, plus one column to its left,
'          so the block never sits flush against other content. A cell counts as used if it holds a
'          formula or shows a value (so spilled arrays count). Returns Nothing if the sheet has no room
'          or the read fails (logged).
Private Function BlockTarget(ByVal ws As Worksheet, ByVal lngExRow As Long, ByVal lngFirstCol As Long, _
                             ByVal lngWidth As Long, ByVal lngGames As Long) As Range

    Dim rngBand As Range
    Dim rngLast As Range
    Dim varVals As Variant
    Dim varForm As Variant
    Dim blnUsed() As Boolean
    Dim lngTopRow As Long
    Dim lngBotRow As Long
    Dim lngLeft As Long
    Dim lngLastUsed As Long
    Dim lngR As Long
    Dim lngC As Long
    Dim lngCol As Long
    Dim blnClear As Boolean

    On Error GoTo ErrHandler

    lngTopRow = lngExRow - 1
    If lngTopRow < 1 Then lngTopRow = 1
    lngBotRow = lngExRow + m_BODY_OFFSET_ROWS - 1 + lngGames
    If lngBotRow > ws.Rows.Count Then lngBotRow = ws.Rows.Count
    lngLeft = lngFirstCol - 1
    If lngLeft < 1 Then lngLeft = 1

    ' Last used column in the band, from the gap column rightwards.
    Set rngBand = ws.Range(ws.Cells(lngTopRow, lngLeft), ws.Cells(lngBotRow, ws.Columns.Count))
    lngLastUsed = 0
    Set rngLast = rngBand.Find(What:="*", After:=rngBand.Cells(1, 1), LookIn:=xlFormulas, _
                               SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If Not rngLast Is Nothing Then lngLastUsed = rngLast.Column
    Set rngLast = rngBand.Find(What:="*", After:=rngBand.Cells(1, 1), LookIn:=xlValues, _
                               SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If Not rngLast Is Nothing Then
        If rngLast.Column > lngLastUsed Then lngLastUsed = rngLast.Column
    End If
    If lngLastUsed < lngLeft Then
        Set BlockTarget = ws.Cells(lngExRow, lngFirstCol)
        GoTo Cleanup
    End If

    ' One read of the band, then a used / unused flag per column.
    Set rngBand = ws.Range(ws.Cells(lngTopRow, lngLeft), ws.Cells(lngBotRow, lngLastUsed))
    varVals = rngBand.Value2
    varForm = rngBand.Formula
    If Not IsArray(varVals) Then
        ReDim varVals(1 To 1, 1 To 1)
        ReDim varForm(1 To 1, 1 To 1)
        varVals(1, 1) = rngBand.Value2
        varForm(1, 1) = rngBand.Formula
    End If
    ReDim blnUsed(lngLeft To lngLastUsed)
    For lngC = 1 To UBound(varVals, 2)
        For lngR = 1 To UBound(varVals, 1)
            If Not IsEmpty(varVals(lngR, lngC)) Or Len(CStr(varForm(lngR, lngC))) > 0 Then
                blnUsed(lngLeft + lngC - 1) = True
                Exit For
            End If
        Next lngR
    Next lngC

    ' The nearest start column whose gap column and block columns are all unused.
    For lngCol = lngFirstCol To lngLastUsed + 2
        If lngCol + lngWidth - 1 > ws.Columns.Count Then Exit For
        blnClear = True
        For lngC = lngCol - 1 To lngCol + lngWidth - 1
            If lngC >= lngLeft And lngC <= lngLastUsed Then
                If blnUsed(lngC) Then
                    blnClear = False
                    Exit For
                End If
            End If
        Next lngC
        If blnClear Then
            Set BlockTarget = ws.Cells(lngExRow, lngCol)
            GoTo Cleanup
        End If
    Next lngCol

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "BlockTarget", Err.Number, Err.Description
    Set BlockTarget = Nothing
    Resume Cleanup
End Function

' Purpose: The last input cell of a block: the run of XLOOKUP cells right of the input cell that read
'          the game from it. With no inputs, the cell right of the input cell (the old end state).
Private Function LastInputCell(ByVal rngInput As Range) As Range

    Dim ws As Worksheet
    Dim strAddr As String
    Dim strForm As String
    Dim lngCol As Long

    On Error GoTo ErrHandler

    Set ws = rngInput.Parent
    Set LastInputCell = rngInput.Offset(0, 1)
    strAddr = rngInput.Address(True, True)
    lngCol = rngInput.Column + 1
    Do While lngCol <= ws.Columns.Count
        strForm = CStr(ws.Cells(rngInput.Row, lngCol).Formula)
        If InStr(1, strForm, "XLOOKUP(", vbTextCompare) = 0 Then Exit Do
        If Not RefersToCell(strForm, strAddr) Then Exit Do
        Set LastInputCell = ws.Cells(rngInput.Row, lngCol)
        lngCol = lngCol + 1
    Loop

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "LastInputCell", Err.Number, Err.Description
    Set LastInputCell = rngInput.Offset(0, 1)
    Resume Cleanup
End Function

' Purpose: Scroll the active window so the block (its header row down to ANSWER, from the input cell
'          to the landing cell and one column beyond) is on screen. Only scrolls when part of it is
'          off screen, so a block already in view does not jump. Cosmetic: a failure is logged and
'          otherwise ignored.
Private Sub ShowBlock(ByVal rngInput As Range, ByVal rngLand As Range)

    Dim ws As Worksheet
    Dim rngShow As Range
    Dim rngSeen As Range
    Dim lngCol As Long
    Dim lngRow As Long
    Dim lngCancelKey As Long

    On Error GoTo ErrHandler

    ' A scroll lets Excel notice Esc, and this cosmetic step has nothing to stop: no Continue / End / Debug box.
    lngCancelKey = Application.EnableCancelKey
    Application.EnableCancelKey = xlDisabled
    Set ws = rngInput.Parent
    Set rngShow = ws.Range(ws.Cells(rngInput.Row - 1, rngInput.Column), _
                           ws.Cells(rngInput.Row + m_FORMULA_OFFSET_ROWS, rngLand.Column + 1))
    With ActiveWindow
        Set rngSeen = Intersect(.VisibleRange, rngShow)
        If Not rngSeen Is Nothing Then
            If rngSeen.Address = rngShow.Address Then GoTo Cleanup
        End If
        ' Left edge of the block two columns in; header row two rows down.
        lngCol = rngInput.Column - 2
        If lngCol < 1 Then lngCol = 1
        lngRow = rngInput.Row - 3
        If lngRow < 1 Then lngRow = 1
        If rngShow.Column < .VisibleRange.Column Or _
           rngShow.Column + rngShow.Columns.Count > .VisibleRange.Column + .VisibleRange.Columns.Count Then
            .ScrollColumn = lngCol
        End If
        If rngShow.Row < .VisibleRange.Row Or _
           rngShow.Row + rngShow.Rows.Count > .VisibleRange.Row + .VisibleRange.Rows.Count Then
            .ScrollRow = lngRow
        End If
    End With

Cleanup:
    Application.EnableCancelKey = lngCancelKey
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "ShowBlock", Err.Number, Err.Description
    Resume Cleanup
End Sub

' Purpose: The sheet a link formula such as ='L01'!$E$14 or =L01!E14 points at, or "".
Private Function LinkedSheetName(ByVal strFormula As String) As String

    Dim lngBang As Long
    Dim strSheet As String

    On Error GoTo ErrHandler

    If Left$(strFormula, 1) <> "=" Then GoTo Cleanup
    lngBang = InStr(1, strFormula, "!")
    If lngBang = 0 Then GoTo Cleanup
    strSheet = Mid$(strFormula, 2, lngBang - 2)
    If Left$(strSheet, 1) = "'" And Right$(strSheet, 1) = "'" And Len(strSheet) >= 2 Then
        strSheet = Replace(Mid$(strSheet, 2, Len(strSheet) - 2), "''", "'")
    End If
    ' A plain link only - a formula with functions or operators before the "!" is not a link.
    If strSheet Like "*[(,+*/&=<>]*" Then GoTo Cleanup
    LinkedSheetName = strSheet

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LinkedSheetName = vbNullString
    Resume Cleanup
End Function

' Purpose: The hidden sheet-level name that remembers this input cell's "Example#" label, or Nothing.
'          The name REFERS TO the input cell (so it follows the cell when rows or columns move) and
'          keeps the label in its Comment. Found by where it points, not by its own text, so a stale
'          name left at the same address by another block can never be picked up.
Private Function LabelNameFor(ByVal rngInput As Range) As Name

    Dim nmAny As Name
    Dim rngRef As Range

    On Error GoTo ErrHandler

    For Each nmAny In rngInput.Parent.Names
        If InStr(1, nmAny.Name, m_LABEL_PREFIX, vbTextCompare) > 0 Then
            Set rngRef = Nothing
            ' Probe: a name whose target was deleted has no RefersToRange.
            On Error Resume Next
            Set rngRef = nmAny.RefersToRange
            On Error GoTo ErrHandler
            If Not rngRef Is Nothing Then
                If rngRef.Parent Is rngInput.Parent And rngRef.Address = rngInput.Address Then
                    Set LabelNameFor = nmAny
                    Exit Function
                End If
            End If
        End If
    Next nmAny
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Set LabelNameFor = Nothing
End Function

' Purpose: The block's "Example#" label: the input cell's text if it still holds it, else the
'          remembered label, else "".
Private Function ExampleLabel(ByVal rngInput As Range) As String

    Dim nmLabel As Name

    On Error GoTo ErrHandler

    If VarType(rngInput.Value2) = vbString Then
        ExampleLabel = rngInput.Value2
        Exit Function
    End If

    Set nmLabel = LabelNameFor(rngInput)
    If Not nmLabel Is Nothing Then ExampleLabel = nmLabel.Comment
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ExampleLabel = vbNullString
End Function

' Purpose: Make sure the block's "Example#" label is remembered before a game overwrites it.
'          Returns True when the label is safely remembered (already, or now); False if not - the
'          caller must then leave the input cell alone.
Private Function RememberLabel(ByVal rngInput As Range) As Boolean

    Dim nmLabel As Name
    Dim strSheet As String
    Dim strBase As String
    Dim strName As String
    Dim lngN As Long

    On Error GoTo ErrHandler

    If VarType(rngInput.Value2) <> vbString Then
        ' A game is already loaded: fine only if the label was remembered earlier.
        RememberLabel = Not (LabelNameFor(rngInput) Is Nothing)
        Exit Function
    End If

    Set nmLabel = LabelNameFor(rngInput)
    If nmLabel Is Nothing Then
        ' A name with this text may already exist for another block that has since moved (rows were
        ' inserted) - Names.Add would silently re-point it. Pick an unused name instead.
        strBase = m_LABEL_PREFIX & Replace(rngInput.Address(False, False), "$", "")
        strName = strBase
        lngN = 1
        Do While SheetNameExists(rngInput.Parent, strName)
            lngN = lngN + 1
            strName = strBase & "_" & lngN
        Loop
        strSheet = Replace(rngInput.Parent.Name, "'", "''")
        Set nmLabel = rngInput.Parent.Names.Add(Name:=strName, _
                                                RefersTo:="='" & strSheet & "'!" & rngInput.Address(True, True), _
                                                Visible:=False)
    End If
    nmLabel.Comment = CStr(rngInput.Value2)
    RememberLabel = (nmLabel.Comment = CStr(rngInput.Value2))
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    LogError "RememberLabel", Err.Number, Err.Description
    RememberLabel = False
End Function

' Purpose: True if WS has a sheet-level name with exactly this text (Worksheet.Names reports them as
'          "'Sheet'!Name" or "Sheet!Name").
Private Function SheetNameExists(ByVal ws As Worksheet, ByVal strName As String) As Boolean

    Dim nmAny As Name
    Dim strFull As String

    On Error GoTo ErrHandler

    For Each nmAny In ws.Names
        strFull = nmAny.Name
        If InStr(1, strFull, "!") > 0 Then strFull = Mid$(strFull, InStrRev(strFull, "!") + 1)
        If StrComp(strFull, strName, vbTextCompare) = 0 Then
            SheetNameExists = True
            GoTo Cleanup
        End If
    Next nmAny

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    SheetNameExists = False
    Resume Cleanup
End Function

' Purpose: Remove the remembered label once the input cell holds it again, so no hidden names pile up.
Private Sub ForgetLabel(ByVal rngInput As Range)

    Dim nmLabel As Name

    On Error GoTo ErrHandler

    Set nmLabel = LabelNameFor(rngInput)
    If Not nmLabel Is Nothing Then nmLabel.Delete
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
End Sub

' Purpose: " Example check: MATCH." from the Check row Create Data Table puts above the table,
'          or "" for a block built before the check existed.
Private Function ExampleCheckText(ByVal rngInput As Range) As String

    Dim rngLabel As Range

    On Error GoTo ErrHandler

    Set rngLabel = rngInput.Offset(2, 0)
    If VarType(rngLabel.Value2) = vbString Then
        If rngLabel.Value2 = "Check" Then
            ExampleCheckText = " Example check: " & SafeText(rngLabel.Offset(0, 1).Value2) & "."
        End If
    End If
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ExampleCheckText = vbNullString
End Function

' Purpose: A value as text, with error values shown as "#error".
Private Function SafeText(ByVal varValue As Variant) As String
    On Error GoTo ErrHandler
    If IsError(varValue) Then
        SafeText = "#error"
    Else
        SafeText = CStr(varValue)
    End If
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    SafeText = vbNullString
End Function

' Purpose: Decide Run Data Table's per-game recalc scope. Returns m_SCOPE_SHEET when recalculating only
'          wsCalc is proven to give the same answers as a full recalculation AND is worth it, else
'          m_SCOPE_FULL. strWhy says which, and why (shown on the StatusBar).
'          rngFormula is the whole output row (ANSWER and any SIDE heads): the probes compare every cell
'          of it and the structural scan follows the precedents of all of them, because a side output
'          can depend on a sheet the answer does not.
'            1. First probe, and worth it? - game 1 is calculated in full (timed: the loop's per-game full
'               cost), the input is parked on a sentinel value and calculated in full, then game 1 is
'               read again with a sheet-only recalculation (timed). The two answers must agree. What the
'               loop would save, less the second probe, is the budget for step 2; if it does not beat
'               SCAN_ALLOWANCE the full recalc is used - a light level gains nothing.
'            2. Structural - CrossSheetFeedback: nothing the solve depends on (on other sheets, followed
'               sheet to sheet) reads back from wsCalc, and nothing on that path is out of the scan's
'               sight (INDIRECT, another workbook, a sheet reference it cannot resolve). This catches a
'               helper that only matters for some games, which the two probes would miss. It gives up,
'               and gives full, once it runs past the budget.
'            3. Second probe - the last game, the same way.
'          The sentinel parking means any stale cell elsewhere holds the same known state during the
'          sheet-only probes as during the loop (the sheet-only steps never touch other sheets).
'          Esc (error 18) is passed up to Run Data Table; any other error is logged and gives full.
'          Leaves the input cell holding the game last probed and other sheets parked - the loop overwrites
'          the input, and Run Data Table recalculates in full on every way out.
Private Function ChooseRecalcScope(ByVal wsCalc As Worksheet, ByVal rngInput As Range, _
                                   ByVal rngFormula As Range, ByVal varGames As Variant, _
                                   ByRef strWhy As String) As Long

    ' --- CONSTANTS (local to function) ---
    Const MIN_GAMES As Long = 4             ' below this the check can never pay for itself
    Const SCAN_ALLOWANCE As Double = 0.25   ' seconds the structural scan may need on a large sheet

    Dim lngCount As Long
    Dim lngPick As Long
    Dim lngI As Long
    Dim varSheet As Variant
    Dim varFull As Variant
    Dim strVia As String
    Dim dblT0 As Double
    Dim dblT1 As Double
    Dim dblSheetSecs As Double
    Dim dblFullSecs As Double
    Dim dblBudget As Double
    Dim blnFullDone As Boolean

    On Error GoTo ErrHandler

    ChooseRecalcScope = m_SCOPE_FULL
    lngCount = UBound(varGames, 1)
    If lngCount < MIN_GAMES Then
        strWhy = "full - too few games to gain from a sheet-only recalc"
        GoTo Cleanup
    End If

    For lngPick = 1 To 2
        If lngPick = 1 Then lngI = 1 Else lngI = lngCount

        ' The true answer, from a full recalculation.
        rngInput.Value2 = varGames(lngI, 1)
        dblT0 = HighResSeconds()
        blnFullDone = CalculateToDone()
        dblT1 = HighResSeconds()
        If dblT0 < 0 Or dblT1 < 0 Then
            strWhy = "full - no high-resolution timer to size the check"
            GoTo Cleanup
        End If
        If lngPick = 1 Then dblFullSecs = dblT1 - dblT0
        If Not blnFullDone Then
            strWhy = "full - calculation did not finish"
            GoTo Cleanup
        End If
        varFull = rngFormula.Value2

        ' Park everything on the sentinel, then read the same game with a sheet-only recalculation.
        If Not ParkOnSentinel(rngInput, m_CLEAR_VALUE) Then
            strWhy = "full - calculation did not finish"
            GoTo Cleanup
        End If
        rngInput.Value2 = varGames(lngI, 1)
        ' No CalculationState test after the sheet-only calculation: it reads "pending" whenever
        ' anything outside wsCalc is dirty. Interrupt keys are off, so it always runs to the end.
        dblT0 = HighResSeconds()
        wsCalc.Calculate
        dblT1 = HighResSeconds()
        If dblT0 < 0 Or dblT1 < 0 Then
            strWhy = "full - no high-resolution timer to size the check"
            GoTo Cleanup
        End If
        If lngPick = 1 Then dblSheetSecs = dblT1 - dblT0
        varSheet = rngFormula.Value2

        If Not SameValues(varSheet, varFull) Then
            strWhy = "full - game " & SafeText(varGames(lngI, 1)) & " differs on a sheet-only recalc"
            GoTo Cleanup
        End If

        If lngPick = 1 Then
            ' Worth it? What the loop would save, less the second probe, is the scan's budget.
            dblBudget = lngCount * (dblFullSecs - dblSheetSecs) - (2 * dblFullSecs + dblSheetSecs)
            If dblBudget <= SCAN_ALLOWANCE Then
                strWhy = "full - this solve recalculates too fast to gain from a sheet-only recalc"
                GoTo Cleanup
            End If

            ' Structural check.
            strVia = CrossSheetFeedback(wsCalc, rngFormula, dblBudget)
            If Len(strVia) > 0 Then
                strWhy = "full - " & strVia
                GoTo Cleanup
            End If
        End If
    Next lngPick

    ChooseRecalcScope = m_SCOPE_SHEET
    strWhy = "sheet only"

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ' Esc: raised again from inside the handler, so it reaches Run Data Table's handler and cancels the run.
    If Err.Number = 18 Then Err.Raise 18
    If LogError("ChooseRecalcScope", Err.Number, Err.Description) Then
        strWhy = "full - the recalc check failed, see " & LogLocation()
    Else
        strWhy = "full - the recalc check failed"
    End If
    ChooseRecalcScope = m_SCOPE_FULL
    Resume Cleanup
End Function

' Purpose: Put the sentinel in the input cell and calculate everything, so every cell that depends on the
'          input holds one known state. Returns False if the calculation did not finish.
Private Function ParkOnSentinel(ByVal rngInput As Range, ByVal dblSentinel As Double) As Boolean

    On Error GoTo ErrHandler

    rngInput.Value2 = dblSentinel
    ParkOnSentinel = CalculateToDone()

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    ParkOnSentinel = False
    Resume Cleanup
End Function

' Purpose: Recalculate after a game is written to the input cell. blnSheetOnly: this sheet only (an error in
'          the output is redone in full, #12, and counted in lngRechecked), else every open workbook until Excel
'          says it is done. blnDirty: mark every formula on the sheet dirty first, for stale cells that no
'          calculation reaches otherwise (#17). Only this sheet is marked: a stale cell on another sheet is not
'          reached. When a full calculation never reports finished, the game is redone from the clear value
'          and kept only if its output settles (SettledRecalc, #20); blnSettled is then set True.
'          Returns False if the output could not be trusted. Esc (error 18) is passed up.
Private Function RecalcGame(ByVal wsCalc As Worksheet, ByVal rngInput As Range, ByVal rngFormula As Range, _
                            ByRef blnLive() As Boolean, ByVal blnSheetOnly As Boolean, ByVal blnDirty As Boolean, _
                            ByRef lngRechecked As Long, ByRef blnSettled As Boolean) As Boolean

    On Error GoTo ErrHandler

    If blnDirty Then wsCalc.UsedRange.Dirty
    If blnSheetOnly Then
        ' CalculationState means nothing after a sheet-only calculation (other workbooks keep it pending).
        wsCalc.Calculate
        RecalcGame = True
        If OutputHasError(rngFormula.Value2, blnLive) Then
            lngRechecked = lngRechecked + 1
            RecalcGame = CalculateToDone()
        End If
    ElseIf Not m_blnNeverDone Then
        RecalcGame = CalculateToDone()
    End If
    If Not RecalcGame Then
        If Not m_blnNeverDone Then
            m_blnNeverDone = True
            m_strNeverState = CalcStateText()
        End If
        RecalcGame = SettledRecalc(wsCalc, rngInput, rngFormula, blnLive)
        If RecalcGame Then blnSettled = True
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    RecalcGame = False
    Resume Cleanup
End Function

' Purpose: The game in rngInput, recalculated without relying on Excel saying the calculation finished. On some
'          machines Application.CalculationState never reaches xlDone although nothing is left to calculate (#20:
'          every game came back #N/A while the example matched). The game starts from the clear value, so the
'          output is seen to move; if any filled column has not moved, the sheet is marked dirty and calculated
'          again. It is kept (True) only if one more calculation leaves it unchanged. Leaves the game in rngInput,
'          on the error path too. Esc (error 18) is passed up.
Private Function SettledRecalc(ByVal wsCalc As Worksheet, ByVal rngInput As Range, ByVal rngFormula As Range, _
                               ByRef blnLive() As Boolean) As Boolean

    Dim varGame  As Variant
    Dim varClear As Variant
    Dim varFirst As Variant
    Dim blnParked As Boolean
    Dim lngErr   As Long
    Dim strDesc  As String

    On Error GoTo ErrHandler

    varGame = rngInput.Value2
    rngInput.Value2 = m_CLEAR_VALUE
    blnParked = True
    Application.Calculate
    varClear = rngFormula.Value2

    rngInput.Value2 = varGame
    blnParked = False
    Application.Calculate
    varFirst = rngFormula.Value2
    If AnyLiveUnmoved(varFirst, varClear, blnLive) Then
        wsCalc.UsedRange.Dirty
        Application.Calculate
        varFirst = rngFormula.Value2
    End If

    Application.Calculate
    SettledRecalc = SameValues(rngFormula.Value2, varFirst)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    ' Kept first: the call below returns with Err cleared.
    lngErr = Err.Number
    strDesc = Err.Description
    ' Put the game back, so no caller reads the clear value's output as this game's.
    If blnParked Then PutValueBack rngInput, varGame
    If lngErr = 18 Then Err.Raise 18
    LogError "SettledRecalc", lngErr, strDesc
    SettledRecalc = False
    Resume Cleanup
End Function

' Purpose: Write varValue into rngCell from an error handler. Never raises.
Private Sub PutValueBack(ByVal rngCell As Range, ByVal varValue As Variant)
    On Error GoTo ErrHandler
    rngCell.Value2 = varValue
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
End Sub

' Purpose: True if any filled column of the output row reads the same in varA and varB (a scalar for a one-cell
'          row, else a 1 x n array). Unsure (an error here) = True, so the caller does the extra dirty recalc.
Private Function AnyLiveUnmoved(ByVal varA As Variant, ByVal varB As Variant, ByRef blnLive() As Boolean) As Boolean

    Dim lngJ As Long

    On Error GoTo ErrHandler

    If IsArray(varA) And IsArray(varB) Then
        For lngJ = LBound(blnLive) To UBound(blnLive)
            If blnLive(lngJ) Then
                If SameResult(varA(1, lngJ), varB(1, lngJ)) Then
                    AnyLiveUnmoved = True
                    Exit For
                End If
            End If
        Next lngJ
    Else
        AnyLiveUnmoved = SameValues(varA, varB)
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    AnyLiveUnmoved = True
    Resume Cleanup
End Function

' Purpose: Excel's calculation mode in a few words, for the StatusBar.
Private Function CalcModeText() As String
    On Error GoTo ErrHandler
    Select Case Application.Calculation
        Case xlCalculationAutomatic:     CalcModeText = "auto"
        Case xlCalculationSemiautomatic: CalcModeText = "auto except tables"
        Case xlCalculationManual:        CalcModeText = "manual"
        Case Else:                       CalcModeText = CStr(Application.Calculation)
    End Select
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    CalcModeText = "unknown"
End Function

' Purpose: Excel's calculation state as a word, for the StatusBar.
Private Function CalcStateText() As String
    On Error GoTo ErrHandler
    Select Case Application.CalculationState
        Case xlDone:        CalcStateText = "done"
        Case xlCalculating: CalcStateText = "calculating"
        Case xlPending:     CalcStateText = "pending"
        Case Else:          CalcStateText = CStr(Application.CalculationState)
    End Select
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    CalcStateText = "unknown"
End Function

' Purpose: True if a recalculation leaves the solve stale (#17): for the first and the last game, the output after
'          the run's normal recalculation is compared with the output after marking the sheet dirty. strWhy says
'          which game showed it. Leaves the input cell holding the last game probed - the loop overwrites it.
'          Esc (error 18) is passed up; any other error is logged and gives False (the loop's own check remains).
Private Function StaleOnRecalc(ByVal wsCalc As Worksheet, ByVal rngInput As Range, ByVal rngFormula As Range, _
                               ByVal varGames As Variant, ByRef blnLive() As Boolean, _
                               ByVal blnSheetOnly As Boolean, ByRef strWhy As String) As Boolean

    Dim lngPick As Long
    Dim lngI As Long
    Dim lngCount As Long
    Dim lngUnused As Long
    Dim blnUnused As Boolean
    Dim varNormal As Variant

    On Error GoTo ErrHandler

    lngCount = UBound(varGames, 1)
    For lngPick = 1 To 2
        If lngPick = 1 Then lngI = 1 Else lngI = lngCount
        If lngPick = 2 And lngCount = 1 Then Exit For
        rngInput.Value2 = varGames(lngI, 1)
        If Not RecalcGame(wsCalc, rngInput, rngFormula, blnLive, blnSheetOnly, False, lngUnused, blnUnused) Then GoTo Cleanup
        varNormal = rngFormula.Value2
        If Not RecalcGame(wsCalc, rngInput, rngFormula, blnLive, blnSheetOnly, True, lngUnused, blnUnused) Then GoTo Cleanup
        If Not SameValues(rngFormula.Value2, varNormal) Then
            strWhy = "stale on game " & SafeText(varGames(lngI, 1))
            StaleOnRecalc = True
            GoTo Cleanup
        End If
    Next lngPick

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    LogError "StaleOnRecalc", Err.Number, Err.Description
    StaleOnRecalc = False
    Resume Cleanup
End Function

' Purpose: A result as Run Data Table writes it. Text gets a leading apostrophe so Excel stores it exactly as it
'          is instead of reading it as if typed (#16: "2-5-00" became a date). Text that already starts with an
'          apostrophe (the ="'"&... workaround) is written as it is, so Excel still takes that apostrophe as the
'          prefix and the stored answer is unchanged from before. Empty text stays empty; numbers, booleans and
'          errors are unchanged.
Public Function AsStored(ByVal varValue As Variant) As Variant

    On Error GoTo ErrHandler

    AsStored = varValue
    If VarType(varValue) = vbString Then
        If Len(varValue) > 0 Then
            If Left$(varValue, 1) <> "'" Then AsStored = "'" & varValue
        End If
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    AsStored = varValue
    Resume Cleanup
End Function

' Purpose: Recalculate every open workbook until Excel reports the calculation finished. Straight after a
'          formula is entered, one pass can stop short when a spill grows past anything calculated before,
'          leaving CalculationState pending and a dependent cell on an error (#12); the next pass finishes
'          it. Returns False if it is still not done after MAX_PASSES. Esc (error 18) is passed up.
Private Function CalculateToDone() As Boolean

    ' --- CONSTANTS (local to function) ---
    Const MAX_PASSES As Long = 4

    Dim lngPass As Long

    On Error GoTo ErrHandler

    For lngPass = 1 To MAX_PASSES
        Application.Calculate
        If Application.CalculationState = xlDone Then
            CalculateToDone = True
            Exit For
        End If
    Next lngPass
    If m_SIM_NEVER_DONE Then CalculateToDone = False

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    CalculateToDone = False
    Resume Cleanup
End Function

' Purpose: True if any filled column of Run Data Table's output row holds an error. varRow is the row's
'          Value2: a scalar when the row is one cell, else a 1-row array. Unsure (an error here) = True,
'          so the caller recalculates in full rather than keeping a doubtful value.
Private Function OutputHasError(ByVal varRow As Variant, ByRef blnLive() As Boolean) As Boolean

    Dim lngJ As Long

    On Error GoTo ErrHandler

    If IsArray(varRow) Then
        For lngJ = LBound(blnLive) To UBound(blnLive)
            If blnLive(lngJ) Then
                If IsError(varRow(1, lngJ)) Then
                    OutputHasError = True
                    Exit For
                End If
            End If
        Next lngJ
    Else
        OutputHasError = IsError(varRow)
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    OutputHasError = True
    Resume Cleanup
End Function

' Purpose: Seconds from the high-resolution performance counter (Timer is too coarse to time one recalc).
'          Returns -1 when the counter is unavailable (e.g. Excel for Mac) - callers must check. Never mixes
'          in Timer, which runs on a different clock.
Private Function HighResSeconds() As Double

    Dim curCount As Currency
    Dim curFreq As Currency

    On Error GoTo ErrHandler

    HighResSeconds = -1
    If QueryPerformanceCounter(curCount) = 0 Then GoTo Cleanup
    If QueryPerformanceFrequency(curFreq) = 0 Then GoTo Cleanup
    If curFreq > 0 Then HighResSeconds = CDbl(curCount) / CDbl(curFreq)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    HighResSeconds = -1
    Resume Cleanup
End Function

' Purpose: Why a sheet-only recalc of wsCalc cannot be trusted for the solve, or "" if it can.
'          The solve is rngFormula and its precedents on wsCalc. The sheets those formulas reference are
'          followed sheet to sheet (a whole sheet's formulas count once it is reached); if any reached
'          sheet references wsCalc, the solve's inputs can change during a game on another sheet, and a
'          sheet-only recalc would read them stale. Links from other sheets that the solve never reaches
'          (answer and score links on the Case or level sheets) do not count.
'          Defined names count in every scope (a sheet-scoped and a global "Rate" are merged - an over-count
'          is safe), including names built on other names; tables count as names; a 3D reference counts
'          every sheet in its span.
'          Anything the scan cannot follow returns a reason instead of "": INDIRECT, another workbook, a
'          sheet reference that does not resolve, a block too large to read, running past dblBudgetSecs,
'          or an error. Esc (error 18) is passed up.
Private Function CrossSheetFeedback(ByVal wsCalc As Worksheet, ByVal rngFormula As Range, _
                                    ByVal dblBudgetSecs As Double) As String

    Dim wbCalc As Workbook
    Dim reRef As Object
    Dim reText As Object
    Dim dicNameText As Object       ' UPPER name -> its RefersTo text, all scopes joined
    Dim dicNameSheets As Object     ' UPPER name or table -> "|KEY|KEY|" sheet keys behind it
    Dim dicReached As Object        ' UPPER sheet name -> True (sheets the solve depends on)
    Dim dicKeys As Object
    Dim dicSheets As Object
    Dim colQueue As Collection
    Dim rngSolve As Range
    Dim rngPrec As Range
    Dim nmAny As Name
    Dim wsAny As Worksheet
    Dim loAny As ListObject
    Dim wsNext As Worksheet
    Dim varKey As Variant
    Dim strName As String
    Dim strCalcUpper As String
    Dim strProblem As String
    Dim dblStart As Double
    Dim lngPass As Long
    Dim blnChanged As Boolean

    On Error GoTo ErrHandler

    dblStart = HighResSeconds()
    Set wbCalc = wsCalc.Parent
    strCalcUpper = UCase$(wsCalc.Name)

    ' 'Sheet name'! or SheetName! - group 1 the quoted form, group 2 the plain form. Either may be a 3D
    ' span (First:Last) or carry a [Book] prefix. The plain form stops at any operator or separator, so
    ' unquoted non-ASCII names are read whole.
    Set reRef = CreateObject("VBScript.RegExp")
    reRef.Global = True
    reRef.Pattern = "(?:'((?:[^']|'')+)'|([^\s'!""(),;:=+\-*/&^<>{}%#$@]+(?::[^\s'!""(),;:=+\-*/&^<>{}%#$@]+)?))!"

    ' String literals, removed before matching ("Total!" in a text is not a reference).
    Set reText = CreateObject("VBScript.RegExp")
    reText.Global = True
    reText.Pattern = """(?:[^""]|"""")*"""

    ' Defined names, every scope, joined by name.
    Set dicNameText = CreateObject("Scripting.Dictionary")
    For Each nmAny In wbCalc.Names
        strName = nmAny.Name
        If InStr(1, strName, "!") > 0 Then strName = Mid$(strName, InStrRev(strName, "!") + 1)
        strName = UCase$(strName)
        If Left$(strName, 6) <> "_XLNM." Then
            If dicNameText.Exists(strName) Then
                dicNameText(strName) = dicNameText(strName) & " " & CStr(nmAny.RefersTo)
            Else
                dicNameText(strName) = CStr(nmAny.RefersTo)
            End If
        End If
    Next nmAny

    ' The sheets each name refers to directly; tables are used like names.
    Set dicNameSheets = CreateObject("Scripting.Dictionary")
    For Each varKey In dicNameText.Keys
        Set dicKeys = CreateObject("Scripting.Dictionary")
        AddSheetKeys CStr(dicNameText(varKey)), reRef, reText, Nothing, dicKeys
        AddNameSheets dicNameSheets, CStr(varKey), dicKeys
    Next varKey
    For Each wsAny In wbCalc.Worksheets
        For Each loAny In wsAny.ListObjects
            dicNameSheets(UCase$(loAny.Name)) = "|" & UCase$(wsAny.Name) & "|"
        Next loAny
    Next wsAny

    ' Names built on names: fold each name's sheets into the names that use it, until nothing changes.
    Do
        blnChanged = False
        lngPass = lngPass + 1
        For Each varKey In dicNameText.Keys
            Set dicKeys = CreateObject("Scripting.Dictionary")
            AddSheetKeys CStr(dicNameText(varKey)), reRef, reText, dicNameSheets, dicKeys
            If AddNameSheets(dicNameSheets, CStr(varKey), dicKeys) Then blnChanged = True
        Next varKey
        If OverBudget(dblStart, dblBudgetSecs) Then
            CrossSheetFeedback = "the recalc check ran out of time"
            GoTo Cleanup
        End If
    Loop While blnChanged And lngPass <= dicNameText.Count

    ' The solve: the ANSWER cell and its precedents on wsCalc. Precedents raises when there are none.
    Set rngSolve = rngFormula
    Set rngPrec = Nothing
    On Error Resume Next
    Set rngPrec = rngFormula.Precedents
    On Error GoTo ErrHandler
    If Not rngPrec Is Nothing Then Set rngSolve = Application.Union(rngFormula, rngPrec)

    ' Sheets the solve references directly.
    Set dicKeys = CreateObject("Scripting.Dictionary")
    strProblem = SolveSheetKeys(rngSolve, reRef, reText, dicNameSheets, dicKeys)
    Set dicSheets = CreateObject("Scripting.Dictionary")
    If Len(strProblem) = 0 Then strProblem = ExpandSheetKeys(wbCalc, wsCalc.Name, dicKeys, dicSheets)
    If Len(strProblem) = 0 And OverBudget(dblStart, dblBudgetSecs) Then strProblem = "the recalc check ran out of time"
    If Len(strProblem) > 0 Then
        CrossSheetFeedback = strProblem
        GoTo Cleanup
    End If

    Set dicReached = CreateObject("Scripting.Dictionary")
    Set colQueue = New Collection
    For Each varKey In dicSheets.Keys
        If varKey <> strCalcUpper And Not dicReached.Exists(varKey) Then
            dicReached(varKey) = True
            colQueue.Add varKey
        End If
    Next varKey

    ' Follow sheet to sheet. Any reached sheet that references wsCalc closes the loop.
    Do While colQueue.Count > 0
        If OverBudget(dblStart, dblBudgetSecs) Then
            CrossSheetFeedback = "the recalc check ran out of time"
            GoTo Cleanup
        End If
        strName = CStr(colQueue(1))
        colQueue.Remove 1
        Set wsNext = FindWorksheet(wbCalc, strName)     ' resolved by ExpandSheetKeys, so it exists

        Set dicKeys = CreateObject("Scripting.Dictionary")
        strProblem = UsedRangeSheetKeys(wsNext, reRef, reText, dicNameSheets, dicKeys)
        Set dicSheets = CreateObject("Scripting.Dictionary")
        If Len(strProblem) = 0 Then strProblem = ExpandSheetKeys(wbCalc, wsNext.Name, dicKeys, dicSheets)
        If Len(strProblem) > 0 Then
            CrossSheetFeedback = strProblem
            GoTo Cleanup
        End If
        If dicSheets.Exists(strCalcUpper) Then
            CrossSheetFeedback = "the solve links through " & wsNext.Name
            GoTo Cleanup
        End If
        For Each varKey In dicSheets.Keys
            If varKey <> strCalcUpper And Not dicReached.Exists(varKey) Then
                dicReached(varKey) = True
                colQueue.Add varKey
            End If
        Next varKey
    Loop

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    LogError "CrossSheetFeedback", Err.Number, Err.Description
    CrossSheetFeedback = "the recalc check hit an unreadable reference"
    Resume Cleanup
End Function

' Purpose: True once dblBudgetSecs have passed since dblStart (a HighResSeconds reading), or if the
'          counter cannot be read.
Private Function OverBudget(ByVal dblStart As Double, ByVal dblBudgetSecs As Double) As Boolean

    Dim dblNow As Double

    On Error GoTo ErrHandler

    dblNow = HighResSeconds()
    OverBudget = (dblNow < 0 Or dblStart < 0 Or dblNow - dblStart > dblBudgetSecs)

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    OverBudget = True
    Resume Cleanup
End Function

' Purpose: Adds the keys of dicKeys to the "|KEY|KEY|" entry for strName in dicNameSheets. Returns True if
'          anything was new. A name with no keys gets no entry (keeps the per-formula name search short).
Private Function AddNameSheets(ByVal dicNameSheets As Object, ByVal strName As String, _
                               ByVal dicKeys As Object) As Boolean

    Dim varKey As Variant
    Dim strList As String

    On Error GoTo ErrHandler

    If dicNameSheets.Exists(strName) Then strList = dicNameSheets(strName) Else strList = "|"
    For Each varKey In dicKeys.Keys
        If InStr(1, strList, "|" & varKey & "|", vbBinaryCompare) = 0 Then
            strList = strList & varKey & "|"
            AddNameSheets = True
        End If
    Next varKey
    If AddNameSheets Then dicNameSheets(strName) = strList

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Err.Raise Err.Number, "AddNameSheets", Err.Description             ' the caller decides (full recalc)
End Function

' Purpose: Adds to dicKeys the sheet keys of the formulas in rngSolve (cells on one sheet). The areas are
'          read in ONE formula read of their bounding block, clipped to the used range, with only the areas'
'          own cells scanned - a solve with thousands of precedent areas still costs one read. Returns ""
'          or the reason the block could not be scanned.
Private Function SolveSheetKeys(ByVal rngSolve As Range, ByVal reRef As Object, ByVal reText As Object, _
                                ByVal dicNameSheets As Object, ByVal dicKeys As Object) As String

    Dim wsSolve As Worksheet
    Dim rngUsed As Range
    Dim rngArea As Range
    Dim varForm As Variant
    Dim blnMark() As Boolean
    Dim lngAreaTop() As Long
    Dim lngAreaLeft() As Long
    Dim lngAreaBottom() As Long
    Dim lngAreaRight() As Long
    Dim lngAreas As Long
    Dim lngA As Long
    Dim lngLastRow As Long
    Dim lngLastCol As Long
    Dim lngTop As Long
    Dim lngLeft As Long
    Dim lngBottom As Long
    Dim lngRight As Long
    Dim lngR As Long
    Dim lngC As Long

    On Error GoTo ErrHandler

    Set wsSolve = rngSolve.Worksheet
    Set rngUsed = wsSolve.UsedRange
    lngLastRow = rngUsed.Row + rngUsed.Rows.Count - 1
    lngLastCol = rngUsed.Column + rngUsed.Columns.Count - 1

    ' Each area clipped to the used range (whole-column precedents such as B:B stop there), and the
    ' bounding block of them all.
    lngAreas = rngSolve.Areas.Count
    ReDim lngAreaTop(1 To lngAreas)
    ReDim lngAreaLeft(1 To lngAreas)
    ReDim lngAreaBottom(1 To lngAreas)
    ReDim lngAreaRight(1 To lngAreas)
    lngTop = lngLastRow + 1
    lngLeft = lngLastCol + 1
    lngA = 0
    For Each rngArea In rngSolve.Areas
        lngA = lngA + 1
        lngAreaTop(lngA) = rngArea.Row
        lngAreaLeft(lngA) = rngArea.Column
        lngAreaBottom(lngA) = rngArea.Row + rngArea.Rows.Count - 1
        lngAreaRight(lngA) = rngArea.Column + rngArea.Columns.Count - 1
        If lngAreaBottom(lngA) > lngLastRow Then lngAreaBottom(lngA) = lngLastRow
        If lngAreaRight(lngA) > lngLastCol Then lngAreaRight(lngA) = lngLastCol
        If lngAreaTop(lngA) <= lngAreaBottom(lngA) And lngAreaLeft(lngA) <= lngAreaRight(lngA) Then
            If lngAreaTop(lngA) < lngTop Then lngTop = lngAreaTop(lngA)
            If lngAreaLeft(lngA) < lngLeft Then lngLeft = lngAreaLeft(lngA)
            If lngAreaBottom(lngA) > lngBottom Then lngBottom = lngAreaBottom(lngA)
            If lngAreaRight(lngA) > lngRight Then lngRight = lngAreaRight(lngA)
        End If
    Next rngArea
    If lngBottom = 0 Then GoTo Cleanup      ' nothing inside the used range

    If CDbl(lngBottom - lngTop + 1) * CDbl(lngRight - lngLeft + 1) > m_SCAN_CELL_LIMIT Then
        SolveSheetKeys = "the solve on " & wsSolve.Name & " spans too many cells to check"
        GoTo Cleanup
    End If

    If lngBottom = lngTop And lngRight = lngLeft Then
        ReDim varForm(1 To 1, 1 To 1)
        varForm(1, 1) = wsSolve.Cells(lngTop, lngLeft).Formula
    Else
        varForm = wsSolve.Range(wsSolve.Cells(lngTop, lngLeft), wsSolve.Cells(lngBottom, lngRight)).Formula
    End If

    ' Mark the areas' own cells, then scan only those.
    ReDim blnMark(1 To lngBottom - lngTop + 1, 1 To lngRight - lngLeft + 1)
    For lngA = 1 To lngAreas
        For lngR = lngAreaTop(lngA) To lngAreaBottom(lngA)
            For lngC = lngAreaLeft(lngA) To lngAreaRight(lngA)
                blnMark(lngR - lngTop + 1, lngC - lngLeft + 1) = True
            Next lngC
        Next lngR
    Next lngA

    For lngR = 1 To UBound(varForm, 1)
        For lngC = 1 To UBound(varForm, 2)
            If blnMark(lngR, lngC) Then
                If Left$(CStr(varForm(lngR, lngC)), 1) = "=" Then
                    AddSheetKeys CStr(varForm(lngR, lngC)), reRef, reText, dicNameSheets, dicKeys
                End If
            End If
        Next lngC
    Next lngR

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Err.Raise Err.Number, "SolveSheetKeys", Err.Description            ' the caller decides (full recalc)
End Function

' Purpose: Adds to dicKeys the sheet keys of every formula in wsScan's used range, in one formula read.
'          Returns "" or the reason the sheet could not be scanned.
Private Function UsedRangeSheetKeys(ByVal wsScan As Worksheet, ByVal reRef As Object, ByVal reText As Object, _
                                    ByVal dicNameSheets As Object, ByVal dicKeys As Object) As String

    Dim rngUsed As Range
    Dim varForm As Variant
    Dim lngR As Long
    Dim lngC As Long

    On Error GoTo ErrHandler

    Set rngUsed = wsScan.UsedRange
    If rngUsed.CountLarge > m_SCAN_CELL_LIMIT Then
        UsedRangeSheetKeys = "the solve reaches " & wsScan.Name & ", too large to check"
        GoTo Cleanup
    End If

    If rngUsed.CountLarge = 1 Then
        ReDim varForm(1 To 1, 1 To 1)
        varForm(1, 1) = rngUsed.Formula
    Else
        varForm = rngUsed.Formula
    End If

    ' Constants come back as their text and are skipped by the "=" test.
    For lngR = 1 To UBound(varForm, 1)
        For lngC = 1 To UBound(varForm, 2)
            If Left$(CStr(varForm(lngR, lngC)), 1) = "=" Then
                AddSheetKeys CStr(varForm(lngR, lngC)), reRef, reText, dicNameSheets, dicKeys
            End If
        Next lngC
    Next lngR

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Err.Raise Err.Number, "UsedRangeSheetKeys", Err.Description        ' the caller decides (full recalc)
End Function

' Purpose: Adds to dicOut the sheet keys (UPPER) one formula or name definition references: each sheet
'          reference as written ("SHEET", "FIRST:LAST" for a 3D span, text with [ ] for another
'          workbook), the keys behind any defined name or table it uses (dicNameSheets may be Nothing), and
'          m_KEY_INDIRECT if it calls INDIRECT. String literals are ignored. ExpandSheetKeys resolves them.
Private Sub AddSheetKeys(ByVal strFormula As String, ByVal reRef As Object, ByVal reText As Object, _
                         ByVal dicNameSheets As Object, ByVal dicOut As Object)

    Dim objMatch As Object
    Dim strText As String
    Dim strUpper As String
    Dim strSheet As String
    Dim strBefore As String
    Dim strAfter As String
    Dim varKey As Variant
    Dim varParts As Variant
    Dim lngPos As Long
    Dim lngP As Long

    On Error GoTo ErrHandler

    strText = reText.Replace(strFormula, """""")
    strUpper = UCase$(strText)

    If InStr(1, strUpper, "INDIRECT(", vbBinaryCompare) > 0 Then dicOut(m_KEY_INDIRECT) = True

    For Each objMatch In reRef.Execute(strText)
        If Len(objMatch.SubMatches(0)) > 0 Then
            strSheet = Replace(objMatch.SubMatches(0), "''", "'")
        Else
            strSheet = objMatch.SubMatches(1)
        End If
        If Len(strSheet) > 0 Then dicOut(UCase$(strSheet)) = True
    Next objMatch

    If Not dicNameSheets Is Nothing Then
        For Each varKey In dicNameSheets.Keys
            lngPos = InStr(1, strUpper, varKey, vbBinaryCompare)
            Do While lngPos > 0
                strBefore = vbNullString
                strAfter = vbNullString
                If lngPos > 1 Then strBefore = Mid$(strUpper, lngPos - 1, 1)
                If lngPos + Len(varKey) <= Len(strUpper) Then strAfter = Mid$(strUpper, lngPos + Len(varKey), 1)
                If Not (strBefore Like "[A-Z0-9_.]") And Not (strAfter Like "[A-Z0-9_.]") Then
                    varParts = Split(Mid$(dicNameSheets(varKey), 2), "|")
                    For lngP = LBound(varParts) To UBound(varParts)
                        If Len(varParts(lngP)) > 0 Then dicOut(varParts(lngP)) = True
                    Next lngP
                    Exit Do
                End If
                lngPos = InStr(lngPos + 1, strUpper, varKey, vbBinaryCompare)
            Loop
        Next varKey
    End If

Cleanup:
    Exit Sub

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Err.Raise Err.Number, "AddSheetKeys", Err.Description              ' the caller decides (full recalc)
End Sub

' Purpose: Resolves the sheet keys found on strWhere (see AddSheetKeys) into dicSheets as UPPER worksheet
'          names - a 3D span adds every worksheet from its first to its last sheet. Returns "" or the reason a
'          key cannot be trusted: INDIRECT, another workbook, or a name that is not a worksheet here.
Private Function ExpandSheetKeys(ByVal wbCalc As Workbook, ByVal strWhere As String, _
                                 ByVal dicKeys As Object, ByVal dicSheets As Object) As String

    Dim varKey As Variant
    Dim strKey As String
    Dim wsFirst As Worksheet
    Dim wsLast As Worksheet
    Dim lngColon As Long
    Dim lngFrom As Long
    Dim lngTo As Long
    Dim lngS As Long

    On Error GoTo ErrHandler

    For Each varKey In dicKeys.Keys
        strKey = CStr(varKey)
        If strKey = m_KEY_INDIRECT Then
            ExpandSheetKeys = "INDIRECT on " & strWhere & " cannot be followed"
            GoTo Cleanup
        End If
        If InStr(1, strKey, "[") > 0 Or InStr(1, strKey, "]") > 0 Then
            ExpandSheetKeys = strWhere & " links to another workbook"
            GoTo Cleanup
        End If

        lngColon = InStr(1, strKey, ":")
        If lngColon > 0 Then
            Set wsFirst = FindWorksheet(wbCalc, Left$(strKey, lngColon - 1))
            Set wsLast = FindWorksheet(wbCalc, Mid$(strKey, lngColon + 1))
        Else
            Set wsFirst = FindWorksheet(wbCalc, strKey)
            Set wsLast = wsFirst
        End If
        If wsFirst Is Nothing Or wsLast Is Nothing Then
            ExpandSheetKeys = strWhere & " has a sheet reference that cannot be resolved (" & strKey & ")"
            GoTo Cleanup
        End If

        If wsFirst.Index <= wsLast.Index Then
            lngFrom = wsFirst.Index
            lngTo = wsLast.Index
        Else
            lngFrom = wsLast.Index
            lngTo = wsFirst.Index
        End If
        For lngS = lngFrom To lngTo
            If TypeName(wbCalc.Sheets(lngS)) = "Worksheet" Then dicSheets(UCase$(wbCalc.Sheets(lngS).Name)) = True
        Next lngS
    Next varKey

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Err.Raise Err.Number, "ExpandSheetKeys", Err.Description           ' the caller decides (full recalc)
End Function

' Purpose: The worksheet called strName in wbCalc (not case sensitive), or Nothing.
Private Function FindWorksheet(ByVal wbCalc As Workbook, ByVal strName As String) As Worksheet

    On Error GoTo ErrHandler

    ' Probe: Worksheets() raises when there is no such sheet.
    On Error Resume Next
    Set FindWorksheet = wbCalc.Worksheets(strName)
    On Error GoTo ErrHandler

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    Set FindWorksheet = Nothing
    Resume Cleanup
End Function

' Purpose: True if two reads of the same output row match: a single cell (a scalar) or a row read as a
'          1 x n array, compared cell by cell with SameResult.
Private Function SameValues(ByVal varA As Variant, ByVal varB As Variant) As Boolean

    Dim lngC As Long

    On Error GoTo ErrHandler

    If IsArray(varA) And IsArray(varB) Then
        If UBound(varA, 2) <> UBound(varB, 2) Then GoTo Cleanup
        For lngC = 1 To UBound(varA, 2)
            If Not SameResult(varA(1, lngC), varB(1, lngC)) Then GoTo Cleanup
        Next lngC
        SameValues = True
    ElseIf Not IsArray(varA) And Not IsArray(varB) Then
        SameValues = SameResult(varA, varB)
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    SameValues = False
    Resume Cleanup
End Function

' Purpose: True if two cell values are the same - numbers, text, booleans, or the same error value.
Private Function SameResult(ByVal varA As Variant, ByVal varB As Variant) As Boolean

    On Error GoTo ErrHandler

    If IsError(varA) Or IsError(varB) Then
        ' CStr of an error value gives e.g. "Error 2042", so equal text means the same error.
        If IsError(varA) And IsError(varB) Then SameResult = (CStr(varA) = CStr(varB))
    ElseIf VarType(varA) = VarType(varB) Then
        SameResult = (varA = varB)
    End If

Cleanup:
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    If Err.Number = 18 Then Err.Raise 18
    SameResult = False
    Resume Cleanup
End Function

' Purpose: Find the input cell of a data table block on WS. A candidate is a cell outside column B
'          with a number 4 rows below it (the first game), a formula or "ANSWER" 3 rows below and
'          1 column right (the formula cell), and EITHER text starting "Example" OR a loaded game
'          number that the lookup cell to its right refers to (e.g. =XLOOKUP($J$2,...)) with at least one
'          of Create Data Table's marks: "Expected", "Check" or the green ANSWER cell (GitHub #38).
'          A loaded game with the lookup but none of the marks is never skipped over: unless the active
'          cell is inside another block, nothing is run and strMsg names the cell.
'          The block holding rngActive wins; with exactly one candidate it is used; with several and
'          the active cell in none of them, nothing is guessed - strMsg asks for a cell inside a block.
'          With rngZone given, only a block whose INPUT CELL lies inside rngZone is returned (the first
'          one found) - used by Solve Level to pick one level's block on a sheet holding several.
'          blnSearchFailed is set True when the search itself raised, so callers need not parse strMsg.
Private Function FindInputCell(ByVal ws As Worksheet, ByVal rngActive As Range, ByVal strCaller As String, _
                               ByRef strMsg As String, Optional ByVal rngZone As Range = Nothing, _
                               Optional ByRef blnSearchFailed As Boolean) As Range

    Dim rngLast As Range
    Dim rngArea As Range
    Dim rngCand As Range
    Dim rngOnly As Range
    Dim varVals As Variant
    Dim varForm As Variant
    Dim lngRows As Long
    Dim lngCols As Long
    Dim lngR As Long
    Dim lngC As Long
    Dim lngGames As Long
    Dim lngCandidates As Long
    Dim blnInput As Boolean
    Dim strAnswer As String
    Dim blnUnmarked As Boolean       ' a loaded game whose block has lost all three marks (GitHub #38)
    Dim strUnmarked As String        ' the first such input cell, for the message

    On Error GoTo ErrHandler

    blnSearchFailed = False

    ' Bound the scan by real content, not UsedRange - whole-row formatting can stretch UsedRange
    ' to column XFD. Anchored at A1 so array indices are sheet row / column numbers.
    Set rngLast = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If rngLast Is Nothing Then GoTo NotFound
    lngRows = rngLast.Row
    Set rngLast = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    lngCols = rngLast.Column
    If lngRows < m_BODY_OFFSET_ROWS + 1 Or lngCols < 4 Then GoTo NotFound

    ' Two reads for the whole area: values for types, formulas for the structure checks.
    Set rngArea = ws.Range(ws.Cells(1, 1), ws.Cells(lngRows, lngCols))
    varVals = rngArea.Value2
    varForm = rngArea.Formula

    For lngR = 1 To lngRows - m_BODY_OFFSET_ROWS
        For lngC = 3 To lngCols - 1
            If IsNumericCell(varVals(lngR + m_BODY_OFFSET_ROWS, lngC)) Then
                blnInput = False
                blnUnmarked = False
                If VarType(varVals(lngR, lngC)) = vbString Then
                    ' Same matching as Create Data Table: spaces ignored, so " Example 3" counts.
                    ' Shared example-word list (English / French / Brazilian Portuguese) rather than
                    ' a hardcoded "Example" - see modCaseSetup.m_EXAMPLE_WORDS.
                    blnInput = (modCaseSetup.ExamplePrefixLen(Replace(varVals(lngR, lngC), " ", "")) > 0)
                ElseIf IsNumericCell(varVals(lngR, lngC)) Then
                    ' A game loaded into the calculation: the lookup to its right refers to exactly this cell, and
                    ' the block carries at least one of Create Data Table's marks. Ordinary number grids with
                    ' absolute references must never match.
                    If RefersToCell(CStr(varForm(lngR, lngC + 1)), ws.Cells(lngR, lngC).Address(True, True)) Then
                        blnInput = HasBlockMark(ws, varVals, lngR, lngC)
                        blnUnmarked = Not blnInput
                    End If
                End If

                If blnUnmarked And Len(strUnmarked) = 0 Then
                    strAnswer = CStr(varForm(lngR + m_FORMULA_OFFSET_ROWS, lngC + 1))
                    If Left$(strAnswer, 1) = "=" Or UCase$(strAnswer) = "ANSWER" Then
                        strUnmarked = ws.Cells(lngR, lngC).Address(False, False)
                    End If
                End If

                If blnInput Then
                    strAnswer = CStr(varForm(lngR + m_FORMULA_OFFSET_ROWS, lngC + 1))
                    If Left$(strAnswer, 1) = "=" Or UCase$(strAnswer) = "ANSWER" Then
                        Set rngCand = ws.Cells(lngR, lngC)
                        If Not rngZone Is Nothing Then
                            If Not Intersect(rngCand, rngZone) Is Nothing Then
                                Set FindInputCell = rngCand
                                Exit Function
                            End If
                            GoTo NextCell
                        End If
                        lngCandidates = lngCandidates + 1
                        Set rngOnly = rngCand
                        lngGames = CountGames(rngCand.Offset(m_BODY_OFFSET_ROWS, 0))
                        ' Inside this block (input row down to the last result; the game and answer
                        ' columns plus any SIDE columns)?
                        If Not Intersect(rngActive, rngCand.Resize(m_BODY_OFFSET_ROWS + lngGames, _
                                                                   2 + SideColumnCount(rngCand))) Is Nothing Then
                            Set FindInputCell = rngCand
                            Exit Function
                        End If
                    End If
                End If
            End If
NextCell:
        Next lngC
    Next lngR

    If Not rngZone Is Nothing Then
        strMsg = strCaller & ": no data table block for this level on " & ws.Name & "."
        Exit Function
    End If

    ' Never run another level because this one was not recognised (GitHub #38).
    If Len(strUnmarked) > 0 Then
        strMsg = strCaller & ": NOTHING RUN. The table at " & strUnmarked & " has a game loaded but no Expected, " & _
                 "Check or green ANSWER cell. Type Expected in the cell under " & strUnmarked & ", or select a cell " & _
                 "in another table."
        Exit Function
    End If

    If lngCandidates = 1 Then
        Set FindInputCell = rngOnly
        Exit Function
    End If
    If lngCandidates > 1 Then
        strMsg = strCaller & ": " & lngCandidates & " data table blocks on " & ws.Name & " - select a cell inside the one to use."
        Exit Function
    End If

NotFound:
    strMsg = strCaller & ": no data table block found on " & ws.Name & " - run Create Data Table first."
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    strMsg = strCaller & ": could not search " & ws.Name & " - " & Err.Number & ": " & Err.Description
    blnSearchFailed = True
    Set FindInputCell = Nothing
End Function

' Purpose: True if the block whose input cell is row lngR, column lngC still carries one of Create Data Table's
'          marks: "Expected" below the input, "Check" two below it, or the green fill on the ANSWER cell
'          (GitHub #38: one overwritten label must not hide the block). Part of FindInputCell; its errors go there.
Private Function HasBlockMark(ByVal ws As Worksheet, ByRef varVals As Variant, ByVal lngR As Long, _
                              ByVal lngC As Long) As Boolean

    If VarType(varVals(lngR + 1, lngC)) = vbString Then
        If varVals(lngR + 1, lngC) = "Expected" Then HasBlockMark = True
    End If
    If VarType(varVals(lngR + 2, lngC)) = vbString Then
        If varVals(lngR + 2, lngC) = "Check" Then HasBlockMark = True
    End If
    If Not HasBlockMark Then
        ' The exact colour, not ColorIndex: ColorIndex reports the NEAREST palette entry, so plain green would pass.
        HasBlockMark = (ws.Cells(lngR + m_FORMULA_OFFSET_ROWS, lngC + 1).Interior.Color = g_ANSWER_GREEN)
    End If
End Function

' Purpose: Count contiguous numeric cells from rngFirst downwards (the game numbers).
'          The bottom limit comes from the real last used row, not End(xlUp), which stops short
'          over filtered or hidden rows.
Private Function CountGames(ByVal rngFirst As Range) As Long

    ' --- CONSTANTS (local to function) ---
    Const MAX_GAMES As Long = 100000

    Dim ws As Worksheet
    Dim rngLast As Range
    Dim lngLast As Long
    Dim varVals As Variant
    Dim lngI As Long

    On Error GoTo ErrHandler

    Set ws = rngFirst.Parent
    If Not IsNumericCell(rngFirst.Value2) Then Exit Function

    Set rngLast = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If rngLast Is Nothing Then Exit Function
    lngLast = rngLast.Row
    If lngLast <= rngFirst.Row Then
        CountGames = 1
        Exit Function
    End If
    If lngLast - rngFirst.Row + 1 > MAX_GAMES Then lngLast = rngFirst.Row + MAX_GAMES - 1

    varVals = rngFirst.Resize(lngLast - rngFirst.Row + 1, 1).Value2
    For lngI = 1 To UBound(varVals, 1)
        If Not IsNumericCell(varVals(lngI, 1)) Then Exit For
        CountGames = lngI
    Next lngI
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    CountGames = 0
End Function

' Purpose: True for a real number (not blank, not text that looks numeric, not an error).
Private Function IsNumericCell(ByVal varValue As Variant) As Boolean
    On Error GoTo ErrHandler
    IsNumericCell = (VarType(varValue) = vbDouble)
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    IsNumericCell = False
End Function

' Purpose: True if formula text refers to exactly strAddress (e.g. "$J$2"): not $J$20 or $J$200,
'          and not the same address on another sheet ('L01'!$J$2).
Private Function RefersToCell(ByVal strFormula As String, ByVal strAddress As String) As Boolean

    Dim lngPos As Long
    Dim strBefore As String
    Dim strAfter As String

    On Error GoTo ErrHandler

    lngPos = InStr(1, strFormula, strAddress, vbTextCompare)
    Do While lngPos > 0
        strBefore = vbNullString
        strAfter = vbNullString
        If lngPos > 1 Then strBefore = Mid$(strFormula, lngPos - 1, 1)
        If lngPos + Len(strAddress) <= Len(strFormula) Then strAfter = Mid$(strFormula, lngPos + Len(strAddress), 1)
        If Not (strAfter Like "[0-9]") And Not (strBefore Like "[A-Za-z0-9!_'.]") Then
            RefersToCell = True
            Exit Function
        End If
        lngPos = InStr(lngPos + 1, strFormula, strAddress, vbTextCompare)
    Loop
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    RefersToCell = False
End Function

' Purpose: True if any cell in rngCheck holds a What-If TABLE() formula. Public so Create Data Table
'          can refuse to build over an old What-If table.
Public Function HasTableFormulas(ByVal rngCheck As Range) As Boolean

    Dim varForm As Variant
    Dim lngI As Long

    On Error GoTo ErrHandler

    If rngCheck.Cells.Count = 1 Then
        HasTableFormulas = (UCase$(Left$(CStr(rngCheck.Formula), 7)) = "=TABLE(")
        Exit Function
    End If

    varForm = rngCheck.Formula
    For lngI = 1 To UBound(varForm, 1)
        If UCase$(Left$(CStr(varForm(lngI, 1)), 7)) = "=TABLE(" Then
            HasTableFormulas = True
            Exit Function
        End If
    Next lngI
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    HasTableFormulas = False
End Function

' Purpose: What will slow Run Data Table down in this workbook, as short text for the StatusBar:
'          live What-If data tables and volatile functions, by sheet, e.g.
'          "data tables on L01, L02; INDIRECT on Calc". "" if nothing found.
'          Every pass recalculates the whole workbook's dirty and volatile cells, so every sheet counts.
Private Function SlowdownsIn(ByVal wbCase As Workbook) As String

    Dim wsAny As Worksheet
    Dim rngForm As Range
    Dim rngArea As Range
    Dim varForm As Variant
    Dim varNames As Variant
    Dim lngI As Long
    Dim lngR As Long
    Dim lngC As Long
    Dim strF As String
    Dim strTables As String
    Dim strVolatile As String
    Dim strFound As String
    Dim blnTable As Boolean

    On Error GoTo ErrHandler

    varNames = Split(m_VOLATILE_LIST, "|")

    For Each wsAny In wbCase.Worksheets
        Set rngForm = Nothing
        ' Probe: SpecialCells raises when the sheet has no formulas.
        On Error Resume Next
        Set rngForm = wsAny.Cells.SpecialCells(xlCellTypeFormulas)
        On Error GoTo ErrHandler

        If Not rngForm Is Nothing Then
            blnTable = False
            strFound = vbNullString
            For Each rngArea In rngForm.Areas
                If rngArea.Cells.Count = 1 Then
                    ReDim varForm(1 To 1, 1 To 1)
                    varForm(1, 1) = rngArea.Formula
                Else
                    varForm = rngArea.Formula
                End If
                For lngR = 1 To UBound(varForm, 1)
                    For lngC = 1 To UBound(varForm, 2)
                        strF = UCase$(CStr(varForm(lngR, lngC)))
                        If Left$(strF, 7) = "=TABLE(" Then blnTable = True
                        For lngI = LBound(varNames) To UBound(varNames)
                            If InStr(1, strF, varNames(lngI), vbBinaryCompare) > 0 Then
                                If InStr(1, "," & strFound & ",", "," & varNames(lngI) & ",", vbBinaryCompare) = 0 Then
                                    If Len(strFound) > 0 Then strFound = strFound & ","
                                    strFound = strFound & varNames(lngI)
                                End If
                            End If
                        Next lngI
                    Next lngC
                Next lngR
            Next rngArea

            If blnTable Then
                If Len(strTables) > 0 Then strTables = strTables & ", "
                strTables = strTables & wsAny.Name
            End If
            If Len(strFound) > 0 Then
                If Len(strVolatile) > 0 Then strVolatile = strVolatile & "; "
                strVolatile = strVolatile & Replace(strFound, "(", "") & " on " & wsAny.Name
            End If
        End If
    Next wsAny

    If Len(strTables) > 0 Then SlowdownsIn = "data tables on " & strTables
    If Len(strVolatile) > 0 Then
        If Len(SlowdownsIn) > 0 Then SlowdownsIn = SlowdownsIn & "; "
        SlowdownsIn = SlowdownsIn & strVolatile
    End If
    Exit Function

ErrHandler:
    If m_DEBUG_MODE Then Stop: Resume
    SlowdownsIn = vbNullString
End Function

