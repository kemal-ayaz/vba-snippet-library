Attribute VB_Name = "libApp"
Option Explicit

' Application-level helpers: performance mode, a simple stopwatch and a yes/no prompt.

Private Type AppState
    Saved As Boolean
    ScreenUpdating As Boolean
    DisplayAlerts As Boolean
    EnableEvents As Boolean
    EnableAnimations As Boolean
    Calculation As XlCalculation
End Type

Private mState As AppState
Private mTimerStart As Double

' Turns off screen updating, alerts, events, animations and automatic calculation.
' The current settings are saved first; PerformanceModeOff puts them back.
Public Sub PerformanceModeOn()
    With Application
        If Not mState.Saved Then
            mState.ScreenUpdating = .ScreenUpdating
            mState.DisplayAlerts = .DisplayAlerts
            mState.EnableEvents = .EnableEvents
            mState.EnableAnimations = .EnableAnimations
            mState.Calculation = .Calculation
            mState.Saved = True
        End If
        .ScreenUpdating = False
        .DisplayAlerts = False
        .EnableEvents = False
        .EnableAnimations = False
        .Calculation = xlCalculationManual
    End With
End Sub

' Restores the settings saved by PerformanceModeOn.
' If nothing was saved, switches everything back to the Excel defaults.
Public Sub PerformanceModeOff()
    With Application
        If mState.Saved Then
            .ScreenUpdating = mState.ScreenUpdating
            .DisplayAlerts = mState.DisplayAlerts
            .EnableEvents = mState.EnableEvents
            .EnableAnimations = mState.EnableAnimations
            .Calculation = mState.Calculation
            mState.Saved = False
        Else
            .ScreenUpdating = True
            .DisplayAlerts = True
            .EnableEvents = True
            .EnableAnimations = True
            .Calculation = xlCalculationAutomatic
        End If
    End With
End Sub

' Template: run long work in performance mode and always restore the settings,
' even when an error stops the macro.
Public Sub PerformanceModeTemplate()
    Dim errNumber As Long
    Dim errText As String

    On Error GoTo CleanUp
    PerformanceModeOn

    ' ... long running work here ...

CleanUp:
    errNumber = Err.Number
    errText = Err.Description
    PerformanceModeOff
    If errNumber <> 0 Then MsgBox errText, vbExclamation, "Error " & errNumber
End Sub

' Starts a simple stopwatch. Read it with ElapsedTime.
Public Sub StartTimer()
    mTimerStart = Timer
End Sub

' Returns the time since StartTimer as hh:mm:ss (works across midnight).
Public Function ElapsedTime() As String
    Dim seconds As Double
    seconds = Timer - mTimerStart
    If seconds < 0 Then seconds = seconds + 86400
    ElapsedTime = Format$(seconds / 86400, "hh:mm:ss")
End Function

' Shows a Yes/No question and returns True when the user clicks Yes.
Public Function AskYesNo(ByVal promptText As String, Optional ByVal dialogTitle As String = "Confirm") As Boolean
    AskYesNo = (MsgBox(promptText, vbQuestion + vbYesNo, dialogTitle) = vbYes)
End Function
