VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Connection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'
' Phantom
'
' Copyright (©) Adrian Smith 2003
'
' This program is free software; you can redistribute it and/or modify it
' under the terms of the GNU General Public License as published by the Free
' Software Foundation; either version 2 of the License, or (at your option)
' any later version.
'
' This program is distributed in the hope that it will be useful, but WITHOUT
' ANY WARRANTY; without even the implied warranty of MERCHANTABILITY or
' FITNESS FOR A PARTICULAR PURPOSE. See the GNU General Public License for
' more details.
'
' You should have received a copy of the GNU General Public License along with
' this program; if not, write to the
'    Free Software Foundation, Inc.,
'    59 Temple Place,
'    Suite 330,
'    Boston,
'    MA 02111-1307
'    USA
'
Option Explicit

Private pMetaData As ConnectionMetaData
Private pStartTime As Date
Private pStartTimeInThisPeriod As Date
Private pEndTime As Date
Private pLatestSecondsRemaining As Double
Private pAlertHasBeenShown As Boolean


Public Sub DoStartupTasks(ConnectionName As String)
    
    'Set the StartTime
    pStartTime = Now
    pStartTimeInThisPeriod = Now
    
    'Read in the saved info from the registry
    GetMetaData ConnectionName
    
End Sub


Public Sub StartNewPeriod(NewPeriod As Integer)
    pStartTimeInThisPeriod = Now
    MetaData.SecondsRemaining = MetaData.FreeSecondsEachMonth
    MetaData.WorkingPeriod = NewPeriod
End Sub


Public Sub DoCleanupTasks()

    'Set the endtime
    pEndTime = Now
    
    'Save the connection stats to the registry
    SaveMetaData
    
    'Save the session to the session log
    SaveSession Me
    
End Sub


Public Property Get MetaData() As ConnectionMetaData
    Set MetaData = pMetaData
End Property


Public Property Set MetaData(ByVal vNewValue As ConnectionMetaData)
    Set pMetaData = vNewValue
End Property


Public Property Get EndTime() As Date
    EndTime = pEndTime
End Property


Public Property Let EndTime(aDate As Date)
    pEndTime = aDate
End Property


Public Property Let StartTime(aDate As Date)
    pStartTime = aDate
End Property


Public Property Get StartTime() As Date
    StartTime = pStartTime
End Property


'Return the number of seconds remaining
Private Function SecondsRemaining(UpUntil As Date) As Double
    Dim SecondsGone As Double
    SecondsGone = DateDiff("s", pStartTimeInThisPeriod, UpUntil)
    SecondsRemaining = MetaData.SecondsRemaining - SecondsGone
End Function


Public Property Get LatestSecondsRemaining() As Double
    LatestSecondsRemaining = pLatestSecondsRemaining
End Property


Public Function TimeRemaining(UpUntil As Date) As String
        
    'Calculate the seconds remaining
    pLatestSecondsRemaining = SecondsRemaining(UpUntil)
    TimeRemaining = SecondsAsHoursMinutesSeconds(pLatestSecondsRemaining)
        
End Function


'Retrieve the ConnectionMetaData from the registry
Private Function GetMetaData(ConnectionName As String)

    'Create a new ConnectionMetaData object
    Set pMetaData = New ConnectionMetaData
    MetaData.Name = ConnectionName
    
    'Read the time remaining from the registry
    MetaData.SecondsRemaining = GetSetting(App.Title, ConnectionName, SECONDS_REMAINING, "0")
    
    'Get the working period
    MetaData.WorkingPeriod = GetSetting(App.Title, ConnectionName, WORKING_PERIOD, Month(Now))
    
    'Get the free seconds each month
    MetaData.FreeSecondsEachMonth = GetSetting(App.Title, ConnectionName, FREE_SECONDS_EACH_MONTH, "0")
    
End Function


'Save the ConnectionMetaData to the registry
Private Function SaveMetaData()
    SaveSetting App.Title, MetaData.Name, SECONDS_REMAINING, SecondsRemaining(pEndTime)
    SaveSetting App.Title, MetaData.Name, WORKING_PERIOD, MetaData.WorkingPeriod
End Function


'Return the time elapsed
Public Function TimeElapsed(UpUntil As Date) As String

    Dim SecondsGone As Double
    Dim hoursGoneStr As String
    Dim minutesGoneStr As String
    Dim secondsGoneStr As String
        
    'Get the total number of seconds elapsed
    SecondsGone = DateDiff("s", pStartTime, UpUntil)
    
    'Build up return String
    hoursGoneStr = lpad(CStr(Int((SecondsGone / 60) / 60)), 2)
    minutesGoneStr = lpad(CStr(Int((SecondsGone - (hoursGoneStr * 60 * 60)) / 60)), 2)
    secondsGoneStr = lpad(CStr(SecondsGone - ((hoursGoneStr * 60 * 60) + (minutesGoneStr * 60))), 2)
    
    TimeElapsed = hoursGoneStr + ":" + minutesGoneStr + ":" + secondsGoneStr

End Function


Public Function ShowAlert(AlertSeconds As Double) As Boolean
    'If we haven't already shown the alert during this session
    If Not pAlertHasBeenShown Then
        If pLatestSecondsRemaining < AlertSeconds Then
            Dim Message As String
            'Two minutes or more remaining
            If pLatestSecondsRemaining > 119 Then
                Message = "Only " & Int(pLatestSecondsRemaining / 60) & " minutes remaining on your " & MetaData.Name & " connection"
            'One to 2 minutes remaining
            ElseIf pLatestSecondsRemaining > 59 And pLatestSecondsRemaining < 120 Then
                Message = "Only " & Int(pLatestSecondsRemaining / 60) & " minute remaining on your " & MetaData.Name & " connection"
            'Less than 1 minute remaining
            ElseIf pLatestSecondsRemaining < 60 And pLatestSecondsRemaining > 0 Then
                Message = "Only " & pLatestSecondsRemaining & " seconds remaining on your " & MetaData.Name & " connection"
            'No time remaining
            Else
                Message = "Free time all used up on your " & MetaData.Name & " connection"
            End If
            
            'Show the error message
            'Turn off always on top if it's on
            Dim OldValueForAlwaysOnTop As Boolean
            OldValueForAlwaysOnTop = frmMain.AlwaysOnTop
            frmMain.AlwaysOnTop = False
            MsgBox Message, vbCritical, App.Title + " Warning"
            pAlertHasBeenShown = True
            frmMain.AlwaysOnTop = OldValueForAlwaysOnTop
            
        End If
    End If
End Function
