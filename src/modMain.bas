Attribute VB_Name = "modMain"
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

'The connection currently being displayed on the Main form
Public ConnectionOnDisplay As Connection

'For playing a WAV file
Public Const SND_FILENAME = &H20000 ' name is a file name
Public Const SND_ASYNC = &H1
Public Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" (ByVal lpszName As String, ByVal hModule As Long, ByVal dwFlags As Long) As Long
'PlaySound "c:\windows\media\notifywav", ByVal 0&, SND_FILENAME Or SND_ASYNC

'This method is used to send a message to a combo box asking it for an item index
Public Declare Function SendMessageByString Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As String) As Long
Public Const CB_FINDSTRINGEXACT = &H158

'Statics for registry entries
Public Const SECONDS_REMAINING = "SecondsRemaining"
Public Const ALWAYS_ON_TOP = "AlwaysOnTop"
Public Const ALERT_MINUTES = "AlertMinutes"
Public Const ENABLE_ALERT = "EnableAlert"
Public Const GENERAL_SECTION = "General"
Public Const WORKING_PERIOD = "WorkingPeriod"
Public Const FREE_SECONDS_EACH_MONTH = "FreeSecondsEachMonth"
Public Const START_WHEN_WINDOWS_STARTS = "StartWhenWindowsStarts"
Public Const START_MINIMISED = "StartMinimised"

'The name of the session log file
Public Const SESSION_FILE = "SessionLog.dat"
'Define the DialupSession type
Public Type DialupSessionStruct
    ConnectionName As String * 32
    ConnectionTime As Date
    DisconnectionTime As Date
    BytesSent As Double
    BytesRecieved As Double
End Type

'Functions to handle windows
Public Declare Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
Public Declare Function GetActiveWindow Lib "user32" () As Long
Public Const SW_MINIMIZE = 6

'Used for setting a form "Always On Top"
Declare Function SetWindowPos& Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long)


'Remove the given item from the given ComboBox
Public Sub RemoveItem(aComboBox As ComboBox, theItem As String)
    Dim ndx As Long
    ndx = SendMessageByString(aComboBox.hwnd, CB_FINDSTRINGEXACT, -1, theItem)
    If ndx <> -1 Then
        aComboBox.RemoveItem ndx
        aComboBox.ListIndex = ndx - 1
    End If
End Sub


'Select the given item
Public Sub SelectItem(aComboBox As ComboBox, theItem As String)
    Dim ndx As Long
    ndx = SendMessageByString(aComboBox.hwnd, CB_FINDSTRINGEXACT, -1, theItem)
    If ndx <> -1 Then
        aComboBox.ListIndex = ndx
    End If
End Sub


'Save the session details
Public Sub SaveSession(aConnection As Connection)

    'Create the record to write to the file
    Dim ds As DialupSessionStruct
    ds.ConnectionName = aConnection.MetaData.Name
    ds.ConnectionTime = aConnection.StartTime
    ds.DisconnectionTime = aConnection.EndTime
    
    'Write the record to the file
    Dim hFile As Long
    Dim totalRecs As Long

    hFile = FreeFile
    Open App.Path + "\" + SESSION_FILE For Random Access Write As #hFile Len = Len(ds)
    totalRecs = LOF(hFile) \ Len(ds)
    Put #hFile, totalRecs + 1, ds

    Close #hFile
    
End Sub


Public Function lpad(aString As String, length As Integer) As String
    While Len(aString) < length
        aString = "0" + aString
    Wend
    lpad = aString
End Function


Public Function SecondsAsHoursMinutesSeconds(Seconds As Double) As String

    Dim AbsSeconds As Double
    Dim HoursStr As String
    Dim MinutesStr As String
    Dim SecondsStr As String
        
    'Build up return String
    AbsSeconds = Abs(Seconds)
    HoursStr = lpad(CStr(Int((AbsSeconds / 60) / 60)), 2)
    MinutesStr = lpad(CStr(Int((AbsSeconds - (HoursStr * 60 * 60)) / 60)), 2)
    SecondsStr = lpad(CStr(AbsSeconds - ((HoursStr * 60 * 60) + (MinutesStr * 60))), 2)
    
    'Put on the - sign if we're in negative numbers
    SecondsAsHoursMinutesSeconds = HoursStr + ":" + MinutesStr + ":" + SecondsStr
    If Seconds < 0 Then
        SecondsAsHoursMinutesSeconds = "-" + SecondsAsHoursMinutesSeconds
    End If
        
End Function


'Convert the given string which in is the format HH:MM:SS into seconds. There may
'or may not be a - sign in front of this string
Public Function HoursMinutesSecondsAsSeconds(HoursMinutesSeconds As String) As Double

    Dim Hours As String
    Dim Minutes As String
    Dim Seconds As String

    'Get the hour part first
    Dim HourSeperatorPos As Integer
    HourSeperatorPos = InStr(1, HoursMinutesSeconds, ":", vbTextCompare)
    If HourSeperatorPos = 0 Then
        Err.Raise 10000, App.Title + ".Connection.HoursMinutesSecondsAsSeconds()", "Cannot find the hour part"
    Else
        Hours = Mid(HoursMinutesSeconds, 1, HourSeperatorPos - 1)
        If Not IsNumeric(Hours) Then
            Err.Raise 10000, App.Title + ".Connection.HoursMinutesSecondsAsSeconds()", "The hours part is not numeric"
        End If
    End If
    
    'Check the minute part
    Dim MinuteSeperatorPos As Integer
    MinuteSeperatorPos = InStr(HourSeperatorPos + 1, HoursMinutesSeconds, ":", vbTextCompare)
    If MinuteSeperatorPos = 0 Then
        Err.Raise 10000, App.Title + ".Connection.HoursMinutesSecondsAsSeconds()", "Cannot find the minute part"
    Else
        Minutes = Mid(HoursMinutesSeconds, HourSeperatorPos + 1, MinuteSeperatorPos - HourSeperatorPos - 1)
        If Not IsNumeric(Minutes) Then
            Err.Raise 10000, App.Title + ".Connection.HoursMinutesSecondsAsSeconds()", "The minutes part is not numeric"
        End If
    End If
    
    'Check the second part
    Seconds = Right(HoursMinutesSeconds, Len(HoursMinutesSeconds) - MinuteSeperatorPos)
    If Not IsNumeric(Seconds) Then
        Err.Raise 10000, App.Title + ".Connection.HoursMinutesSecondsAsSeconds()", "The seconds part is not numeric"
    End If

    'If the string passed in was negative but with zero hours then manually
    'set the seconds to - (because -0 = +0)
    HoursMinutesSecondsAsSeconds = CDbl(Seconds) + (CDbl(Minutes) * 60) + (CDbl(Hours) * 60 * 60)
    If Left(HoursMinutesSeconds, 1) = "-" And CDbl(Hours) = 0 Then
        HoursMinutesSecondsAsSeconds = HoursMinutesSecondsAsSeconds * -1
    End If
    
End Function


Public Sub Minimize()
    ShowWindow GetActiveWindow, SW_MINIMIZE
    frmMain.Form_Resize
End Sub


Public Sub SaveASession()
    Dim aConnection As Connection
    Set aConnection = New Connection
    Set aConnection.MetaData = New ConnectionMetaData
    aConnection.MetaData.Name = "UTVip XL"
    aConnection.StartTime = #10/1/2003 8:23:19 PM#
    aConnection.EndTime = #10/1/2003 8:53:19 PM#
    SaveSession aConnection
End Sub
