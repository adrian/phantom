VERSION 5.00
Begin VB.Form frmConfig 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Configuration"
   ClientHeight    =   5775
   ClientLeft      =   2565
   ClientTop       =   1500
   ClientWidth     =   3750
   Icon            =   "frmConfig.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5775
   ScaleWidth      =   3750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkStartMinimised 
      Caption         =   "Start Minimised"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CheckBox chkStartWhenWindowsStarts 
      Caption         =   "Start when Windows starts"
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   750
      Width           =   2295
   End
   Begin VB.TextBox txtFreeEachMonth 
      Height          =   285
      Left            =   360
      TabIndex        =   4
      Top             =   2600
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Alert"
      Height          =   1425
      Left            =   120
      TabIndex        =   20
      Top             =   3720
      Width           =   3495
      Begin VB.TextBox txtAlertMinutes 
         Height          =   285
         Left            =   240
         TabIndex        =   7
         Text            =   "5"
         Top             =   960
         Width           =   495
      End
      Begin VB.CheckBox chkEnableAlert 
         Caption         =   "Enable Alert"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label4 
         Caption         =   "Minutes remaining before alert is activated"
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   720
         Width           =   3015
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "General"
      Height          =   1335
      Left            =   120
      TabIndex        =   19
      Top             =   120
      Width           =   3495
      Begin VB.CheckBox chkAlwaysOnTop 
         Caption         =   "Always On Top"
         Height          =   255
         Left            =   240
         TabIndex        =   0
         Top             =   300
         Width           =   1455
      End
   End
   Begin VB.Frame fraSample1 
      Caption         =   "Connection"
      Height          =   2145
      Left            =   120
      TabIndex        =   17
      Top             =   1520
      Width           =   3495
      Begin VB.ComboBox cmbConnections 
         Height          =   315
         ItemData        =   "frmConfig.frx":08CA
         Left            =   240
         List            =   "frmConfig.frx":08CC
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   360
         Width           =   2415
      End
      Begin VB.TextBox txtTimeRemaining 
         Height          =   285
         Left            =   240
         TabIndex        =   5
         Top             =   1680
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Free Time Each Month"
         Height          =   255
         Left            =   240
         TabIndex        =   22
         Top             =   840
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "Time Remaining This Month"
         Height          =   255
         Left            =   240
         TabIndex        =   18
         Top             =   1440
         Width           =   2055
      End
   End
   Begin VB.PictureBox picOptions 
      BorderStyle     =   0  'None
      Height          =   3780
      Index           =   3
      Left            =   -20000
      ScaleHeight     =   3780
      ScaleWidth      =   5685
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   480
      Width           =   5685
      Begin VB.Frame fraSample4 
         Caption         =   "Sample 4"
         Height          =   1785
         Left            =   2100
         TabIndex        =   16
         Top             =   840
         Width           =   2055
      End
   End
   Begin VB.PictureBox picOptions 
      BorderStyle     =   0  'None
      Height          =   3780
      Index           =   2
      Left            =   -20000
      ScaleHeight     =   3780
      ScaleWidth      =   5685
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   480
      Width           =   5685
      Begin VB.Frame fraSample3 
         Caption         =   "Sample 3"
         Height          =   1785
         Left            =   1545
         TabIndex        =   15
         Top             =   675
         Width           =   2055
      End
   End
   Begin VB.PictureBox picOptions 
      BorderStyle     =   0  'None
      Height          =   3780
      Index           =   1
      Left            =   -20000
      ScaleHeight     =   3780
      ScaleWidth      =   5685
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   480
      Width           =   5685
      Begin VB.Frame fraSample2 
         Caption         =   "Sample 2"
         Height          =   1785
         Left            =   645
         TabIndex        =   14
         Top             =   300
         Width           =   2055
      End
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   2520
      TabIndex        =   10
      Top             =   5280
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1320
      TabIndex        =   9
      Top             =   5280
      Width           =   1095
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   90
      TabIndex        =   8
      Top             =   5280
      Width           =   1095
   End
End
Attribute VB_Name = "frmConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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

'MetaData for all the connections
Private ConnectionsMetaData As Collection
'New connection has just been selected from the combo box
Private NewConnectionSelected As Boolean



'The AlwaysOnTop checkbox has changed so enable the apply button
Private Sub chkAlwaysOnTop_Click()
    cmdApply.Enabled = True
End Sub


'The Enable Alert checkbox has been clicked so enable the Apply button
'and change the state of the other alert controls
Private Sub chkEnableAlert_Click()
    cmdApply.Enabled = True
    SetStatusOfAlertControls
End Sub


Private Sub chkStartMinimised_Click()
    cmdApply.Enabled = True
End Sub


Private Sub chkStartWhenWindowsStarts_Click()
    cmdApply.Enabled = True
End Sub


'The selection in the connection list combo has changed so
'read the config from the registry for the selected connection
Private Sub cmbConnections_Click()

    NewConnectionSelected = True
    
    'Get the MetaData for the selected connection
    Dim ConnectionInfo As ConnectionMetaData
    Set ConnectionInfo = ConnectionsMetaData.Item(cmbConnections.Text)

    'If the selected connection is connected
    If Not ConnectionOnDisplay Is Nothing Then
        If ConnectionOnDisplay.MetaData.Name = ConnectionInfo.Name Then
            txtTimeRemaining.Enabled = False
            txtFreeEachMonth.Enabled = False
        Else
            txtTimeRemaining.Enabled = True
            txtFreeEachMonth.Enabled = True
        End If
    End If
    
    'Populate the connection information fields
    txtTimeRemaining.Text = SecondsAsHoursMinutesSeconds(ConnectionInfo.SecondsRemaining)
    txtFreeEachMonth.Text = SecondsAsHoursMinutesSeconds(ConnectionInfo.FreeSecondsEachMonth)
    
    NewConnectionSelected = False
    
End Sub


'The Apply button has been clicked so save the config
Private Sub cmdApply_Click()
    SaveConfig
End Sub


'The Cancel button has been clicked so close the form
Private Sub cmdCancel_Click()
    Unload Me
End Sub


'The OK button has been clicked so save the config if it needs
'to be saved. This can be told by reading the state of the Apply button's
'enabled attribute
Private Sub cmdOK_Click()
    If cmdApply.Enabled Then
        SaveConfig
    End If
    Unload Me
End Sub


'Save the config
Private Sub SaveConfig()

    'The General section
    SaveSetting App.Title, GENERAL_SECTION, ALWAYS_ON_TOP, chkAlwaysOnTop.Value
    SaveSetting App.Title, GENERAL_SECTION, START_WHEN_WINDOWS_STARTS, chkStartWhenWindowsStarts.Value
    SaveSetting App.Title, GENERAL_SECTION, START_MINIMISED, chkStartMinimised.Value
    
    'Write/Delete the registry key for start on windows start
    If chkStartWhenWindowsStarts.Value = 1 Then
        regCreate_Key_Value HKEY_CURRENT_USER, "Software\Microsoft\Windows\CurrentVersion\Run", "Phantom", App.Path + "\" + App.EXEName + ".exe"
    Else
        regDelete_Sub_Key HKEY_CURRENT_USER, "Software\Microsoft\Windows\CurrentVersion\Run", "Phantom"
    End If

    'Save the connection information
    Dim i As Integer
    i = 1
    While i < ConnectionsMetaData.Count + 1
        Dim ConnectionInfo As ConnectionMetaData
        Set ConnectionInfo = ConnectionsMetaData.Item(i)
        SaveSetting App.Title, ConnectionInfo.Name, SECONDS_REMAINING, ConnectionInfo.SecondsRemaining
        SaveSetting App.Title, ConnectionInfo.Name, FREE_SECONDS_EACH_MONTH, ConnectionInfo.FreeSecondsEachMonth
        i = i + 1
    Wend
    
    'The Alert section
    SaveSetting App.Title, GENERAL_SECTION, ENABLE_ALERT, chkEnableAlert.Value
    'Update this flag on the Main form where it's used becuase it's only read in at startup there
    frmMain.AlertsEnabled = chkEnableAlert.Value
    If AlertMinutesIsValid Then
        SaveSetting App.Title, GENERAL_SECTION, ALERT_MINUTES, txtAlertMinutes.Text
    End If
    
    cmdApply.Enabled = False
    
End Sub


'On the load of the form populate the connetion list combo and select
'the first item in the list
Private Sub Form_Load()

    'Load the connections list
    GetEntries cmbConnections
    
    'Create a ConnectionMetaData object for each connection
    Set ConnectionsMetaData = New Collection
    Dim i As Integer
    While i < cmbConnections.ListCount
        Dim ConnectionInfo As ConnectionMetaData
        Set ConnectionInfo = New ConnectionMetaData
        ConnectionInfo.Name = cmbConnections.List(i)
        ConnectionInfo.SecondsRemaining = GetSetting(App.Title, ConnectionInfo.Name, SECONDS_REMAINING, "0")
        ConnectionInfo.FreeSecondsEachMonth = GetSetting(App.Title, ConnectionInfo.Name, FREE_SECONDS_EACH_MONTH, "0")
        ConnectionsMetaData.Add ConnectionInfo, ConnectionInfo.Name
        i = i + 1
    Wend
    
    'Select the first item in the combobox
    If cmbConnections.ListCount > 0 Then
        cmbConnections.ListIndex = 0
    End If
    
    'Read in the value of the General section
    chkAlwaysOnTop.Value = Val(GetSetting(App.Title, GENERAL_SECTION, ALWAYS_ON_TOP, "0"))
    chkStartWhenWindowsStarts.Value = Val(GetSetting(App.Title, GENERAL_SECTION, START_WHEN_WINDOWS_STARTS, "0"))
    chkStartMinimised.Value = Val(GetSetting(App.Title, GENERAL_SECTION, START_MINIMISED, "0"))
    
    'Read in the value of the alert fields
    chkEnableAlert.Value = Val(GetSetting(App.Title, GENERAL_SECTION, ENABLE_ALERT, "0"))
    txtAlertMinutes.Text = GetSetting(App.Title, GENERAL_SECTION, ALERT_MINUTES, "0")
    SetStatusOfAlertControls
        
    'Disable the apply button
    cmdApply.Enabled = False
        
End Sub


'Set the status of the alert controls based on the status of the Enable Alerts checkbox
Private Sub SetStatusOfAlertControls()
    If chkEnableAlert.Value = 0 Then
        txtAlertMinutes.Enabled = False
        Label4.Enabled = False
    Else
        txtAlertMinutes.Enabled = True
        Label4.Enabled = True
    End If
End Sub


'Check the value of the AlertMinutes and ensure it's ok
Private Function AlertMinutesIsValid() As Boolean

    AlertMinutesIsValid = True
    
    'Check that the AlertMinutes is numeric
    If Not IsNumeric(txtAlertMinutes.Text) Then
        AlertMinutesIsValid = False
    End If

End Function


'On unload of the form, check to see if the config has to be saved. If it does
'then ask the user
Private Sub Form_Unload(Cancel As Integer)

    'If the Apply button is enabled then ask the user if they want to save the settings
    If cmdApply.Enabled Then
        Dim userResponse As Integer
        userResponse = MsgBox("Save changed settings?", vbExclamation + vbYesNo, "Settings Changed")
        If userResponse = vbYes Then
            SaveConfig
        End If
    End If
    
    'Set the AlwaysOnTop flag on the Main window
    If chkAlwaysOnTop.Value = 1 Then
        frmMain.AlwaysOnTop = True
    Else
        frmMain.AlwaysOnTop = False
    End If
    
End Sub


'The txtMinutesRemaining attribute has been changed so enable the Apply button
Private Sub txtAlertMinutes_Change()
    cmdApply.Enabled = True
End Sub


'Check that the MinutesRemaining is numeric
Private Sub txtAlertMinutes_Validate(KeepFocus As Boolean)
    If Not AlertMinutesIsValid Then
        MsgBox "Invalid value for Minutes Remaining. Must be numeric", vbExclamation, "Invalid vale for Minutes Remaining"
        KeepFocus = True
    End If
End Sub


Private Sub txtFreeEachMonth_Change()
    If Not NewConnectionSelected Then
        cmdApply.Enabled = True
    End If
End Sub


Private Sub txtFreeEachMonth_LostFocus()
    Dim ConnectionInfo As ConnectionMetaData
    Set ConnectionInfo = ConnectionsMetaData.Item(cmbConnections.Text)
    ConnectionInfo.FreeSecondsEachMonth = HoursMinutesSecondsAsSeconds(txtFreeEachMonth.Text)
End Sub


Private Sub txtFreeEachMonth_Validate(KeepFocus As Boolean)
    If Not FormatAndValidateTimeRemaining(txtFreeEachMonth) Then
        MsgBox "Invalid value for 'Free Time Each Month'. Must be in the format HH:MM:SS", vbExclamation, "Invalid vale for Time Remaining"
        KeepFocus = True
    End If
End Sub


'Check to see if the value in the TimeRemaining field is valid
Private Function FormatAndValidateTimeRemaining(TimeRemaining As TextBox) As Boolean

    Dim HourPart As String
    Dim Minutes As String
    Dim Seconds As String

    FormatAndValidateTimeRemaining = True

    'Check the hour part first
    Dim HourSeperatorPos As Integer
    HourSeperatorPos = InStr(1, TimeRemaining.Text, ":", vbTextCompare)
    If HourSeperatorPos = 0 Then
        FormatAndValidateTimeRemaining = False
    Else
        HourPart = Mid(TimeRemaining.Text, 1, HourSeperatorPos - 1)
        If Not IsNumeric(HourPart) Then
            FormatAndValidateTimeRemaining = False
        Else
            'Pad the hour string out to 2 characters with a - sign if it's negative
            If Left(HourPart, 1) = "-" Then
                HourPart = "-" + lpad(Abs(HourPart), 2)
            Else
                HourPart = lpad(HourPart, 2)
            End If
        End If
    End If
    
    'No point in checking the minutes if the hours are wrong
    If FormatAndValidateTimeRemaining Then
    
        'Check the minute part
        Dim MinuteSeperatorPos As Integer
        MinuteSeperatorPos = InStr(HourSeperatorPos + 1, TimeRemaining.Text, ":", vbTextCompare)
        If MinuteSeperatorPos = 0 Then
            FormatAndValidateTimeRemaining = False
        Else
            Minutes = Mid(TimeRemaining.Text, HourSeperatorPos + 1, MinuteSeperatorPos - HourSeperatorPos - 1)
            If Not IsNumeric(Minutes) Then
                FormatAndValidateTimeRemaining = False
            Else
                If Minutes < 0 Or Minutes > 59 Then
                    FormatAndValidateTimeRemaining = False
                Else
                    Minutes = lpad(Minutes, 2)
                End If
            End If
        End If
    
        'No point in checking the seconds if the hours or minutes are wrong
        If FormatAndValidateTimeRemaining Then
        
            'Check the second part
            Seconds = Right(TimeRemaining.Text, Len(TimeRemaining.Text) - MinuteSeperatorPos)
            If Not IsNumeric(Seconds) Then
                FormatAndValidateTimeRemaining = False
            Else
                If Seconds < 0 Or Seconds > 59 Then
                    FormatAndValidateTimeRemaining = False
                Else
                    Seconds = lpad(Seconds, 2)
                End If
            End If
        
        End If
        
    End If
    
    If FormatAndValidateTimeRemaining Then
        TimeRemaining.Text = HourPart + ":" + Minutes + ":" + Seconds
    End If
    
End Function


'When the txtTimeRemaining attribute has changed then enable the Apply button
Private Sub txtTimeRemaining_Change()
    If Not NewConnectionSelected Then
        cmdApply.Enabled = True
    End If
End Sub


Private Sub txtTimeRemaining_LostFocus()
    Dim ConnectionInfo As ConnectionMetaData
    Set ConnectionInfo = ConnectionsMetaData.Item(cmbConnections.Text)
    ConnectionInfo.SecondsRemaining = HoursMinutesSecondsAsSeconds(txtTimeRemaining.Text)
End Sub


'Validate the txtTimeRemaining field
Private Sub txtTimeRemaining_Validate(KeepFocus As Boolean)
    If Not FormatAndValidateTimeRemaining(txtTimeRemaining) Then
        MsgBox "Invalid value for Time Remaining. Must be in the format HH:MM:SS", vbExclamation, "Invalid vale for Time Remaining"
        KeepFocus = True
    End If
End Sub
