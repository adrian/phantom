VERSION 5.00
Begin VB.Form frmMain 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Phantom"
   ClientHeight    =   2610
   ClientLeft      =   150
   ClientTop       =   540
   ClientWidth     =   2835
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   174
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   189
   ShowInTaskbar   =   0   'False
   Begin VB.Timer HeartBeat 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   2280
      Top             =   240
   End
   Begin VB.PictureBox picDisconnected 
      Height          =   375
      Left            =   1200
      Picture         =   "frmMain.frx":08CA
      ScaleHeight     =   315
      ScaleWidth      =   555
      TabIndex        =   10
      Top             =   2040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.PictureBox picConnected 
      Height          =   375
      Left            =   240
      Picture         =   "frmMain.frx":1194
      ScaleHeight     =   315
      ScaleWidth      =   555
      TabIndex        =   9
      Top             =   2040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   2175
      Begin VB.CommandButton cmdHelp 
         Caption         =   "?"
         Height          =   255
         Left            =   1680
         TabIndex        =   11
         Top             =   840
         Width           =   375
      End
      Begin VB.CommandButton cmdSessions 
         Caption         =   "S"
         Height          =   255
         Left            =   1680
         TabIndex        =   7
         Top             =   1200
         Width           =   375
      End
      Begin VB.CommandButton cmdConnectionState 
         Caption         =   "C"
         Height          =   255
         Left            =   1680
         TabIndex        =   6
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton cmdOptions 
         Caption         =   "..."
         Height          =   255
         Left            =   1680
         TabIndex        =   5
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label lblConnection 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Idle"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   210
         Width           =   1920
      End
      Begin VB.Label Label2 
         Caption         =   "Session Duration"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Time Remaining"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label txtSessionDuration 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sess Time"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   1560
         Width           =   1335
      End
      Begin VB.Label txtTimeRemaining 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Time Rem"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   960
         Width           =   1215
      End
   End
   Begin VB.Menu mnuPopUp 
      Caption         =   "PopUp"
      Begin VB.Menu mnuRestore 
         Caption         =   "Restore"
      End
      Begin VB.Menu mnuConfigure 
         Caption         =   "Configure"
      End
      Begin VB.Menu mnuSessionLogs 
         Caption         =   "Session Logs"
      End
      Begin VB.Menu mnuLine 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "Exit"
      End
   End
End
Attribute VB_Name = "frmMain"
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

Public AlertsEnabled As Boolean
Private AlertSeconds As Double
Private ExitSelected As Boolean 'Did the user explicitly ask to exit the app
Private pAlwaysOnTop As Boolean


Private Sub cmdConnectionState_Click()
    If ConnectionState Then
        ConnectionState = False
        Me.cmdConnectionState.Caption = "C"
    Else
        ConnectionState = True
        Me.cmdConnectionState.Caption = "D"
    End If
End Sub


Private Sub cmdHelp_Click()
    
    'Save the value in the OldValueForAlwaysOnTop attribute
    Dim OldValueForAlwaysOnTop As Boolean
    OldValueForAlwaysOnTop = Me.AlwaysOnTop
    Me.AlwaysOnTop = False
    
    frmAbout.Show vbModal, Me
    
    Me.AlwaysOnTop = OldValueForAlwaysOnTop
    
End Sub


Private Sub cmdOptions_Click()
    'Show the config form in modal
    Me.AlwaysOnTop = False
    frmConfig.Show vbModal, Me
End Sub


Private Sub cmdSessions_Click()
    
    'Save the value in the OldValueForAlwaysOnTop attribute
    Dim OldValueForAlwaysOnTop As Boolean
    OldValueForAlwaysOnTop = Me.AlwaysOnTop
    Me.AlwaysOnTop = False
    
    'Show the sessions form in modal
    frmSessions.Show vbModal, Me
    
    Me.AlwaysOnTop = OldValueForAlwaysOnTop
    
End Sub


Private Sub Form_Load()

    With IconData
        .cbSize = Len(IconData) ' The length of the NOTIFYICONDATA type
        .hIcon = Me.Icon ' A reference to the form's icon
        .hwnd = Me.hwnd ' hWnd of the form
        .szTip = "My Tooltip" & Chr(0) ' Tooltip string delimited with a null character
        .uCallbackMessage = WM_MOUSEMOVE ' The icon we're placing will send messages to the MouseMove event
        .uFlags = NIF_ICON Or NIF_TIP Or NIF_MESSAGE ' It will have message handling and a tooltip
        .uID = vbNull ' uID is not used by VB, so it's set to a Null value
    End With

    'Default to false
    ExitSelected = False
    
    'Position the window
    Me.Left = 250
    Me.Top = 250
    
    'Hide the menu - it's for the system tray context menu
    mnuPopUp.Visible = False
    
    'Hide or display the debug button
    #If DEBUG_MODE = 1 Then
        cmdConnectionState.Visible = True
    #Else
        cmdConnectionState.Visible = False
    #End If

    'Size the window
    Me.Height = 2475
    Me.Width = 2385

    'Initialise the time labels
    UpdateDisplay

    'Set the Always On Top status
    Dim AlwaysOnTopValue As Integer
    AlwaysOnTopValue = Val(GetSetting(App.Title, GENERAL_SECTION, ALWAYS_ON_TOP, "0"))
    If AlwaysOnTopValue = 1 Then
        Me.AlwaysOnTop = True
    Else
        Me.AlwaysOnTop = False
    End If
    
    'Read in the value of the alert fields
    AlertsEnabled = Val(GetSetting(App.Title, GENERAL_SECTION, ENABLE_ALERT, "0"))
    AlertSeconds = GetSetting(App.Title, GENERAL_SECTION, ALERT_MINUTES, "0") * 60
    
    'Should the app be minised on startup
    Dim minimise As String
    minimise = Val(GetSetting(App.Title, GENERAL_SECTION, START_MINIMISED, "0"))
    If minimise = 1 Then
        Minimize
    End If
    
    'Enable the Heartbeat
    HeartBeat.Enabled = True

End Sub


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, Msg As Single, y As Single)
    If Msg = WM_LBUTTONDBLCLK Then    ' Handle a double-click on the icon
        'Show the menu
        Call mnuRestore_Click
    ElseIf Msg = WM_RBUTTONDOWN Then  ' Right-click
        'Show the popup menu
        PopupMenu mnuPopUp, , , , mnuRestore
    ElseIf Msg = WM_MOUSEMOVE Then
        'Update the tray icon text
        Dim text As String
        If ConnectionOnDisplay Is Nothing Then
            text = "Idle" & Chr(0)
        Else
            text = ConnectionOnDisplay.MetaData.Name & "-" & ConnectionOnDisplay.TimeRemaining(Now) & Chr(0)
        End If
        IconData.szTip = text
        Shell_NotifyIcon NIM_MODIFY, IconData
    End If
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    
    'If we're shutting down then clean up all open connections
    If UnloadMode = 2 Then
        If Not ConnectionOnDisplay Is Nothing Then
            ConnectionOnDisplay.DoCleanupTasks
        End If
    Else
        'Otherwise minimise or exit, depending on how the close form was initiaited
        If ExitSelected Then
            'Ensure that there are no active sessions before exiting
            If Not ConnectionOnDisplay Is Nothing Then
                Dim result As Integer
                result = MsgBox("There is an active connection. Are you sure you want to exit?", vbExclamation + vbYesNo, App.Title)
                If result = vbNo Then
                    Cancel = 1
                    ExitSelected = False
                Else
                    ConnectionOnDisplay.DoCleanupTasks
                End If
            End If
        Else
            'Don't exit, just minimise
            Cancel = 1
            Minimize
        End If
    End If

    'If we're still exiting then remove the tray icon
    If Cancel = 0 Then
        Shell_NotifyIcon NIM_DELETE, IconData
    End If
    
End Sub


Public Sub Form_Resize()
    'If the window has been minimised then show the system tray
    'icon and hide the form
    If frmMain.WindowState = 1 Then
        Call Shell_NotifyIcon(NIM_ADD, IconData)
        Me.Hide
    End If
End Sub


Private Sub HeartBeat_Timer()

    'Disable the heartbeat until we've finished with the update
    HeartBeat.Enabled = False

    'Get the RAS Connection Information
    Dim aRASConnection As RASConnection
    Set aRASConnection = GetRASConnection
    
    'Check for new connection
    If Not aRASConnection Is Nothing And ConnectionOnDisplay Is Nothing Then
        Set ConnectionOnDisplay = New Connection
        ConnectionOnDisplay.DoStartupTasks (aRASConnection.Name)
        UpdateToolTrayIcon
    ElseIf aRASConnection Is Nothing And Not ConnectionOnDisplay Is Nothing Then
        'Check for ended connection
        ConnectionOnDisplay.DoCleanupTasks
        Set ConnectionOnDisplay = Nothing
        UpdateToolTrayIcon
    End If
    
    If Not ConnectionOnDisplay Is Nothing Then
    
        'Check for period changeover
        Dim CurrentPeriod As Integer
        CurrentPeriod = Month(Now)
        If Not ConnectionOnDisplay Is Nothing Then
            If ConnectionOnDisplay.MetaData.WorkingPeriod < CurrentPeriod Then
                ConnectionOnDisplay.StartNewPeriod (CurrentPeriod)
            End If
        End If
    
        'Update the display
        UpdateDisplay
    
        'Show alerts
        If AlertsEnabled And Not ConnectionOnDisplay Is Nothing Then
            ConnectionOnDisplay.ShowAlert (AlertSeconds)
        End If
    
    End If
    
    HeartBeat.Enabled = True

End Sub


Private Sub UpdateDisplay()
    
    'If the window is in view then update the display with the new times
    If ConnectionOnDisplay Is Nothing Then
        lblConnection.Caption = "Idle"
        txtSessionDuration.Caption = "--:--:--"
        txtTimeRemaining.Caption = "--:--:--"
        Caption = App.Title + " - Idle"
    Else
        lblConnection.Caption = ConnectionOnDisplay.MetaData.Name
        txtTimeRemaining.Caption = ConnectionOnDisplay.TimeRemaining(Now)
        txtSessionDuration.Caption = ConnectionOnDisplay.TimeElapsed(Now)
        Caption = txtTimeRemaining + " - " + lblConnection.Caption
    End If
    
    'Manage the TimeRemaining color
    If Not ConnectionOnDisplay Is Nothing Then
        If ConnectionOnDisplay.LatestSecondsRemaining < 0 Then
            txtTimeRemaining.ForeColor = &HFF&
        Else
            txtTimeRemaining.ForeColor = &H0&
        End If
    Else
        txtTimeRemaining.ForeColor = &H0&
    End If

End Sub


'Bring up the configuration form
Private Sub mnuConfigure_Click()
    frmConfig.Show
End Sub


'Exit the application
Private Sub mnuExit_Click()
    ExitSelected = True
    Unload Me
End Sub


'Restore the application from the system tray
Private Sub mnuRestore_Click()
    'Unload the Configuration dialog just in case it's on view
    Unload frmConfig
    Unload frmSessions
    Me.WindowState = vbNormal
    Shell_NotifyIcon NIM_DELETE, IconData
    Me.Show
End Sub


Private Sub mnuSessionLogs_Click()
    frmSessions.Show
End Sub


Public Property Get AlwaysOnTop() As Variant
    AlwaysOnTop = pAlwaysOnTop
End Property


Public Property Let AlwaysOnTop(ByVal vNewValue As Variant)
    If vNewValue Then
        SetWindowPos frmMain.hwnd, -1, 0, 0, 0, 0, 3
    Else
        SetWindowPos frmMain.hwnd, -2, 0, 0, 0, 0, 3
    End If
    pAlwaysOnTop = vNewValue
End Property


Private Sub UpdateToolTrayIcon()
    
    'Update the Form Icon
    If ConnectionOnDisplay Is Nothing Then
        Icon = picDisconnected.Picture
    Else
        Icon = picConnected.Picture
    End If
    
    'Update the tray icon
    With IconData
        .cbSize = Len(IconData) ' The length of the NOTIFYICONDATA type
        .hIcon = Me.Icon ' A reference to the form's icon
        .hwnd = Me.hwnd ' hWnd of the form
        .szTip = "My Tooltip" & Chr(0) ' Tooltip string delimited with a null character
        .uCallbackMessage = WM_MOUSEMOVE ' The icon we're placing will send messages to the MouseMove event
        .uFlags = NIF_ICON Or NIF_TIP Or NIF_MESSAGE ' It will have message handling and a tooltip
        .uID = vbNull ' uID is not used by VB, so it's set to a Null value
    End With
    
    Refresh
    
End Sub

