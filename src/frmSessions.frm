VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSessions 
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Session Log"
   ClientHeight    =   3675
   ClientLeft      =   60
   ClientTop       =   330
   ClientWidth     =   7440
   Icon            =   "frmSessions.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3675
   ScaleWidth      =   7440
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtTotal 
      Height          =   285
      Left            =   3840
      TabIndex        =   6
      Text            =   "00:00"
      Top             =   3240
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   80
      TabIndex        =   1
      Top             =   0
      Width           =   5295
      Begin VB.ComboBox cmbMonth 
         Height          =   315
         Left            =   2640
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   240
         Width           =   1215
      End
      Begin VB.ComboBox cmbYear 
         Height          =   315
         Left            =   600
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Month"
         Height          =   255
         Left            =   2040
         TabIndex        =   5
         Top             =   300
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Year"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   300
         Width           =   495
      End
   End
   Begin MSComctlLib.ListView lvSessions 
      Height          =   1935
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   4335
      _ExtentX        =   7646
      _ExtentY        =   3413
      SortKey         =   1
      View            =   3
      SortOrder       =   -1  'True
      Sorted          =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   4
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Connection Name"
         Object.Width           =   2937
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Connection Time"
         Object.Width           =   3572
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Disconnection Time"
         Object.Width           =   3572
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "Duration"
         Object.Width           =   1799
      EndProperty
   End
   Begin VB.Label lblTotal 
      Caption         =   "Total"
      Height          =   255
      Left            =   2400
      TabIndex        =   7
      Top             =   3240
      Width           =   1215
   End
End
Attribute VB_Name = "frmSessions"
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

Private Sessions As Collection


Private Sub cmbMonth_Click()
    LoadListview
End Sub


Private Sub cmbYear_Click()
    LoadListview
End Sub


Private Sub Form_Load()

    'Load the sessions
    LoadSessions
    
    'Load the comboboxes
    LoadComboBoxes
    
End Sub


Private Sub LoadComboBoxes()

    Dim ndx As Long
    Dim Session As Object
    Dim MonthStr As String
    Dim YearStr As String
    
    For Each Session In Sessions
    
        'The year
        YearStr = Year(Session.ConnectionTime)
        ndx = SendMessageByString(cmbYear.hwnd, CB_FINDSTRINGEXACT, -1, YearStr)
        If ndx = -1 Then
            cmbYear.AddItem YearStr
        End If
        
        'The month
        MonthStr = Format(Session.ConnectionTime, "mmmm")
        ndx = SendMessageByString(cmbMonth.hwnd, CB_FINDSTRINGEXACT, -1, MonthStr)
        If ndx = -1 Then
            cmbMonth.AddItem MonthStr
        End If
        
    Next Session
    
    'Select the current year and month
    If cmbYear.ListCount > 0 Then
        SelectItem cmbYear, Year(Now)
    End If
    
    If cmbMonth.ListCount > 0 Then
        SelectItem cmbMonth, Format(Now, "mmmm")
    End If
        
End Sub


Private Sub LoadListview()

    Dim Session As DialupSession
    Dim YearStr As String
    Dim MonthStr As String
    Dim ConnectionDate As Date
    Dim DisconnectionDate As Date
    Dim TotalSeconds As Double
    
    'Remove all items form the listview
    While lvSessions.ListItems.Count > 0
        lvSessions.ListItems.Remove 1
    Wend
    
    'Populate the listview
    For Each Session In Sessions
        YearStr = Year(Session.ConnectionTime)
        MonthStr = Format(Session.ConnectionTime, "mmmm")
        Dim aListItem As ListItem
        If YearStr = cmbYear.Text And MonthStr = cmbMonth.Text Then
            Set aListItem = lvSessions.ListItems.Add(, , Trim(Session.ConnectionName))
            aListItem.ListSubItems.Add , , Session.ConnectionTime
            aListItem.ListSubItems.Add , , Session.DisconnectionTime
            ConnectionDate = Session.ConnectionTime
            DisconnectionDate = Session.DisconnectionTime
            Dim Seconds As Double
            Seconds = DateDiff("s", ConnectionDate, DisconnectionDate)
            TotalSeconds = TotalSeconds + Seconds
            aListItem.ListSubItems.Add , , SecondsAsHoursMinutesSeconds(Seconds)
        End If
    Next Session
    
    'Update the total text box
    Me.txtTotal.Text = SecondsAsHoursMinutesSeconds(TotalSeconds)
    
End Sub


Private Sub LoadSessions()

    'Create the record structure in the file
    Dim ds As DialupSessionStruct
    Set Sessions = New Collection

    Dim hFile As Long
    Dim totalRecs As Long
    Dim CurrentRecord As Long
    
    'Read each record from the file
    hFile = FreeFile
    Open App.Path + "\" + SESSION_FILE For Random Access Read As #hFile Len = Len(ds)
    totalRecs = LOF(hFile) \ Len(ds)
    CurrentRecord = 1
    While CurrentRecord < totalRecs + 1
        Get #hFile, CurrentRecord, ds
        Dim Session As DialupSession
        Set Session = New DialupSession
        Session.ConnectionName = ds.ConnectionName
        Session.ConnectionTime = ds.ConnectionTime
        Session.DisconnectionTime = ds.DisconnectionTime
        Sessions.Add Session
        CurrentRecord = CurrentRecord + 1
    Wend
    
    Close #hFile

End Sub


Private Sub Form_Resize()
    
    Dim Height As Integer
    Dim Width As Integer
    Dim FrameWidth As Integer
    
    Height = ScaleHeight - 1200
    If Height < 0 Then
        Height = 0
    End If
    
    Width = ScaleWidth - 10
    If Width < 0 Then
        Width = 0
    End If
    
    FrameWidth = Me.Width - 275
    If FrameWidth < 0 Then
        FrameWidth = 0
    End If

    lvSessions.Move 10, 800, Width, Height
    Frame1.Width = FrameWidth

    'Position the "Total" text box and label
    Me.txtTotal.Left = Me.Width - 1710
    Me.txtTotal.Top = Me.Height - 745
    
    Me.lblTotal.Left = Me.txtTotal.Left - 475
    Me.lblTotal.Top = Me.Height - 700
        
End Sub
