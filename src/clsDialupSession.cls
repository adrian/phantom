VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DialupSession"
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

'local variable(s) to hold property value(s)
Private mvarConnectionName As String 'local copy
Private mvarConnectionTime As Date 'local copy
Private mvarDisconnectionTime As Date 'local copy


Public Property Let DisconnectionTime(ByVal vData As Date)
    mvarDisconnectionTime = vData
End Property


Public Property Get DisconnectionTime() As Date
    DisconnectionTime = mvarDisconnectionTime
End Property


Public Property Let ConnectionTime(ByVal vData As Date)
    mvarConnectionTime = vData
End Property


Public Property Get ConnectionTime() As Date
    ConnectionTime = mvarConnectionTime
End Property


Public Property Let ConnectionName(ByVal vData As String)
    mvarConnectionName = vData
End Property


Public Property Get ConnectionName() As String
    ConnectionName = mvarConnectionName
End Property

