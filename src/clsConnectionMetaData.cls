VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ConnectionMetaData"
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

Private pName As String
Private pSecondsRemaining As Double
Private pWorkingPeriod As Integer
Private pFreeSecondsEachMonth As Double


Public Property Get Name() As String
    Name = pName
End Property


Public Property Let Name(ByVal vNewValue As String)
    pName = vNewValue
End Property


Public Property Get SecondsRemaining() As Double
    SecondsRemaining = pSecondsRemaining
End Property


Public Property Let SecondsRemaining(ByVal vNewValue As Double)
    pSecondsRemaining = vNewValue
End Property


Public Property Get WorkingPeriod() As Integer
    WorkingPeriod = pWorkingPeriod
End Property


Public Property Let WorkingPeriod(ByVal vNewValue As Integer)
    pWorkingPeriod = vNewValue
End Property


Public Property Get FreeSecondsEachMonth() As Double
    FreeSecondsEachMonth = pFreeSecondsEachMonth
End Property


Public Property Let FreeSecondsEachMonth(ByVal vNewValue As Double)
    pFreeSecondsEachMonth = vNewValue
End Property

