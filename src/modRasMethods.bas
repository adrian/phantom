Attribute VB_Name = "modRASMethods"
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

Global Const APINULL = 0&
Global Const GMEM_FIXED = &H0
Global Const GMEM_ZEROINIT = &H40
Global Const GPTR = (GMEM_FIXED Or GMEM_ZEROINIT)
Global Const ERROR_BUFFER_TOO_SMALL = 603
Global Const RAS_MaxEntryName = 256
Global Const RAS_MaxDeviceType = 16
Global Const RAS_MaxDeviceName = 128

Public Type RASCONN
    dwSize As Long
    hRasConn As Long
    szEntryName(RAS_MaxEntryName) As Byte
    szDeviceType(RAS_MaxDeviceType) As Byte
    szDeviceName(RAS_MaxDeviceName) As Byte
End Type

Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (hpvDest As Any, hpvSource As Any, ByVal cbCopy As Long)
Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As Long) As Long
Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
Public Declare Function RasEnumConnections Lib "rasapi32.dll" Alias "RasEnumConnectionsA" (lprasconn As Any, lpcb As Long, lpcConnections As Long) As Long

Public ConnectionState As Boolean


Function ByteToString(bytearray() As Byte) As String
    Dim i As Integer, t As String
    i = 0
    t = ""
    While i < UBound(bytearray) And bytearray(i) <> 0
        t = t & Chr$(bytearray(i))
        i = i + 1
    Wend
    ByteToString = t
End Function


Public Function GetRASConnection() As RASConnection

    #If DEBUG_MODE = 0 Then
    
        Dim lprasconn As RASCONN
        Dim lpcb As Long
        Dim lpcConnections As Long
        Dim lptr As Long
        Dim tptr As Long
        Dim i As Long
        Dim nRet As Long
        
        lpcb = 0
        lprasconn.dwSize = 412
        nRet = RasEnumConnections(lprasconn, lpcb, lpcConnections)
        If (ERROR_BUFFER_TOO_SMALL = nRet And lpcb <> 0) Then
            lptr = GlobalAlloc(GPTR, lpcb)
            CopyMemory ByVal lptr, lprasconn, LenB(lprasconn)
            nRet = RasEnumConnections(ByVal lptr, lpcb, lpcConnections)
            If (nRet <> 0) Then
                MsgBox ("RasEnumConnections failed: Error = " & nRet), , "Error"
                GlobalFree (lptr)
                Exit Function
            Else
                tptr = lptr
                
                'There should only be one connection
                '(We'll assume that anyeay)
                CopyMemory lprasconn, ByVal tptr, LenB(lprasconn)
                    
                'Create a new connection information object
                Set GetRASConnection = New RASConnection
                GetRASConnection.Name = ByteToString(lprasconn.szEntryName)
                GetRASConnection.DeviceName = ByteToString(lprasconn.szDeviceName)
                GetRASConnection.DeviceType = ByteToString(lprasconn.szDeviceType)
                
            End If
            GlobalFree (lptr)
        End If
        
    #Else

        If ConnectionState Then
            'Build up a set of dummy connection information
            Set GetRASConnection = New RASConnection
            GetRASConnection.Name = "IOL Free"
            GetRASConnection.DeviceName = "Default Modem"
            GetRASConnection.DeviceType = "Modem"
        End If
        
    #End If
    
End Function

