Attribute VB_Name = "modRegistry"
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
  
Private m_lngRetVal As Long
  
Private Const REG_SZ As Long = 1
Private Const REG_DWORD As Long = 4
Public Const HKEY_CURRENT_USER As Long = &H80000001

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal lngRootKey As Long) As Long
  
Private Declare Function RegCreateKey Lib "advapi32.dll" Alias "RegCreateKeyA" _
          (ByVal lngRootKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
  
Private Declare Function RegDeleteValue Lib "advapi32.dll" Alias "RegDeleteValueA" _
          (ByVal lngRootKey As Long, ByVal lpValueName As String) As Long
  
Private Declare Function RegOpenKey Lib "advapi32.dll" Alias "RegOpenKeyA" _
          (ByVal lngRootKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
  
Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" _
          (ByVal lngRootKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, _
           ByVal dwType As Long, lpData As Any, ByVal cbData As Long) As Long


Public Function regDelete_Sub_Key(ByVal lngRootKey As Long, ByVal strRegKeyPath As String, ByVal strRegSubKey As String)
    Dim lngKeyHandle As Long
    If regDoes_Key_Exist(lngRootKey, strRegKeyPath) Then
        m_lngRetVal = RegOpenKey(lngRootKey, strRegKeyPath, lngKeyHandle)
        m_lngRetVal = RegDeleteValue(lngKeyHandle, strRegSubKey)
        m_lngRetVal = RegCloseKey(lngKeyHandle)
    End If
End Function


Public Function regDoes_Key_Exist(ByVal lngRootKey As Long, ByVal strRegKeyPath As String) As Boolean
    Dim lngKeyHandle As Long
    lngKeyHandle = 0
    m_lngRetVal = RegOpenKey(lngRootKey, strRegKeyPath, lngKeyHandle)

    If lngKeyHandle = 0 Then
        regDoes_Key_Exist = False
    Else
        regDoes_Key_Exist = True
    End If

    m_lngRetVal = RegCloseKey(lngKeyHandle)
End Function


Public Sub regCreate_Key_Value(ByVal lngRootKey As Long, ByVal strRegKeyPath As String, _
                               ByVal strRegSubKey As String, varRegData As Variant)
    Dim lngKeyHandle As Long
    Dim lngDataType As Long
    Dim lngKeyValue As Long
    Dim strKeyValue As String
  
    If IsNumeric(varRegData) Then
        lngDataType = REG_DWORD
    Else
        lngDataType = REG_SZ
    End If
  
    m_lngRetVal = RegCreateKey(lngRootKey, strRegKeyPath, lngKeyHandle)
    Select Case lngDataType
        Case REG_SZ:
            strKeyValue = Trim(varRegData) & Chr(0)
            m_lngRetVal = RegSetValueEx(lngKeyHandle, strRegSubKey, 0&, lngDataType, ByVal strKeyValue, Len(strKeyValue))
        Case REG_DWORD:
            lngKeyValue = CLng(varRegData)
            m_lngRetVal = RegSetValueEx(lngKeyHandle, strRegSubKey, 0&, lngDataType, lngKeyValue, 4&)
    End Select
    
    m_lngRetVal = RegCloseKey(lngKeyHandle)
  
End Sub
