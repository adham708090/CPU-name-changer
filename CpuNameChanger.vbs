
Option Explicit

Dim shell, wmi, processors, cpu
Dim newName, choice, regPath

Set shell = CreateObject("WScript.Shell")

regPath = "HKLM\HARDWARE\DESCRIPTION\System\CentralProcessor\0\ProcessorNameString"

If Not IsAdmin() Then
    MsgBox "Please run this script as Administrator.", vbExclamation
    WScript.Quit
End If

Set wmi = GetObject("winmgmts:\\.\root\CIMV2")
Set processors = wmi.ExecQuery("SELECT Name FROM Win32_Processor")

For Each cpu In processors
    MsgBox "Current CPU: " & cpu.Name, vbInformation
Next

newName = InputBox("Enter your desired CPU name:", _
                   "CPU Name Changer", _
                   "Intel Core i9-14900K")

If newName = "" Then WScript.Quit

On Error Resume Next

shell.RegWrite regPath, newName, "REG_SZ"

If Err.Number = 0 Then
    MsgBox "CPU display name updated!" & vbCrLf & _
           "New name: " & newName & vbCrLf & vbCrLf & _
           "Restart Windows to check.", vbInformation
Else
    MsgBox "Could not modify the registry: " & Err.Description, vbCritical
End If

Function IsAdmin()
    On Error Resume Next
    CreateObject("WScript.Shell").RegRead _
        "HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProductName"
    IsAdmin = (Err.Number = 0)
End Function
