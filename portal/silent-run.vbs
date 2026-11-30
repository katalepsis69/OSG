Set WshShell = CreateObject("WScript.Shell")
Dim cmd, i, arg, eqPos, keyPart, valPart
cmd = ""
For i = 0 To WScript.Arguments.Count - 1
    arg = WScript.Arguments(i)
    If InStr(arg, " ") > 0 And Left(arg, 1) <> """" Then
        eqPos = InStr(arg, "=")
        If eqPos > 1 And InStr(Left(arg, eqPos - 1), " ") = 0 Then
            keyPart = Left(arg, eqPos)
            valPart = Mid(arg, eqPos + 1)
            If Left(valPart, 1) <> """" Then
                arg = keyPart & """" & valPart & """"
            End If
        Else
            arg = """" & arg & """"
        End If
    End If
    If i > 0 Then cmd = cmd & " "
    cmd = cmd & arg
Next
WshShell.Run cmd, 0, False
