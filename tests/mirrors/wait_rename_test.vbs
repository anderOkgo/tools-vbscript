' Prueba aislada del primer WshShell.Run de RenamerList\RenamerDinamico.vbs, que ahora
' espera (wait=True) a que el rename condicional termine antes de seguir.
' Si se modifica esa linea en el script real, replicar el cambio aca.
'
' Se espera correr con el directorio de trabajo actual = una carpeta de prueba que
' contenga un archivo "So.txt".

Dim exe, fso, nom, exte, nexte
Set exe = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
nom = "So"
exte = "txt"
nexte = "txt"

If Not fso.FileExists(nom & "." & exte) Then
	WScript.Echo "FAIL: falta el fixture " & nom & "." & exte & " en el directorio actual"
	WScript.Quit 1
End If

t0 = Timer
exe.run "cmd /c if exist "  &  nom  & "." & exte  & " (rename "  &  nom  & "." & exte & " """ &  nom  & " (" & 0 & ")." & nexte & """ )", 1, True
elapsed = Timer - t0

If fso.FileExists(nom & " (0)." & nexte) Then
	WScript.Echo "PASS: rename aplicado de forma sincronica en " & elapsed & "s"
Else
	WScript.Echo "FAIL: no se encontro el archivo renombrado"
End If
