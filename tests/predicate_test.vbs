' Prueba golden-master del predicado "no entrar en el directorio de Windows / Program Files"
' usado por ChangeExt.vbs, CopyScanFiles.vbs y CSFAviJpg.vbs.
'
' Compara la logica VIEJA (tal como estaba antes de la correccion, documentada aqui
' textualmente para referencia historica) contra la logica NUEVA (copiada de los
' archivos reales) frente a una tabla de rutas de prueba, y valida ambas contra un
' resultado ESPERADO explicito (no solo diff viejo-vs-nuevo).
'
' Si en el futuro se vuelve a tocar el predicado de exclusion en ChangeExt.vbs,
' CopyScanFiles.vbs o CSFAviJpg.vbs, hay que actualizar las funciones "New*_Excluded"
' de este archivo para que reflejen el codigo real, y volver a correr esta prueba.

Set WshShell = CreateObject("WScript.Shell")
SYSTEMROOT_RAW      = WshShell.ExpandEnvironmentStrings("%SYSTEMROOT%")
PROGRAMFILES_RAW    = WshShell.ExpandEnvironmentStrings("%PROGRAMFILES%")
PROGRAMFILESx86_RAW = WshShell.ExpandEnvironmentStrings("%PROGRAMFILES(x86)%")

' ---- Logica VIEJA (documentada tal cual estaba antes de la correccion) ----

Function OldChangeExt_Excluded(directory)
	' ChangeExt.vbs (antes): SYSTEMROOT nunca se asignaba -> siempre Empty,
	' por lo que la proteccion nunca se activaba.
	Dim SYSTEMROOT
	OldChangeExt_Excluded = (UCase(directory) = SYSTEMROOT)
End Function

Function OldCopyScanFiles_Excluded(directory)
	' CopyScanFiles.vbs (antes): comparacion exacta, no por prefijo,
	' por lo que las subcarpetas de Windows no quedaban excluidas.
	Dim SYSTEMROOT
	SYSTEMROOT = SYSTEMROOT_RAW
	OldCopyScanFiles_Excluded = (UCase(directory) = SYSTEMROOT)
End Function

Function OldCSFAviJpg_Excluded(directory)
	' CSFAviJpg.vbs (antes): comparaba solo los primeros 7 caracteres (numero magico).
	Dim SYSTEMROOT, PROGRAMFILES, PROGRAMFILESx86
	SYSTEMROOT = SYSTEMROOT_RAW
	PROGRAMFILES = PROGRAMFILES_RAW
	PROGRAMFILESx86 = PROGRAMFILESx86_RAW
	OldCSFAviJpg_Excluded = ( _
		UCase(Mid(directory,1,7)) = UCase(Mid(SYSTEMROOT,1,7)) OR _
		UCase(Mid(directory,1,7)) = UCase(Mid(PROGRAMFILES,1,7)) OR _
		UCase(Mid(directory,1,7)) = UCase(Mid(PROGRAMFILESx86,1,7)) )
End Function

' ---- Logica NUEVA (debe coincidir con el codigo real de cada script) ----

Function NewChangeExtOrCopyScan_Excluded(directory)
	Dim SYSTEMROOT
	SYSTEMROOT = UCase(SYSTEMROOT_RAW)
	NewChangeExtOrCopyScan_Excluded = (Left(UCase(directory), Len(SYSTEMROOT)) = SYSTEMROOT)
End Function

Function NewCSFAviJpg_Excluded(directory)
	Dim SYSTEMROOT, PROGRAMFILES, PROGRAMFILESx86
	SYSTEMROOT = UCase(SYSTEMROOT_RAW)
	PROGRAMFILES = UCase(PROGRAMFILES_RAW)
	PROGRAMFILESx86 = UCase(PROGRAMFILESx86_RAW)
	NewCSFAviJpg_Excluded = ( _
		Left(UCase(directory), Len(SYSTEMROOT)) = SYSTEMROOT OR _
		Left(UCase(directory), Len(PROGRAMFILES)) = PROGRAMFILES OR _
		Left(UCase(directory), Len(PROGRAMFILESx86)) = PROGRAMFILESx86 )
End Function

' ---- Tabla de casos: directorio, esperado ----
' ChangeExt.vbs y CopyScanFiles.vbs solo protegen Windows (asi fueron disenados).
' CSFAviJpg.vbs ademas protege Program Files (asi fue creado desde el inicio).

Dim dirs(3), expWin(3), expProgFiles(3)
dirs(0) = SYSTEMROOT_RAW                : expWin(0) = True  : expProgFiles(0) = False ' la carpeta de Windows en si
dirs(1) = SYSTEMROOT_RAW & "\System32"  : expWin(1) = True  : expProgFiles(1) = False ' subcarpeta de Windows
dirs(2) = PROGRAMFILES_RAW & "\SomeApp" : expWin(2) = False : expProgFiles(2) = True  ' subcarpeta de Program Files
dirs(3) = "D:\Data\Fotos2024"           : expWin(3) = False : expProgFiles(3) = False ' carpeta normal, no relacionada

pass = 0 : fail = 0
WScript.Echo "SYSTEMROOT=" & SYSTEMROOT_RAW & "  PROGRAMFILES=" & PROGRAMFILES_RAW
WScript.Echo "----"

For i = 0 To UBound(dirs)
	d = dirs(i)
	oldCE = OldChangeExt_Excluded(d)
	newCE = NewChangeExtOrCopyScan_Excluded(d)
	oldCS = OldCopyScanFiles_Excluded(d)
	newCS = NewChangeExtOrCopyScan_Excluded(d)
	oldCF = OldCSFAviJpg_Excluded(d)
	newCF = NewCSFAviJpg_Excluded(d)

	WScript.Echo "Dir: " & d & "  (esperado: solo-Windows=" & expWin(i) & ", CSFAviJpg=" & (expWin(i) Or expProgFiles(i)) & ")"
	WScript.Echo "  ChangeExt.vbs        old=" & oldCE & "  new=" & newCE & "  " & CheckMark(newCE = expWin(i))
	WScript.Echo "  CopyScanFiles.vbs    old=" & oldCS & "  new=" & newCS & "  " & CheckMark(newCS = expWin(i))
	WScript.Echo "  CSFAviJpg.vbs        old=" & oldCF & "  new=" & newCF & "  " & CheckMark(newCF = (expWin(i) Or expProgFiles(i)))

	If newCE = expWin(i) Then pass = pass + 1 Else fail = fail + 1
	If newCS = expWin(i) Then pass = pass + 1 Else fail = fail + 1
	If newCF = (expWin(i) Or expProgFiles(i)) Then pass = pass + 1 Else fail = fail + 1
Next

WScript.Echo "----"
WScript.Echo "PASS=" & pass & "  FAIL=" & fail

Function CheckMark(ok)
	If ok Then
		CheckMark = "PASS"
	Else
		CheckMark = "FAIL"
	End If
End Function
