'============================================================
' PROPOSITO:
'   Version de CopyScanFiles.vbs sin preguntas: siempre hace copia
'   diferencial (no escaneo) de archivos .mp4 y .jpg, de todas las
'   unidades del sistema, hacia sandbox\<carpeta origen>\.
'
' USO:
'   Doble click, o: cscript CSFAviJpg.vbs
'   (sin preguntas: arranca a copiar apenas se ejecuta)
'
' PIDE:
'   Nada por pantalla. Extensiones ("ext") y alcance ("sys") estan
'   fijos en las primeras lineas del script.
'
' EFECTOS EN DISCO:
'   Crea sandbox\ y sandbox\Auditoria.txt (log), y copia dentro de
'   sandbox\ todos los .mp4/.jpg que encuentre en todas las
'   unidades. No borra ni renombra nada del origen.
'
' NO TOCA:
'   La carpeta de Windows ni Program Files (32 y 64 bits).
'
' ADVERTENCIA:
'   No pide confirmacion de ningun tipo: al ejecutarlo empieza a
'   recorrer y copiar TODAS las unidades de inmediato.
'============================================================

Dim ext, ext2, except, sys, dir

escan = false
sys   = true
ext   = "mp4,jpg"
if ext <> "" Then
	ext = Split(ext,",")
End if

'Crear archivos y carpetas necesarios
Set fso = CreateObject("Scripting.FileSystemObject")
If not fso.FolderExists("sandbox") Then fso.CreateFolder "sandbox" End If
if not fso.FileExists("sandbox\Auditoria.txt") then fso.createtextfile("sandbox\Auditoria.txt") End if
Set ts  = fso.OpenTextFile("sandbox\Auditoria.txt",8, True)

if sys = true then
	'Lee todas las unidades de disco.
	Set discos = fso.drives
	ts.WriteLine ("---> Inicio	" & now)
	ts.WriteLine ("Accion	Ruta Carpeta	 Nombre Archivo 	 Extension 	 Ruta Completa")
	For each disk in discos
		On error resume next
		dir = disk.driveletter 
		if dir <> UCase(except) then
			Set IDir  = fso.getfolder(dir & ":\")
			ListDirs(IDir)
		end if
	Next
else
	'Lee una ubicación especifica.
	dir = inputbox("Digite la direccion del directorio de busqueda")
	If dir = "" Then
		WScript.quit
	End if

	Set IDir = fso.getfolder(dir)
	ts.WriteLine ("----> Inicio	" & now)
	ts.WriteLine ("Accion	Ruta Carpeta	 Nombre Archivo 	 Extension 	 Ruta Completa")
	ListDirs(IDir)
end if

ts.WriteLine ("----> Final	" & now)
ts.close

Function ListDirs(IFol)
	Set WshShell  = CreateObject("WScript.Shell")
	SYSTEMROOT    = UCase(WshShell.ExpandEnvironmentStrings("%SYSTEMROOT%"))
	PROGRAMFILES  = UCase(WshShell.ExpandEnvironmentStrings("%PROGRAMFILES%"))
	PROGRAMFILESx86   = UCase(WshShell.ExpandEnvironmentStrings("%PROGRAMFILES(x86)%"))
	Set directory = fso.GetFolder (IFol.path) 'obtener objeto file basado en una ruta
	If Left(UCase(directory), Len(SYSTEMROOT)) <> SYSTEMROOT AND Left(UCase(directory), Len(PROGRAMFILES)) <> PROGRAMFILES AND Left(UCase(directory), Len(PROGRAMFILESx86)) <> PROGRAMFILESx86 then 'No entra en el directorio de windows ni en sus subcarpetas
		NewPath = "sandbox\" & fso.GetBaseName(directory) & "\"
		For Each fichero IN directory.Files
			If escan = true Then
				If ext2 = "AllExt" Then
					ts.WriteLine ("Archivo	" & directory.path & "	" & fso.GetBaseName(fichero.Name) & "	" & fso.GetExtensionName(fichero.Name))
				Else
					For i = 0 to UBound(ext)
						If UCase(fso.GetExtensionName(fichero.Name)) = UCase(ext(i)) Then
							ts.WriteLine ("Archivo	" & directory.path & "	" & fso.GetBaseName(fichero.Name) & "	" & fso.GetExtensionName(fichero.Name))
						End if
					Next
				End if
			Else
				If ext2 = "AllExt" Then
					WScript.quit
				Else
					For i = 0 to UBound(ext)
						if UCase(fso.GetExtensionName(fichero.Name)) = UCase(ext(i)) Then
							If not fso.FolderExists(NewPath) Then fso.CreateFolder NewPath End If

							If fso.FileExists(NewPath & fichero.Name) Then
								If (fso.GetFile(NewPath & fichero.Name).DateLastModified <> fichero.DateLastModified) Then
									AlterName = fso.GetBaseName(NewPath & fichero.Name) & "_" & Replace(Replace(FormatDateTime(fichero.DateLastModified,0),"/","-"), ":","-") & fso.GetExtensionName(fichero.Name)
									fso.CopyFile fichero.path, NewPath  & "\" & AlterName, true
									ts.WriteLine ("Copiado	" & directory.path & "	" & fso.GetBaseName(fichero.Name) & "	" & fso.GetExtensionName(fichero.Name))
								End If
							Else
								fso.CopyFile fichero.path, NewPath & fichero.Name, true
								ts.WriteLine ("Copiado	" & directory.path & "	" & fso.GetBaseName(fichero.Name) & "	" & fso.GetExtensionName(fichero.Name))
							End If
						end if
					Next
				End If
			End If
		Next
	end if

	'Lee los subdirectorios de la carpeta actual y los los envia a la función ListDirs  
	On error resume next
	Set SubsIFol = IFol.subfolders
	For each SF in SubsIFol
		ListDirs(SF)
	Next
End Function