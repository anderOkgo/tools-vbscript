'============================================================
' PROPOSITO:
'   Cambia la extension de los archivos que coincidan con una
'   extension dada, recursivamente, dentro de una carpeta.
'
' USO:
'   Doble click, o: cscript ChangeExt.vbs
'
' PIDE (en orden):
'   1) Extension a buscar (ej: jpg)
'   2) Nueva extension (ej: png)
'   3) Carpeta donde buscar (recursivo, incluye subcarpetas)
'
' EFECTOS EN DISCO:
'   Renombra (MoveFile) los archivos que coincidan. Irreversible,
'   sin log de nombre viejo -> nuevo.
'
' NO TOCA:
'   La carpeta de Windows (%SYSTEMROOT%) ni sus subcarpetas.
'
' MODO NO INTERACTIVO (para pruebas automatizadas, uso normal no cambia):
'   Si se le pasan 3 argumentos, los usa en vez de preguntar con InputBox:
'   cscript ChangeExt.vbs <extension> <nueva_extension> <carpeta>
'============================================================

Dim ext, dir

If WScript.Arguments.Count >= 3 Then
	ext     = WScript.Arguments(0)
	new_ext = WScript.Arguments(1)
Else
	ext     = inputbox("Digite la extension ")
	new_ext = inputbox("Digite la nueva extension.")
End If
if ext = "" Then
	msgbox "Cancelado: no digito la extension",48
	WScript.quit
end if

'Crear archivos y carpetas necesarios
Set fso = CreateObject("Scripting.FileSystemObject")

'Directorio de Windows, para no modificar archivos del sistema
Set WshShell = CreateObject("WScript.Shell")
SYSTEMROOT   = UCase(WshShell.ExpandEnvironmentStrings("%SYSTEMROOT%"))

'Lee una ubicación especifica.
If WScript.Arguments.Count >= 3 Then
	dir = WScript.Arguments(2)
Else
	dir = inputbox("Digite la direccion del directorio de busqueda")
End If
If dir = "" Then
	msgbox "Cancelado: no digito la ruta de busqueda",48
	WScript.quit
End if

Set IDir = fso.getfolder(dir)
ListDirs(IDir)
If WScript.Arguments.Count >= 3 Then
	WScript.Echo "Terminado"
Else
	msgbox "Terminado",64
End If

Function ListDirs(IFol)
	Set directory = fso.GetFolder (IFol.path) 'obtener objeto file basado en una ruta
	If Left(UCase(directory), Len(SYSTEMROOT)) <> SYSTEMROOT then 'No entra en el directorio de windows ni en sus subcarpetas
		For Each fichero IN directory.Files
			If UCase(fso.GetExtensionName(fichero.Name)) = UCase(ext) Then
				AlterName = fso.GetBaseName(fichero.Name) & "." & new_ext
				fso.MoveFile fichero.path, IFol & "\" & AlterName
			End If
		Next
	end if
	
	'Lee los subdirectorios de la carpeta actual y los los envia a la función ListDirs
	Set SubsIFol = IFol.subfolders
	
	For each SF in SubsIFol
		ListDirs(SF)
	Next
End Function