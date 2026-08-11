'============================================================
' PROPOSITO:
'   Renombra en bloque todos los archivos de una carpeta y sus
'   subcarpetas: agrega un prefijo al nombre, o busca un texto
'   dentro del nombre y lo reemplaza por otro.
'
' USO:
'   Doble click, o: cscript CambiarCoincidenciaOprefijo.vbs
'
' PIDE (en orden):
'   1) Carpeta donde buscar (recursivo, incluye subcarpetas)
'   2) Si/No: Si = agregar prefijo, No = buscar y reemplazar
'   3a) (si eligio Si) el prefijo a agregar
'   3b) (si eligio No) el texto a buscar, y el texto de reemplazo
'
' EFECTOS EN DISCO:
'   Renombra TODOS los archivos de la carpeta y subcarpetas.
'   No hay confirmacion previa ni log de nombre viejo -> nuevo.
'   Irreversible: si el texto buscado/reemplazado esta mal escrito
'   no hay forma de deshacerlo salvo un backup externo.
'============================================================

dire        = inputbox("Digite la direccion del directorio de busqueda")
result      = MsgBox ("Si: Para Aregar prefijo" + vbCrLf + "No: Para Modificar Coincidencia", vbYesNo, "Escoja una opcion")
Set fso     = CreateObject("Scripting.FileSystemObject")
Set IDir    = fso.getfolder(dire)

Set objshell = createobject("wscript.shell")
Select Case result
	Case vbYes
		pref = inputbox("Digite el prefijo que desea Agregar")
	Case vbNo
		busq = inputbox("Digite la Coincidencia a Buscar")
		pref = inputbox("Digite el reemplazo de la Coincidencia")
End Select

ListDirs(IDir)
msgbox "Finalizado",64

Function ListDirs(IFol)
	sum = ""
	Set directorio = fso.GetFolder (IFol.path)
	For Each fichero IN directorio.Files
		Set file = fso.GetFile(fichero)
		Select Case result
			Case vbYes
				b = pref & fichero.Name
			Case vbNo
				b = replace(fichero.Name, busq, pref)
		End Select
		sum = sum + "fso.moveFile  " & """" & directorio & "\" & fichero.Name & """" & "," & """" &  directorio & "\" & b & """" & vbCrLf
	Next
	Execute sum

	Set SubsIFol = IFol.subfolders
	For each SF in SubsIFol
		ListDirs(SF)
	Next
End Function
