'============================================================
' PROPOSITO:
'   Prepara Lista.inf a partir de Lista2.inf, recortando del
'   principio de cada linea una cantidad fija de caracteres
'   (pensado para lineas con formato "numero<tab>titulo").
'   Es un paso previo para RenamerDinamico.vbs, que despues lee
'   Lista.inf.
'
' USO:
'   Doble click, o: cscript CutNum.vbs
'   (debe correrse desde esta misma carpeta, que debe tener
'   Lista2.inf con el listado de origen)
'
' PIDE (en orden):
'   1) Cantidad de caracteres a quitar del principio de cada linea
'   2) Popup Si/No: si la numeracion de Lista2.inf es simetrica
'      (mismo ancho en todos los numeros). Si no se responde en
'      10 segundos, sigue con la respuesta por defecto.
'
' EFECTOS EN DISCO:
'   Sobreescribe Lista.inf sin pedir confirmacion.
'============================================================

cortar=inputbox("Digite la cantidad caracters a quitar")
Const ForReading = 1
Set fso = CreateObject("Scripting.FileSystemObject")
Set f1 = fso.CreateTextFile("Lista.inf", True)
Set ts = fso.OpenTextFile("Lista2.inf", ForReading)
Set objshell = createobject("Wscript.shell")
msg = objshell.popup("¿ La numeracion es Simetrica ?",10,"Mensaje Popup",36)
Do While Not ts.AtEndOfStream
	if msg=6 then
	else
		i=i+1
	end if
	cut=len(i)
	sText = replace(ts.ReadLine,"	","")
	tot=len(stext)
	If Trim(sText) <> "" Then
		finPal=mid(stext,cut+cortar,tot)
		f1.WriteLine (finpal)
	End If
loop
f1.Close

