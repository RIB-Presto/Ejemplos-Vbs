' Abrir el archivo CSV para escritura
' Dim archivo As String
' archivo = "C:\ruta\a\archivo.csv"


Msg = "Exporta un archivo CSV en el formato necesario para procesar con One Click LCA"
Msg = Msg & vbCrLf & vbCrLf & "Exporta sólo materiales donde Código2 tenga la clase:"
Msg = Msg & vbCrLf & vbCrLf & "BEAM | BUILDINGTECH | COLUMN | COVERINGS | DOOR | EXTERNAL WALL | FINISH | FOUNDATION | FURNITURE | HORIZONTAL FINISH | INTERNAL WALL | OTHER | ROOF | SITE | SLAB | STAIRS | SYSTEM | VERTICAL FINISH | WALL | WINDOW"  


Respuesta = MsgBox(Msg, vbOKCancel, "Exporta One Click LCA")
if Respuesta = vbOk then

	Set po = GetObject("", "Presto.App.18") 
	po.MsgClear
	po.MsgSetTabs "4;12;16;18"
	po.MsgText "CLASS"&vbtab& "MATERIAL"&vbtab& "QUANTITY"&vbtab& "QTY_TYPE" & vbnewline, 0

	po.SetElement 1, "Conceptos","Conceptos.Código" , """*""", "Conceptos.Nat == 8 && Conceptos.Código2 !="""" && Conceptos.Código2 !=""NA"" && Conceptos.CanTotPres"
	   
	' Recorrer los conceptos básicos
	While po.GetElement(1) = 0 
		CLASS_ = po.GetField ("Conceptos.Código2")
		MATERIAL = po.GetField ("Conceptos.Resumen")
		QUANTITY = po.EvalNum("Conceptos.CanTotPres")
		QTY_TYPE = Replace (UCase (po.GetField ("Conceptos.Ud")), ".", "")
		if QTY_TYPE = "L" then 
			QTY_TYPE = "M3"
			QUANTITY = QUANTITY / 1000
		end if
		if Left (QTY_TYPE, 1) = "U" then QTY_TYPE = "UNIT"
		
		po.MsgText CLASS_ & vbtab & MATERIAL & vbtab & QUANTITY & vbtab& QTY_TYPE & vbCrLf, 0
	Wend
End if

' Cerrar el archivo CSV
' Close #1

' MsgBox "Archivo CSV generado correctamente en " & archivo