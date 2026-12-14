Descripcion = "Corrige las unidades de medida"
' Puede buscar en Presto las unidades usadas mediante "Filtrar por diferencias"

Set po = GetObject("", "Presto.App.18")   
SoloLectura = (po.ReadOnly = 1)

If SoloLectura Then
	Respuesta = MsgBox ("La obra está en solo lectura. Los cambios se ven, pero no se aplican.", vbOKCancel, Descripcion)
End If
If Respuesta = vbOK or Not SoloLectura Then

Dim Pares 
Mensaje1 = "Se cambia el primer texto por el segundo, incluyendo todas las variantes de mayúsculas y minúsculas:"
Pares = Array (_
"u|ud","ud|ud"_
,"m|m", "m1|m","ml|m","km|km"_
,"m2|m2","m²|m2","ha|ha"_
,"m3|m3","m³|m3", "dm2|dm2","dm3|dm3","l|l"_
,"h|h"_
,"kg|kg","tm|t","t|t"_
,"cv|CV", "kw|kW","kwh|kWh"_
,"tnk|tkm"_
)
Mensaje2 = "Además se quitan puntos y espacios."
          
For i = 0 to UBound (Pares)
	Mensaje = Mensaje & Pares (i) &vbNewLine 
Next

Respuesta = MsgBox (Mensaje1  & vbNewLIne& vbNewLIne& Mensaje & vbNewLIne & Mensaje2 & vbNewLIne & Mensaje3 & vbNewLIne & vbNewLIne , vbOKCancel, Descripcion)
If Respuesta = vbOK then

     
	' Abre la tabla de conceptos con máscara y que tengan Unidad 
	po.SetElement 1, "Conceptos", "Conceptos.Código", """*""", "Conceptos.Ud != """""   

	PrimeraVez = True
	Cambios = 0
	While po.GetElement(1) = 0                        'Se posiciona en los elementos
		Codigo = po.GetField ("Conceptos.Código")
		UnidadOriginal = po.GetField ("Conceptos.Ud")
		Unidad = UnidadOriginal
		Unidad = Replace (Unidad,  " ", "")			' Quita espacios
		Unidad = Replace (Unidad,  ".", "")			' Quita puntos 

		Encontrado = False
		Par = 0
		While Par <= UBound(Pares) and Not Encontrado
			Pareja = Split(Pares (Par), "|") 
			If UCase(Pareja(0)) = UCase(Unidad) Then  
				Unidad = Pareja(1)
				Encontrado = True
			End if
			Par = Par + 1
		Wend 
		
		If  Unidad <> UnidadOriginal Then
			po.SetField "Conceptos.Ud", Unidad                                  
			If PrimeraVez = True Then	' Lanza el inicio de estas funciones justo cuando es necesario
				po.LogBegin ""
				po.SetModal 0
				po.BeginRedo
				po.SetUpdateScreen 0
				PrimeraVez = False
			End If
			po.UpdateRecord ("Conceptos")               
			Cambios = Cambios + 1
			po.LogMsg Codigo &": "& chr(9)& UnidadOriginal &chr(9)& Unidad, 0     ' Para comprobación
		End If
	Wend
	If PrimeraVez = False Then	' Lanza el fin del deshacer si se lanzó el inicio
		po.LogEnd
		po.SetModal 1
		po.EndRedo
		po.SetUpdateScreen 1
		po.UpdateScreen
	End If

	If Cambios = 1 then
		Texto = " cambio"
	else
		Texto = " cambios"
	END IF
	po.LogMsg Cambios & Texto, 1

End if
End If



