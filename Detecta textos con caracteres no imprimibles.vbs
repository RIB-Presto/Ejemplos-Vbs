Descripcion = "Localiza textos con caracteres no imprimibles, además de '\' y '{'"

Dim Caracteres (32) 
For i = 1 to 30			' A partir del 32 empiezan los caracteres normales		
	Caracteres (i) = chr(i)
Next	
' Más caracteres a detectar
Caracteres (31) = "\"	'chr(92)
Caracteres (32) = "{"	'chr(123)

' Caracteres que no afectan
Caracteres (9) = chr(1)   	' Tabulador
Caracteres (10) = chr(1)   	' Nueva línea
Caracteres (13) = chr(1)	' Retorno de carro   

Set po = GetObject("", "Presto.App.18") 

Mensaje = Descripcion & vbCrLf & vbCrLf & "Marca el campo Tag" & vbNewLine & vbNewLine
SoloLectura = po.ReadOnly
If SoloLectura Then
	Mensaje = Mensaje & "La po está en solo lectura. Sólo se emitirán los mensajes."
End if
Respuesta = MsgBox (Mensaje & vbNewLine, vbOK, Descripcion)

If Respuesta = vbOK then
	PrimeraVez = True		' Para activar el BeginRedo una sola vez

	po.SetElement 1, "Conceptos","Conceptos.Código", """*""" , "len (Conceptos.Texto) || Conceptos.It!= 0"
				
	While po.GetElement(1) = 0
		Codigo = po.GetField ("Conceptos.Código")
		Texto = po.GetText ("Conceptos.Texto")
		It_ = po.GetFieldNum ("Conceptos.It")
		For i = 1 to UBound(Caracteres)
			Posicion = InStr (Texto, Caracteres(i))
			If Posicion or (len(Texto)=0 and It_=1) Then 
				If PrimeraVez = True Then	' Lanza el inicio de estas funciones justo cuando es necesario
					po.LogBegin ""
					po.SetModal 0
					po.BeginRedo
					po.SetUpdateScreen 0
					PrimeraVez = False
				End If
				po.SetField "Conceptos.Tag", 1	
				po.UpdateRecord("Conceptos")
				If Posicion < 11 Then 
					Cadena = Mid (Texto, 1, 20)  & "..."
				else 
					Cadena = "..." & Mid (Texto, Posicion -10, 20) & "..."
				End If
					if Posicion=0 then
					   Cadena="El texto está vacío, solo hay caracteres rtf de saltos de línea"
					   po.LogMsg Codigo & vbTab & Cadena , 0
					else
				       po.LogMsg Codigo & vbTab & " Chr(" & asc(Caracteres(i)) & ") en posición " & Posicion & chr(9) & " " & Cadena , 0
				    end if
				Exit For			
			End IF
		Next
	Wend
	po.LogMsg "FIN",0
	If PrimeraVez = False Then	' Lanza el fin del deshacer si se lanzó el inicio
		po.SetModal 1
		po.EndRedo
		po.SetUpdateScreen 1
		po.UpdateScreen
	End If
po.LogEnd
End if
	 