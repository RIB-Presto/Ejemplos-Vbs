Descripcion = "Asigna color en proporción al importe de los capítulos" 

Dim Colores 			' Pregunta el color base del sistema HSB H (Hue)
Colores = Array (_
"0     Rojo"_
,"11   Naranja"_
,"17   Amarillo"_
,"33   Verde"_
,"44   Turquesa"_
,"50   Cian"_
,"62   Azul"_
,"75   Magenta"_
,"82   Violeta"_
,"100 Rojo"_
)

Mensaje = "Asigna color a los capítulos del primer nivel en proporción a su importe" & vbLf
Mensaje = Mensaje & "No altera el color de los conceptos con precio nulo"& vbLf & vbLf 

For i = 0 to UBound (Colores)
Mensaje = Mensaje & Colores (i) &vbLf 
Next

Hue = InputBox (Mensaje &vbLf  & "Color base entre 0 y 100:" & vbNewLine, Descripcion, 0)

If Hue <> "" then       ' Cancelar
    If IsNumeric (Hue) Then 
        if Hue >= 0 and Hue <= 100 then 
            Hue = Hue / 100
            Main
        End if
    End if
End If
            
Sub Main
Dim Conceptos (100, 2)
    
    Suma = 0
    NumConceptos = 0
    PresMin = 99999999999
    PresMax = 0
    PrimeraVez = True

    Set po = GetObject("", "Presto.App.18") 				' Lee los conceptos del primer nivel 
    po.SetElement 1, "Conceptos","Conceptos.Código" , """*""", "Conceptos.Nivel == 1 && Conceptos.Pres > 0"
    
    While po.GetElement(1) = 0 and NumConceptos < 100			' Lee los precios, calcula número, suma, mínimo y máximo
        Codigo = po.GetField ("Conceptos.Código")
        Pres = po.GetField ("Conceptos.Pres")
        Conceptos (NumConceptos, 0) = Codigo
        Conceptos (NumConceptos, 1) = Pres
        Suma = Suma + Pres
        If Pres > PresMax Then PresMax = Pres 
        If Pres <> 0 and Pres < PresMin Then PresMin = Pres 
        NumConceptos = NumConceptos + 1
    Wend

    For i = 0 to NumConceptos - 1				' Cálculo de pesos y colores
        Pres = Conceptos (i, 1)
        Saturation =  Peso (Pres, PresMin, PresMax)  ' La saturación es lo que varía con el peso
        If Saturation = 0 Then 
            RGBColor = 0		
        Else 					
            RGBColor = HSBtoRGB (Hue, Saturation, 1)		' Conversión de HSB a RGB , el brillo es 1
        End If
        If PrimeraVez = True Then
			po.SetModal 0
			po.BeginRedo
			po.SetUpdateScreen 0
            PrimeraVez = False
        End if
        po.FindEqual "Conceptos", "Conceptos.Código", Conceptos(i, 0)   ' Actualiza el valor
        po.SetField "Conceptos.Color", RGBColor
        po.UpdateRecord ("Conceptos")
    Next
	If PrimeraVez = False Then	' Lanza el fin del deshacer si se lanzó el inicio
		po.SetModal 1
		po.EndRedo
		po.SetUpdateScreen 1
		po.UpdateScreen
	End If
End Sub

Function Peso (Pres, PresMin, PresMax)
	If Pres < PresMin * 1.04 Then		 	' Si son muy bajos evita el blanco
		Peso = 0.03
		Else If Pres > PresMax *.98 Then 	' Si son muy altos evita la división por cero
			Peso = 1
			Else If Pres > PresMin Then
				Peso = -1 / log((Pres - PresMin) / (PresMax - PresMin))   ' Proporcional al log del importe
				If Peso > 1 then Peso = 1
			End If
		End If
	End If
End Function
	
Function HSBtoRGB(ByVal Hue, ByVal Saturation, ByVal Brightness) ' Funcion genérica que convierte HSB en RGB
    If Saturation = 0 Then
        ' Si la saturación es 0, el color es una escala de grises
        R = Brightness
        G = Brightness
        B = Brightness
    Else
        ' Calcular el ángulo en el círculo de color (0 a 360 grados)
        Hue = Hue * 360 Mod 360

        Dim H, i, f, p, q, t
        H = Hue / 60
        i = Int(H)
        f = H - i
        p = Brightness * (1 - Saturation)
        q = Brightness * (1 - Saturation * f)
        t = Brightness * (1 - Saturation * (1 - f))

        Select Case i
            Case 0
                R = Brightness
                G = t
                B = p
            Case 1
                R = q
                G = Brightness
                B = p
            Case 2
                R = p
                G = Brightness
                B = t
            Case 3
                R = p
                G = q
                B = Brightness
            Case 4
                R = t
                G = p
                B = Brightness
            Case Else
                R = Brightness
                G = p
                B = q
        End Select
    End If

    ' Escalar los valores de 0 a 255
    R = Int(R * 255)
    G = Int(G * 255)
    B = Int(B * 255)

	HSBtoRGB = RGB(R, G, B)
End Function