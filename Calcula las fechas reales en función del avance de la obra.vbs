Comentario = "Calcula las fechas reales según el avance de la po"

Dim Opciones			
Opciones = Array (_
 "En las partidas se toman las cantidades directamente de los campos Can*"_
,"En las tareas se toman los importes de los campos PresTarea, CertTarea... que provienen de las líneas de medición"_
,"Solo afecta a las actividades calculadas"_
,"Si hay fecha real de inicio se mantiene"_
," "_
,"1  Certificación respecto a presupuesto"_
,"2  Certificación respecto a objetivo"_
,"3  Producción respecto a objetivo"_
,"4  Avance dado por el usuario en ""PorAvance"""_
)
            
For I = 0 to UBound (Opciones)
Mensaje = Mensaje & Opciones (i) &vbNewLine 
Next

Opcion = InputBox ("Opción" & vbNewLine & vbNewLine & Mensaje, Comentario, 0)
If IsNumeric (Opcion) Then 
	If Opcion >= 1 and Opcion <=4 then

		Set po = GetObject("", "Presto.App.18")
				
		po.MsgClear
		' Partidas o tareas, calculadas
		po.SetElement 1, "Relaciones", "Relaciones.Relación", , "(Conceptos.Nat==5 || Conceptos.Nat==218) && Relaciones.TipoActividadPlan == 2" 
		
		PrimeraVez = True
		While po.GetElement(1) = 0
			Codigo = po.GetField ("Conceptos.Código")
			Nat = po.GetField ("Conceptos.Nat")
			
			CanPres = po.GetField("Relaciones.CanPres") 
			CanObj = po.GetField("Relaciones.CanObj") 
			CanCert = po.GetField("Relaciones.CanCert") 
			CanReal = po.GetField("Relaciones.CanReal") 
			PresTarea = po.GetField("Relaciones.PresTarea") 
			CertTarea = po.GetField("Relaciones.CertTarea") 
			RealTarea = po.GetField("Relaciones.RealTarea") 
			ObjTarea = po.GetField("Relaciones.ObjTarea") 
			
			Avance = 0
			Select Case Opcion
				Case 1
					If Nat = 5 and CanPres Then Avance = CanCert / CanPres
					If Nat = 218 and PresTarea Then Avance = CertTarea / PresTarea
				Case 2
					If Nat = 5 and CanObj Then Avance = CanCert / CanObj
					If Nat = 218 and ObjTarea Then Avance = CertTarea / ObjTarea
				Case 3 
					If Nat = 5 and CanObj Then Avance = CanReal / CanObj
					If Nat = 218 and ObjTarea Then Avance = RealTarea / ObjTarea
				Case 4
					Avance = po.GetField("Relaciones.PorAvance") / 100
			End Select
			
			FecIPlan = po.GetField("Relaciones.FecIPlan")
			FecFPlan = po.GetField("Relaciones.FecFPlan")
			FecIReal = po.GetField("Relaciones.FecIReal")
			FecFReal = po.GetField("Relaciones.FecFReal")
			FecDia = po.EvalStr ("po.FecDía")
			
			' Fecha inicial
			FecIRealNueva = FecIReal
			If FecIReal = 0 And Avance > 0 Then 
				FecIRealNueva = FecIPlan 
			End If
					
			' Fecha final			
				FecFRealNueva = 0
				If FecIRealNueva > 0 Then
					FecFRealNueva = FecIRealNueva + round((FecFPlan - FecIPlan) * Avance, 0)
				End If
				' Por si se quiere cortar los avances a la fecha del día
				' If Cint(FecFRealNueva) > Cint(FecDia) Then FecFRealNueva = FecDia
				
				If FecIRealNueva <> FecIReal or FecFRealNueva <> FecFReal then
					po.SetField "Relaciones.FecIReal", Cint(FecIRealNueva)
					po.SetField "Relaciones.FecFReal", CInt(FecFRealNueva)
					If PrimeraVez Then 
						po.BeginRedo
						po.MsgText "Actividades modificadas" & vbNewLine, 0
						PrimeraVez = False
					End If
					po.UpdateRecord("Relaciones")
					po.MsgText Codigo & vbNewLine, 0
				End IF
		Wend
		po.EndRedo
	End If
End if
	