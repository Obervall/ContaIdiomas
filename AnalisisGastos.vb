Imports System.Data
Imports System.Data.OleDb
Imports System.Drawing
Imports System.Windows.Forms
Imports System.Windows.Forms.DataVisualization.Charting

Public Class AnalisisGastos

    Private cargandoCombos As Boolean = True

    Private Sub AnalisisGastos_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        cargandoCombos = True

        CmbEjercicio.DropDownStyle = ComboBoxStyle.DropDownList
        CmbMes.DropDownStyle = ComboBoxStyle.DropDownList
        CmbCuenta.DropDownStyle = ComboBoxStyle.DropDownList

        CargarCombosFiltro()

        cargandoCombos = False
        ActualizarAnalisisCompleto()
    End Sub

    ' =========================================================================
    ' 1. CARGA INICIAL DE COMBOS DE FILTRO
    ' =========================================================================
    Private Sub CargarCombosFiltro()
        If conexion1.State = ConnectionState.Closed Then conexion1.Open()

        ' A) Ejercicios disponibles en apuntes
        CmbEjercicio.Items.Clear()
        Using cmd As New OleDbCommand("SELECT DISTINCT EjercicioAPU FROM apuntes ORDER BY EjercicioAPU DESC", conexion1)
            Using dr As OleDbDataReader = cmd.ExecuteReader()
                While dr.Read()
                    If dr("EjercicioAPU") IsNot DBNull.Value Then
                        CmbEjercicio.Items.Add(dr("EjercicioAPU").ToString())
                    End If
                End While
            End Using
        End Using

        If CmbEjercicio.Items.Count = 0 Then CmbEjercicio.Items.Add(vAñoEjercicio.ToString())
        Dim idxEj As Integer = CmbEjercicio.Items.IndexOf(vAñoEjercicio.ToString())
        CmbEjercicio.SelectedIndex = If(idxEj >= 0, idxEj, 0)

        ' B) Meses (Índice 0 = Todo el año, 1..12 = Enero..Diciembre)
        CmbMes.Items.Clear()
        CmbMes.Items.Add(If(resManager.GetString("TodoElAño"), "Todo el año"))
        For m As Integer = 1 To 12
            Dim nombreMes As String = Globalization.CultureInfo.CurrentUICulture.DateTimeFormat.GetMonthName(m)
            CmbMes.Items.Add(Globalization.CultureInfo.CurrentUICulture.TextInfo.ToTitleCase(nombreMes))
        Next
        ' Seleccionamos el mes actual si estamos en el ejercicio en curso, o Todo el año si es un año pasado
        If CInt(CmbEjercicio.SelectedItem) = Date.Today.Year Then
            CmbMes.SelectedIndex = Date.Today.Month
        Else
            CmbMes.SelectedIndex = 0
        End If

        ' C) Cuentas Bancarias (Índice 0 = Todas las cuentas)
        CmbCuenta.Items.Clear()
        CmbCuenta.Items.Add(New ItemCuenta With {.Id = 0, .Nombre = If(resManager.GetString("TodasLasCuentas"), "Todas las cuentas")})
        Using cmdCta As New OleDbCommand("SELECT IdCuentaCUE, NombreCUE FROM cuentas ORDER BY NombreCUE ASC", conexion1)
            Using drCta As OleDbDataReader = cmdCta.ExecuteReader()
                While drCta.Read()
                    CmbCuenta.Items.Add(New ItemCuenta With {
                        .Id = Convert.ToInt32(drCta("IdCuentaCUE")),
                        .Nombre = drCta("NombreCUE").ToString().Trim()
                    })
                End While
            End Using
        End Using
        CmbCuenta.SelectedIndex = 0

    End Sub

    ' =========================================================================
    ' 2. EVENTOS DE CAMBIO DE FILTRO Y BOTÓN ACTUALIZAR
    ' =========================================================================
    Private Sub CmbEjercicio_SelectedIndexChanged(sender As Object, e As EventArgs) Handles CmbEjercicio.SelectedIndexChanged
        If Not cargandoCombos Then ActualizarAnalisisCompleto()
    End Sub

    Private Sub CmbMes_SelectedIndexChanged(sender As Object, e As EventArgs) Handles CmbMes.SelectedIndexChanged
        If Not cargandoCombos Then ActualizarAnalisisCompleto()
    End Sub

    Private Sub CmbCuenta_SelectedIndexChanged(sender As Object, e As EventArgs) Handles CmbCuenta.SelectedIndexChanged
        If Not cargandoCombos Then ActualizarAnalisisCompleto()
    End Sub

    Private Sub BtnActualizar_Click(sender As Object, e As EventArgs) Handles BtnActualizar.Click
        ActualizarAnalisisCompleto()
    End Sub

    ' =========================================================================
    ' 3. MOTOR PRINCIPAL: CÁLCULO DE LOS 4 KPIs Y LOS 3 GRÁFICOS
    ' =========================================================================
    Public Sub ActualizarAnalisisCompleto()
        If CmbEjercicio.SelectedItem Is Nothing Then Exit Sub
        If conexion1.State = ConnectionState.Closed Then conexion1.Open()

        Dim añoSel As Integer = CInt(CmbEjercicio.SelectedItem)
        Dim mesSel As Integer = CmbMes.SelectedIndex ' 0 = Todo el año, 1..12 = Mes concreto

        ' Capturamos el ID numérico de la cuenta seleccionada (0 = Todas las cuentas)
        Dim cuentaObj As ItemCuenta = TryCast(CmbCuenta.SelectedItem, ItemCuenta)
        Dim idCuentaSel As Integer = If(cuentaObj IsNot Nothing, cuentaObj.Id, 0)

        ' Filtro SQL dinámico común para el periodo seleccionado
        Dim filtroWhere As String = " WHERE EjercicioAPU = " & añoSel
        If mesSel > 0 Then
            filtroWhere &= " AND Month(FechaAPU) = " & mesSel
        End If
        If idCuentaSel > 0 Then
            filtroWhere &= " AND CuentaAPU = " & idCuentaSel
        End If

        ' ---------------------------------------------------------------------
        ' KPI 1: GASTO DEL PERIODO Y COMPARATIVA VS PERIODO ANTERIOR
        ' ---------------------------------------------------------------------
        Dim gastoActual As Decimal = ObtenerSumaSQL("SELECT SUM(ImporteAPU) FROM apuntes" & filtroWhere & " AND ImporteAPU < 0")
        gastoActual = Math.Abs(gastoActual)
        LblSumaGastos.Text = gastoActual.ToString("N2") & " " & vMoneda

        ' Calculamos periodo anterior (si es mes concreto -> mes anterior; si es año completo -> año anterior)
        Dim filtroAnterior As String = ""
        If mesSel > 1 Then
            filtroAnterior = " WHERE EjercicioAPU = " & añoSel & " AND Month(FechaAPU) = " & (mesSel - 1)
        ElseIf mesSel = 1 Then
            filtroAnterior = " WHERE EjercicioAPU = " & (añoSel - 1) & " AND Month(FechaAPU) = 12"
        Else
            filtroAnterior = " WHERE EjercicioAPU = " & (añoSel - 1)
        End If
        If idCuentaSel > 0 Then
            filtroAnterior &= " AND CuentaAPU = " & idCuentaSel
        End If

        Dim gastoAnterior As Decimal = Math.Abs(ObtenerSumaSQL("SELECT SUM(ImporteAPU) FROM apuntes" & filtroAnterior & " AND ImporteAPU < 0"))

        If gastoAnterior > 0D Then
            Dim diff As Decimal = gastoActual - gastoAnterior
            Dim pct As Decimal = (diff / gastoAnterior) * 100D
            Dim signo As String = If(diff > 0, "+", "")
            LblSubGastosPeriodo.Text = String.Format("{0}{1:N2} {2} ({0}{3:N1}%) vs anterior", signo, diff, vMoneda, pct)
            LblSubGastosPeriodo.ForeColor = If(diff <= 0, Color.DarkGreen, Color.Firebrick)
        Else
            LblSubGastosPeriodo.Text = If(resManager.GetString("SinDatosAnteriores"), "Sin datos en periodo anterior")
            LblSubGastosPeriodo.ForeColor = Color.DimGray
        End If

        ' ---------------------------------------------------------------------
        ' KPI 2: MEDIA MENSUAL (ÚLTIMOS 6 MESES CON ACTIVIDAD O DEL AÑO)
        ' ---------------------------------------------------------------------
        Dim fechaRef As Date = If(mesSel > 0, New Date(añoSel, mesSel, Date.DaysInMonth(añoSel, mesSel)), New Date(añoSel, 12, 31))
        Dim fechaHace6M As Date = fechaRef.AddMonths(-5)
        fechaHace6M = New Date(fechaHace6M.Year, fechaHace6M.Month, 1)

        Dim sql6M As String = "SELECT SUM(ImporteAPU) FROM apuntes WHERE ImporteAPU < 0 " &
                              "AND FechaAPU >= #" & fechaHace6M.ToString("yyyy-MM-dd") & "# " &
                              "AND FechaAPU <= #" & fechaRef.ToString("yyyy-MM-dd") & "#"
        If idCuentaSel > 0 Then
            sql6M &= " AND CuentaAPU = " & idCuentaSel
        End If

        Dim total6M As Decimal = Math.Abs(ObtenerSumaSQL(sql6M))
        Dim mediaMensual As Decimal = total6M / 6D
        LblMediaMensual.Text = mediaMensual.ToString("N2") & " " & vMoneda
        LblSubRitmoGasto.Text = If(resManager.GetString("PromedioUltimos6Meses"), "Promedio últimos 6 meses")

        ' ---------------------------------------------------------------------
        ' KPI 3: TASA DE AHORRO Y RATIO GASTO / INGRESO
        ' ---------------------------------------------------------------------
        Dim ingresosActual As Decimal = ObtenerSumaSQL("SELECT SUM(ImporteAPU) FROM apuntes" & filtroWhere & " AND ImporteAPU > 0")

        If ingresosActual > 0D Then
            Dim ahorroNeto As Decimal = ingresosActual - gastoActual
            Dim tasaAhorro As Decimal = (ahorroNeto / ingresosActual) * 100D
            Dim ratioGasto As Decimal = (gastoActual / ingresosActual) * 100D

            LblTasaAhorro.Text = tasaAhorro.ToString("N1") & " %"
            LblTasaAhorro.ForeColor = If(tasaAhorro >= 0, Color.DarkGreen, Color.Firebrick)
            LblSubTasaAhorro.Text = String.Format("Gasto / Ingreso: {0:N1}% ({1:N2} {2})", ratioGasto, ahorroNeto, vMoneda)
        Else
            LblTasaAhorro.Text = "0,0 %"
            LblTasaAhorro.ForeColor = Color.DimGray
            LblSubTasaAhorro.Text = If(resManager.GetString("SinIngresosPeriodo"), "Sin ingresos registrados")
        End If

        ' ---------------------------------------------------------------------
        ' KPI 4: MAYOR GASTO (TOP CONCEPTO DEL PERIODO)
        ' ---------------------------------------------------------------------
        Dim sqlTop1 As String = "SELECT TOP 1 conceptos.CodigoCON, SUM(apuntes.ImporteAPU) AS TotalGasto " &
                                "FROM apuntes INNER JOIN conceptos ON apuntes.ConceptoAPU = conceptos.IdConceptoCON " &
                                filtroWhere.Replace("WHERE ", "WHERE apuntes.") & " AND apuntes.ImporteAPU < 0 " &
                                "GROUP BY conceptos.CodigoCON ORDER BY SUM(apuntes.ImporteAPU) ASC"

        Using cmdTop As New OleDbCommand(sqlTop1, conexion1)
            Using drTop As OleDbDataReader = cmdTop.ExecuteReader()
                If drTop.Read() Then
                    Dim codConcepto As String = TraducirNombreConcepto(drTop("CodigoCON").ToString())
                    Dim impTop As Decimal = Math.Abs(ConvertirDecimalSeguro(drTop("TotalGasto")))
                    Dim pesoTop As Decimal = If(gastoActual > 0, (impTop / gastoActual) * 100D, 0D)

                    LblMayorGasto.Text = codConcepto
                    LblSubMayorGasto.Text = String.Format("{0:N2} {1} ({2:N1}% del gasto)", impTop, vMoneda, pesoTop)
                Else
                    LblMayorGasto.Text = "-"
                    LblSubMayorGasto.Text = "0,00 " & vMoneda
                End If
            End Using
        End Using

        ' ---------------------------------------------------------------------
        ' GRÁFICOS CIRCULARES (ANILLOS)
        ' ---------------------------------------------------------------------
        CargarChartClasificacion(filtroWhere)
        CargarChartTopConceptos(filtroWhere)
        CargarChartCuentas(filtroWhere)
    End Sub

    ' =========================================================================
    ' 4. GRÁFICO 1: POR CLASIFICACIÓN (ESENCIAL / OPCIONAL / DEUDA / AHORRO)
    ' =========================================================================
    Private Sub CargarChartClasificacion(filtroWhere As String)
        ConfigurarEstiloAnillo(Chart1, If(resManager.GetString("ClasificacionGasto"), "Clasificación").TrimEnd(":"c).Trim())
        Dim sql As String = "SELECT conceptos.ClasificacionCON, SUM(apuntes.ImporteAPU) AS Total " &
        "FROM apuntes INNER JOIN conceptos ON apuntes.ConceptoAPU = conceptos.IdConceptoCON " &
        filtroWhere.Replace("WHERE ", "WHERE apuntes.") & " AND apuntes.ImporteAPU < 0 " &
        "GROUP BY conceptos.ClasificacionCON ORDER BY SUM(apuntes.ImporteAPU) ASC"
        Using cmd As New OleDbCommand(sql, conexion1)
            Using dr As OleDbDataReader = cmd.ExecuteReader()
                While dr.Read()
                    Dim codClas As Integer = If(dr("ClasificacionCON") Is DBNull.Value, 1, Convert.ToInt32(dr("ClasificacionCON")))
                    Dim valor As Decimal = Math.Abs(ConvertirDecimalSeguro(dr("Total")))
                    If valor <= 0D Then Continue While
                    Dim etiqueta As String = ""
                    Select Case codClas
                        Case 1 : etiqueta = If(resManager.GetString("ClasificacionEsencial"), "Esencial").ToUpper()
                        Case 2 : etiqueta = If(resManager.GetString("ClasificacionOpcional"), "Opcional").ToUpper()
                        Case 3 : etiqueta = If(resManager.GetString("ClasificacionDeuda"), "Deuda").ToUpper()
                        Case 4 : etiqueta = If(resManager.GetString("ClasificacionAhorro"), "Ahorro").ToUpper()
                        Case Else : etiqueta = If(resManager.GetString("Otros"), "Otros").ToUpper()
                    End Select
                    AgregarPuntoAnillo(Chart1, etiqueta, valor)
                End While
            End Using
        End Using
    End Sub
    ' =========================================================================
    ' 5. GRÁFICO 2: TOP 6 CONCEPTOS + "OTROS"
    ' =========================================================================
    Private Sub CargarChartTopConceptos(filtroWhere As String)
        ConfigurarEstiloAnillo(Chart2, If(resManager.GetString("TopConceptos"), "Top Conceptos"))
        Dim sql As String = "SELECT conceptos.CodigoCON, SUM(apuntes.ImporteAPU) AS Total " &
        "FROM apuntes INNER JOIN conceptos ON apuntes.ConceptoAPU = conceptos.IdConceptoCON " &
        filtroWhere.Replace("WHERE ", "WHERE apuntes.") & " AND apuntes.ImporteAPU < 0 " &
        "GROUP BY conceptos.CodigoCON ORDER BY SUM(apuntes.ImporteAPU) ASC"
        Dim contador As Integer = 0
        Dim sumaOtros As Decimal = 0D
        Using cmd As New OleDbCommand(sql, conexion1)
            Using dr As OleDbDataReader = cmd.ExecuteReader()
                While dr.Read()
                    Dim valor As Decimal = Math.Abs(ConvertirDecimalSeguro(dr("Total")))
                    If valor <= 0D Then Continue While
                    contador += 1
                    If contador <= 6 Then
                        Dim nombreConcepto As String = TraducirNombreConcepto(dr("CodigoCON").ToString())
                        AgregarPuntoAnillo(Chart2, nombreConcepto, valor)
                    Else
                        sumaOtros += valor
                    End If
                End While
            End Using
        End Using
        If sumaOtros > 0D Then
            AgregarPuntoAnillo(Chart2, If(resManager.GetString("Otros"), "Otros").ToUpper(), sumaOtros)
        End If
    End Sub
    ' =========================================================================
    ' 6. GRÁFICO 3: GASTOS POR CUENTA BANCARIA
    ' =========================================================================
    Private Sub CargarChartCuentas(filtroWhere As String)
        ConfigurarEstiloAnillo(Chart3, If(resManager.GetString("GastosPorCuenta"), "Por Cuenta Bancaria"))

        Dim sql As String = "SELECT cuentas.NombreCUE, SUM(apuntes.ImporteAPU) AS Total " &
                        "FROM apuntes LEFT JOIN cuentas ON apuntes.CuentaAPU = cuentas.IdCuentaCUE " &
                        filtroWhere.Replace("WHERE ", "WHERE apuntes.") & " AND apuntes.ImporteAPU < 0 " &
                        "GROUP BY cuentas.NombreCUE ORDER BY SUM(apuntes.ImporteAPU) ASC"

        Using cmd As New OleDbCommand(sql, conexion1)
            Using dr As OleDbDataReader = cmd.ExecuteReader()
                While dr.Read()
                    Dim cuenta As String = If(dr("NombreCUE") Is DBNull.Value, "-", dr("NombreCUE").ToString().Trim())
                    Dim valor As Decimal = Math.Abs(ConvertirDecimalSeguro(dr("Total")))
                    If valor > 0D Then
                        AgregarPuntoAnillo(Chart3, cuenta, valor)
                    End If
                End While
            End Using
        End Using
    End Sub
    ' =========================================================================
    ' 7. AUXILIARES DE FORMATO DE GRÁFICOS Y CONSULTAS
    ' =========================================================================
    Private Sub ConfigurarEstiloAnillo(grafico As Chart, titulo As String)
        grafico.Series.Clear()
        grafico.Titles.Clear()
        grafico.Legends.Clear()
        grafico.Titles.Add(titulo)
        grafico.Titles(0).Font = New Font("Microsoft Sans Serif", 10, FontStyle.Bold)
        Dim leyenda As New Legend("Leyenda")
        leyenda.Docking = Docking.Bottom
        leyenda.Alignment = StringAlignment.Center
        grafico.Legends.Add(leyenda)
        Dim serie As New Series("Datos")
        serie.ChartType = SeriesChartType.Doughnut
        serie("DoughnutRadius") = "60"
        serie("PieLabelStyle") = "Disabled" ' Evita textos montados encima del anillo
        serie.LegendText = "#VALX (#PERCENT{P0})"
        serie.ToolTip = "#VALX: #VALY{N2} " & vMoneda & " (#PERCENT{P1})"
        grafico.Series.Add(serie)
    End Sub
    Private Sub AgregarPuntoAnillo(grafico As Chart, etiqueta As String, valor As Decimal)
        Dim idx As Integer = grafico.Series("Datos").Points.AddXY(etiqueta, Math.Round(valor, 2))
        grafico.Series("Datos").Points(idx).LegendText = String.Format("{0} ({1:N0} {2})", etiqueta, valor, vMoneda)
    End Sub
    Private Function ObtenerSumaSQL(sql As String) As Decimal
        Using cmd As New OleDbCommand(sql, conexion1)
            Dim res As Object = cmd.ExecuteScalar()
            If res IsNot Nothing AndAlso res IsNot DBNull.Value Then
                Return ConvertirDecimalSeguro(res)
            End If
        End Using
        Return 0D
    End Function
    Private Function TraducirNombreConcepto(codigoOriginal As String) As String
        Dim limpio As String = codigoOriginal.Trim()
        Dim llave As String = limpio.Replace(" ", "_").ToUpper()
        Dim trad As String = resManager.GetString(llave)
        If Not String.IsNullOrEmpty(trad) Then
            Return trad.Trim().ToUpper()
        End If
        Return limpio.Replace("_", " ").ToUpper()
    End Function
    Private Class ItemCuenta
        Public Property Id As Integer
        Public Property Nombre As String
        Public Overrides Function ToString() As String
            Return Nombre
        End Function
    End Class

End Class