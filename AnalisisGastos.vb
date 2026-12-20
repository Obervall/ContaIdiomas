Imports System.Data
Imports System.Data.OleDb
Imports System.Drawing
Imports System.Windows.Forms
Imports System.Windows.Forms.DataVisualization.Charting

Public Class AnalisisGastos

    Private cargandoCombos As Boolean = True
    Private filtroClasificacionSQL As String

    Private Sub AnalisisGastos_Load(sender As Object, e As EventArgs) Handles MyBase.Load

		If My.Settings.FormPosicionAnalisis <> System.Drawing.Point.Empty Then
			' Opcional: Validar que la posición guardada esté dentro de la pantalla visible
			Me.StartPosition = FormStartPosition.Manual
			Me.Location = My.Settings.FormPosicionAnalisis
		End If

        Dim colsGuardadas As Integer = My.Settings.AnalisisGastosColumnas
        If colsGuardadas < NudColumnas.Minimum OrElse colsGuardadas > NudColumnas.Maximum Then colsGuardadas = 10
        NudColumnas.Value = colsGuardadas

        cargandoCombos = True

        CmbEjercicio.DropDownStyle = ComboBoxStyle.DropDownList
        CmbMes.DropDownStyle = ComboBoxStyle.DropDownList
        CmbCuenta.DropDownStyle = ComboBoxStyle.DropDownList
        CmbClasificacion.DropDownStyle = ComboBoxStyle.DropDownList

        CargarCombosFiltro()

        cargandoCombos = False
        ActualizarAnalisisCompleto()
    End Sub

    Private Sub NudColumnas_ValueChanged(sender As Object, e As EventArgs) Handles NudColumnas.ValueChanged
        If Not cargandoCombos Then
            My.Settings.AnalisisGastosColumnas = CInt(NudColumnas.Value)
            My.Settings.Save()
            ActualizarAnalisisCompleto()
        End If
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

        ' C) Cuentas Bancarias (-1 = Todas las cuentas [por defecto], 0 = Sin tarjetas, >0 = Cuenta concreta)
        CmbCuenta.Items.Clear()
        CmbCuenta.Items.Add(New ItemCuenta With {.Id = -1, .Nombre = If(resManager.GetString("TodasLasCuentas"), "Todas las cuentas")})
        CmbCuenta.Items.Add(New ItemCuenta With {.Id = 0, .Nombre = If(resManager.GetString("CuentasSinTarjetas"), "Cuentas principales (sin tarjetas)")})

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
        CmbCuenta.SelectedIndex = 0 ' Selecciona "Todas las cuentas" por defecto

        ' D) Clasificación del gasto (Índice 0 = Todas, 1 = Esencial, 2 = Opcional, 3 = Deuda, 4 = Ahorro)
        CmbClasificacion.Items.Clear()
        CmbClasificacion.Items.Add(If(resManager.GetString("TodasLasClasificaciones"), "Todas las clasificaciones"))
        CmbClasificacion.Items.Add(If(resManager.GetString("ClasificacionEsencial"), "Esencial").ToUpper())
        CmbClasificacion.Items.Add(If(resManager.GetString("ClasificacionOpcional"), "Opcional").ToUpper())
        CmbClasificacion.Items.Add(If(resManager.GetString("ClasificacionDeuda"), "Deuda").ToUpper())
        CmbClasificacion.Items.Add(If(resManager.GetString("ClasificacionAhorro"), "Ahorro").ToUpper())
        CmbClasificacion.SelectedIndex = 0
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

    Private Sub CmbClasificacion_SelectedIndexChanged(sender As Object, e As EventArgs) Handles CmbClasificacion.SelectedIndexChanged
        If Not cargandoCombos Then ActualizarAnalisisCompleto()
    End Sub

    Private Sub BtnActualizar_Click(sender As Object, e As EventArgs) Handles BtnActualizar.Click
        cargandoCombos = True
        CargarCombosFiltro()
        cargandoCombos = False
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

        ' Capturamos el ID numérico de la cuenta seleccionada:
        ' 0 = Cuentas principales (sin tarjetas), -1 = Todas las cuentas, >0 = Cuenta concreta
        Dim cuentaObj As ItemCuenta = TryCast(CmbCuenta.SelectedItem, ItemCuenta)
        Dim idCuentaSel As Integer = If(cuentaObj IsNot Nothing, cuentaObj.Id, 0)

        Dim filtroCuentaSQL As String = ""
        If idCuentaSel > 0 Then
            filtroCuentaSQL = " AND apuntes.CuentaAPU = " & idCuentaSel
        ElseIf idCuentaSel = 0 Then
            filtroCuentaSQL = " AND cuentas.TipoCUE <> 7"
        End If

        ' Capturamos el filtro de Clasificación (0 = Todas, 1..4 = Esencial..Ahorro)
        Dim clasSel As Integer = CmbClasificacion.SelectedIndex
        Dim filtroClasificacionSQL As String = If(clasSel > 0, " AND conceptos.ClasificacionCON = " & clasSel, " AND conceptos.ClasificacionCON > 0")

        ' Cláusula FROM común con doble JOIN con paréntesis (obligatorio en Microsoft Access)
        Dim fromConJoins As String = " FROM (apuntes INNER JOIN conceptos ON apuntes.ConceptoAPU = conceptos.IdConceptoCON) " &
                                     "INNER JOIN cuentas ON apuntes.CuentaAPU = cuentas.IdCuentaCUE "

        ' Filtro SQL dinámico común
        Dim filtroWhere As String = " WHERE apuntes.EjercicioAPU = " & añoSel & filtroCuentaSQL
        If mesSel > 0 Then
            filtroWhere &= " AND Month(apuntes.FechaAPU) = " & mesSel
        End If

        ' ---------------------------------------------------------------------
        ' KPI 1: GASTO DEL PERIODO Y COMPARATIVA VS PERIODO ANTERIOR
        ' ---------------------------------------------------------------------
        Dim sqlGastoActual As String = "SELECT SUM(apuntes.ImporteAPU)" & fromConJoins &
                                       filtroWhere & " AND apuntes.ImporteAPU < 0" & filtroClasificacionSQL
        Dim gastoActual As Decimal = Math.Abs(ObtenerSumaSQL(sqlGastoActual))
        LblSumaGastos.Text = gastoActual.ToString("N2") & " " & vMoneda

        ' Calculamos periodo anterior (si es mes concreto -> mes anterior; si es año completo -> año anterior)
        Dim filtroAnterior As String = ""
        If mesSel > 1 Then
            filtroAnterior = " WHERE apuntes.EjercicioAPU = " & añoSel & " AND Month(apuntes.FechaAPU) = " & (mesSel - 1) & filtroCuentaSQL
        ElseIf mesSel = 1 Then
            filtroAnterior = " WHERE apuntes.EjercicioAPU = " & (añoSel - 1) & " AND Month(apuntes.FechaAPU) = 12" & filtroCuentaSQL
        Else
            filtroAnterior = " WHERE apuntes.EjercicioAPU = " & (añoSel - 1) & filtroCuentaSQL
        End If

        Dim sqlGastoAnterior As String = "SELECT SUM(apuntes.ImporteAPU)" & fromConJoins &
                                         filtroAnterior & " AND apuntes.ImporteAPU < 0" & filtroClasificacionSQL
        Dim gastoAnterior As Decimal = Math.Abs(ObtenerSumaSQL(sqlGastoAnterior))

        If gastoAnterior > 0D Then
            Dim diff As Decimal = gastoActual - gastoAnterior
            Dim pct As Decimal = (diff / gastoAnterior) * 100D
            Dim signo As String = If(diff > 0, "+", "")
            Dim txtVsAnterior As String = If(resManager.GetString("VsAnterior"), "vs anterior")
            LblSubGastosPeriodo.Text = String.Format("{0}{1:N2} {2} ({0}{3:N1}%) {4}", signo, diff, vMoneda, pct, txtVsAnterior)
            LblSubGastosPeriodo.ForeColor = If(diff <= 0, Color.DarkGreen, Color.Firebrick)
        Else
            LblSubGastosPeriodo.Text = If(resManager.GetString("SinDatosAnteriores"), "Sin datos en periodo anterior")
            LblSubGastosPeriodo.ForeColor = Color.DimGray
        End If

        ' ---------------------------------------------------------------------
        ' KPI 2: MEDIA MENSUAL (ÚLTIMOS 6 MESES)
        ' ---------------------------------------------------------------------
        Dim fechaRef As Date = If(mesSel > 0, New Date(añoSel, mesSel, Date.DaysInMonth(añoSel, mesSel)), New Date(añoSel, 12, 31))
        Dim fechaHace6M As Date = fechaRef.AddMonths(-5)
        fechaHace6M = New Date(fechaHace6M.Year, fechaHace6M.Month, 1)

        Dim sql6M As String = "SELECT SUM(apuntes.ImporteAPU)" & fromConJoins &
                              "WHERE apuntes.ImporteAPU < 0" & filtroClasificacionSQL & filtroCuentaSQL &
                              " AND apuntes.FechaAPU >= #" & fechaHace6M.ToString("yyyy-MM-dd") & "# " &
                              "AND apuntes.FechaAPU <= #" & fechaRef.ToString("yyyy-MM-dd") & "#"

        Dim total6M As Decimal = Math.Abs(ObtenerSumaSQL(sql6M))
        Dim mediaMensual As Decimal = total6M / 6D
        LblMediaMensual.Text = mediaMensual.ToString("N2") & " " & vMoneda
        LblSubRitmoGasto.Text = If(resManager.GetString("PromedioUltimos6Meses"), "Promedio últimos 6 meses")

        ' ---------------------------------------------------------------------
        ' KPI 3: TASA DE AHORRO Y RATIO GASTO / INGRESO (Ingresos con ClasificacionCON > 0)
        ' ---------------------------------------------------------------------
        Dim sqlIngresos As String = "SELECT SUM(apuntes.ImporteAPU)" & fromConJoins &
                                    filtroWhere & " AND apuntes.ImporteAPU > 0 AND conceptos.ClasificacionCON > 0"
        Dim ingresosActual As Decimal = ObtenerSumaSQL(sqlIngresos)

        If ingresosActual > 0D Then
            Dim ahorroNeto As Decimal = ingresosActual - gastoActual
            Dim tasaAhorro As Decimal = (ahorroNeto / ingresosActual) * 100D
            Dim ratioGasto As Decimal = (gastoActual / ingresosActual) * 100D

            LblTasaAhorro.Text = tasaAhorro.ToString("N1") & " %"
            LblTasaAhorro.ForeColor = If(tasaAhorro >= 0, Color.DarkGreen, Color.Firebrick)
            Dim txtGastoIngreso As String = If(resManager.GetString("RatioGastoIngreso"), "Gasto / Ingreso")
            LblSubTasaAhorro.Text = String.Format("{0}: {1:N1}% ({2:N2} {3})", txtGastoIngreso, ratioGasto, ahorroNeto, vMoneda)
        Else
            LblTasaAhorro.Text = "0,0 %"
            LblTasaAhorro.ForeColor = Color.DimGray
            LblSubTasaAhorro.Text = If(resManager.GetString("SinIngresosPeriodo"), "Sin ingresos registrados")
        End If

        ' ---------------------------------------------------------------------
        ' KPI 4: MAYOR GASTO (TOP CONCEPTO DEL PERIODO)
        ' ---------------------------------------------------------------------
        Dim sqlTop1 As String = "SELECT TOP 1 conceptos.CodigoCON, SUM(apuntes.ImporteAPU) AS TotalGasto" & fromConJoins &
                                filtroWhere & " AND apuntes.ImporteAPU < 0" & filtroClasificacionSQL &
                                " GROUP BY conceptos.CodigoCON ORDER BY SUM(apuntes.ImporteAPU) ASC"

        Using cmdTop As New OleDbCommand(sqlTop1, conexion1)
            Using drTop As OleDbDataReader = cmdTop.ExecuteReader()
                If drTop.Read() Then
                    Dim codConcepto As String = TraducirNombreConcepto(drTop("CodigoCON").ToString())
                    Dim impTop As Decimal = Math.Abs(ConvertirDecimalSeguro(drTop("TotalGasto")))
                    Dim pesoTop As Decimal = If(gastoActual > 0, (impTop / gastoActual) * 100D, 0D)

                    LblMayorGasto.Text = codConcepto
                    Dim txtDelGasto As String = If(resManager.GetString("DelGasto"), "del gasto")
                    LblSubMayorGasto.Text = String.Format("{0:N2} {1} ({2:N1}% {3})", impTop, vMoneda, pesoTop, txtDelGasto)
                Else
                    LblMayorGasto.Text = "-"
                    LblSubMayorGasto.Text = "0,00 " & vMoneda
                End If
            End Using
        End Using

        ' ---------------------------------------------------------------------
        ' GRÁFICOS DE COLUMNAS
        ' ---------------------------------------------------------------------
        CargarChartClasificacion(fromConJoins, filtroWhere, filtroClasificacionSQL)
        CargarChartTopConceptos(fromConJoins, filtroWhere, filtroClasificacionSQL)
        CargarChartCuentas(fromConJoins, filtroWhere, filtroClasificacionSQL)
    End Sub

    ' =========================================================================
    ' 4. GRÁFICO 1: POR CLASIFICACIÓN (ESENCIAL / OPCIONAL / DEUDA / AHORRO)
    ' =========================================================================
    Private Sub CargarChartClasificacion(fromConJoins As String, filtroWhere As String, filtroClasificacionSQL As String)
        ConfigurarEstiloAnillo(Chart1, If(resManager.GetString("ClasificacionGasto"), "Clasificación").TrimEnd(":"c).Trim())

        Dim sql As String = "SELECT conceptos.ClasificacionCON, SUM(apuntes.ImporteAPU) AS Total" & fromConJoins &
                            filtroWhere & " AND apuntes.ImporteAPU < 0" & filtroClasificacionSQL &
                            " GROUP BY conceptos.ClasificacionCON ORDER BY SUM(apuntes.ImporteAPU) ASC"

        Using cmd As New OleDbCommand(sql, conexion1)
            Using dr As OleDbDataReader = cmd.ExecuteReader()
                While dr.Read()
                    Dim codClas As Integer = Convert.ToInt32(dr("ClasificacionCON"))
                    Dim valor As Decimal = Math.Abs(ConvertirDecimalSeguro(dr("Total")))
                    If valor <= 0D Then Continue While

                    Dim etiqueta As String = ""
                    Select Case codClas
                        Case 1 : etiqueta = If(resManager.GetString("ClasificacionEsencial"), "Esencial").ToUpper()
                        Case 2 : etiqueta = If(resManager.GetString("ClasificacionOpcional"), "Opcional").ToUpper()
                        Case 3 : etiqueta = If(resManager.GetString("ClasificacionDeuda"), "Deuda").ToUpper()
                        Case 4 : etiqueta = If(resManager.GetString("ClasificacionAhorro"), "Ahorro").ToUpper()
                    End Select
                    If Not String.IsNullOrEmpty(etiqueta) Then
                        AgregarPuntoAnillo(Chart1, etiqueta, valor)
                    End If
                End While
            End Using
        End Using
        If Chart1.ChartAreas.Count > 0 Then Chart1.ChartAreas(0).RecalculateAxesScale()
    End Sub

    ' =========================================================================
    ' 5. GRÁFICO 2: TOP 10 CONCEPTOS + "OTROS"
    ' =========================================================================
    Private Sub CargarChartTopConceptos(fromConJoins As String, filtroWhere As String, filtroClasificacionSQL As String)
        ConfigurarEstiloAnillo(Chart2, If(resManager.GetString("TopConceptos"), "Top Conceptos"))
        Dim sql As String = "SELECT conceptos.CodigoCON, SUM(apuntes.ImporteAPU) AS Total" & fromConJoins &
        filtroWhere & " AND apuntes.ImporteAPU < 0" & filtroClasificacionSQL &
        " GROUP BY conceptos.CodigoCON ORDER BY SUM(apuntes.ImporteAPU) ASC"
        Dim contador As Integer = 0
        Dim sumaOtros As Decimal = 0D
        Dim maxColumnas As Integer = CInt(NudColumnas.Value)
        Using cmd As New OleDbCommand(sql, conexion1)
            Using dr As OleDbDataReader = cmd.ExecuteReader()
                While dr.Read()
                    Dim valor As Decimal = Math.Abs(ConvertirDecimalSeguro(dr("Total")))
                    If valor <= 0D Then Continue While
                    contador += 1
                    If contador <= maxColumnas Then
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
        If Chart2.ChartAreas.Count > 0 Then Chart2.ChartAreas(0).RecalculateAxesScale()
    End Sub

    ' =========================================================================
    ' 6. GRÁFICO 3: GASTOS POR CUENTA BANCARIA
    ' =========================================================================
    Private Sub CargarChartCuentas(fromConJoins As String, filtroWhere As String, filtroClasificacionSQL As String)
        ConfigurarEstiloAnillo(Chart3, If(resManager.GetString("GastosPorCuenta"), "Por Cuenta Bancaria"))
        Dim sql As String = "SELECT cuentas.NombreCUE, SUM(apuntes.ImporteAPU) AS Total" & fromConJoins &
        filtroWhere & " AND apuntes.ImporteAPU < 0" & filtroClasificacionSQL &
        " GROUP BY cuentas.NombreCUE ORDER BY SUM(apuntes.ImporteAPU) ASC"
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
        If Chart3.ChartAreas.Count > 0 Then Chart3.ChartAreas(0).RecalculateAxesScale()
    End Sub

    Private Sub ConfigurarEstiloAnillo(grafico As Chart, titulo As String)
        grafico.Series.Clear()
        grafico.Titles.Clear()
        grafico.Legends.Clear()

        grafico.Titles.Add(titulo)
        grafico.Titles(0).Font = New Font("Microsoft Sans Serif", 10, FontStyle.Bold)

        ' Configuramos el área del gráfico limpia (sin cuadrícula recargada)
        If grafico.ChartAreas.Count > 0 Then
            With grafico.ChartAreas(0)
                .AxisX.MajorGrid.Enabled = False
                .AxisX.Interval = 1 ' Obliga a mostrar TODAS las etiquetas del eje X sin saltarse ninguna
                .AxisX.LabelStyle.Font = New Font("Microsoft Sans Serif", 8, FontStyle.Regular)
                .AxisX.LabelStyle.Angle = -35 ' Inclina ligeramente los nombres largos para que no choquen
                .AxisY.MajorGrid.LineColor = Color.Gainsboro
                .AxisY.LabelStyle.Format = "N0"
                .AxisY.Maximum = Double.NaN
                .AxisY.Minimum = 0
            End With
        End If

        Dim serie As New Series("Datos")
        serie.ChartType = SeriesChartType.Column ' Cambia a SeriesChartType.Bar si prefieres barras horizontales
        serie.IsValueShownAsLabel = True         ' Muestra el importe exacto encima de cada columna
        serie.LabelFormat = "N0"
        serie.Font = New Font("Microsoft Sans Serif", 8, FontStyle.Bold)
        serie.Palette = ChartColorPalette.BrightPastel
        serie.ToolTip = "#VALX: #VALY{N2} " & vMoneda & " (#PERCENT{P1})"
        grafico.Series.Add(serie)
    End Sub

    Private Sub AgregarPuntoAnillo(grafico As Chart, etiqueta As String, valor As Decimal)
        grafico.Series("Datos").Points.AddXY(etiqueta, Math.Round(valor, 2))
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

    Private Sub BtnSalir_Click(sender As Object, e As EventArgs) Handles BtnSalir.Click
        Me.Close()
    End Sub

    Private Sub AnalisisGastos_FormClosed(sender As Object, e As FormClosedEventArgs) Handles Me.FormClosed
        frmPrincipal.TsLabelFormulario.Text = resManager.GetString("Usuario") & ": " & txtAvisoBdActiva.Trim() & " " & frmPrincipal.rmse.GetString("MsgEspera")
    End Sub

    Private Sub Main_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
        ' Si el formulario está minimizado o maximizado, guardamos su estado "Normal"
        ' para evitar que la próxima vez se abra deformado.
        If Me.WindowState = FormWindowState.Normal Then
            My.Settings.FormPosicionAnalisis = Me.Location
        Else
            My.Settings.FormPosicionAnalisis = Me.RestoreBounds.Location
        End If
        ' Guardar los cambios en el disco duro
        My.Settings.Save()
    End Sub

End Class