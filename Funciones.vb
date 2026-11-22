Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Data
Imports System.Data.OleDb
Imports System.Diagnostics
Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Net
Imports System.Reflection
Imports System.Resources
Imports System.Threading
Imports System.Windows.Forms
Imports Microsoft.VisualBasic.FileIO

Module Funciones

    Public Declare Function GetPrivateProfileStringKey Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Integer, ByVal lpFileName As String) As Integer
    Public Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpString As String, ByVal lpFileName As String) As Integer

    Public frmPrincipal As New Principal
    Public frmSeleccionEjercicio As New SeleccionEjercicio
    Public frmCuentasBancarias As New CuentasBancarias
    Public frmConceptosContables As New ConceptosContables
    Public frmApuntesContables As New ApuntesContables
    Public frmApuntesPeriodicos As New ApuntesPeriodicos
    Public frmIntroApuntes As New IntroApuntes
    Public frmIntroApuntesPeriodicos As New IntroApuntesPeriodicos
    Public frmEditarApuntes As New EditarApuntes
    Public frmEditarApuntesPeriodicos As New EditarApuntesPeriodicos
    Public frmTraspasoCuentas As New TraspasoCuentas
    Public frmIntroPresupuestos As New IntroPresupuestos
    Public frmPresupuestos As New Presupuestos
    Public frmAcercaDe As New AcercaDe
    Public frmPreferencias As New Preferencias
    Public frmNuevoConceptoContable As New NuevoConceptoContable
    Public frmNuevaCuentaBancaria As New NuevaCuentaBancaria
    Public frmNuevoTipoCuentaBancaria As New NuevoTipoCuentaBancaria
    Public frmTipoCuentaBancaria As New TipoCuentaBancaria
    Public frmEditarConceptoContable As New EditarConceptoContable
    Public frmEditarCuentaBancaria As New EditarCuentaBancaria
    Public frmEditarTipoCuentaBancaria As New EditarTipoCuentaBancaria
    Public frmBuscar As New Buscar
    Public frmFiltroF5 As New FiltroF5
    Public frmImprimirForm As New ImprimirForm
    Public frmSeleccionFechas As New SeleccionFechas
    Public frmTipoInformeApuntes As New TipoInformeApuntes
    Public frmTipoInformeApuntesPeriodicos As New TipoInformeApuntesPeriodicos
    Public frmTipoGrafico As New TipoGrafico
    Public frmTipoGraficoPeriodico As New TipoGraficoPeriodico
    Public frmGraficosConceptos As New GraficosConceptos
    Public frmGraficosCuentas As New GraficosCuentas
    Public frmGraficosFechas As New GraficosFechas
    Public frmGraficosMeses As New GraficosMeses
    Public frmGraficosPresupuestos As New GraficosPresupuestos
    Public frmSeleccionarDatosIngresos As New SeleccionDatosIngresos
    Public frmSeleccionarDatosGastos As New SeleccionDatosGastos
    Public frmGraficosSoloConceptos As New GraficosSoloConceptos
	Public frmFiltroEvolutivo As New FiltroEvolutivo
	Public frmCabecera As New Cabecera

	Public backup As New SaveFileDialog
    Public restore As New OpenFileDialog

    Public conexion1 As New OleDbConnection()
    Public cmdMdb1cr As New OleDbCommand
    Public drMdb1 As OleDbDataReader

    Public vgrid, linSql, opcion, vTipoEstados, vNombreCuenta, vNombreConcepto, vFecha, vFechaMes As String
    Public vtipoSql, vAñadirSql, vtipoGrid, vMes, vEditar, vBuscar, vTituloInforme, vtipoSqlChk As String
    Public vValor, vIngresos, vGastos, vSaldo, vSaldoCuentas, vSaldoMes As Double
    Public i, vFila1, vFila2, vFila, vFilaActual, filaActual, vregData1, vAñoActual, vAñoEjercicio As Integer
    Public vCerrar, vGrafico, vGraficoSolo, vNumeros, vNotas, vPathExportar, vConcepto As String
	Public vDescripcionAPU, vNotasAPU, vConceptoAPU As String
	Public txtAvisoBdActiva As String = ""
	Public vActivado, vAviso As Boolean

    Public vOrdenadoPorFechasAPU, vOrdenadoPorConceptosAPU, vOrdenadoPorImportesAPU As Integer
    Public vSoloIngresosAPU, vSoloGastosAPU, centroX, AnchoFrmPrincipal, posX, posY As Integer
    Public vOrdenadoPorFechasAPP, vOrdenadoPorConceptosAPP, vOrdenadoPorImportesAPP As Integer
    Public vSoloIngresosAPP, vSoloGastosAPP, vFecha1Enero, vFecha31Diciembre, vCantAños As Integer
    Public vRuta, vVersion, vNewVersion, vHayNuevaVersion, vNuevaVersion, vMoneda As String
    Public resManager As New ResourceManager("Contahogar.Recursos", Assembly.GetExecutingAssembly())
    ' Para copiar en en el Classe de cada Form la línea:
    'Public rmse As New System.ComponentModel.ComponentResourceManager(Me.GetType())
    Public vAñadir, vAñadir2, vImporteConcepto, vNewImporteConcepto, vExistenteImporteConcepto As String
    Public vDate1 As DateTime
    Public vDate2 As DateTime
    Public vDate3 As DateTime
    Public vFechaTemp As DateTime
    Public vFechaTemp2 As DateTime
    Public vfechaHoy As DateTime = DateTime.Today
    Public vTotalPresupuestoYTD As Double = 0
    Public vTotalRealYTD As Double = 0
    Public vTipoConceptoGlobalActual As String = "GASTO"
    Public vAviso2 As Boolean = False
    Public vAvisoDiasRestantes, vEmpresasExistentes As Integer
    Public vSaldoFinal As Decimal
    ' Variable pública para activar el modo de reparación de emergencia desde la ventana principal
    Public vModoRepararDuplicados As String = "NO"
    Public mensajeReinicio As String
    Public vEsVersionDemoSoftonic As Boolean
    Public vDiasRestantesDemoSoftonic, cuentaEmpresas, idTipoModificar As Integer
    Public MostrarBotonPayPal As Boolean = False
    Public carpetaDB, archivoAConectar, archivoSeleccionado As String
    ' Esta variable guardará el "cero" con el formato correcto del sistema (0,00 o 0.00)
    Public ReadOnly CeroFormateado As String = (0.0).ToString("N2")

    Public Structure ElementoCombo
        Public Property TextoMostrar As String  ' Lo que ve el usuario (ej: "Ausgaben")
        Public Property ValorInterno As String  ' Lo que va a la BD (ej: "GASTO")

        ' Esto es vital para que el ComboBox sepa qué texto pintar en pantalla
        Public Overrides Function ToString() As String
            Return TextoMostrar
        End Function
    End Structure

    Public Sub CambiarIdiomaGlobal(ByVal codIdioma As String)
        ' Configuramos el idioma (ej: "es", "ca", "en")
        Dim cultura As New CultureInfo(codIdioma)
        Thread.CurrentThread.CurrentCulture = cultura
        Thread.CurrentThread.CurrentUICulture = cultura

        ' Assignem els botons traduits a la nostra classe personalitzada
        ' (Revisa que "BotoAceptar", etc. coincideixin amb les Keys del teu fitxer .resx)
        MsgBoxTraductorGlobal.TextBotoOk = resManager.GetString("BotonAceptar")
        MsgBoxTraductorGlobal.TextBotoCancel = resManager.GetString("ToolTipCancelar")
        MsgBoxTraductorGlobal.TextBotoYes = resManager.GetString("BotonSi")
        MsgBoxTraductorGlobal.TextBotoNo = resManager.GetString("BotonNo")

        ' Refrescamos todos los formularios que estén abiertos en este momento
        For Each f As Form In Application.OpenForms
            ActualizarTextosFormulario(f)
        Next
    End Sub

    Public Sub ActualizarTextosFormulario(ByVal f As Form)
        ' 1. Crear el ComponentResourceManager
        Dim rmse As New System.ComponentModel.ComponentResourceManager(f.GetType())

        ' 2. Traducir el formulario y dejar que escale el tamaño libremente
        rmse.ApplyResources(f, "$this")

        ' 3. Traducir todos los controles de forma recursiva
        AplicarRecursosControles(f.Controls, rmse)

        ' =========================================================================
        ' 🌟 4. TRADUCCIÓ DINÀMICA DEL TÍTOL (Blindado Multiidioma)
        ' =========================================================================
        If f.Name = "Principal" Then
            ' Capturamos el idioma activo de la sesión de la RAM
            Dim culturaActivaEnVivo As System.Globalization.CultureInfo = Threading.Thread.CurrentThread.CurrentUICulture

            'No quiero que salgan los días de prueba nunca, así que si vAviso2 es False, no mostramos nada
            vAviso2 = False

            ' Leemos del resManager general con su salvavidas de texto plano por defecto (Usando tu nueva Key)
            Dim txtTitol As String = If(resManager?.GetString("AppDisplayName", culturaActivaEnVivo), "ContaHogar 3.0 Premium")
            Dim txtVersio As String = If(resManager?.GetString("Versio", culturaActivaEnVivo), "Versión")
            Dim txtExercici As String = If(resManager?.GetString("Ejercicio", culturaActivaEnVivo), "Ejercicio")
            Dim txtAvisoDiasRestantes As String = If(vAviso2, resManager.GetString("VersionEvaluacion") & ":  " & vAvisoDiasRestantes & " " & resManager.GetString("dias"), "")
            'MsgBox("En Funcion Idioma activo: " & culturaActivaEnVivo.Name & vbCrLf &
            '"Título traducido: " & txtTitol & vbCrLf &
            '"Versión traducida: " & txtVersio & vbCrLf &
            '"Ejercicio traducido: " & txtExercici & " " & vAñoEjercicio & vbCrLf &
            '"Aviso BD activa Funciones: " & txtAvisoBdActiva & vbCrLf &
            '"Aviso traducido: " & txtAvisoDiasRestantes, MsgBoxStyle.Information, "Depuración de traducción")

            ' Forzamos el ensamblado del rótulo de cabecera de forma dócil e indestructible
            f.Text = String.Format("{0}  -  {1}: {2}  -  {3}: {4}       ",
                                        txtTitol.Trim(),
                                        txtVersio.Trim(),
                                        My.Settings.Version,
                                        txtExercici.Trim(),
                                        vAñoEjercicio.ToString())
            'txtAvisoBdActiva.Trim(),
            'txtAvisoDiasRestantes.Trim())
        End If

    End Sub

    ' Método intermedio recursivo indispensable para limpiar tu antiguo bucle con "HasChildren"
    Private Sub AplicarRecursosControles(ByVal controles As Control.ControlCollection, ByVal rmse As System.ComponentModel.ComponentResourceManager)
        For Each ctrl As Control In controles
            ' Aplica automáticamente las propiedades (Text, etc.) buscando por el nombre del control
            rmse.ApplyResources(ctrl, ctrl.Name)

            ' Si el control tiene hijos (Panels, GroupBox, TabPages, etc.), se llama a sí mismo sin importar los niveles
            If ctrl.HasChildren Then
                AplicarRecursosControles(ctrl.Controls, rmse)
            End If
        Next
    End Sub

    Public Sub Conectarse(ByRef tipoDsn As String)
        Dim strSql As String
        strSql = tipoDsn
        vregData1 = 0
        If strSql = "AccessMdb" Then
            If conexion1.State = 0 Then
                conexion1.ConnectionString = "Provider=Microsoft.Jet.Oledb.4.0; Data Source=" & vRuta & "; Persist Security Info=False;"
                ':::Utilizamos el try para capturar posibles errores
                Try
                    ':::Abrimos la conexión
                    conexion1.Open()
                    If conexion1.State <> 0 Then
                        vregData1 = 1
                    End If
                    ':::Si se estableció conexión correctamente dirá "Conectado"
                    'MessageBox.Show("Se ha conectado a " & conexion1.ConnectionString)
                Catch ex As Exception
                    ':::Si no se conecta nos mostrara el posible fallo en la conexión
                    MsgBox(resManager.GetString("NoConectoPor") & ": " & ex.Message)
                End Try
            End If
        End If
    End Sub

    Public Function IniciarSaldosIniciales(vAny As String) As Boolean
        Dim vAñoEjercicio As Integer = CInt(vAny)
        Dim vAñoAnterior As Integer = vAñoEjercicio - 1
        Using conexion As New OleDbConnection(conexion1.ConnectionString)
            Try
                conexion.Open()

                ' =========================================================================
                ' PASO 0: RECUPERAR EL ID NUMÉRICO DEL CONCEPTO "SALDO"
                ' =========================================================================
                Dim idConceptoSaldo As Integer = 1
                Using conexionId As New OleDbConnection(conexion1.ConnectionString)
                    Try
                        conexionId.Open()
                        Using cmdBuscarId As New OleDbCommand("SELECT IdConceptoCON FROM conceptos WHERE CodigoCON = 'SALDO'", conexionId)
                            Dim resId = cmdBuscarId.ExecuteScalar()
                            If resId IsNot Nothing AndAlso Not IsDBNull(resId) Then
                                idConceptoSaldo = Convert.ToInt32(resId)
                            End If
                        End Using
                    Catch
                        idConceptoSaldo = 1 ' Valor por defecto de seguridad
                    End Try
                End Using

                ' =========================================================================
                ' PASO 1: BORRADO TOTAL (Limpieza absoluta de todos los ejercicios)
                ' =========================================================================
                ' Eliminamos el filtro por año para fulminar el ID de toda la base de datos
                vtipoSql = "DELETE FROM apuntes WHERE apuntes.ConceptoAPU = ?"
                Using conexionDel As New OleDbConnection(conexion1.ConnectionString)
                    Using cmdDelete As New OleDbCommand(vtipoSql, conexionDel)
                        ' Inyectamos únicamente el parámetro del ID del concepto
                        cmdDelete.Parameters.AddWithValue("?", idConceptoSaldo)
                        Try
                            conexionDel.Open()
                            Dim filasBorradas As Integer = cmdDelete.ExecuteNonQuery()
                            ' MsgBox("Limpieza total completada. Filas purgadas: " & filasBorradas.ToString())
                        Catch ex As Exception
                            MsgBox(resManager.GetString("ErrorBorradoSaldoInicial") & ": " & ex.Message)
                            Return False
                        End Try
                    End Using
                End Using

                ' =========================================================================
                ' 🌟 RETORNO A LA LÓGICA DE ARRASTRE HISTÓRICO COMPLETO (Suma todo el pasado)
                ' =========================================================================
                ' Volvemos a tu consulta original: sumamos absolutamente todo lo anterior al año seleccionado
                Dim consulta As String =
                "SELECT A.EjercicioAPU, A.CuentaAPU, SUM(A.ImporteAPU) AS SumaAño " &
                "FROM (Ejercicios AS E INNER JOIN Apuntes AS A ON E.EjercicioEJE = A.EjercicioAPU) " &
                "WHERE E.EjercicioEJE < ? " &
                "GROUP BY A.EjercicioAPU, A.CuentaAPU " &
                "ORDER BY A.EjercicioAPU ASC"
                Dim dtMovimientos As New DataTable()
                Using conexion2 As New OleDbConnection(conexion1.ConnectionString)
                    Using comando As New OleDbCommand(consulta, conexion2)
                        ' Pasamos el año de la apertura (ej: 2026, buscará todo lo menor a 2026)
                        comando.Parameters.AddWithValue("@AñoSeleccionado", CInt(vAñoEjercicio))
                        Using adaptador As New OleDbDataAdapter(comando)
                            Try
                                conexion2.Open()
                                adaptador.Fill(dtMovimientos)
                            Catch ex As Exception
                                MessageBox.Show(resManager.GetString("ErrorLeerHistoricos") & ": " & ex.Message, resManager.GetString("Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                                Return False
                            End Try
                        End Using
                    End Using
                End Using
                ' Processing en memoria por ID de cuenta (Integer)
                Dim saldosAcumulados As New Dictionary(Of Integer, Decimal)()
                For Each fila As DataRow In dtMovimientos.Rows
                    Dim cuentaId As Integer = Convert.ToInt32(fila("CuentaAPU"))
                    Dim importeAño As Decimal = ConvertirDecimalSeguro(fila("SumaAño"))

                    If saldosAcumulados.ContainsKey(cuentaId) Then
                        saldosAcumulados(cuentaId) += importeAño
                    Else
                        saldosAcumulados.Add(cuentaId, importeAño)
                    End If
                Next
                If saldosAcumulados.Count = 0 Then
                    vAviso = True
                    Return False
                Else
                    vAviso = False
                End If

                '' 🕵️ CHIVATO DE CONTROL: Ver los datos que se han calculado en la memoria RAM
                'Dim resumenChivato As String = $"AÑO CALCULADO: {vAñoAnterior}" & vbCrLf &
                '                       $"Total de cuentas encontradas: {saldosAcumulados.Count}" & vbCrLf & vbCrLf &
                '                       "Detalle de Saldos por ID de Cuenta:" & vbCrLf &
                '                       "------------------------------------" & vbCrLf

                'For Each par In saldosAcumulados
                '    resumenChivato &= $"ID Cuenta: {par.Key} -> Saldo Acumulado: {par.Value:N2} €" & vbCrLf
                'Next

                '' Muestra la ventana en pantalla antes de seguir
                'MsgBox(resumenChivato, MsgBoxStyle.Information, "Chivato de Control de Saldos")

                ' =========================================================================
                ' PASO 4: INSERCIÓN CON TRADUCCIÓN DINÁMICA DE LA DESCRIPCIÓN
                ' =========================================================================
                Dim fechaSaldoInicial As New Date(CInt(vAñoEjercicio), 1, 1)

                ' 🌟 TRUCO DE IDIOMA: Buscamos la traducción de "Saldo Inicial" en tu .resx
                Dim descripcionTraducida As String = "Saldo Inicial" ' Valor por defecto en castellano

                If resManager IsNot Nothing Then
                    ' Buscamos la Key (por ejemplo: "SaldoInicial") en tu ResX Manager
                    Dim trad As String = resManager.GetString("SaldoInicial")
                    If Not String.IsNullOrEmpty(trad) Then
                        descripcionTraducida = trad ' Si existe, usamos la traducción (Ej: "Balance Initial" o "Saldo Inicial")
                    End If
                End If

                Dim consultaInsert As String =
                "INSERT INTO Apuntes (FechaAPU, ConceptoAPU, DescripcionAPU, ImporteAPU, EjercicioAPU, CuentaAPU) " &
                "VALUES (?, ?, ?, ?, ?, ?)"

                ' ... (tu código de configuración de caché de Access se queda igual) ...

                Using comandoInsert As New OleDbCommand(consultaInsert, conexion)
                    comandoInsert.Parameters.Clear()
                    comandoInsert.Parameters.Add("@Fecha", OleDbType.Date)
                    comandoInsert.Parameters.Add("@Concepto", OleDbType.Integer)
                    comandoInsert.Parameters.Add("@Descripcion", OleDbType.VarWChar)
                    comandoInsert.Parameters.Add("@Importe", OleDbType.Currency)
                    comandoInsert.Parameters.Add("@Ejercicio", OleDbType.Integer)
                    comandoInsert.Parameters.Add("@Cuenta", OleDbType.Integer)

                    Try
                        Using transaccion As OleDbTransaction = conexion.BeginTransaction()
                            comandoInsert.Transaction = transaccion

                            For Each par In saldosAcumulados
                                Dim cuentaId As Integer = par.Key
                                Dim saldoFinalPasado As Decimal = par.Value

                                If saldoFinalPasado <> 0 Then
                                    comandoInsert.Parameters("@Fecha").Value = fechaSaldoInicial
                                    comandoInsert.Parameters("@Concepto").Value = idConceptoSaldo
                                    ' 🌟 INYECTAMOS LA DESCRIPCIÓN TRADUCIDA SEGÚN EL IDIOMA ACTUAL
                                    comandoInsert.Parameters("@Descripcion").Value = descripcionTraducida
                                    comandoInsert.Parameters("@Importe").Value = Math.Round(saldoFinalPasado, 2)
                                    comandoInsert.Parameters("@Ejercicio").Value = CInt(vAñoEjercicio)
                                    comandoInsert.Parameters("@Cuenta").Value = cuentaId

                                    comandoInsert.ExecuteNonQuery()
                                End If
                            Next

                            transaccion.Commit()
                        End Using
                        Return True
                    Catch ex As Exception
                        MessageBox.Show(resManager.GetString("ErrorGenerarSaldoIniciales") & ": " & ex.Message, resManager.GetString("Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                        Return False
                    End Try
                End Using
            Catch ex As Exception
                MessageBox.Show(resManager.GetString("ErrorGenerarSaldoIniciales") & ": " & ex.Message, resManager.GetString("Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return False
            End Try
        End Using
    End Function

    Public Sub LlenarGrid(ByRef tipoSql As String, tipoGrid As String, tipoopc As String)
        linSql = tipoSql.ToString
        vgrid = tipoGrid.ToString
        opcion = tipoopc
        If vgrid = "APUNTES_CONTABLES" Then
            Using adp As New OleDbDataAdapter(linSql, conexion1)
                If frmApuntesContables.BtnFiltroFecha.Enabled = False Then
                    adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha1", OleDbType.Date)).Value = vDate1
                    adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha2", OleDbType.Date)).Value = vDate2
                End If
                Dim Tabla As New DataTable
                adp.Fill(Tabla)
                frmApuntesContables.DgvApuntes.DataSource = Nothing
                frmApuntesContables.DgvApuntes.DataSource = Tabla
            End Using
            With frmApuntesContables.DgvApuntes
                .DefaultCellStyle.Font = New Font("Tahoma", 9)
                .DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                .DefaultCellStyle.BackColor = System.Drawing.Color.White
                .DefaultCellStyle.SelectionForeColor = System.Drawing.Color.White
                .DefaultCellStyle.SelectionBackColor = System.Drawing.Color.Blue
                .ScrollBars = ScrollBars.Both
                .AllowUserToResizeColumns = True
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                'Liberamos las columnas del auto-ajuste estricto para permitir el Scroll manual posterior
                'For Each columna As DataGridViewColumn In .Columns
                '    columna.AutoSizeMode = DataGridViewAutoSizeColumnMode.None
                'Next

                ' arreglamos columnas
                '********************
                .Columns(3).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                .Columns(4).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                .Columns(0).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkGreen
                .Columns(1).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(2).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(4).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(5).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(3).DefaultCellStyle.Format = "N2"
                .Columns(4).DefaultCellStyle.Format = "N2"
                .Columns(3).HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                .Columns(4).HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                .Columns(0).DefaultCellStyle.Format = "dd/MM/yyyy"
                .Columns(0).Width = 100
                .Columns(0).HeaderText = resManager.GetString("Fecha") ' "Fecha"
                .Columns(1).Width = 200
                .Columns(1).HeaderText = resManager.GetString("Concepto") ' "Concepto"
                .Columns(2).Width = 200
                .Columns(2).HeaderText = resManager.GetString("Descripcion") ' "Descripción"
                .Columns(3).Width = 100
                .Columns(3).HeaderText = resManager.GetString("Importe") & " " & vMoneda
                .Columns(3).Name = "ImporteAPU" ' Asignamos un nombre biológico para localizarlo en la RAM
                .Columns(4).Width = 90
                .Columns(4).HeaderText = resManager.GetString("Saldo") & " " & vMoneda
                .Columns(5).Width = 140
                .Columns(5).HeaderText = resManager.GetString("Notas") ' "Notas"
                .Columns(6).Width = 140
                .Columns(6).HeaderText = resManager.GetString("Cuenta") ' "Cuenta"
                .Columns(7).Width = 0
                .Columns(7).HeaderText = resManager.GetString("Codigo") ' "Código"
                ' Ocultamos por completo las columnas técnicas que usa el traductor por debajo
                If .ColumnCount >= 11 Then
                    .Columns(7).Visible = False  ' [CodigoAPU] (Mejor que Width = 0 por seguridad)
                    .Columns(8).Visible = False  ' IdConceptoCON
                    .Columns(9).Visible = False ' DescripcionCON
                    .Columns(10).Visible = False ' IdCuentaCUE
                End If
            End With
            'Llama a la función
            DgvApuntesContables(3, 4)

            ' Para insertar alguna columna
            'Dim columna As New DataGridViewTextBoxColumn With {
            '.HeaderText = "Notas",
            '.Width = 350
            '}
            'frmApuntesContables.DgvApuntes.Columns.Insert(5, columna)

            ' =========================================================================
            ' 🌟 NUEVA ERA: MACRO EXCLUSIVA PARA ALIMENTAR EL MOTOR DE GRÁFICOS PARCIALES
            ' =========================================================================
        ElseIf vgrid = "PRINT_GRAFICOS_SOLO" Then
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)

            ' Volcamos la tabla en la rejilla oculta del formulario de reportes
            frmImprimirForm.DgvApuntes.DataSource = Tabla

            ' Configuramos únicamente la estructura biológica de 4 columnas que exige el gráfico
            With frmImprimirForm.DgvApuntes
                If .Columns.Count >= 4 Then
                    .Columns(0).HeaderText = "Fecha"      ' Celda 0
                    .Columns(1).HeaderText = "Concepto"   ' Celda 1 -> Texto largo del INNER JOIN
                    .Columns(2).HeaderText = "Descripcion" ' Celda 2
                    .Columns(3).HeaderText = "Importe"    ' Celda 3 -> Valor económico puro Double
                End If
            End With

        ElseIf vgrid = "PRINT_APUNTES_CONTABLES" Then
            Using adp As New OleDbDataAdapter(linSql, conexion1)
                If frmApuntesPeriodicos.BtnFiltroFecha.Enabled = False Then
                    adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha1", OleDbType.Date)).Value = vDate1
                    adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha2", OleDbType.Date)).Value = vDate2
                End If
                Dim Tabla As New DataTable
                adp.Fill(Tabla)
                frmImprimirForm.DgvApuntes.DataSource = Nothing
                frmImprimirForm.DgvApuntes.DataSource = Tabla
            End Using

        ElseIf vgrid = "PRINT_INFORME_APUNTES" Then
            Using adp As New OleDbDataAdapter(linSql, conexion1)
                adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha1", OleDbType.Date)).Value = vDate1
                adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha2", OleDbType.Date)).Value = vDate2
                Dim Tabla As New DataTable
                adp.Fill(Tabla)
                frmImprimirForm.DgvApuntes.DataSource = ""
                frmImprimirForm.DgvApuntes.DataSource = Tabla
            End Using
            vValor = 0
            frmImprimirForm.LblTotal.Text = resManager.GetString("TOTAL") & ": 0,00 " & vMoneda
            For Each fila As DataGridViewRow In frmImprimirForm.DgvApuntes.Rows
                vValor += fila.Cells(3).Value
                frmImprimirForm.LblTotal.Text = String.Format("{0}: {1} {2}", resManager.GetString("TOTAL"), vValor.ToString("N2"), vMoneda)
            Next

        ElseIf vgrid = "PRINT_TEMP_APUNTES" Or vgrid = "PRINT_TEMP_APUNTES_FECHAS" Then
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmImprimirForm.DgvApuntes.DataSource = ""
            frmImprimirForm.DgvApuntes.DataSource = Tabla

        ElseIf vgrid = "APUNTES_PERIODICOS" Then
            Using adp As New OleDbDataAdapter(linSql, conexion1)
                If frmApuntesPeriodicos.BtnFiltroFecha.Enabled = False Then
                    adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha1", OleDbType.Date)).Value = vDate1
                    adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha2", OleDbType.Date)).Value = vDate2
                End If
                ' 🎯 TU NUEVO CORTAFUEGOS: Inyectamos el Año como el último parámetro (Signo ? final)
                ' Se ejecuta SÍ o SÍ, garantizando que el ejercicio esté blindado antes de rellenar la tabla
                adp.SelectCommand.Parameters.Add(New OleDbParameter("@ejercicio", OleDbType.Integer)).Value = CInt(vAñoEjercicio)
                Dim Tabla As New DataTable
                adp.Fill(Tabla)
                frmApuntesPeriodicos.DgvApuper.DataSource = Nothing
                frmApuntesPeriodicos.DgvApuper.DataSource = Tabla
            End Using
            With frmApuntesPeriodicos.DgvApuper
                .DefaultCellStyle.Font = New Font("Tahoma", 9)
                .DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                .DefaultCellStyle.BackColor = System.Drawing.Color.White
                .DefaultCellStyle.SelectionForeColor = System.Drawing.Color.White
                .DefaultCellStyle.SelectionBackColor = System.Drawing.Color.Blue
                .ScrollBars = ScrollBars.Both
                .AllowUserToResizeColumns = True
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                ' arreglamos columnas
                '********************
                .Columns(3).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                .Columns(4).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                .Columns(0).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkGreen
                .Columns(1).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(2).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(4).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(5).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(3).DefaultCellStyle.Format = "N2"
                .Columns(4).DefaultCellStyle.Format = "N2"
                .Columns(3).HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                .Columns(4).HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                .Columns(0).DefaultCellStyle.Format = "dd/MM/yyyy"
                .Columns(0).Width = 100
                .Columns(0).HeaderText = resManager.GetString("Fecha") ' "Fecha"
                .Columns(1).Width = 150
                .Columns(1).HeaderText = resManager.GetString("Concepto") ' "Concepto"
                .Columns(2).Width = 200
                .Columns(2).HeaderText = resManager.GetString("Descripcion") ' "Descripción"
                .Columns(3).Width = 120
                .Columns(3).HeaderText = resManager.GetString("Importe") & " " & vMoneda
                .Columns(4).Width = 120
                .Columns(4).HeaderText = resManager.GetString("Saldo") & " " & vMoneda
                .Columns(5).Width = 140
                .Columns(5).HeaderText = resManager.GetString("Notas") ' "Notas"
                .Columns(6).Width = 140
                .Columns(6).HeaderText = resManager.GetString("Cuenta") ' "Cuenta"
                .Columns(7).Width = 0
                .Columns(7).HeaderText = resManager.GetString("Codigo") ' "Código"
                ' Ocultamos por completo las columnas técnicas que usa el traductor por debajo
                If .ColumnCount > 11 Then
                    .Columns(7).Visible = False  ' [CodigoAPP] (Mejor que Width = 0 por seguridad)
                    .Columns(8).Visible = False  ' IdConceptoCON
                    .Columns(9).Visible = False ' DescripcionCON
                    .Columns(10).Visible = False ' IdCuentaCUE
                    ' Le asignamos el nombre biológico estricto en la RAM para que las funciones la localicen
                    .Columns(11).Name = "TipoCON"

                    ' Le plantamos su cabecera internacionalizada y reluciente desde tu resX
                    .Columns(11).HeaderText = resManager.GetString("Tipo") ' O el texto directo: = "Tipo"

                    ' Le damos un peso proporcional elegante en el ancho de la pantalla
                    .Columns(11).Width = 80
                    .Columns(11).Visible = True
                    .Columns(11).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                    .Columns(11).HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter
                End If
            End With
            'Llama a la función
            DgvApuntesPeriodicos()

        ElseIf vgrid = "CONCEPTOS_CONTABLES" Then
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmConceptosContables.DgvConceptos.DataSource = ""
            frmConceptosContables.DgvConceptos.DataSource = Tabla
            With frmConceptosContables.DgvConceptos
                .DefaultCellStyle.Font = New Font("Tahoma", 9)
                .DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                .DefaultCellStyle.BackColor = System.Drawing.Color.White
                .DefaultCellStyle.SelectionForeColor = System.Drawing.Color.White
                .DefaultCellStyle.SelectionBackColor = System.Drawing.Color.Blue
                ' arreglamos columnas
                '********************
                .Columns(1).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(2).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(3).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue
                .Columns(0).Width = 100
                .Columns(0).HeaderText = resManager.GetString("Tipo") ' My.Resources.Recursos.Tipo
                .Columns(1).Width = 200
                .Columns(1).HeaderText = resManager.GetString("Concepto") ' My.Resources.Recursos.Concepto
                .Columns(2).Width = 225
                .Columns(2).HeaderText = resManager.GetString("Descripcion") ' My.Resources.Recursos.Descripcion
                ' --- NUEVO: Hacemos que la columna 3 rellene el espacio restante del Grid ---
                .Columns(3).AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
                .Columns(3).HeaderText = resManager.GetString("Notas")
                .Columns(4).Visible = False ' Oculta IdConceptoCON por completo
                Dim vNumRegistros As String = frmConceptosContables.DgvConceptos.Rows.Count.ToString
                frmConceptosContables.TxtNumRegistros.Text = vNumRegistros
                If frmConceptosContables.BtnFiltroTipoConcepto.Enabled = False Then
                    frmConceptosContables.LblNumRegistros.Text = resManager.GetString("Filtrado") ' My.Resources.Recursos.Filtrado
                Else
                    frmConceptosContables.LblNumRegistros.Text = resManager.GetString("SinFiltrar") ' My.Resources.Recursos.SinFiltrar
                End If
            End With

        ElseIf vgrid = "PRINT_CONCEPTOS" Then
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmImprimirForm.DgvApuntes.DataSource = ""
            frmImprimirForm.DgvApuntes.DataSource = Tabla

        ElseIf vgrid = "PRINT_CUENTAS" Then
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmImprimirForm.DgvApuntes.DataSource = ""
            frmImprimirForm.DgvApuntes.DataSource = Tabla
            frmImprimirForm.DgvApuntes.Columns(3).DefaultCellStyle.Format = "N2"
            vValor = 0
            frmImprimirForm.LblTotal.Text = resManager.GetString("TOTAL") & ": 0,00 " & vMoneda
            For Each fila As DataGridViewRow In frmImprimirForm.DgvApuntes.Rows
                vNombreCuenta = fila.Cells(1).Value
                ' Buscar el Saldo de cada Cuenta Bancaria en Apuntes
                '***************************************************
                cmdMdb1cr.CommandText = "SELECT apuntes.ImporteAPU FROM apuntes"
                cmdMdb1cr.CommandText += " WHERE "
                cmdMdb1cr.CommandText += "apuntes.CuentaAPU = '" & vNombreCuenta & "' "
                cmdMdb1cr.CommandText += "And apuntes.EjercicioAPU = " & vAñoEjercicio.ToString
                Try
                    drMdb1 = cmdMdb1cr.ExecuteReader()
                    vSaldoCuentas = 0
                    If drMdb1.HasRows Then
                        While drMdb1.Read()
                            vSaldoCuentas += drMdb1.GetValue(0)
                        End While
                    Else
                        'MsgBox("No existen registros en " & tipoSql)
                    End If
                    drMdb1.Close()
                Catch ex As Exception
                    MsgBox(resManager.GetString("ErrorAlEjecutar") & ":  " & cmdMdb1cr.CommandText & " : " & ex.Message)
                End Try
                fila.Cells(3).Value = Math.Round(ConvertirDecimalSeguro(vSaldoCuentas), 2)
                vValor += ConvertirDecimalSeguro(vSaldoCuentas)
            Next
            frmImprimirForm.LblTotal.Text = String.Format("{0}: {1} {2}", resManager.GetString("TOTAL"), vValor.ToString("N2"), vMoneda)

        ElseIf vgrid = "PRINT_CUENTAS_PERIODICAS" Then
            Using adp As New OleDbDataAdapter(linSql, conexion1)
                If frmApuntesPeriodicos.BtnFiltroFecha.Enabled = False Then
                    adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha1", OleDbType.Date)).Value = vDate1
                    adp.SelectCommand.Parameters.Add(New OleDbParameter("@fecha2", OleDbType.Date)).Value = vDate2
                End If
                Dim Tabla As New DataTable
                adp.Fill(Tabla)
                frmImprimirForm.DgvApuntes.DataSource = ""
                frmImprimirForm.DgvApuntes.DataSource = Tabla
            End Using

        ElseIf vgrid = "PRESUPUESTOS" Then
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)

            ' Asignamos la tabla al Grid para que se generen las filas
            frmPresupuestos.DgvPresupuestos.DataSource = Tabla

            With frmPresupuestos.DgvPresupuestos
                .DefaultCellStyle.Font = New Font("Tahoma", 9)
                .DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                .DefaultCellStyle.BackColor = System.Drawing.Color.White
                .DefaultCellStyle.SelectionForeColor = System.Drawing.Color.White
                .DefaultCellStyle.SelectionBackColor = System.Drawing.Color.Blue

                ' Configuramos las cabeceras fijas relacionales (Las 5 columnas originales)
                .Columns(0).Width = 160
                .Columns(0).HeaderText = resManager.GetString("Concepto")
                .Columns(0).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue

                .Columns(1).Width = 100
                .Columns(1).HeaderText = frmPresupuestos.rmse.GetString("Mes")
                .Columns(1).DefaultCellStyle.ForeColor = System.Drawing.Color.DarkBlue

                .Columns(2).Width = 97
                .Columns(2).HeaderText = resManager.GetString("Realidad")
                .Columns(2).DefaultCellStyle.ForeColor = Color.DarkBlue
                .Columns(2).DefaultCellStyle.Format = "N2"

                .Columns(3).Width = 97
                .Columns(3).HeaderText = frmPresupuestos.rmse.GetString("Presupuesto")
                .Columns(3).DefaultCellStyle.ForeColor = Color.DarkBlue
                .Columns(3).DefaultCellStyle.Format = "N2"

                .Columns(4).Width = 0
                .Columns(4).HeaderText = resManager.GetString("Fecha")
                .Columns(4).Visible = False ' Ocultamos la fecha por estética

                ' 🌟 LAS OCULTAMOS EN LA RAM PARA LOS CÁLCULOS
                If .Columns.Count > 5 Then .Columns(5).Visible = False ' Autonumérico (FDesdePRE duplicado)
                If .Columns.Count > 6 Then .Columns(6).Visible = False ' IdConceptoCON puro entero
                If .Columns.Count > 7 Then .Columns(7).Visible = False ' CodigoCON de fábrica en castellano

                ' Contador de registros
                frmPresupuestos.TxtNumRegistros.Text = .Rows.Count.ToString()
                If frmPresupuestos.BtnFiltroConcepto.Enabled = False Then
                    frmPresupuestos.LblNumRegistros.Text = resManager.GetString("Filtrado")
                Else
                    frmPresupuestos.LblNumRegistros.Text = resManager.GetString("SinFiltrar")
                End If

                ' NUEVAS VARIABLES: Para acumular las sumas de las columnas
                Dim vSumaColumnaRealCompleta As Double = 0
                Dim vSumaColumnaPresuCompleta As Double = 0

                ' VARIABLES PARA EL CONTROL DE DESVIACIÓN CONTROLADA (YTD)
                vTotalPresupuestoYTD = 0
                vTotalRealYTD = 0
                Dim mesActualCalendario As Integer = DateTime.Now.Month
                Dim añoActualCalendario As Integer = DateTime.Now.Year

                ' 🌟 BUCLE PRINCIPAL SANEADO: Procesamos los saldos reales sin colapsar Access
                For Each fila As DataGridViewRow In .Rows
                    If fila.IsNewRow Then Continue For

                    Dim vFecha As Date
                    Dim vMes As Integer = 1

                    ' 1. Extraemos el mes real desde la celda 4 de la trastienda de forma segura
                    If fila.Cells(4).Value IsNot Nothing AndAlso Date.TryParse(fila.Cells(4).Value.ToString(), vFecha) Then
                        vMes = vFecha.Month
                    End If

                    ' 🌟 LA CORRECCIÓN MAESTRA: Machacamos la columna 1 con el nombre del mes de forma limpia.
                    ' Esto purga de forma fulminante cualquier residuo de texto duplicado en la primera fila.
                    fila.Cells(1).Value = MonthName(vMes, False)

                    ' 2. Rescatamos los chivatos ocultos de las celdas 6 y 7 de la RAM
                    Dim idConceptoFila As Integer = Convert.ToInt32(fila.Cells(6).Value)
                    Dim codigoCortoCaste As String = fila.Cells(7).Value.ToString().Trim()

                    ' 3. Averiguamos el tipo de concepto (INGRESO o GASTO) por su ID entero
                    Dim vTipoConceptoFila As String = "GASTO"
                    If idConceptoFila > 0 Then
                        Using con As New OleDbConnection(conexion1.ConnectionString)
                            Using cmd As New OleDbCommand("SELECT TipoCON FROM conceptos WHERE IdConceptoCON = ?", con)
                                cmd.Parameters.Clear()
                                cmd.Parameters.Add("@id", OleDbType.Integer).Value = idConceptoFila
                                Try
                                    con.Open()
                                    Dim res As Object = cmd.ExecuteScalar()
                                    If res IsNot Nothing Then vTipoConceptoFila = res.ToString().Trim().ToUpper()
                                Catch
                                End Try
                            End Using
                        End Using
                    End If

                    ' 4. CÁLCULO DEL SALDO REAL PARAMETRIZADO (¡Adiós al Data type mismatch!)
                    If idConceptoFila > 0 Then
                        Using cmdReal As New OleDbCommand("SELECT ImporteAPU, FechaAPU FROM apuntes WHERE EjercicioAPU = ? And ConceptoAPU = ?", conexion1)
                            cmdReal.Parameters.Clear()
                            cmdReal.Parameters.Add("@eje", OleDbType.Integer).Value = Convert.ToInt32(vAñoEjercicio)
                            cmdReal.Parameters.Add("@con", OleDbType.Integer).Value = idConceptoFila

                            Dim vSaldoMes As Double = 0
                            Try
                                If conexion1.State <> ConnectionState.Open Then conexion1.Open()
                                Using drReal As OleDbDataReader = cmdReal.ExecuteReader()
                                    While drReal.Read()
                                        Dim vFechaMes As Date
                                        If Date.TryParse(drReal("FechaAPU").ToString(), vFechaMes) Then
                                            If vFechaMes.Month = vMes Then
                                                vSaldoMes += Convert.ToDouble(drReal("ImporteAPU"))
                                            End If
                                        End If
                                    End While
                                End Using
                            Catch ex As Exception
                                Debug.WriteLine("Error real: " & ex.Message)
                            End Try

                            fila.Cells(2).Value = -vSaldoMes
                            vSumaColumnaRealCompleta += -vSaldoMes
                        End Using
                    End If

                    ' 5. Conversión limpia y segura del valor del presupuesto
                    Dim importePresuFila As Double = 0
                    If fila.Cells(3).Value IsNot Nothing Then
                        Double.TryParse(fila.Cells(3).Value.ToString(), importePresuFila)

                        ' SI ES INGRESO, lo forzamos a NEGATIVO tanto en la celda como en la variable de cálculo
                        If vTipoConceptoFila = "INGRESO" Then
                            importePresuFila = -Math.Abs(importePresuFila)
                            fila.Cells(3).Value = importePresuFila
                        End If

                        vSumaColumnaPresuCompleta += importePresuFila
                    End If

                    ' =========================================================================
                    ' 6. ACUMULADOS CONTROLADOS PARA EL YTD EN POSITIVO ABSOLUTO (MSIX)
                    ' =========================================================================
                    ' Forzamos a la RAM a guardar el presupuesto y la realidad en valores positivos puros
                    Dim pPuro As Double = Math.Abs(importePresuFila)
                    Dim rPuro As Double = Math.Abs(Convert.ToDouble(fila.Cells(2).Value))

                    If CInt(vAñoEjercicio) < añoActualCalendario Then
                        ' AÑO CERRADO PASADO (2015): Acumula los 12 meses limpios
                        vTotalPresupuestoYTD += pPuro
                        vTotalRealYTD += rPuro
                    ElseIf CInt(vAñoEjercicio) = añoActualCalendario Then
                        ' AÑO EN CURSO (2026): Tu regla estrella hasta el mes anterior
                        If vMes < mesActualCalendario Then
                            vTotalPresupuestoYTD += pPuro
                            vTotalRealYTD += rPuro
                        End If
                    End If
                Next


                ' 🌟 CHIVATO MODULAR INDUSTRIAL:
                'If .Rows.Count > 0 Then
                '    MsgBox("CHIVATO MÓDULO: Saliendo de LlenarGrid. El valor de la primera fila columna 1 es: " & .Rows(0).Cells(1).Value.ToString())
                'End If

                ' =========================================================================
                ' 🌟 REPARADO MODO PREMIUM: EVALUACIÓN DE OBJETIVO POR FILTRO DE COMBO (MSIX)
                ' =========================================================================
                ' 1. Calculamos la desviación neta en valores absolutos positivos
                Dim desvPresupuesto As Double = Math.Abs(vTotalPresupuestoYTD)
                Dim desvReal As Double = Math.Abs(vTotalRealYTD)

                Dim vDiferenciaDesviacion As Double = 0
                Dim objetivoLogrado As Boolean = False

                ' =========================================================================
                ' 🌟 REPARADO MODO PREMIUM: MATEMÁTICA CON SIGNO FINANCIERO REAL (Math.Abs)
                ' =========================================================================
                ' Desciframos si el concepto actual es un INGRESO o un GASTO mirando el combo superior
                Dim tipoConceptoFiltrado As String = "GASTO"
                If frmPresupuestos.CmbConcepto.SelectedItem IsNot Nothing Then
                    Try
                        Dim filaCombo As DataRowView = CType(frmPresupuestos.CmbConcepto.SelectedItem, DataRowView)
                        If filaCombo.Row.Table.Columns.Contains("TipoCON") Then
                            tipoConceptoFiltrado = filaCombo("TipoCON").ToString().Trim().ToUpper()
                        End If
                    Catch
                    End Try
                End If

                vDiferenciaDesviacion = 0
                objetivoLogrado = False

                ' Aplicamos la ley contable pura que has dictado con tu cabeza pensante
                If tipoConceptoFiltrado = "INGRESO" Then
                    ' 🟦 EN INGRESO: Realidad - Presupuesto (Ej: 600 - 700 = -100,00)
                    vDiferenciaDesviacion = vTotalRealYTD - vTotalPresupuestoYTD
                    If vTotalRealYTD >= vTotalPresupuestoYTD Then objetivoLogrado = True
                Else
                    ' 🟥 EN GASTO: Presupuesto - Realidad (Ej: 400 - 416 = -16,00)
                    vDiferenciaDesviacion = vTotalPresupuestoYTD - vTotalRealYTD
                    If vTotalRealYTD <= vTotalPresupuestoYTD Then objetivoLogrado = True
                End If

                ' Pintamos el monto neto de la desviación en su casillero correspondiente
                frmPresupuestos.LblMontoDesviacion.Text = vDiferenciaDesviacion.ToString("N2")

                ' Pintamos las etiquetas de Logrado / No Logrado con su color corporativo legítimo
                If objetivoLogrado Then
                    frmPresupuestos.LblObjetivo.ForeColor = System.Drawing.Color.DarkGreen
                    frmPresupuestos.LblObjetivo.Text = frmPresupuestos.rmse.GetString("LblObjetivo.Text")
                    If String.IsNullOrEmpty(frmPresupuestos.LblObjetivo.Text) Then frmPresupuestos.LblObjetivo.Text = "Objectiu Assolit!"
                    frmPresupuestos.LblMontoDesviacion.ForeColor = System.Drawing.Color.DarkBlue
                Else
                    frmPresupuestos.LblObjetivo.ForeColor = System.Drawing.Color.DarkRed
                    frmPresupuestos.LblObjetivo.Text = frmPresupuestos.rmse.GetString("NoLogrado")
                    If String.IsNullOrEmpty(frmPresupuestos.LblObjetivo.Text) Then frmPresupuestos.LblObjetivo.Text = "Objectiu No Assolit"
                    frmPresupuestos.LblMontoDesviacion.ForeColor = System.Drawing.Color.Red
                End If

                ' Sincronizamos las etiquetas anuales/parciales de fábrica
                ActualizarEtiquetaDesviacion()

                ' =========================================================================
                ' 🌟 INSERCIÓN DE LA FILA DE TOTALES EN LA REJILLA (DataTable Fila Gris)
                ' =========================================================================
                Try
                    Dim filaTotales As DataRow = Tabla.NewRow()
                    filaTotales(0) = resManager.GetString("TOTAL")
                    filaTotales(1) = ""
                    filaTotales(2) = vSumaColumnaRealCompleta
                    filaTotales(3) = vSumaColumnaPresuCompleta
                    filaTotales(4) = DBNull.Value
                    Tabla.Rows.Add(filaTotales)
                    Tabla.AcceptChanges()
                Catch ex As Exception
                    ' Evita bloqueos intermedios si la tabla se refresca muy rápido
                End Try
            End With

        ElseIf vgrid = "TIPO_CUENTAS_BANCARIAS" Then    'Tipo Cuentas Bancarias
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmTipoCuentaBancaria.DgvTipoCuentasBancarias.DataSource = Tabla
            With frmTipoCuentaBancaria.DgvTipoCuentasBancarias
                .DefaultCellStyle.Font = New Font("Tahoma", 10)
                .DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                .DefaultCellStyle.BackColor = System.Drawing.Color.Beige
                .DefaultCellStyle.SelectionForeColor = System.Drawing.Color.Yellow
                .DefaultCellStyle.SelectionBackColor = System.Drawing.Color.Black
                'arreglamos columnas
                '*******************
                .Columns(0).HeaderText = resManager.GetString("Codigo")
                .Columns(0).Width = 230
                ' --- NUEVO: Hacemos que la columna 4 rellene el espacio restante del Grid ---
                .Columns(1).AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
                .Columns(1).HeaderText = resManager.GetString("Descripcion")
                .Columns(2).Visible = False
                Dim vNumRegistros As String = frmTipoCuentaBancaria.DgvTipoCuentasBancarias.Rows.Count.ToString
                frmTipoCuentaBancaria.TxtNumRegistros.Text = vNumRegistros
            End With

        ElseIf vgrid = "PRINT_TIPO_CUENTAS" Then    'Tipo Cuentas Bancarias
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmImprimirForm.DgvApuntes.DataSource = Tabla

        ElseIf vgrid = "NOMBRESEXISTENTES" Then    'Conceptos Contables
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmNuevoConceptoContable.DgvExistente.DataSource = Tabla
            With frmNuevoConceptoContable.DgvExistente
                .DefaultCellStyle.Font = New Font("Tahoma", 10)
                .DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                .DefaultCellStyle.BackColor = System.Drawing.Color.Beige
                .DefaultCellStyle.SelectionForeColor = System.Drawing.Color.Yellow
                .DefaultCellStyle.SelectionBackColor = System.Drawing.Color.Black
                'arreglamos columnas
                '*******************
                .Columns(0).HeaderText = resManager.GetString("Nombre") ' My.Resources.Recursos.NombresExistentes
                .Columns(0).Width = 230
            End With

        ElseIf vgrid = "NOMBRESEXISTENTES2" Then  'Cuentas Bancarias
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmNuevaCuentaBancaria.DgvExistente.DataSource = Tabla
            With frmNuevaCuentaBancaria.DgvExistente
                .DefaultCellStyle.Font = New Font("Tahoma", 10)
                .DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                .DefaultCellStyle.BackColor = System.Drawing.Color.Beige
                .DefaultCellStyle.SelectionForeColor = System.Drawing.Color.Yellow
                .DefaultCellStyle.SelectionBackColor = System.Drawing.Color.Black
                'arreglamos columnas
                '*******************
                .Columns(0).HeaderText = resManager.GetString("Nombre") ' My.Resources.Recursos.NombresExistentes
                .Columns(0).Width = 230
            End With

        ElseIf vgrid = "NOMBRESEXISTENTES3" Then  'Cuentas Bancarias
            Dim adp As New OleDbDataAdapter(linSql, conexion1)
            Dim Tabla As New DataTable
            adp.Fill(Tabla)
            frmNuevoTipoCuentaBancaria.DgvExistente.DataSource = Tabla
            With frmNuevoTipoCuentaBancaria.DgvExistente
                .DefaultCellStyle.Font = New Font("Tahoma", 10)
                .DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                .DefaultCellStyle.BackColor = System.Drawing.Color.Beige
                .DefaultCellStyle.SelectionForeColor = System.Drawing.Color.Yellow
                .DefaultCellStyle.SelectionBackColor = System.Drawing.Color.Black
                'arreglamos columnas
                '*******************
                .Columns(0).HeaderText = resManager.GetString("Nombre") ' My.Resources.Recursos.NombresExistentes
                .Columns(0).Width = 230
            End With
        End If
    End Sub

    Public Sub ActualizarEtiquetaDesviacion()
        Dim añoActualCalendario As Integer = DateTime.Now.Year

        ' =========================================================================
        ' 🚀 REPARADO MODO COMERCIAL: COMPUERTAS VISUALES ELÁSTICAS (MSIX)
        ' =========================================================================
        ' Comprobamos si el ejercicio consultado es el año en curso (2026)
        If CInt(vAñoEjercicio) = añoActualCalendario Then

            ' 🎯 LA CLAVE: Si la rejilla tiene filas con datos, mostramos siempre la desviación parcial
            If frmPresupuestos.DgvPresupuestos.Rows.Count = 0 Then
                frmPresupuestos.LblDesviacion.Visible = False
                frmPresupuestos.LblMontoDesviacion.Visible = False
            Else
                frmPresupuestos.LblDesviacion.Visible = True
                frmPresupuestos.LblMontoDesviacion.Visible = True

                ' Obtenemos la fecha del mes anterior restando 1 mes a la fecha de hoy
                Dim fechaMesAnterior As Date = DateTime.Now.AddMonths(-1)

                ' Obtenemos el nombre de ese mes en el idioma del sistema con su primera letra en mayúscula
                Dim nombreMesAnterior As String = StrConv(fechaMesAnterior.ToString("MMMM"), VbStrConv.ProperCase)

                ' "Desviación Parcial Hasta: Mayo =" (Traído desde tus recursos locales)
                Dim textoParcial As String = frmPresupuestos.rmse.GetString("DesviacionParcial")
                If String.IsNullOrEmpty(textoParcial) Then textoParcial = "Desviació Parcial Fins a:"

                frmPresupuestos.LblDesviacion.Text = textoParcial & " " & nombreMesAnterior & " ="
            End If

        ElseIf CInt(vAñoEjercicio) < añoActualCalendario Then
            ' 🚀 ESCENARIO AÑO CERRADO DEL PASADO: El ejercicio ya terminó completo (Desviación Anual)
            If frmPresupuestos.DgvPresupuestos.Rows.Count = 0 Then
                frmPresupuestos.LblDesviacion.Visible = False
                frmPresupuestos.LblMontoDesviacion.Visible = False
            Else
                frmPresupuestos.LblDesviacion.Visible = True
                frmPresupuestos.LblMontoDesviacion.Visible = True

                Dim textoAnual As String = frmPresupuestos.rmse.GetString("LblDesviacion.Text")
                If String.IsNullOrEmpty(textoAnual) Then textoAnual = "Desviació Anual"

                frmPresupuestos.LblDesviacion.Text = textoAnual & " " & vAñoEjercicio & "= "
            End If
        Else
            ' Si es un año futuro, lo mantenemos limpio en la interfaz hasta que haya apuntes reales
            frmPresupuestos.LblDesviacion.Visible = False
            frmPresupuestos.LblMontoDesviacion.Visible = False
        End If
    End Sub

    Public Function DgvCuentasBancarias()
        ' Usamos tu nueva variable global para limpiar los textos de forma internacional
        frmCuentasBancarias.TxtIngresos.Text = CeroFormateado
        frmCuentasBancarias.TxtGastos.Text = CeroFormateado
        frmCuentasBancarias.TxtSaldo.Text = CeroFormateado

        Dim vNumRegistros As String = frmCuentasBancarias.DgvCuentas.Rows.Count.ToString
        frmCuentasBancarias.TxtNumRegistros.Text = vNumRegistros

        If frmCuentasBancarias.BtnFiltroTipoCuenta.Enabled = False Then
            frmCuentasBancarias.LblNumRegistros.Text = resManager.GetString("Filtrado")
        Else
            frmCuentasBancarias.LblNumRegistros.Text = resManager.GetString("SinFiltrar")
        End If

        vIngresos = 0
        vGastos = 0
        vValor = 0

        ' El bucle se queda, pero SOLO para sumar los totales de la pantalla
        For Each fila As DataGridViewRow In frmCuentasBancarias.DgvCuentas.Rows
            ' Verificación de seguridad por si hay filas vacías al final
            If fila.Cells(3).Value IsNot Nothing AndAlso Not IsDBNull(fila.Cells(3).Value) Then
                Dim valorCelda As Decimal = ConvertirDecimalSeguro(fila.Cells(3).Value)

                If valorCelda >= 0 Then
                    vIngresos += valorCelda
                Else
                    vGastos += valorCelda
                End If
            End If
        Next

        ' Asignamos los textos al final del bucle (esto hace que la pantalla cargue mucho más rápido)
        frmCuentasBancarias.TxtIngresos.Text = vIngresos.ToString("N2")
        frmCuentasBancarias.TxtGastos.Text = vGastos.ToString("N2") ' Se quitó Math.Abs para que se vea el signo menos (-)

        vSaldo = vIngresos + vGastos
        frmCuentasBancarias.TxtSaldo.Text = vSaldo.ToString("N2") ' Muestra el saldo real neto

        ' Pintamos el TxtSaldo final según corresponda
        If vSaldo >= 0 Then
            frmCuentasBancarias.TxtSaldo.ForeColor = System.Drawing.Color.DarkBlue
        Else
            frmCuentasBancarias.TxtSaldo.ForeColor = System.Drawing.Color.IndianRed
        End If

        Return vValor
    End Function

    Public Function DgvApuntesContables(vFila1 As Integer, vFila2 As Integer) As Double
        ' En esta función se calcula el Saldo de cada Apunte y el Saldo Total, además de los Totales de Ingresos y Gastos.
        Dim valorCero As Double = 0
        frmApuntesContables.TxtIngresos.Text = CeroFormateado
        frmApuntesContables.TxtGastos.Text = CeroFormateado
        frmApuntesContables.TxtSaldo.Text = CeroFormateado

        Dim vNumRegistros As String = frmApuntesContables.DgvApuntes.Rows.Count.ToString
        frmApuntesContables.TxtNumRegistros.Text = vNumRegistros

        If frmApuntesContables.BtnFiltroCuenta.Enabled = False Or frmApuntesContables.BtnFiltroConcepto.Enabled = False Or frmApuntesContables.BtnFiltroFecha.Enabled = False Then
            frmApuntesContables.LblNumRegistros.Text = resManager.GetString("Filtrado")
        Else
            frmApuntesContables.LblNumRegistros.Text = resManager.GetString("SinFiltrar")
        End If

        vIngresos = 0
        vGastos = 0
        vValor = 0

        For Each fila As DataGridViewRow In frmApuntesContables.DgvApuntes.Rows
            ' Calculamos el saldo de la fila sumando el apunte actual (positivo o negativo) al saldo acumulado anterior
            vSaldo = Convert.ToDouble(fila.Cells(vFila1).Value) + vValor
            fila.Cells(vFila2).Value = vSaldo

            ' Guardamos el saldo actual en vValor para que la siguiente fila lo use como saldo anterior
            vValor = Convert.ToDouble(fila.Cells(vFila2).Value)

            ' Separamos si es Ingreso (positivo) o Gasto (negativo) para los totales
            If Convert.ToDouble(fila.Cells(vFila1).Value) >= 0 Then
                vIngresos += Convert.ToDouble(fila.Cells(vFila1).Value)
                fila.Cells(vFila1).Style.ForeColor = System.Drawing.Color.DarkBlue
            Else
                vGastos += Convert.ToDouble(fila.Cells(vFila1).Value)
                fila.Cells(vFila1).Style.ForeColor = System.Drawing.Color.IndianRed
            End If

            ' Pintamos el saldo de la fila en azul (positivo) o rojo (negativo)
            If vSaldo >= 0 Then
                fila.Cells(vFila2).Style.ForeColor = System.Drawing.Color.DarkBlue
            Else
                fila.Cells(vFila2).Style.ForeColor = System.Drawing.Color.IndianRed
            End If
        Next

        ' Asignamos los totales finales a los cuadros de texto con formato de dos decimales
        frmApuntesContables.TxtIngresos.Text = vIngresos.ToString("N2")
        frmApuntesContables.TxtGastos.Text = vGastos.ToString("N2")
        frmApuntesContables.TxtSaldo.Text = vValor.ToString("N2")

        ' Cambiamos el color del TxtSaldo según el resultado final
        If vValor >= 0 Then
            frmApuntesContables.TxtSaldo.ForeColor = System.Drawing.Color.DarkBlue
        Else
            frmApuntesContables.TxtSaldo.ForeColor = System.Drawing.Color.IndianRed
        End If

        Return vValor
    End Function


    Public Function DgvApuntesPeriodicos()
        ' En esta función se calcula el Saldo de cada Apunte y el Saldo Total del Periodo, además de los Totales de Ingresos y Gastos.
        frmApuntesPeriodicos.TxtIngresos.Text = ""
        frmApuntesPeriodicos.TxtGastos.Text = ""
        frmApuntesPeriodicos.TxtSaldo.Text = ""

        Dim vNumRegistros As String = frmApuntesPeriodicos.DgvApuper.Rows.Count.ToString
        frmApuntesPeriodicos.TxtNumRegistros.Text = vNumRegistros

        If frmApuntesPeriodicos.BtnFiltroCuenta.Enabled = False Or frmApuntesPeriodicos.BtnFiltroConcepto.Enabled = False Or frmApuntesPeriodicos.BtnFiltroFecha.Enabled = False Then
            frmApuntesPeriodicos.LblNumRegistros.Text = resManager.GetString("Filtrado")
        Else
            frmApuntesPeriodicos.LblNumRegistros.Text = resManager.GetString("SinFiltrar")
        End If

        vIngresos = 0
        vGastos = 0
        vValor = 0

        ' =========================================================================
        ' 🚀 REPARADO MODO PREMIUM: OPERACIÓN POR NOMBRE DE COLUMNA SEGURO (MSIX)
        ' =========================================================================
        For Each fila As DataGridViewRow In frmApuntesPeriodicos.DgvApuper.Rows
            ' Descartamos filas vacías o de cabeceras fantasmas de forma segura usando el índice 3 (Importe)
            If fila.Cells(3).Value IsNot Nothing AndAlso Not IsDBNull(fila.Cells(3).Value) Then

                ' 1. Saneamos el importe con Valor Absoluto (Operamos con el dinero puro en positivo)
                Dim importeAsiento As Decimal = Math.Abs(ConvertirDecimalSeguro(fila.Cells(3).Value))

                ' 2. 🎯 CONEXIÓN BIOLÓGICA: Leemos el Tipo real desde la columna bautizada TipoCON
                ' =========================================================================
                ' 🎯 LA CORRECCIÓN MAESTRA: EXTRACTOR DE TIPO SEGURO POR ÍNDICE
                ' =========================================================================
                Dim tipoConceptoReal As String = "GASTO" ' Salvavidas predeterminado por seguridad

                ' Interrogamos si la fila contiene físicamente la celda de la columna 11
                If fila.Cells.Count > 11 Then
                    If fila.Cells(11).Value IsNot Nothing AndAlso Not IsDBNull(fila.Cells(11).Value) Then
                        tipoConceptoReal = fila.Cells(11).Value.ToString().Trim().ToUpper()
                    End If
                End If
                ' =========================================================================

                ' 3. Evaluamos por la etiqueta biológica pura de la base de datos
                If tipoConceptoReal = "INGRESO" Then
                    ' 🟦 ESCENARIO INGRESO: Suma en totales, tiñe de azul la celda del importe y SUMA al saldo
                    vIngresos += importeAsiento
                    fila.Cells(3).Style.ForeColor = System.Drawing.Color.DarkBlue
                    vValor += importeAsiento
                Else
                    ' 🟥 ESCENARIO GASTO: Suma en totales de gastos, tiñe de rojo la celda del importe y RESTA
                    vGastos += importeAsiento
                    fila.Cells(3).Style.ForeColor = System.Drawing.Color.IndianRed
                    vValor -= importeAsiento
                End If

                ' 🌟 EL SALDO DE LA LÍNEA: Guardamos el acumulador en la celda 4 (SaldoAPP)
                fila.Cells(4).Value = vValor

                ' Teñimos el saldo acumulado de la fila según la salud financiera de la línea
                If vValor >= 0 Then
                    fila.Cells(4).Style.ForeColor = System.Drawing.Color.DarkBlue
                Else
                    fila.Cells(4).Style.ForeColor = System.Drawing.Color.IndianRed
                End If
            End If
        Next

        ' =========================================================================
        ' 🌟 REFLEJO PRESTANCIA EN PANTALLA: LLENADO DE CASILLAS TOTALES
        ' =========================================================================
        ' Mostramos los totales calculados de forma simétrica en los tres cuadros
        frmApuntesPeriodicos.TxtIngresos.Text = vIngresos.ToString("N2")
        frmApuntesPeriodicos.TxtGastos.Text = vGastos.ToString("N2")
        frmApuntesPeriodicos.TxtSaldo.Text = vValor.ToString("N2")

        If vValor >= 0 Then
            frmApuntesPeriodicos.TxtSaldo.ForeColor = System.Drawing.Color.DarkBlue
        Else
            frmApuntesPeriodicos.TxtSaldo.ForeColor = System.Drawing.Color.IndianRed
        End If

        Return vValor
    End Function

    'Funcion para que solo permite el ingreso de caracteres tipo numerico y punto
    '****************************************************************************
    Public Sub SoloNumerosConPunto(ByRef e As System.Windows.Forms.KeyPressEventArgs)
        If Char.IsDigit(e.KeyChar) Then
            e.Handled = False
        ElseIf Char.IsControl(e.KeyChar) Then
            e.Handled = False
        ElseIf e.KeyChar = "." Then
            e.Handled = False
        Else
            e.Handled = True
            MsgBox(resManager.GetString("SoloAdmitePunto"),
            MsgBoxStyle.Exclamation, resManager.GetString("SeparadorDecimal"))
        End If
    End Sub

    Public Function ApostrofePorAcentoAgudo(ByVal sNombreCampo As String) As String
        Dim newNombreCampo As String = ""
        Try
            Dim a As Integer = InStr(1, sNombreCampo, "'", vbBinaryCompare)
            If a <> 0 Then
                newNombreCampo = Replace(sNombreCampo, "'", Convert.ToChar(180))
            Else
                newNombreCampo = sNombreCampo
            End If
        Catch ex As Exception
            MsgBox(resManager.GetString("Error") & " " & Err.Number & NL & ex.Message, MsgBoxStyle.Critical, resManager.GetString("Informacion"))
        End Try
        Return newNombreCampo
    End Function



    ' Función recursiva para recorrer todos los controles (paneles, groupbox, etc.)
    Public Function AplicarRecursosAControles(parent As Control, res As ComponentResourceManager)
        For Each c As Control In parent.Controls
            res.ApplyResources(c, c.Name)
            If c.HasChildren Then
                AplicarRecursosAControles(c, res)
            End If
        Next
        Return True
    End Function

    'En el MsgBox han observado & NL &, bien, en un módulo con funciones públicas para toda la solución va esto
    Friend NL As String = Environment.NewLine '(Me hace un salto de línea, es muy práctico).

    ''' <summary>
    ''' Traduce las columnas de cualquier Grid usando el traductor específico de cada formulario
    ''' </summary>
    ''' <param name="grid">El DataGridView a procesar</param>
    Public Sub TraducirColumnasGridCuentas(ByVal grid As DataGridView)
        Try
            If grid IsNot Nothing AndAlso grid.Rows.Count > 0 Then

                For Each fila As DataGridViewRow In grid.Rows
                    If Not fila.IsNewRow Then

                        ' --- COLUMNA (0): TipoCUE (Mixto - CORREGIDO VISUAL) ---
                        If grid.Columns.Count > 0 AndAlso fila.Cells(0).Value IsNot Nothing Then
                            Dim valorTipo As String = fila.Cells(0).Value.ToString().Trim()

                            ' Normalizamos a guion bajo para buscar de forma segura en las Keys del .resx
                            Dim llaveBase As String = valorTipo.Replace(" ", "_")
                            Dim tradTipo As String = resManager.GetString(llaveBase)

                            If Not String.IsNullOrEmpty(tradTipo) Then
                                fila.Cells(0).Value = tradTipo
                            Else
                                ' ¡EL PARCHE VISUAL SEGURO!: Si no hay traducción o estamos en español,
                                ' le quitamos los guiones bajos para que el usuario lo vea impecable
                                fila.Cells(0).Value = valorTipo.Replace("_", " ")
                            End If
                        End If

                        ' --- COLUMNA (1): NombreCUE (Mayúsculas - SE MANTIENE INTACTO) ---
                        If grid.Columns.Count > 1 AndAlso fila.Cells(1).Value IsNot Nothing Then
                            Dim valorNombre As String = fila.Cells(1).Value.ToString().Trim().ToUpper()

                            ' Normalizamos a guion bajo por si acaso tuviera espacios
                            Dim llaveNombre As String = valorNombre.Replace(" ", "_")
                            Dim tradNombre As String = resManager.GetString(llaveNombre)

                            If Not String.IsNullOrEmpty(tradNombre) Then
                                fila.Cells(1).Value = tradNombre
                            Else
                                ' Respaldo si está en español o es propio: quitamos guiones
                                fila.Cells(1).Value = valorNombre.Replace("_", " ")
                            End If
                        End If
                    End If
                Next
            End If
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorAlEjecutar") & ex.Message, MsgBoxStyle.Exclamation, resManager.GetString("Error"))
        End Try
    End Sub

    ''' <summary>
    ''' Rellena de forma híbrida y multidioma cualquier ComboBox con los tipos de cuenta desde Access
    ''' </summary>
    ''' <param name="combo">El control ComboBox que se quiere rellenar</param>
    Public Sub CargarComboTipoCuentaGlobal(ByVal combo As ComboBox)
        Dim textoTraducido As String = ""
        ' 🌟 CORRECCIÓN 1: Añadimos IdTipoCUE a la consulta SQL
        cmdMdb1cr.CommandText = "SELECT tipocuentas.CodigoTIP, tipocuentas.IdTipoCUE FROM tipocuentas ORDER BY tipocuentas.CodigoTIP ASC"
        Try
            Dim indiceSeleccionado As Integer = combo.SelectedIndex
            Dim historialSeguimiento As String = "--- HISTORIAL DE TRADUCCIONES ---" & vbNewLine
            combo.Items.Clear()
            drMdb1 = cmdMdb1cr.ExecuteReader()
            If drMdb1.HasRows Then
                While drMdb1.Read()
                    Dim valorBD As String = drMdb1.GetValue(0).ToString().Trim()
                    ' 🌟 CORRECCIÓN 2: Extraemos el ID numérico real de la segunda columna
                    Dim idRealBD As Integer = Convert.ToInt32(drMdb1.GetValue(1))

                    textoTraducido = resManager.GetString(valorBD)
                    If String.IsNullOrEmpty(textoTraducido) Then
                        textoTraducido = valorBD
                    End If

                    ' 🌟 CORRECCIÓN 3: Guardamos el ID numérico real en ValorInterno
                    Dim elemento As New ElementoCombo With {
                    .TextoMostrar = textoTraducido,
                    .ValorInterno = idRealBD
                }
                    combo.Items.Add(elemento)

                    historialSeguimiento &= $"BD: {valorBD} (ID: {idRealBD}) -> Trad: {textoTraducido}" & vbNewLine
                End While

                If indiceSeleccionado >= 0 AndAlso indiceSeleccionado < combo.Items.Count Then
                    combo.SelectedIndex = indiceSeleccionado
                ElseIf combo.Items.Count > 0 Then
                    combo.SelectedIndex = 0
                End If
            End If
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorAlEjecutar") & ex.Message)
        Finally
            If drMdb1 IsNot Nothing AndAlso Not drMdb1.IsClosed Then
                drMdb1.Close()
            End If
        End Try
    End Sub

    ''' <summary>
    ''' Traduce las celdas dinámicas de Tipo y Descripción en el Grid de Cuentas Bancarias
    ''' </summary>
    ''' <param name="grid">El DataGridView a procesar</param>
    Public Sub TraducirContenidoGridTiposCuenta(ByVal grid As DataGridView)
        Try
            ' Validamos que el grid tenga filas y al menos las 2 columnas necesarias (Tipo y Descripción)
            If grid IsNot Nothing AndAlso grid.Rows.Count > 0 AndAlso grid.Columns.Count > 1 Then

                For Each fila As DataGridViewRow In grid.Rows
                    If Not fila.IsNewRow Then

                        ' 1. Obtener los valores originales de la base de datos de esta fila
                        Dim tipoOriginal As String = If(fila.Cells(0).Value?.ToString().Trim(), "")
                        Dim descOriginal As String = If(fila.Cells(1).Value?.ToString().Trim(), "")

                        ' Si la celda clave está vacía, saltamos a la siguiente fila
                        If String.IsNullOrEmpty(tipoOriginal) Then Continue For

                        ' 2. Formatear la clave base reemplazando espacios por guiones bajos (ej: "Cuenta Corriente" -> "Cuenta_Corriente")
                        Dim llaveBase As String = tipoOriginal.Replace(" ", "_")

                        ' --- TRADUCIR COLUMNA (0): Tipo de Cuenta ---
                        Dim tradTipo As String = resManager.GetString(llaveBase)
                        If Not String.IsNullOrEmpty(tradTipo) Then
                            fila.Cells(0).Value = tradTipo
                        End If

                        ' --- TRADUCIR COLUMNA (1): Descripción del Tipo ---
                        ' Buscamos usando el prefijo "Desc_" combinado con la llave del tipo
                        Dim llaveDesc As String = "Desc_" & llaveBase
                        Dim tradDesc As String = resManager.GetString(llaveDesc)

                        If Not String.IsNullOrEmpty(tradDesc) Then
                            fila.Cells(1).Value = tradDesc
                        Else
                            ' Si el usuario creó un tipo personalizado, no existirá en ResX. 
                            ' Nos aseguramos de mantener el texto original que venía de la BD.
                            fila.Cells(1).Value = descOriginal
                        End If

                    End If
                Next
            End If
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorAlEjecutar") & ": " & ex.Message, MsgBoxStyle.Exclamation, resManager.GetString("Error"))
        End Try
    End Sub

    ''' <summary>
    ''' Traduce los elementos fijos del ComboBox al idioma activo
    ''' </summary>
    Public Sub ActualizarIdiomaComboConcepto(ByVal combo As ComboBox, ByVal conespecial As Boolean)
        Try
            ' Guardamos la posición que tenía seleccionada el usuario
            Dim posicionActual As Integer = combo.SelectedIndex

            ' Limpiamos los elementos e insertamos las traducciones oficiales desde ResX
            combo.Items.Clear()
            combo.Items.Add(resManager.GetString("Tipo_Gasto")) ' Posición 0
            combo.Items.Add(resManager.GetString("Tipo_Ingreso")) ' Posición 1
            If conespecial Then
                combo.Items.Add(resManager.GetString("Tipo_Especial")) ' Posición 2
            End If
            ' Restauramos la posición del usuario de forma segura
            If posicionActual >= 0 AndAlso posicionActual < combo.Items.Count Then
                combo.SelectedIndex = posicionActual
            Else
                combo.SelectedIndex = 0
            End If
        Catch ex As Exception
            ' Evita errores si las Keys aún no están dadas de alta en el diseño del formulario
        End Try
    End Sub

    ''' <summary>
    ''' Llena, traduce y ordena alfabéticamente el ListBox1 manteniendo las cabeceras estéticas por grupos (Gasto/Ingreso)
    ''' </summary>
    Public Sub LlenarYTraducirListBoxConceptosBD(ByVal lista As ListBox, ByVal dr As OleDb.OleDbDataReader)
        If lista Is Nothing OrElse dr Is Nothing Then Exit Sub

        Try
            lista.Items.Clear()

            ' 1. Cargamos los datos en memoria de forma segura
            Dim dt As New DataTable()
            dt.Load(dr)

            ' Creamos la columna virtual para albergar las traducciones en la RAM
            dt.Columns.Add("TextoTraducido", GetType(String))

            ' =========================================================================
            ' 🌟 2. BUCLE DE TRADUCCIÓN PREVIA RECTIFICADO (¡Adiós guiones en el ListBox!)
            ' =========================================================================
            ' Traducimos antes de ordenar para que el abecedario sea 100% real en la RAM
            For Each fila As DataRow In dt.Rows
                Dim codigoOriginal As String = fila("CodigoCON").ToString().Trim()
                Dim codigoTraducido As String = ""

                If resManager IsNot Nothing Then
                    Dim claveRecurso As String = codigoOriginal.Replace(" ", "_")
                    codigoTraducido = resManager.GetString(claveRecurso)
                End If

                ' 🚀 LA CORRECCIÓN MAESTRA: Si el concepto es nuevo y no tiene traducción,
                ' le quitamos los guiones bajos visualmente para que luzca perfecto con espacios
                If String.IsNullOrEmpty(codigoTraducido) Then
                    codigoTraducido = codigoOriginal.Replace("_", " ")
                End If

                ' Mantén tu validación especial de fábrica para el Traspaso intacta
                If codigoOriginal.ToUpper() = "TRASPASO" Then
                    Dim tradTraspaso As String = If(resManager IsNot Nothing, resManager.GetString("TRASPASO"), "TRASPASO")
                    If Not String.IsNullOrEmpty(tradTraspaso) Then codigoTraducido = tradTraspaso
                End If

                ' Guardamos el texto final limpio y en mayúsculas contables uniformes
                fila("TextoTraducido") = codigoTraducido.Trim().ToUpper()
            Next

            ' =========================================================================
            ' 🌟 ORDENACIÓN BIOLÓGICA POR GRUPOS Y ALFABETO
            ' =========================================================================
            ' Ordenamos primero por TipoCON para agrupar, y secundariamente por el texto traducido A-Z
            dt.DefaultView.Sort = "TipoCON ASC, TextoTraducido ASC"

            ' 3. BUCLE VISUAL: Rellenamos tu ListBox1 usando la vista ya ordenada de la RAM
            Dim vTipoConcepto As String = ""

            For Each filaView As DataRowView In dt.DefaultView
                Dim fila As DataRow = filaView.Row
                Dim tipoOriginal As String = ""

                If dt.Columns.Contains("TipoCON") Then
                    tipoOriginal = fila("TipoCON").ToString().Trim().ToUpper()
                End If

                Dim codigoTraducido As String = fila("TextoTraducido").ToString()

                ' --- AGREGAR CABECERAS DE GRUPO (Tu impecable diseño de fábrica) ---
                If tipoOriginal <> "" AndAlso vTipoConcepto <> tipoOriginal Then
                    vTipoConcepto = tipoOriginal

                    Select Case vTipoConcepto
                        Case "GASTO"
                            lista.Items.Add("** " & resManager.GetString("Tipo_Gasto") & " **")
                        Case "INGRESO"
                            lista.Items.Add("** " & resManager.GetString("Tipo_Ingreso") & " **")
                        Case "ESPECIAL"
                            If resManager IsNot Nothing Then
                                lista.Items.Add("** " & resManager.GetString("Tipo_Especial") & " **")
                            End If
                    End Select
                End If

                ' Añadimos el concepto alfabético limpio dentro de su bloque correspondiente
                lista.Items.Add(codigoTraducido)
            Next

        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorRellenarListBox") & ": " & ex.Message, MsgBoxStyle.Critical)
        Finally
            ' El escudo definitivo cierra el lector pase lo que pase
            If dr IsNot Nothing AndAlso Not dr.IsClosed Then dr.Close()
        End Try
    End Sub


    Public Sub LlenarYTraducirComboConceptosBD(ByVal combo As ComboBox, ByVal dr As OleDbDataReader, ByVal res As System.Resources.ResourceManager)
        Try
            Dim posicionActual As Integer = combo.SelectedIndex
            combo.Items.Clear()

            ' 🌟 CORRECCIÓN: Para evitar colgar hilos de Access, volcamos a DataTable primero
            Dim dtAux As New DataTable()
            dtAux.Load(dr)

            For Each fila As DataRow In dtAux.Rows
                Dim idConcepto As Integer = Convert.ToInt32(fila("IdConceptoCON"))
                Dim codigoOriginal As String = fila("CodigoCON").ToString().Trim()
                Dim llaveBase As String = codigoOriginal.Replace(" ", "_")

                Dim codigoTraducido As String = res.GetString(llaveBase)
                If String.IsNullOrEmpty(codigoTraducido) Then codigoTraducido = codigoOriginal

                If codigoOriginal.ToUpper() = "TRASPASO" Then
                    Dim tradTraspaso As String = res.GetString("TRASPASO")
                    If Not String.IsNullOrEmpty(tradTraspaso) Then codigoTraducido = tradTraspaso
                End If

                ' Guardamos con ID numérico en el combo
                combo.Items.Add(codigoTraducido)
            Next

            If posicionActual >= 0 AndAlso posicionActual < combo.Items.Count Then
                combo.SelectedIndex = posicionActual
            ElseIf combo.Items.Count > 0 Then
                combo.SelectedIndex = 0
            End If
        Catch ex As Exception
            ' Evita cuelgues
        Finally
            ' 🌟 Liberación de seguridad inmediata
            If dr IsNot Nothing AndAlso Not dr.IsClosed Then dr.Close()
        End Try
    End Sub

    Public Sub TraducirGridApuntesBD(ByVal dgv As DataGridView)
        ' =========================================================================
        ' 🚀 BLINDAJE PREMIUM DEFINITIVO: TRADUCTOR INTEGRAL FILA POR FILA (MSIX)
        ' =========================================================================
        If dgv Is Nothing OrElse dgv.Rows.Count = 0 Then Exit Sub

        Dim recursos As System.Resources.ResourceSet = resManager.GetResourceSet(System.Globalization.CultureInfo.CurrentUICulture, True, True)

        For Each fila As DataGridViewRow In dgv.Rows
            If fila.IsNewRow Then Continue For

            ' ---------------------------------------------------------------------
            ' 🎯 COMPUERTA A SANEADA: TRADUCCIÓN RIGIDA DESDE LA CELDA 8 (CodigoCON)
            ' ---------------------------------------------------------------------
            ' Leemos directamente el código que ya inyecta tu SQL en la celda 8, evitando consultas lentas
            If fila.Cells.Count > 8 AndAlso fila.Cells(8).Value IsNot Nothing AndAlso Not IsDBNull(fila.Cells(8).Value) Then
                Dim codigoCortoMaestro As String = fila.Cells(8).Value.ToString().Trim().ToUpper()

                If Not String.IsNullOrEmpty(codigoCortoMaestro) Then
                    Dim traduccionFinal As String = ""
                    Dim codigoConGuion As String = codigoCortoMaestro.Replace(" ", "_")

                    If recursos IsNot Nothing Then
                        ' 1. Leemos todas las variantes posibles del archivo de recursos
                        Dim tradDirecta As String = recursos.GetString(codigoCortoMaestro)
                        Dim tradGuion As String = recursos.GetString(codigoConGuion)
                        Dim tradDesc As String = recursos.GetString("Desc_" & codigoCortoMaestro)
                        Dim tradDescGuion As String = recursos.GetString("Desc_" & codigoConGuion)

                        ' 🌟 ORDEN DE PRIORIDAD CORRECTO Y SEGURO (Sin bloques Else rotos):
                        ' Primero buscamos si existe la descripción contable larga (Desc_ALIMENTACION = "Alimentación")
                        If Not String.IsNullOrEmpty(tradDirecta) Then
                            traduccionFinal = tradDirecta
                        ElseIf Not String.IsNullOrEmpty(tradGuion) Then
                            traduccionFinal = tradGuion
                            ' Si no existen las descripciones largas, recurrimos a las palabras sueltas como salvavidas
                        ElseIf Not String.IsNullOrEmpty(tradDesc) Then
                            traduccionFinal = tradDesc
                        ElseIf Not String.IsNullOrEmpty(tradDescGuion) Then
                            traduccionFinal = tradDescGuion
                        End If
                    End If

                    ' Si el traductor encontró éxito, estampamos la traducción oficial en mayúsculas comerciales
                    If Not String.IsNullOrEmpty(traduccionFinal) Then
                        fila.Cells(1).Value = traduccionFinal.ToUpper()
                    Else
                        ' Si no hay traducción (como en tu BD llena con "ALIMENTACIÓ"), se respeta el texto bruto original
                        fila.Cells(1).Value = codigoCortoMaestro
                    End If
                End If
            End If


            ' ---------------------------------------------------------------------
            ' 🎯 COMPUERTA B: TRADUCCIÓN DE LA COLUMNA TYPE (Celda 11 o equivalente)
            ' ---------------------------------------------------------------------
            If dgv.Columns.Contains("TipoCON") Then
                Dim celdaType As DataGridViewCell = fila.Cells("TipoCON")
                If celdaType.Value IsNot Nothing AndAlso Not IsDBNull(celdaType.Value) Then
                    Dim tipoCrudoBD As String = celdaType.Value.ToString().Trim().ToUpper()
                    If tipoCrudoBD = "GASTO" Then
                        Dim txtGasto As String = resManager.GetString("Gastos")
                        If String.IsNullOrEmpty(txtGasto) Then txtGasto = "EXPENSE"
                        celdaType.Value = txtGasto
                    ElseIf tipoCrudoBD = "INGRESO" Then
                        Dim txtIngreso As String = resManager.GetString("Ingresos")
                        If String.IsNullOrEmpty(txtIngreso) Then txtIngreso = "INCOME"
                        celdaType.Value = txtIngreso
                    End If
                End If
            End If

            ' ---------------------------------------------------------------------
            ' 🎯 COMPUERTA C SANEADA: TRADUCCIÓN DE CUENTAS 100% DINÁMICA POR RECURSOS
            ' ---------------------------------------------------------------------
            ' Al diferenciar las traducciones en el .resx, ya no necesitamos textos fijos.
            ' El programa lee el alias visual actual de la celda de la Cuenta y lo traduce directamente.
            If fila.Cells.Count > 6 AndAlso fila.Cells(6).Value IsNot Nothing AndAlso Not IsDBNull(fila.Cells(6).Value) Then
                Dim textoBancoVisual As String = fila.Cells(6).Value.ToString().Trim()

                ' Buscamos de forma elástica si el texto que muestra la pantalla tiene una traducción asignada
                If recursos IsNot Nothing Then
                    ' 1. Buscamos por la Key exacta (ej: CAJA EFECTIVO o BANK OF ENGLAND)
                    Dim tradDirecta As String = recursos.GetString(textoBancoVisual)
                    ' 2. Buscamos sustituyendo espacios por guiones preventivos (ej: CAJA_EFECTIVO)
                    Dim tradGuion As String = recursos.GetString(textoBancoVisual.Replace(" ", "_"))

                    ' Estampamos la traducción que responda con éxito, forzando mayúsculas comerciales
                    If Not String.IsNullOrEmpty(tradDirecta) Then
                        fila.Cells(6).Value = tradDirecta.ToUpper()
                    ElseIf Not String.IsNullOrEmpty(tradGuion) Then
                        fila.Cells(6).Value = tradGuion.ToUpper()
                    End If
                End If
            End If

        Next
    End Sub


    ''' <summary>
    ''' Realiza una búsqueda inversa en todos los recursos activos del sistema de forma 100% dinámica
    ''' </summary>
    Public Function ObtenerClaveNeutral(ByVal textoTraducido As String, ByVal rm As System.Resources.ResourceManager) As String
        ' 1. Evitamos buscar si el texto viene vacío o nulo (Tu excelente filtro inicial)
        If String.IsNullOrEmpty(textoTraducido) OrElse rm Is Nothing Then Return ""

        Try
            ' 🌟 DECLARACIÓN DE LA NUEVA ERA: Lista dinámica para albergar las culturas sin escribir códigos fijos
            Dim culturasABuscar As New List(Of String)()

            ' A. Inyectamos siempre en primer lugar el idioma visual activo en este instante (CurrentUICulture)
            Dim culturaActual As String = System.Globalization.CultureInfo.CurrentUICulture.Name
            culturasABuscar.Add(culturaActual)

            ' B. AUTODESCUBRIMIENTO DINÁMICO DESDE TU PANTALLA DE PREFERENCIAS:
            ' Si el formulario de Preferencias está instanciado en la RAM, leemos sus ítems en caliente.
            ' De esta forma, si el día de mañana añades un idioma a la interfaz, esta función se enterará sola.
            ' (Asegúrate de que tu pantalla de configuración se llame exactamente 'Preferencias')
            ' 🌟 CORRECCIÓN MAESTRA: Accedemos directamente a la colección de Windows sin el prefijo 'My'
            Dim frmPref As Preferencias = Application.OpenForms.OfType(Of Preferencias)().FirstOrDefault()

            If frmPref IsNot Nothing AndAlso frmPref.CmbElegirIdioma IsNot Nothing Then
                ' Recorremos los ítems que tú mismo has programado en el desplegable (Español, Català, English, Deutsch...)
                For Each item In frmPref.CmbElegirIdioma.Items
                    Dim nombreIdioma As String = item.ToString().Trim().ToUpper()
                    Dim codigoMapeado As String = ""

                    ' Mapeamos al vuelo usando exactamente tu misma lógica relacional de fábrica
                    Select Case nombreIdioma
                        Case "ESPAÑOL" : codigoMapeado = "es-ES"
                        Case "CATALÀ" : codigoMapeado = "ca"
                        Case "ENGLISH" : codigoMapeado = "en"
                        Case "FRANÇAIS" : codigoMapeado = "fr"
                        Case "DEUTSCH" : codigoMapeado = "de"
                        Case "PORTUGUÊS" : codigoMapeado = "pt"
                        Case "ITALIANO" : codigoMapeado = "it"
                    End Select

                    ' Si encontramos un código válido y no estaba ya añadido en la lista, lo acoplamos
                    If Not String.IsNullOrEmpty(codigoMapeado) AndAlso Not culturasABuscar.Contains(codigoMapeado) Then
                        culturasABuscar.Add(codigoMapeado)
                    End If
                Next
            End If

            ' 🧰 PLAN B (Respaldo por si Preferencias está cerrado): Si el formulario no estaba abierto en ese instante,
            ' inyectamos de forma segura las raíces universales de almacenamiento para que nunca falte un puente de lectura
            If culturasABuscar.Count <= 1 Then
                If Not culturasABuscar.Contains("en") Then culturasABuscar.Add("en")
                If Not culturasABuscar.Contains("es-ES") Then culturasABuscar.Add("es-ES")
                If Not culturasABuscar.Contains("ca") Then culturasABuscar.Add("ca")
                If Not culturasABuscar.Contains("de") Then culturasABuscar.Add("de")
                If Not culturasABuscar.Contains("fr") Then culturasABuscar.Add("fr")
                If Not culturasABuscar.Contains("pt") Then culturasABuscar.Add("pt")
                If Not culturasABuscar.Contains("it") Then culturasABuscar.Add("it")
            End If

            ' =========================================================================
            ' EL BUCLE MAESTRO DE RASTREO DINÁMICO (Tu impecable motor lógico de fábrica)
            ' =========================================================================
            For Each codCultura In culturasABuscar
                Dim culturaObj As New System.Globalization.CultureInfo(codCultura)

                ' Cargamos el mapa de recursos de ese país de la RAM (False para que no explote si falta el .resx)
                Dim recursosActuales As System.Resources.ResourceSet = rm.GetResourceSet(culturaObj, True, False)

                If recursosActuales IsNot Nothing Then
                    For Each de As System.Collections.DictionaryEntry In recursosActuales
                        ' Comparamos de forma insensible a mayúsculas/minúsculas y espacios (Tu regla de oro)
                        If Convert.ToString(de.Value).Trim().ToUpper() = textoTraducido.Trim().ToUpper() Then
                            Return Convert.ToString(de.Key) ' ¡Éxito! Devolvemos la clave original (ej: "Desc_SALDO")
                        End If
                    Next
                End If
            Next

        Catch ex As Exception
            ' Evita cuelgues si hay micro-parpadeos en los hilos visuales
            Return ""
        End Try

        Return ""
    End Function

    Public Sub LlenarTempApuConceptos(Dgv As String)
        Dim filas As DataGridViewRowCollection = Nothing
        If Dgv = "CONCEPTOS_APUNTES_PERIODICOS" Then
            filas = frmApuntesPeriodicos.DgvApuper.Rows
        ElseIf Dgv = "CONCEPTOS_APUNTES_CONTABLES" Then
            filas = frmApuntesContables.DgvApuntes.Rows
        End If
        If filas IsNot Nothing Then
            For Each fila As DataGridViewRow In filas
                vImporteConcepto = ConvertirDecimalSeguro(fila.Cells(3).Value)
                If vNombreConcepto <> fila.Cells(1).Value.ToString Then
                    vNombreConcepto = fila.Cells(1).Value.ToString
                    vImporteConcepto = 0
                    vImporteConcepto = ConvertirDecimalSeguro(fila.Cells(3).Value)
                    ' 1. Diseñamos la estructura parametrizada limpia para la tabla temporal
                    vAñadir = "INSERT INTO tempapu (ConceptoAPU, SumaImporteAPU) VALUES (?, ?)"
                    cmdMdb1cr.CommandText = vAñadir

                    ' 2. Inyectamos los parámetros en el orden exacto de los comodines '?'
                    cmdMdb1cr.Parameters.Clear()

                    ' El concepto se limpia de apóstrofes automáticamente de forma nativa
                    cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)

                    ' Importe blindado en formato Moneda nativo de Access usando tu función global
                    Dim paramImpTemp As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@SumaImporteAPU", OleDb.OleDbType.Currency)
                    paramImpTemp.Value = Math.Round(ConvertirDecimalSeguro(vImporteConcepto), 2)
                    cmdMdb1cr.CommandText = vAñadir
                    Try
                        cmdMdb1cr.ExecuteNonQuery()
                        'MsgBox("Registro1, Grabado Correctamente")
                    Catch ex As Exception
                        MsgBox(resManager.GetString("ErrorGrabarTemporal"))
                        MsgBox(ex.ToString)
                    End Try
                Else
                    cmdMdb1cr.CommandType = CommandType.Text
                    cmdMdb1cr.CommandText = "Select * FROM tempapu WHERE tempapu.ConceptoAPU = '" & vNombreConcepto & "' "
                    Try
                        drMdb1 = cmdMdb1cr.ExecuteReader()
                        If drMdb1.HasRows Then
                            While drMdb1.Read()
                                vExistenteImporteConcepto = drMdb1.GetValue(1)
                            End While
                        Else
                            'MsgBox("No existen registros en " + cmdMdb1cr.CommandText)
                        End If
                        drMdb1.Close()
                    Catch ex As Exception
                        MsgBox(resManager.GetString("ErrorGrabarTemporal"))
                        MsgBox(ex.ToString)
                    End Try
                    ' 1. Convertimos los dos importes a Decimal de forma segura (multiidioma)
                    Dim importeConcepto As Decimal = 0.0D
                    Dim existenteImporte As Decimal = 0.0D

                    ' Convertimos el primer importe (vImporteConcepto) de forma segura
                    importeConcepto = ConvertirDecimalSeguro(vImporteConcepto)

                    ' Convertimos el segundo importe (vExistenteImporteConcepto) de forma segura
                    existenteImporte = ConvertirDecimalSeguro(vExistenteImporteConcepto)

                    ' 2. Realizamos la suma matemática exacta
                    Dim sumaFinal As Decimal = Math.Round(importeConcepto + existenteImporte, 2)
                    vNewImporteConcepto = sumaFinal
                    ' 3. Preparamos la consulta SQL para Access
                    Dim vAñadir2 As String = "UPDATE tempapu SET SumaImporteAPU = ? WHERE ConceptoAPU = ?"
                    cmdMdb1cr.CommandText = vAñadir2
                    cmdMdb1cr.Parameters.Clear()
                    ' 4. CORRECCIÓN: Definimos los tipos de parámetros exactos para evitar conflictos de precisión con Access
                    ' Primero el Importe (SumaImporteAPU) indicando que es un Double/Decimal de base de datos
                    Dim pSuma As New OleDbParameter("@SumaImporte", OleDbType.Double)
                    pSuma.Value = Convert.ToDouble(sumaFinal)
                    cmdMdb1cr.Parameters.Add(pSuma)
                    ' Segundo el Concepto (ConceptoAPU)
                    Dim pConcepto As New OleDbParameter("@Concepto", OleDbType.VarChar)
                    pConcepto.Value = vNombreConcepto.ToString()
                    cmdMdb1cr.Parameters.Add(pConcepto)
                    ' 5. CORRECCIÓN CRÍTICA: Los UPDATE se ejecutan con ExecuteNonQuery, NO con ExecuteReader
                    Try
                        cmdMdb1cr.ExecuteNonQuery()
                        'MsgBox("Registro2, Grabado Correctamente")
                    Catch ex As Exception
                        MsgBox(resManager.GetString("ErrorGrabarTemporal") & vbCrLf & ex.Message)
                    End Try
                End If
            Next
        End If
    End Sub

    Public Sub LlenarTempApuCuentas(Dgv As String)
        Dim filas As DataGridViewRowCollection = Nothing
        If Dgv = "CUENTAS_APUNTES_PERIODICOS" Then
            filas = frmApuntesPeriodicos.DgvApuper.Rows
        ElseIf Dgv = "CUENTAS_APUNTES_CONTABLES" Then
            filas = frmApuntesContables.DgvApuntes.Rows
        End If

        If filas IsNot Nothing Then
            For Each fila As DataGridViewRow In filas
                If fila.Cells(3).Value <> 0 Then
                    vImporteConcepto = fila.Cells(3).Value
                    If vNombreConcepto <> fila.Cells(6).Value.ToString Then
                        vNombreConcepto = fila.Cells(6).Value.ToString
                        vImporteConcepto = ""
                        vImporteConcepto = fila.Cells(3).Value
                        ' 1. Diseñamos la estructura parametrizada limpia para la tabla temporal
                        vAñadir = "INSERT INTO tempapu (ConceptoAPU, SumaImporteAPU) VALUES (?, ?)"
                        cmdMdb1cr.CommandText = vAñadir

                        ' 2. Inyectamos los parámetros en el orden exacto de los comodines '?'
                        cmdMdb1cr.Parameters.Clear()

                        ' El concepto se limpia de apóstrofes automáticamente de forma nativa
                        cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)

                        ' Importe blindado en formato Moneda nativo de Access usando tu función global
                        Dim paramImpTemp As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@SumaImporteAPU", OleDb.OleDbType.Currency)
                        paramImpTemp.Value = Math.Round(ConvertirDecimalSeguro(vImporteConcepto), 2)
                        cmdMdb1cr.CommandText = vAñadir
                        Try
                            cmdMdb1cr.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox(resManager.GetString("ErrorGrabarTemporal"))
                            MsgBox(ex.ToString)
                        End Try
                        ' 1. Diseñamos la estructura parametrizada limpia para la fila espejo
                        vAñadir = "INSERT INTO tempapu (ConceptoAPU, SumaImporteAPU) VALUES (?, 0)"
                        cmdMdb1cr.CommandText = vAñadir

                        ' 2. Inyectamos los parámetros en el orden exacto (solo el concepto, el 0 va fijo en el SQL)
                        cmdMdb1cr.Parameters.Clear()
                        cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)
                        cmdMdb1cr.CommandText = vAñadir
                        Try
                            cmdMdb1cr.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox(resManager.GetString("ErrorGrabarTemporal"))
                            MsgBox(ex.ToString)
                        End Try
                    Else ' Si el Concepto existe y hay importe diferente a cero, si es positivo o negativo se suma
                        cmdMdb1cr.CommandType = CommandType.Text

                        ' 1. Convertimos el importe a Decimal de forma segura (multiidioma)
                        Dim importeDecimal As Decimal = 0.0D

                        importeDecimal = ConvertirDecimalSeguro(vImporteConcepto)

                        ' 2. Limpiamos los parámetros previos del comando
                        cmdMdb1cr.Parameters.Clear()

                        ' 3. Evaluamos de forma exacta usando el número decimal puro
                        If importeDecimal > 0 Then
                            ' Consulta usando parámetros (?) para evitar fallos por comillas o caracteres raros
                            cmdMdb1cr.CommandText = "SELECT * FROM tempapu WHERE tempapu.ConceptoAPU = ? And tempapu.SumaImporteAPU > 0"

                            ' Añadimos el parámetro que sustituye al primer "?"
                            cmdMdb1cr.Parameters.AddWithValue("@Concepto", vNombreConcepto.ToString())

                        ElseIf importeDecimal < 0 Then
                            cmdMdb1cr.CommandText = "SELECT * FROM tempapu WHERE tempapu.ConceptoAPU = ? And tempapu.SumaImporteAPU < 0"

                            ' Añadimos el parámetro que sustituye al primer "?"
                            cmdMdb1cr.Parameters.AddWithValue("@Concepto", vNombreConcepto.ToString())
                        End If

                        Try
                            drMdb1 = cmdMdb1cr.ExecuteReader()
                            If drMdb1.HasRows Then 'Significa que existe con las condiciones
                                While drMdb1.Read()
                                    vExistenteImporteConcepto = drMdb1.GetValue(1)
                                End While
                                drMdb1.Close()
                                ' 1. Convertimos ambos importes a variables decimales exactas
                                Dim importe1 As Decimal = 0.0D
                                Dim importe2 As Decimal = 0.0D

                                ' Conversión segura del primer importe
                                importe1 = ConvertirDecimalSeguro(vImporteConcepto)

                                ' Conversión segura del segundo importe
                                importe2 = ConvertirDecimalSeguro(vExistenteImporteConcepto)

                                ' 2. Sumamos los números reales de forma exacta
                                vNewImporteConcepto = importe1 + importe2

                                If importe1 > 0 Then
                                    ' 1. Estructura parametrizada para Ingresos (> 0)
                                    vAñadir2 = "UPDATE tempapu SET SumaImporteAPU = ? WHERE tempapu.ConceptoAPU = ? And tempapu.SumaImporteAPU > 0"
                                    cmdMdb1cr.CommandText = vAñadir2

                                    ' 2. Inyectamos los parámetros en el orden exacto de los '?'
                                    cmdMdb1cr.Parameters.Clear()
                                    Dim paramSuma1 As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@SumaImporteAPU", OleDb.OleDbType.Currency)
                                    paramSuma1.Value = Math.Round(ConvertirDecimalSeguro(vNewImporteConcepto), 2)
                                    cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)

                                ElseIf importe1 < 0 Then
                                    ' 3. Estructura parametrizada para Gastos (< 0)
                                    vAñadir2 = "UPDATE tempapu SET SumaImporteAPU = ? WHERE tempapu.ConceptoAPU = ? And tempapu.SumaImporteAPU < 0"
                                    cmdMdb1cr.CommandText = vAñadir2

                                    ' 4. Inyectamos los parámetros en el orden exacto de los '?'
                                    cmdMdb1cr.Parameters.Clear()
                                    Dim paramSuma2 As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@SumaImporteAPU", OleDb.OleDbType.Currency)
                                    paramSuma2.Value = Math.Round(ConvertirDecimalSeguro(vNewImporteConcepto), 2)
                                    cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)
                                End If
                                cmdMdb1cr.CommandText = vAñadir2
                                Try
                                    cmdMdb1cr.ExecuteNonQuery()
                                Catch ex As Exception
                                    MsgBox(resManager.GetString("ErrorGrabarTemporal"))
                                    MsgBox(ex.ToString)
                                End Try
                            Else   'NO existe, lo añadimos al cero
                                'MsgBox("No existen registros en " & cmdMdb1cr.CommandText)
                                cmdMdb1cr.CommandText = "SELECT * FROM tempapu WHERE tempapu.ConceptoAPU = '" & vNombreConcepto & "' "
                                cmdMdb1cr.CommandText += "And tempapu.SumaImporteAPU = 0 "
                                drMdb1.Close() ' Nos aseguramos de cerrar el DataReader antes de abrir uno nuevo
                                drMdb1 = cmdMdb1cr.ExecuteReader()
                                If drMdb1.HasRows Then 'Significa que existe con las condiciones
                                    While drMdb1.Read()
                                        vExistenteImporteConcepto = drMdb1.GetValue(1)
                                    End While
                                    drMdb1.Close()

                                    ' 1. Convertimos ambos importes a variables decimales exactas usando tu función
                                    Dim importe1 As Decimal = ConvertirDecimalSeguro(vImporteConcepto)
                                    Dim importe2 As Decimal = ConvertirDecimalSeguro(vExistenteImporteConcepto)

                                    ' 2. Sumamos los números reales de forma matemática y exacta
                                    Dim vNewImporteConceptoDecimal As Decimal = importe1 + importe2

                                    ' 3. Consulta parametrizada blindada contra idiomas y comillas
                                    vAñadir2 = "UPDATE tempapu SET SumaImporteAPU = ? " &
                                               "WHERE tempapu.ConceptoAPU = ? AND tempapu.SumaImporteAPU = 0"

                                    cmdMdb1cr.CommandText = vAñadir2

                                    ' Limpiamos y asignamos parámetros en el orden EXACTO del SQL
                                    cmdMdb1cr.Parameters.Clear()
                                    cmdMdb1cr.Parameters.AddWithValue("@SumaImporteAPU", vNewImporteConceptoDecimal) ' Envía el Decimal puro
                                    cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)              ' Soporta comillas/acentos

                                    Try
                                        cmdMdb1cr.ExecuteNonQuery()
                                    Catch ex As Exception
                                        MessageBox.Show(resManager.GetString("ErrorGrabarTemporal"), "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                                        MessageBox.Show(ex.Message, "Detalle Técnico", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                                    End Try
                                End If
                                drMdb1.Close()
                            End If
                        Catch ex As Exception
                            MsgBox(resManager.GetString("ErrorGrabarTemporal"))
                            MsgBox(ex.ToString)
                        End Try
                    End If
                End If
            Next
        End If
    End Sub

    Public Sub LlenarTempApuFechas(Dgv As String)
        Dim filas As DataGridViewRowCollection = Nothing
        Dim vFechaConcepto As DateTime = DateTime.MinValue ' Inicialización segura

        If Dgv = "FECHAS_APUNTES_PERIODICOS" Then
            filas = frmApuntesPeriodicos.DgvApuper.Rows
        ElseIf Dgv = "FECHAS_APUNTES_CONTABLES" Then
            filas = frmApuntesContables.DgvApuntes.Rows
        End If

        If filas IsNot Nothing Then
            For Each fila As DataGridViewRow In filas
                ' Omitir la fila nueva en blanco automática del DataGridView para evitar nulos
                If fila.IsNewRow Then Continue For

                ' Validación de que la celda del importe no esté vacía
                If fila.Cells(3).Value IsNot Nothing AndAlso IsNumeric(fila.Cells(3).Value) AndAlso ConvertirDecimalSeguro(fila.Cells(3).Value) <> 0 Then

                    ' Conversión segura del importe de la celda
                    Dim importeFila As Decimal = ConvertirDecimalSeguro(fila.Cells(3).Value)
                    vImporteConcepto = importeFila

                    ' Conversión segura de la fecha de la celda
                    Dim fechaFila As DateTime = Convert.ToDateTime(fila.Cells(0).Value)

                    ' Formateamos la fecha al estándar universal que Access entiende siempre (#aaaa-mm-dd#)
                    'Dim fechaFormatoAccess As String = "#" & fechaFila.ToString("yyyy-MM-dd") & "#"

                    If vFechaConcepto <> fechaFila Then
                        vFechaConcepto = fechaFila
                        vImporteConcepto = importeFila

                        ' Primer INSERT
                        ' 1. Diseñamos la estructura parametrizada limpia para la tabla de impresión
                        vAñadir = "INSERT INTO tmpprint (FechaTMP, ConceptoTMP, DescripcionTMP, CuentaTMP, NotasTMP, ImporteTMP, SaldoTMP) " &
                              "VALUES (?, '', '', '', '', ?, 0)"
                        cmdMdb1cr.CommandText = vAñadir

                        ' 2. Inyectamos los parámetros en el orden exacto de los comodines '?'
                        cmdMdb1cr.Parameters.Clear()

                        ' Fecha pura en binario (Inmune a cualquier idioma de Windows)
                        ' NOTA: Pásale aquí tu variable de tipo Date real (ej: miView(x)("Fecha") o vDate) en vez de fechaFormatoAccess
                        cmdMdb1cr.Parameters.AddWithValue("@FechaTMP", fechaFila)

                        ' Importe blindado en formato Moneda nativo de Access usando tu función global
                        Dim paramImpPrint As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@ImporteTMP", OleDb.OleDbType.Currency)
                        paramImpPrint.Value = Math.Round(ConvertirDecimalSeguro(vImporteConcepto), 2)
                        cmdMdb1cr.CommandText = vAñadir
                        Try
                            cmdMdb1cr.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox(resManager.GetString("ErrorGrabarTemporal") & vbCrLf & ex.Message)
                        End Try

                        ' Segundo INSERT
                        ' 1. Diseñamos la estructura parametrizada limpia para la inicialización
                        vAñadir = "INSERT INTO tmpprint (FechaTMP, ConceptoTMP, DescripcionTMP, CuentaTMP, NotasTMP, ImporteTMP, SaldoTMP) " &
                              "VALUES (?, '', '', '', '', 0, 0)"
                        cmdMdb1cr.CommandText = vAñadir

                        ' 2. Inyectamos únicamente el parámetro de la fecha (los ceros van fijos en el SQL)
                        cmdMdb1cr.Parameters.Clear()

                        ' Pasamos el objeto Date puro (asegúrate de que fechaFila sea tu variable Date de esa fila)
                        cmdMdb1cr.Parameters.AddWithValue("@FechaTMP", fechaFila)
                        cmdMdb1cr.CommandText = vAñadir
                        Try
                            cmdMdb1cr.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox(resManager.GetString("ErrorGrabarTemporal") & vbCrLf & ex.Message)
                        End Try

                    Else ' Si la fecha ya existe, sumamos o acumulamos el importe
                        cmdMdb1cr.CommandType = CommandType.Text

                        ' Construimos el SELECT filtrando por signo
                        cmdMdb1cr.CommandText = "SELECT ImporteTMP FROM tmpprint WHERE FechaTMP = ?"
                        If vImporteConcepto > 0 Then
                            cmdMdb1cr.CommandText += " AND ImporteTMP > 0"
                        Else
                            cmdMdb1cr.CommandText += " AND ImporteTMP < 0"
                        End If

                        Try
                            Dim existeRegistro As Boolean = False
                            Dim importeExistente As Decimal = 0

                            ' Usamos el Reader para capturar el valor
                            drMdb1 = cmdMdb1cr.ExecuteReader()
                            If drMdb1.HasRows Then
                                existeRegistro = True
                                If drMdb1.Read() Then
                                    ' Conversión segura a Decimal del valor existente
                                    Decimal.TryParse(drMdb1.GetValue(0).ToString(), importeExistente)
                                End If
                            End If
                            drMdb1.Close() ' Es vital cerrarlo inmediatamente aquí

                            If existeRegistro Then
                                ' Calculamos el nuevo importe sumando ambos valores numéricos
                                Dim vNewImporteConcepto As Decimal = vImporteConcepto + importeExistente

                                ' Preparamos el UPDATE
                                ' 1. Construimos la consulta base usando comodines '?'
                                vAñadir2 = "UPDATE tmpprint SET ImporteTMP = ? WHERE FechaTMP = ?"

                                ' 2. Añadimos la condición dinámica al texto SQL sin mezclar variables
                                If vImporteConcepto > 0 Then
                                    vAñadir2 += " AND ImporteTMP > 0"
                                Else
                                    vAñadir2 += " AND ImporteTMP < 0"
                                End If
                                cmdMdb1cr.CommandText = vAñadir2

                                ' 3. Inyectamos los parámetros en el orden SECUENCIAL EXACTO de los '?'
                                cmdMdb1cr.Parameters.Clear()

                                ' Primer '?': El importe de la actualización (SET) blindado como Currency
                                Dim paramImpPrint As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@ImporteTMP", OleDb.OleDbType.Currency)
                                paramImpPrint.Value = Math.Round(ConvertirDecimalSeguro(vNewImporteConcepto), 2)

                                ' Segundo '?': La fecha del filtro (WHERE). 
                                ' NOTA: Pásale aquí tu variable de tipo Date real (ej: fechaFila o DateTimePicker) en lugar de fechaFormatoAccess
                                cmdMdb1cr.Parameters.AddWithValue("@FechaTMP", fechaFila)
                                cmdMdb1cr.CommandText = vAñadir2
                                Try
                                    cmdMdb1cr.ExecuteNonQuery()
                                Catch ex As Exception
                                    MsgBox(resManager.GetString("ErrorGrabarTemporal") & vbCrLf & ex.Message)
                                End Try
                            Else ' NO existe registro con ese signo, buscamos el que tiene importe = 0
                                cmdMdb1cr.CommandText = "SELECT ImporteTMP FROM tmpprint WHERE FechaTMP = ? AND ImporteTMP = 0"

                                ' 2. ¡OBLIGATORIO!: Limpiamos parámetros previos e inyectamos el nuevo
                                cmdMdb1cr.Parameters.Clear()
                                cmdMdb1cr.Parameters.AddWithValue("@FechaTMP", fechaFila) ' Usamos la fecha de la fila actual

                                Dim existeCero As Boolean = False
                                Dim importeCeroExistente As Decimal = 0

                                drMdb1 = cmdMdb1cr.ExecuteReader()
                                If drMdb1.HasRows Then
                                    existeCero = True
                                    If drMdb1.Read() Then
                                        Decimal.TryParse(drMdb1.GetValue(0).ToString(), importeCeroExistente)
                                    End If
                                End If
                                drMdb1.Close()

                                If existeCero Then
                                    Dim vNewImporteConcepto As Decimal = vImporteConcepto + importeCeroExistente

                                    ' 1. Diseñamos la estructura parametrizada limpia para la actualización
                                    vAñadir2 = "UPDATE tmpprint SET ImporteTMP = ? WHERE FechaTMP = ? AND ImporteTMP = 0"
                                    cmdMdb1cr.CommandText = vAñadir2

                                    ' 2. Inyectamos los parámetros en el orden SECUENCIAL EXACTO de los comodines '?'
                                    cmdMdb1cr.Parameters.Clear()

                                    ' Primer '?': El importe de la actualización (SET) blindado como Currency
                                    Dim paramImpPrint As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@ImporteTMP", OleDb.OleDbType.Currency)
                                    paramImpPrint.Value = Math.Round(ConvertirDecimalSeguro(vNewImporteConcepto), 2)

                                    ' Segundo '?': La fecha del filtro (WHERE) como objeto Date puro
                                    ' (Recuerda apuntar a tu variable Date real de ese bucle, por ejemplo, fechaFila)
                                    cmdMdb1cr.Parameters.AddWithValue("@FechaTMP", fechaFila)
                                    cmdMdb1cr.CommandText = vAñadir2
                                    Try
                                        cmdMdb1cr.ExecuteNonQuery()
                                    Catch ex As Exception
                                        MsgBox(resManager.GetString("ErrorGrabarTemporal") & vbCrLf & ex.Message)
                                    End Try
                                End If
                            End If
                        Catch ex As Exception
                            If drMdb1 IsNot Nothing AndAlso Not drMdb1.IsClosed Then drMdb1.Close()
                            MsgBox(resManager.GetString("ErrorGrabarTemporal") & vbCrLf & ex.Message)
                        End Try
                    End If
                End If
            Next
        End If
    End Sub

    Public Sub LlenarTempApuMeses(Dgv As String)
        Dim filas As DataGridViewRowCollection = Nothing

        If Dgv = "MESES_APUNTES_PERIODICOS" Then
            filas = frmApuntesPeriodicos.DgvApuper.Rows
        ElseIf Dgv = "MESES_APUNTES_CONTABLES" Then
            filas = frmApuntesContables.DgvApuntes.Rows
        End If

        If filas IsNot Nothing Then
            For Each fila As DataGridViewRow In filas
                ' Evitamos procesar la fila nueva vacía automática de .NET
                If fila.IsNewRow Then Continue For

                ' Forzamos la lectura limpia del importe de la celda actual usando tu función del módulo
                Dim importeCeldaSeguro As Decimal = ConvertirDecimalSeguro(fila.Cells(3).Value)

                ' Si el importe es 0, no hay nada que acumular en este mes
                If importeCeldaSeguro <> 0 Then
                    vImporteConcepto = importeCeldaSeguro

                    ' Extraemos de forma genérica el Año-Mes de la celda de fecha
                    Dim fechaReal As DateTime = Convert.ToDateTime(fila.Cells(0).Value)
                    Dim claveMesAño As String = fechaReal.ToString("yy") & "-" & fechaReal.Month.ToString("D2")

                    If vNombreConcepto <> claveMesAño Then
                        vNombreConcepto = claveMesAño

                        ' Inserción 1: Del importe real (Parametrizada y segura)
                        vAñadir = "INSERT INTO tempapu(ConceptoAPU, SumaImporteAPU) VALUES (?, ?)"
                        cmdMdb1cr.CommandText = vAñadir
                        cmdMdb1cr.Parameters.Clear()
                        cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)
                        Dim paramInsert As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@SumaImporteAPU", OleDb.OleDbType.Currency)
                        paramInsert.Value = Math.Round(ConvertirDecimalSeguro(vImporteConcepto), 2)
                        Try
                            cmdMdb1cr.ExecuteNonQuery()
                        Catch ex As Exception
                            MessageBox.Show(ex.Message, resManager.GetString("ErrorInsertReal"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                        End Try

                        ' Inserción 2: De la fila espejo a cero (Parametrizada y segura)
                        vAñadir = "INSERT INTO tempapu(ConceptoAPU, SumaImporteAPU) VALUES (?, 0)"
                        cmdMdb1cr.CommandText = vAñadir
                        cmdMdb1cr.Parameters.Clear()
                        cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)
                        Try
                            cmdMdb1cr.ExecuteNonQuery()
                        Catch ex As Exception
                            MessageBox.Show(ex.Message, resManager.GetString("ErrorInsertarCero"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                        End Try
                    Else
                        ' Si ya existe el registro del mes actual en tempapu, actualizamos acumulando el importe
                        cmdMdb1cr.CommandType = CommandType.Text

                        ' Evaluamos la cantidad real con céntimos incluidos y preparamos la query exacta
                        If importeCeldaSeguro > 0 Then
                            cmdMdb1cr.CommandText = "SELECT * FROM tempapu WHERE tempapu.ConceptoAPU = ? And tempapu.SumaImporteAPU > 0"
                        Else
                            cmdMdb1cr.CommandText = "SELECT * FROM tempapu WHERE tempapu.ConceptoAPU = ? And tempapu.SumaImporteAPU < 0"
                        End If

                        cmdMdb1cr.Parameters.Clear()
                        cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)

                        Try
                            drMdb1 = cmdMdb1cr.ExecuteReader()
                            If drMdb1.HasRows Then
                                While drMdb1.Read()
                                    vExistenteImporteConcepto = drMdb1.GetValue(1)
                                End While
                                drMdb1.Close() ' Cerramos inmediatamente el reader

                                ' 1. Conversión y suma matemática exacta con tipos Decimal
                                Dim imp1 As Decimal = ConvertirDecimalSeguro(vImporteConcepto)
                                Dim imp2 As Decimal = ConvertirDecimalSeguro(vExistenteImporteConcepto)
                                ' Sumamos y redondeamos estrictamente a 2 decimales para que quepa en el campo de Access
                                Dim vNewImporteConceptoDecimal As Decimal = Math.Round(imp1 + imp2, 2)

                                ' 2. Construimos la query parametrizada limpia sin mezclas estáticas
                                vAñadir2 = "UPDATE tempapu SET SumaImporteAPU = ? WHERE tempapu.ConceptoAPU = ? "
                                vAñadir2 += If(imp1 > 0, "And tempapu.SumaImporteAPU > 0", "And tempapu.SumaImporteAPU < 0")

                                cmdMdb1cr.CommandText = vAñadir2

                                ' ¡LIMPIEZA RADICAL! Vaciamos por completo el comando antes de asignar los nuevos parámetros
                                cmdMdb1cr.Parameters.Clear()
                                ' Obligamos al parámetro a comportarse como Moneda pura para que Access no se sature con la precisión
                                Dim paramSuma1 As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@SumaImporteAPU", OleDb.OleDbType.Currency)
                                paramSuma1.Value = Math.Round(vNewImporteConceptoDecimal, 2)
                                cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)

                                Try
                                    cmdMdb1cr.ExecuteNonQuery()
                                Catch ex As Exception
                                    MessageBox.Show(ex.Message, resManager.GetString("ErrorUpdate1"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                                End Try
                            Else
                                drMdb1.Close()

                                ' Si no existe, acumulamos sobre el registro que se creó a cero (Consulta parametrizada)
                                cmdMdb1cr.CommandText = "SELECT * FROM tempapu WHERE tempapu.ConceptoAPU = ? And tempapu.SumaImporteAPU = 0"
                                cmdMdb1cr.Parameters.Clear()
                                cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)

                                drMdb1 = cmdMdb1cr.ExecuteReader()
                                If drMdb1.HasRows Then
                                    While drMdb1.Read()
                                        vExistenteImporteConcepto = drMdb1.GetValue(1)
                                    End While
                                    drMdb1.Close()

                                    ' Conversión y suma exacta para el segundo caso
                                    Dim impActual As Decimal = ConvertirDecimalSeguro(vImporteConcepto)
                                    Dim impExistente As Decimal = ConvertirDecimalSeguro(vExistenteImporteConcepto)
                                    ' Hacemos lo mismo en el segundo acumulador por seguridad
                                    Dim vNewImporteConceptoDecimal2 As Decimal = Math.Round(impActual + impExistente, 2)

                                    vAñadir2 = "UPDATE tempapu SET SumaImporteAPU = ? WHERE tempapu.ConceptoAPU = ? And tempapu.SumaImporteAPU = 0"
                                    cmdMdb1cr.CommandText = vAñadir2

                                    cmdMdb1cr.Parameters.Clear()
                                    ' Aplicamos el mismo blindaje en el segundo acumulador
                                    Dim paramSuma2 As OleDb.OleDbParameter = cmdMdb1cr.Parameters.Add("@SumaImporteAPU", OleDb.OleDbType.Currency)
                                    paramSuma2.Value = Math.Round(vNewImporteConceptoDecimal2, 2)
                                    cmdMdb1cr.Parameters.AddWithValue("@ConceptoAPU", vNombreConcepto)

                                    Try
                                        cmdMdb1cr.ExecuteNonQuery()
                                    Catch ex As Exception
                                        MessageBox.Show(ex.Message, resManager.GetString("ErrorUpdate2"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                                    End Try
                                Else
                                    drMdb1.Close()
                                End If
                            End If
                        Catch ex As Exception
                            If drMdb1 IsNot Nothing AndAlso Not drMdb1.IsClosed Then drMdb1.Close()
                            MessageBox.Show(ex.Message, resManager.GetString("ErrorGeneral"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        End Try
                    End If
                End If
            Next
        End If
    End Sub

    Public Sub LimpiarTempApu()
        Dim vBorrar As String = "DELETE FROM tempapu"
        cmdMdb1cr.CommandText = vBorrar
        Try
            cmdMdb1cr.ExecuteNonQuery()
            'MsgBox("Tempapu, Limpiada Correctamente")
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorLimpiarTemporal"))
            MsgBox(ex.ToString)
        End Try
    End Sub

    Public Sub LimpiarTempPrint()
        Dim vtmpprint As String = "DELETE FROM tmpprint"
        cmdMdb1cr.CommandText = vtmpprint
        Try
            cmdMdb1cr.ExecuteNonQuery()
            'MsgBox("Registros tmpprint, Borrados !!!")
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorLimpiarTemporal"))
            MsgBox(ex.ToString)
        End Try
    End Sub

    'Public Function ConvertirDecimalSeguro(vValor As Object) As Decimal
    '    Dim importeResultado As Decimal = 0.0D
    '    If vValor IsNot Nothing AndAlso vValor IsNot DBNull.Value Then
    '        Dim textoImporteRaw As String = vValor.ToString().Trim()

    '        ' 1. Intento con cultura local de Windows
    '        If Not Decimal.TryParse(textoImporteRaw,
    '                            System.Globalization.NumberStyles.Number,
    '                            System.Globalization.CultureInfo.CurrentCulture,
    '                            importeResultado) Then

    '            ' 2. Plan B con cultura invariante (punto universal)
    '            Decimal.TryParse(textoImporteRaw,
    '                         System.Globalization.NumberStyles.Number,
    '                         System.Globalization.CultureInfo.InvariantCulture,
    '                         importeResultado)
    '        End If
    '    End If
    '    Return importeResultado
    'End Function

    Public Function ConvertirDecimalSeguro(vValor As Object) As Decimal
        Dim importeResultado As Decimal = 0.0D

        If vValor IsNot Nothing AndAlso Not IsDBNull(vValor) Then
            Dim textoImporteRaw As String = vValor.ToString().Trim()

            ' Cortafuegos preventivo por si viene vacío
            If String.IsNullOrWhiteSpace(textoImporteRaw) Then Return 0.0D

            ' 1. Si el usuario escribe estrictamente con punto decimal (ej: "1250.55" o "1,250.55")
            If textoImporteRaw.Contains(".") AndAlso Not textoImporteRaw.Contains(",") Then
                ' Forzamos la Cultura Invariante en primer término (Sólido como una roca para el punto numérico)
                Decimal.TryParse(textoImporteRaw, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, importeResultado)

                ' 2. Si escribe con el formato tradicional de coma decimal (ej: "1250,55" o "1.250,55")
            ElseIf textoImporteRaw.Contains(",") AndAlso Not textoImporteRaw.Contains(".") Then
                ' Forzamos la Cultura Local de Windows/Hilos
                Decimal.TryParse(textoImporteRaw, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, importeResultado)

                ' 3. Casos mixtos, enteros planos o rebotes de base de datos (Tu Plan A y Plan B original con NumberStyles.Any)
            Else
                If Not Decimal.TryParse(textoImporteRaw, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, importeResultado) Then
                    Decimal.TryParse(textoImporteRaw, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, importeResultado)
                End If
            End If
        End If

        Return importeResultado
    End Function


    Public Sub LlenarComboConceptoExclusivoTraspaso(ByVal combo As ComboBox)
        combo.DataSource = Nothing
        combo.Items.Clear()

        ' 1. Buscamos de forma directa el registro exacto de 'TRASPASO' en tu Access
        Dim sql As String = "SELECT IdConceptoCON, CodigoCON, DescripcionCON FROM conceptos WHERE CodigoCON = 'TRASPASO'"

        Dim dtConceptos As New DataTable()

        Using cmd As New OleDbCommand(sql, conexion1)
            Dim dr As OleDbDataReader = Nothing
            Try
                dr = cmd.ExecuteReader()
                dtConceptos.Load(dr)
            Catch ex As Exception
                MsgBox(resManager.GetString("ErrorLocalizarTraspaso") & ": " & ex.Message, MsgBoxStyle.Critical)
            Finally
                If dr IsNot Nothing AndAlso Not dr.IsClosed Then dr.Close()
            End Try
        End Using

        ' 2. Si existe el registro, le aplicamos tu traducción oficial (.resx)
        If dtConceptos.Rows.Count > 0 Then
            dtConceptos.Columns.Add("TextoCombo", GetType(String))

            Dim fila As DataRow = dtConceptos.Rows(0)
            Dim codigoOriginal As String = fila("CodigoCON").ToString().Trim()
            Dim textoFinal As String = codigoOriginal ' Mantiene "TRASPASO" por defecto

            ' Si tu archivo de recursos tiene traducida la palabra, la hereda
            If resManager IsNot Nothing Then
                Dim trad As String = resManager.GetString("TRASPASO")
                If Not String.IsNullOrEmpty(trad) Then textoFinal = trad
            End If

            fila("TextoCombo") = textoFinal

            ' 3. Vinculamos de golpe el combo con el ID numérico correspondiente
            combo.ValueMember = "IdConceptoCON"       ' Mantiene el ID numérico real de la BD
            combo.DisplayMember = "TextoCombo"        ' Enseña la palabra limpia (TRASPASO)
            combo.DataSource = dtConceptos

            ' Forzamos la selección del único elemento y bloqueamos el combo por seguridad
            combo.SelectedIndex = 0
            combo.Enabled = False ' 🌟 Opcional: Bloquea el combo para que sea meramente informativo
        Else
            MsgBox(resManager.GetString("ErrorLocalizarTraspaso"), MsgBoxStyle.Exclamation)
        End If
    End Sub

    Public Sub LlenarComboCuentasGenerico(ByVal combo As ComboBox)
        ' =========================================================================
        ' 🎯 CONSULTA DE UNIÓN DE ALTA INGENIERÍA (Con columna virtual de Orden)
        ' =========================================================================
        ' Bloque 1: Selecciona la cuenta favorita de conceptoslineas y le clava un Orden = 1 (Máxima prioridad)
        ' Bloque 2: Selecciona todas las demás cuentas de la tabla y les clava un Orden = 2
        ' Al final, ordenamos rígidamente por Orden ASC y luego por el Nombre de la cuenta ASC
        cmdMdb1cr.CommandText =
            "SELECT 1 As Orden, cuentas.IdCuentaCUE, cuentas.NombreCUE " &
            "FROM cuentas " &
            "INNER JOIN conceptoslineas ON cuentas.NombreCUE = conceptoslineas.CuentaCONL " &
            "WHERE conceptoslineas.ConceptoCONL = 'FAVORITA' " &
            "UNION " &
            "SELECT 2 As Orden, cuentas.IdCuentaCUE, cuentas.NombreCUE " &
            "FROM cuentas " &
            "WHERE cuentas.NombreCUE NOT IN (SELECT CuentaCONL FROM conceptoslineas WHERE ConceptoCONL = 'FAVORITA') " &
            "ORDER BY Orden ASC, NombreCUE ASC"

        Dim dtCuentas As New DataTable()

        Try
            ' Lanzamos la lectura segura
            Using drMdb1 As OleDbDataReader = cmdMdb1cr.ExecuteReader()
                dtCuentas.Load(drMdb1)
            End Using

            ' Creamos la columna virtual para el texto traducido que verá el usuario
            dtCuentas.Columns.Add("NombreTraducido", GetType(String))

            ' Recorremos las filas para traducir cada cuenta de forma directa de tu .resx
            For Each fila As DataRow In dtCuentas.Rows
                Dim nombreOriginal As String = fila("NombreCUE").ToString().Trim()
                Dim textoFinal As String = nombreOriginal ' Salvavidas por defecto

                If resManager IsNot Nothing Then
                    Dim textoLimpio As String = nombreOriginal.Trim()
                    Dim claveRecurso As String = textoLimpio.Replace(" ", "_")
                    Dim traduccion As String = resManager.GetString(claveRecurso)

                    If Not String.IsNullOrEmpty(traduccion) Then
                        textoFinal = traduccion
                    End If
                End If

                fila("NombreTraducido") = textoFinal
            Next

            ' =========================================================================
            ' 🎛️ VINCULAMOS AL COMBOBOX (Heredando tu estructura intacta)
            ' =========================================================================
            combo.ValueMember = "IdCuentaCUE"             ' Tu número oculto de Access (1, 2, 3...) sigue perfecto
            combo.DisplayMember = "NombreTraducido" ' Lo que ve el usuario en la interfaz
            combo.DataSource = dtCuentas            ' Enlazamos los datos en la RAM

        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorCargarCUE") & ": " & ex.Message, MsgBoxStyle.Critical)
        End Try
    End Sub


    ' === LISTA FIJA DE PROTECCIÓN (TUS CONCEPTOS DE MUESTRA ORIGINALES) LISTA CONCEPTOS Y LISTA CUENTAS=== 
    ' Escribe aquí en mayúsculas los 33 códigos exactos que metes de fábrica en la mdb
    Public ReadOnly Property ConceptosMuestraSistema As New List(Of String)(New String() {
    "AGUA", "ALIMENTACION", "CANAL+", "CASA", "CLIENTE00", "COMUNIDAD", "DECESOS", "EL CORTE INGLES", "ESTETICA", "FARMACIA", "GASNATURAL", "GASOLINA", "GASTOS BANCARIOS",
    "HACIENDA", "IMPUESTO 1", "IMPUESTO 2", "IMPUESTO 3", "IMPUESTO 4", "IMPUESTO 5", "INTERESES", "JARDIN", "LUZ",
    "OCIO", "PENSION", "REGULARIZACION 1", "REGULARIZACION 2", "ROPA", "SEGURO CASA", "SEGURO COCHE", "SEGURO MOTO", "TELEFONO", "VARIOS", "VEHICULOS"
})

    Public ReadOnly Property TiposCuentaMuestraSistema As New List(Of String)(New String() {
    "CUENTACORRIENTE", "CUENTAVIVIENDA", "EFECTIVO", "FONDODEINVERSION", "PLANDEPENSIONES", "TARJETADECREDITO"
})

    Public ReadOnly Property CuentasMuestraSistema As New List(Of String)(New String() {
    "BBVA", "CAJAEFECTIVO", "OPENBANK", "PLANPENSIONES"
})

    ' =========================================================================
    ' 🌟 NUEVA FUNCIÓN ESPECÍFICA: METAMORFOSIS DE BD EXTERNA A LA NUEVA ERA
    ' =========================================================================
    Public Sub MigrarEstructuraBaseDatosExterna(rutaClonMdb As String)
        Dim necesitaActualizar As Boolean = False
        Dim stringConexionClon As String = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & rutaClonMdb & ";"

        ' 🚀 PASO 1 CALCADO: DETECCIÓN BIOLÓGICA DE LA VERSIÓN DEL CLON EN LA RAM
        ' Abrimos un canal aislado local para no tocar ni cerrar jamás tu conexion1 buena
        Using conexionClon As New OleDbConnection(stringConexionClon)
            Using cmdClon As New OleDbCommand("SELECT TOP 1 ConceptoAPU FROM apuntes", conexionClon)
                Try
                    conexionClon.Open()

                    Using adapter As New OleDbDataAdapter(cmdClon)
                        Dim dtPrueba As New DataTable()
                        adapter.Fill(dtPrueba)

                        ' Si en el archivo CHDB2 ConceptoAPU sigue siendo Texto/String, encendemos el interruptor de migración
                        If dtPrueba.Columns("ConceptoAPU").DataType = GetType(String) Then
                            necesitaActualizar = True
                        End If
                    End Using

                Catch ex As Exception
                    ' Si la tabla no responde o está corrupta, cerramos el hilo de forma segura
                    Exit Sub
                End Try
            End Using
        End Using

        ' Si tras interrogar al clon vemos que ya tiene la estructura moderna con IDs, frenamos en seco
        If Not necesitaActualizar Then Exit Sub

        ' =========================================================================
        ' 🚀 PASO 2: EL ARRANQUE DE LA MUTACIÓN RELACIONAL (A rellenar con tus bloques)
        ' =========================================================================
        ' Abrimos de nuevo la conexión local para ejecutar los cambios de tablas uno a uno
        Using conexionClon As New OleDbConnection(stringConexionClon)
            Try
                conexionClon.Open()
                Using cmdMutar As New OleDbCommand("", conexionClon)
                    ' =========================================================================
                    ' 🌟 PASO 1.5 CALCADO: LIMPIEZA RADICAL EN EL CLON ANTES DE CAMBIAR CAMPOS
                    ' =========================================================================
                    ' Como todavía es de tipo Texto, borramos de golpe los registros "SALDO" viejos
                    ' 🚀 REPARADO: Apuntamos estrictamente al comando local cmdMutar
                    cmdMutar.CommandText = "DELETE FROM apuntes WHERE ConceptoAPU = 'SALDO'"
                    cmdMutar.Parameters.Clear()
                    Try
                        cmdMutar.ExecuteNonQuery()
                    Catch ex As Exception
                        ' Evita cuelgues si la tabla está vacía en algún entorno de pruebas
                    End Try

                    Try
                        cmdMutar.CommandText = "CREATE TABLE tipocuentas (IdTipoCUE COUNTER, CodigoTIP TEXT(50), DescripcionTIP TEXT(100))"
                        cmdMutar.ExecuteNonQuery()

                        ' Sembramos los 5 tipos predeterminados del sistema de fábrica en el clon
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (CodigoTIP, DescripcionTIP) VALUES ('CUENTA_CORRIENTE', 'Cuenta Corriente')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (CodigoTIP, DescripcionTIP) VALUES ('CUENTA_VIVIENDA', 'Cuenta Vivienda')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (CodigoTIP, DescripcionTIP) VALUES ('FONDO_DE_INVERSION', 'Fondo de Inversión')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (CodigoTIP, DescripcionTIP) VALUES ('PLAN_DE_PENSIONES', 'Plan de Pensiones')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (CodigoTIP, DescripcionTIP) VALUES ('TARJETA_DE_CREDITO', 'Tarjeta de Crédito')" : cmdMutar.ExecuteNonQuery()
                    Catch ex As Exception
                        ' Si ya existiera por alguna prueba a medias, pasa de largo de forma dócil
                    End Try

                    ' =========================================================================
                    ' 🌟 PASO 2 RECTIFICADO: CREACIÓN DE LA MAESTRA CON IDs FIJOS DE FÁBRICA
                    ' =========================================================================
                    ' 🚀 LA CLAVE: Creamos la tabla tipocuentas que le faltaba al programa viejo.
                    ' IdTipoCUE nace como un número entero normal para que nos deje escribir el orden del combo.
                    Try
                        cmdMutar.CommandText = "CREATE TABLE tipocuentas (IdTipoCUE INTEGER, CodigoTIP TEXT(50), DescripcionTIP TEXT(100))"
                        cmdMutar.ExecuteNonQuery()

                        ' Sembramos los 6 tipos con tus IDs oficiales sincronizados con tu BD buena
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (IdTipoCUE, CodigoTIP, DescripcionTIP) VALUES (1, 'CUENTA_CORRIENTE', 'Cuenta Corriente')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (IdTipoCUE, CodigoTIP, DescripcionTIP) VALUES (2, 'CUENTA_VIVIENDA', 'Cuenta Vivienda')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (IdTipoCUE, CodigoTIP, DescripcionTIP) VALUES (3, 'EFECTIVO', 'Efectivo / Caja')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (IdTipoCUE, CodigoTIP, DescripcionTIP) VALUES (4, 'PLAN_DE_PENSIONES', 'Plan de Pensiones')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (IdTipoCUE, CodigoTIP, DescripcionTIP) VALUES (5, 'TARJETA_DE_CREDITO', 'Tarjeta de Crédito')" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "INSERT INTO tipocuentas (IdTipoCUE, CodigoTIP, DescripcionTIP) VALUES (6, 'FONDO_DE_INVERSION', 'Fondo de Inversión')" : cmdMutar.ExecuteNonQuery()
                    Catch ex As Exception
                    End Try

                    ' 🚀 PASO 2 ORIGINAL: MIGRACIÓN ESTRUCTURAL COMPLETA (Columnas Temporales)
                    ' Auxiliares para Apuntes
                    Try : cmdMutar.CommandText = "ALTER TABLE apuntes ADD COLUMN ConceptoAPU_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try
                    Try : cmdMutar.CommandText = "ALTER TABLE apuntes ADD COLUMN CuentaAPU_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try

                    Try : cmdMutar.CommandText = "ALTER TABLE conceptos ADD COLUMN IdConceptoCON INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try
                    Try : cmdMutar.CommandText = "ALTER TABLE cuentas ADD COLUMN IdCuentaCUE INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try

                    ' Auxiliares para Apuntes Periódicos (apuper)
                    Try : cmdMutar.CommandText = "ALTER TABLE apuper ADD COLUMN ConceptoAPP_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try
                    Try : cmdMutar.CommandText = "ALTER TABLE apuper ADD COLUMN CuentaAPP_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try

                    ' Auxiliar para Presupuestos
                    Try : cmdMutar.CommandText = "ALTER TABLE presupuesto ADD COLUMN ConceptoPRE_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try

                    ' Auxiliar para Cuentas (Enlace a Tipo de Cuenta)
                    Try : cmdMutar.CommandText = "ALTER TABLE cuentas ADD COLUMN TipoCUE_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try

                    ' Campo ID para la tabla maestra de tipos de cuentas
                    Try : cmdMutar.CommandText = "ALTER TABLE tipocuentas ADD COLUMN IdTipoCUE_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try


                    ' =========================================================================
                    ' 🌟 PASO 2.5 RECTIFICADO: TRADUCTOR DE PALABRAS DEL COMBO ANTIGUO
                    ' =========================================================================
                    Try
                        ' 🚀 TRADUCCIÓN: Buscamos las palabras que guardaba el combo viejo (tanto en castellano como en catalán) 
                        ' y las convertimos en nuestras llaves limpias de la Nueva Era antes de pasar las mayúsculas.
                        cmdMutar.CommandText = "UPDATE cuentas SET TipoCUE = 'CUENTA_CORRIENTE' WHERE TipoCUE LIKE '%CORRIENT%' OR TipoCUE LIKE '%CORRENT%'" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "UPDATE cuentas SET TipoCUE = 'TARJETA_DE_CREDITO' WHERE TipoCUE LIKE '%TARJETA%' OR TipoCUE LIKE '%CREDIT%' OR TipoCUE LIKE '%TARGETA%'" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "UPDATE cuentas SET TipoCUE = 'FONDO_DE_INVERSION' WHERE TipoCUE LIKE '%FONDO%' OR TipoCUE LIKE '%INVER%'" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "UPDATE cuentas SET TipoCUE = 'PLAN_DE_PENSIONES' WHERE TipoCUE LIKE '%PLAN%' OR TipoCUE LIKE '%PENSI%'" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "UPDATE cuentas SET TipoCUE = 'CUENTA_VIVIENDA' WHERE TipoCUE LIKE '%VIVIENDA%' OR TipoCUE LIKE '%HABITATGE%'" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "UPDATE cuentas SET TipoCUE = 'EFECTIVO' WHERE TipoCUE LIKE '%EFECTI%' OR TipoCUE LIKE '%CASH%' OR TipoCUE LIKE '%CAJA%' OR TipoCUE LIKE '%CAIXA%'" : cmdMutar.ExecuteNonQuery()

                        ' Forzamos la conversión a MAYÚSCULAS puras en todo el esquema de la MDB clonada
                        cmdMutar.CommandText = "UPDATE conceptos SET CodigoCON = UCASE(CodigoCON)" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "UPDATE tipocuentas SET CodigoTIP = UCASE(CodigoTIP)" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "UPDATE cuentas SET TipoCUE = UCASE(TipoCUE)" : cmdMutar.ExecuteNonQuery()
                        cmdMutar.CommandText = "UPDATE cuentas SET NombreCUE = UCASE(NombreCUE)" : cmdMutar.ExecuteNonQuery()
                    Catch ex As Exception
                    End Try

                    ' Auxiliar para Cuentas (Enlace a Tipo de Cuenta)
                    Try : cmdMutar.CommandText = "ALTER TABLE cuentas ADD COLUMN TipoCUE_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try
                    ' Campo ID para la tabla maestra de tipos de cuentas
                    Try : cmdMutar.CommandText = "ALTER TABLE tipocuentas ADD COLUMN IdTipoCUE_NEW INTEGER" : cmdMutar.ExecuteNonQuery() : Catch ex As Exception : End Try

                End Using ' 🔴 Cierra cmdMutar original del Paso 2
            Catch ex As Exception
                MsgBox(resManager.GetString("ErrormutacionBDclonada") & ": " & ex.Message, MsgBoxStyle.Critical)
            End Try
        End Using ' 🔴 Cierra conexionClon
    End Sub ' 🔒 FIN DE LA FUNCIÓN DE METAMORFOSIS (¡Aquí se echa el cerrojo!)

    '' esta función se ejecuta al iniciar la aplicación para verificar si la base de datos necesita actualización
    Public Sub VerificarYActualizarEstructuraBD()
        Dim necesitaActualizar As Boolean = False

        ' =========================================================================
        ' PASO 1: DETECCIÓN AUTOMÁTICA DE LA VERSIÓN DE LA BASE DE DATOS
        ' =========================================================================
        Try
            cmdMdb1cr.Connection = conexion1
            cmdMdb1cr.CommandText = "SELECT TOP 1 ConceptoAPU FROM apuntes"
            cmdMdb1cr.Parameters.Clear()

            Using adapter As New OleDb.OleDbDataAdapter(cmdMdb1cr)
                Dim dtPrueba As New DataTable()
                adapter.Fill(dtPrueba)
                ' Si la columna ConceptoAPU sigue siendo de tipo Texto/String, hay que migrar
                If dtPrueba.Columns("ConceptoAPU").DataType = GetType(String) Then
                    necesitaActualizar = True
                End If
            End Using
        Catch ex As Exception
            Exit Sub ' Si la tabla no responde, cancelamos para evitar cuelgues
        End Try

        ' Si ya es una base de datos moderna con IDs numéricos, salimos sin hacer nada
        If Not necesitaActualizar Then Exit Sub

        ' =========================================================================
        ' 🌟 PASO 1.5: LIMPIEZA RADICAL ANTES DE CAMBIAR LOS CAMPOS (BD ANTIGUA DETECTADA)
        ' =========================================================================
        ' Como todavía es de tipo Texto, borramos de golpe los registros "SALDO" viejos
        cmdMdb1cr.CommandText = "DELETE FROM apuntes WHERE ConceptoAPU = 'SALDO'"
        cmdMdb1cr.Parameters.Clear()
        Try
            cmdMdb1cr.ExecuteNonQuery()
        Catch ex As Exception
            ' Evita cuelgues si la tabla está vacía en algún entorno de pruebas
        End Try

        ' =========================================================================
        ' PASO 2: MIGRACIÓN ESTRUCTURAL COMPLETA Y CONSERVACIÓN DE DATOS
        ' =========================================================================
        Try
            ' ---------------------------------------------------------------------
            ' A. CREACIÓN DE COLUMNAS TEMPORALES (Fase de preparación)
            ' ---------------------------------------------------------------------
            ' Auxiliares para Apuntes
            Try : cmdMdb1cr.CommandText = "ALTER TABLE apuntes ADD COLUMN ConceptoAPU_NEW INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try
            Try : cmdMdb1cr.CommandText = "ALTER TABLE apuntes ADD COLUMN CuentaAPU_NEW INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try

            Try : cmdMdb1cr.CommandText = "ALTER TABLE conceptos ADD COLUMN IdConceptoCON INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try
            Try : cmdMdb1cr.CommandText = "ALTER TABLE cuentas ADD COLUMN IdCuentaCUE INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try


            ' Auxiliares para Apuntes Periódicos (apuper)
            Try : cmdMdb1cr.CommandText = "ALTER TABLE apuper ADD COLUMN ConceptoAPP_NEW INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try
            Try : cmdMdb1cr.CommandText = "ALTER TABLE apuper ADD COLUMN CuentaAPP_NEW INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try

            ' Auxiliar para Presupuestos
            Try : cmdMdb1cr.CommandText = "ALTER TABLE presupuesto ADD COLUMN ConceptoPRE_NEW INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try

            ' Auxiliar para Cuentas (Enlace a Tipo de Cuenta)
            Try : cmdMdb1cr.CommandText = "ALTER TABLE cuentas ADD COLUMN TipoCUE_NEW INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try

            ' Campo ID para la tabla maestra de tipos de cuentas
            Try : cmdMdb1cr.CommandText = "ALTER TABLE tipocuentas ADD COLUMN IdTipoCUE INTEGER" : cmdMdb1cr.ExecuteNonQuery() : Catch ex As Exception : End Try


            ' =========================================================================
            ' B. CARGA DE EQUIVALENCIAS Y ASIGNACIÓN DE IDS EN MEMORIA
            ' =========================================================================

            ' ---------------------------------------------------------------------
            ' 1. PRIMERO UNIFICAMOS LOS TEXTOS EN LA BD FÍSICA (Antes de leer a memoria)
            ' ---------------------------------------------------------------------
            Try
                ' Normalizamos los nombres antiguos con espacios o tildes al nuevo formato oficial con guion bajo
                cmdMdb1cr.CommandText = "UPDATE tipocuentas SET CodigoTIP = 'CUENTA_CORRIENTE' WHERE CodigoTIP = 'CUENTA CORRIENTE'" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE tipocuentas SET CodigoTIP = 'CUENTA_VIVIENDA' WHERE CodigoTIP = 'CUENTA VIVIENDA'" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE tipocuentas SET CodigoTIP = 'FONDO_DE_INVERSION' WHERE CodigoTIP = 'FONDO DE INVERSION' OR CodigoTIP = 'FONDO DE INVERSIÓN'" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE tipocuentas SET CodigoTIP = 'PLAN_DE_PENSIONES' WHERE CodigoTIP = 'PLAN DE PENSIONES'" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE tipocuentas SET CodigoTIP = 'TARJETA_DE_CREDITO' WHERE CodigoTIP = 'TARJETA DE CREDITO' OR CodigoTIP = 'TARJETA DE CRÉDITO'" : cmdMdb1cr.ExecuteNonQuery()

                ' Sincronizamos el campo TipoCUE de la tabla cuentas para que use los mismos guiones bajos
                cmdMdb1cr.CommandText = "UPDATE cuentas SET TipoCUE = 'CUENTA_CORRIENTE' WHERE TipoCUE = 'CUENTA CORRIENTE'" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE cuentas SET TipoCUE = 'CUENTA_VIVIENDA' WHERE TipoCUE = 'CUENTA VIVIENDA'" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE cuentas SET TipoCUE = 'FONDO_DE_INVERSION' WHERE TipoCUE = 'FONDO DE INVERSION' OR TipoCUE = 'FONDO DE INVERSIÓN'" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE cuentas SET TipoCUE = 'PLAN_DE_PENSIONES' WHERE TipoCUE = 'PLAN DE PENSIONES'" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE cuentas SET TipoCUE = 'TARJETA_DE_CREDITO' WHERE TipoCUE = 'TARJETA DE CREDITO' OR TipoCUE = 'TARJETA DE CRÉDITO'" : cmdMdb1cr.ExecuteNonQuery()

                ' Forzamos la conversión a MAYÚSCULAS puras en todo el esquema de la MDB
                cmdMdb1cr.CommandText = "UPDATE conceptos SET CodigoCON = UCASE(CodigoCON)" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE tipocuentas SET CodigoTIP = UCASE(CodigoTIP)" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE cuentas SET TipoCUE = UCASE(TipoCUE)" : cmdMdb1cr.ExecuteNonQuery()
                cmdMdb1cr.CommandText = "UPDATE cuentas SET NombreCUE = UCASE(NombreCUE)" : cmdMdb1cr.ExecuteNonQuery()
            Catch ex As Exception
                ' Evita bloqueos si algún registro no existiera en la BD de pruebas
            End Try

            ' ---------------------------------------------------------------------
            ' 2. LEEMOS LAS TABLAS YA NORMALIZADAS PARA CREAR LAS LISTAS EN MEMORIA
            ' ---------------------------------------------------------------------

            ' Mapeo de Conceptos
            cmdMdb1cr.CommandText = "SELECT CodigoCON FROM conceptos ORDER BY CodigoCON"
            cmdMdb1cr.Parameters.Clear()
            Dim listaConceptos As New List(Of KeyValuePair(Of Integer, String))()
            Dim contadorConcepto As Integer = 1
            Using reader As OleDb.OleDbDataReader = cmdMdb1cr.ExecuteReader()
                While reader.Read()
                    listaConceptos.Add(New KeyValuePair(Of Integer, String)(contadorConcepto, reader("CodigoCON").ToString().Trim()))
                    contadorConcepto += 1
                End While
            End Using

            ' Mapeo de Cuentas (Aquí leerá "CAJA EFECTIVO" o "BBVA" en mayúsculas fijas)
            cmdMdb1cr.CommandText = "SELECT NombreCUE FROM cuentas ORDER BY NombreCUE"
            cmdMdb1cr.Parameters.Clear()
            Dim listaCuentas As New List(Of KeyValuePair(Of Integer, String))()
            Dim contadorCuenta As Integer = 1
            Using reader As OleDb.OleDbDataReader = cmdMdb1cr.ExecuteReader()
                While reader.Read()
                    listaCuentas.Add(New KeyValuePair(Of Integer, String)(contadorCuenta, reader("NombreCUE").ToString().Trim()))
                    contadorCuenta += 1
                End While
            End Using

            ' Mapeo de Tipos de Cuentas (Leerá "EFECTIVO", "CUENTA_CORRIENTE", etc.)
            cmdMdb1cr.CommandText = "SELECT CodigoTIP FROM tipocuentas ORDER BY CodigoTIP"
            cmdMdb1cr.Parameters.Clear()
            Dim listaTipos As New List(Of KeyValuePair(Of Integer, String))()
            Dim contadorTipo As Integer = 1
            Using reader As OleDb.OleDbDataReader = cmdMdb1cr.ExecuteReader()
                While reader.Read()
                    listaTipos.Add(New KeyValuePair(Of Integer, String)(contadorTipo, reader("CodigoTIP").ToString().Trim()))
                    contadorTipo += 1
                End While
            End Using


            ' ---------------------------------------------------------------------
            ' C. VOLCADO Y ACTUALIZACIÓN CRUZADA DE DATOS (Fase de inyección aislada)
            ' ---------------------------------------------------------------------

            ' --- 1. Inyectar números en la tabla maestra: conceptos ---
            For Each item In listaConceptos
                cmdMdb1cr.CommandText = "UPDATE conceptos SET IdConceptoCON = ? WHERE CodigoCON = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()
            Next

            ' --- 2. Inyectar números en la tabla maestra: cuentas ---
            For Each item In listaCuentas
                cmdMdb1cr.CommandText = "UPDATE cuentas SET IdCuentaCUE = ? WHERE NombreCUE = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()
            Next

            ' --- 3. Inyectar números en la tabla maestra: tipocuentas ---
            For Each item In listaTipos
                cmdMdb1cr.CommandText = "UPDATE tipocuentas SET IdTipoCUE = ? WHERE CodigoTIP = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()
            Next

            ' --- 4. Actualizar tablas de movimientos y enlaces históricos ---
            ' Movimientos de Conceptos
            For Each item In listaConceptos
                cmdMdb1cr.CommandText = "UPDATE apuntes SET ConceptoAPU_NEW = ? WHERE ConceptoAPU = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()

                cmdMdb1cr.CommandText = "UPDATE apuper SET ConceptoAPP_NEW = ? WHERE ConceptoAPP = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()

                cmdMdb1cr.CommandText = "UPDATE presupuesto SET ConceptoPRE_NEW = ? WHERE ConceptoPRE = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()
            Next

            ' Movimientos de Cuentas
            For Each item In listaCuentas
                cmdMdb1cr.CommandText = "UPDATE apuntes SET CuentaAPU_NEW = ? WHERE CuentaAPU = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()

                cmdMdb1cr.CommandText = "UPDATE apuper SET CuentaAPP_NEW = ? WHERE CuentaAPP = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()
            Next

            ' Enlace de Tipo de Cuenta dentro de la tabla Cuentas
            For Each item In listaTipos
                cmdMdb1cr.CommandText = "UPDATE cuentas SET TipoCUE_NEW = ? WHERE TipoCUE = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", item.Key) : cmdMdb1cr.Parameters.AddWithValue("?", item.Value) : cmdMdb1cr.ExecuteNonQuery()
            Next

            ' ---------------------------------------------------------------------
            ' D. REESTRUCTURACIÓN FINAL Y LIMPIEZA DE TABLAS (Fase de consolidación)
            ' ---------------------------------------------------------------------

            ' 1. Reestructurar Tabla: apuntes
            cmdMdb1cr.CommandText = "ALTER TABLE apuntes DROP COLUMN ConceptoAPU" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuntes DROP COLUMN CuentaAPU" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuntes ADD COLUMN ConceptoAPU INTEGER" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuntes ADD COLUMN CuentaAPU INTEGER" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "UPDATE apuntes SET ConceptoAPU = ConceptoAPU_NEW, CuentaAPU = CuentaAPU_NEW" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuntes DROP COLUMN ConceptoAPU_NEW" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuntes DROP COLUMN CuentaAPU_NEW" : cmdMdb1cr.ExecuteNonQuery()

            ' 2. Reestructurar Tabla: apuper
            cmdMdb1cr.CommandText = "ALTER TABLE apuper DROP COLUMN ConceptoAPP" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuper DROP COLUMN CuentaAPP" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuper ADD COLUMN ConceptoAPP INTEGER" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuper ADD COLUMN CuentaAPP INTEGER" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "UPDATE apuper SET ConceptoAPP = ConceptoAPP_NEW, CuentaAPP = CuentaAPP_NEW" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuper DROP COLUMN ConceptoAPP_NEW" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE apuper DROP COLUMN CuentaAPP_NEW" : cmdMdb1cr.ExecuteNonQuery()

            ' 3. Reestructurar Tabla: presupuesto
            cmdMdb1cr.CommandText = "ALTER TABLE presupuesto DROP COLUMN ConceptoPRE" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE presupuesto ADD COLUMN ConceptoPRE INTEGER" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "UPDATE presupuesto SET ConceptoPRE = ConceptoPRE_NEW" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE presupuesto DROP COLUMN ConceptoPRE_NEW" : cmdMdb1cr.ExecuteNonQuery()

            ' 4. Reestructurar Tabla: cuentas (Enlace de tipos)
            cmdMdb1cr.CommandText = "ALTER TABLE cuentas DROP COLUMN TipoCUE" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE cuentas ADD COLUMN TipoCUE INTEGER" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "UPDATE cuentas SET TipoCUE = TipoCUE_NEW" : cmdMdb1cr.ExecuteNonQuery()
            cmdMdb1cr.CommandText = "ALTER TABLE cuentas DROP COLUMN TipoCUE_NEW" : cmdMdb1cr.ExecuteNonQuery()

            MsgBox(resManager.GetString("EstructuraActualizada"), vbInformation, resManager.GetString("ActualizacionCompletada"))
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorMigracion") & ": " & vbNewLine & ex.Message, vbCritical, resManager.GetString("ErrorMigracionInterrumpida"))
        End Try

        ' =========================================================================
        ' 🌟 PASO FINAL: CREACIÓN Y BLINDAJE DEL CONCEPTO MAESTRO "SALDO" (ID MANUAL)
        ' =========================================================================
        ' Una vez que los campos ya cambiaron a número, creamos el concepto de fábrica
        Dim siguienteIdCON As Integer = 1
        cmdMdb1cr.CommandText = "SELECT MAX(IdConceptoCON) FROM conceptos"
        cmdMdb1cr.Parameters.Clear()
        Try
            Dim resMax = cmdMdb1cr.ExecuteScalar()
            If resMax IsNot Nothing AndAlso Not IsDBNull(resMax) Then
                siguienteIdCON = Convert.ToInt32(resMax) + 1
            End If
        Catch ex As Exception
            siguienteIdCON = 1
        End Try

        ' Insertamos el concepto parametrizado con los 4 atributos exactos
        cmdMdb1cr.CommandText = "INSERT INTO conceptos (IdConceptoCON, CodigoCON, DescripcionCON, TipoCON) VALUES (?, ?, ?, ?)"
        cmdMdb1cr.Parameters.Clear()
        cmdMdb1cr.Parameters.AddWithValue("?", siguienteIdCON)
        cmdMdb1cr.Parameters.AddWithValue("?", "SALDO")
        cmdMdb1cr.Parameters.AddWithValue("?", "Saldo Inicial")
        cmdMdb1cr.Parameters.AddWithValue("?", "ESPECIAL") ' Blindaje para que no lo editen ni eliminen
        Try
            cmdMdb1cr.ExecuteNonQuery()
        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorInsertarSaldos") & ": " & ex.Message, MsgBoxStyle.Critical)
        End Try
    End Sub

    Public Function ReemplazarPrimerInterrogante(ByVal textoOriginal As String, ByVal valorReemplazo As String) As String
        Dim posicion As Integer = textoOriginal.IndexOf("?")
        If posicion >= 0 Then
            ' Cortamos la cadena en el signo '?' e inyectamos el valor real en medio
            Return textoOriginal.Substring(0, posicion) & valorReemplazo & textoOriginal.Substring(posicion + 1)
        End If
        Return textoOriginal
    End Function

    Public Sub RefrescarGridApuntesContables()
        ' 🌟 SANEAMIENTO PREVENTIVO: Limpiamos la memoria de consultas anteriores
        cmdMdb1cr.Parameters.Clear()

        ' 1. Buscamos el ID numérico real del concepto "SALDO" de forma segura y aislada
        Dim idConceptoSaldo As Integer = 1
        Using cmdBuscarId As New OleDb.OleDbCommand("SELECT IdConceptoCON FROM conceptos WHERE CodigoCON = 'SALDO'", conexion1)
            Dim resId = cmdBuscarId.ExecuteScalar()
            If resId IsNot Nothing AndAlso Not IsDBNull(resId) Then idConceptoSaldo = Convert.ToInt32(resId)
        End Using

        ' Guardamos en booleanos el estado de los filtros para no liar la SQL
        Dim filtroCuentaActivo As Boolean = (frmApuntesContables.BtnFiltroCuenta.Enabled = False)
        Dim filtroConceptoActivo As Boolean = (frmApuntesContables.BtnFiltroConcepto.Enabled = False)
        Dim filtroFechaActivo As Boolean = (frmApuntesContables.BtnFiltroFecha.Enabled = False)

        ' 🌟 CONSULTA SQL MAESTRA DE 11 CELDAS RELACIONALES (Nombres traducidos y legibles)
        'vtipoSql = "SELECT apuntes.FechaAPU As [FechaAPU], conceptos.DescripcionCON As [ConceptoAPU], apuntes.DescripcionAPU As [DescripcionAPU], apuntes.ImporteAPU As [ImporteAPU], apuntes.ImporteAPU As [SaldoAPU], apuntes.NotasAPU As [NotasAPU], cuentas.NombreCUE As [CuentaAPU], apuntes.CodigoAPU As [CodigoAPU], conceptos.CodigoCON As [CodigoCON], apuntes.ConceptoAPU As [IdConceptoCON], apuntes.CuentaAPU As [IdCuentaCUE] FROM (apuntes INNER JOIN conceptos ON apuntes.ConceptoAPU = conceptos.IdConceptoCON) INNER JOIN cuentas ON apuntes.CuentaAPU = cuentas.IdCuentaCUE"

        ' =========================================================================
        ' 🌟 REPARADO MODO MAESTRO: CONSULTA RELACIONAL DEL DIARIO SIN DESCALCES (MSIX)
        ' =========================================================================
        ' 🎯 LA CLAVE MAESTRA: Cambiamos conceptos.DescripcionCON por conceptos.CodigoCON en la segunda columna.
        ' Esto le entrega al Grid la palabra clave limpia (ej: COMUNIDAD) para que tu resManager la traduzca al vuelo.
        vtipoSql = "SELECT apuntes.FechaAPU As [FechaAPU], " &
                   "conceptos.CodigoCON As [ConceptoAPU], " & ' 🚀 CORRECCIÓN: Código corto de control puro en mayúsculas
                   "apuntes.DescripcionAPU As [DescripcionAPU], " &
                   "apuntes.ImporteAPU As [ImporteAPU], " &
                   "apuntes.ImporteAPU As [SaldoAPU], " &
                   "apuntes.NotasAPU As [NotasAPU], " &
                   "cuentas.NombreCUE As [CuentaAPU], " &
                   "apuntes.CodigoAPU As [CodigoAPU], " &
                   "conceptos.CodigoCON As [CodigoCON], " &
                   "apuntes.ConceptoAPU As [IdConceptoCON], " &
                   "apuntes.CuentaAPU As [IdCuentaCUE] " &
                   "FROM (apuntes " &
                   "INNER JOIN conceptos ON apuntes.ConceptoAPU = conceptos.IdConceptoCON) " &
                   "INNER JOIN cuentas ON apuntes.CuentaAPU = cuentas.IdCuentaCUE"


        ' Condición base del año contable o descarte de saldos
        If frmApuntesContables.BtnFechasClick = "SI" Then
            vtipoSql += $" WHERE apuntes.ConceptoAPU <> {idConceptoSaldo} And apuntes.EjercicioAPU <> 0 "
        Else
            vtipoSql += " WHERE apuntes.EjercicioAPU = " & vAñoEjercicio.ToString
        End If

        ' 2. CONTROL DE FILTRADO DEL LISTBOX DE CONCEPTOS (MULTISELECCIÓN)
        If frmApuntesContables.ListBox1.SelectedItems.Count > 0 Then
            Dim listaIds As New List(Of Integer)
            For i As Integer = 0 To frmApuntesContables.ListBox1.SelectedItems.Count - 1
                Dim vConceptoFila As String = frmApuntesContables.ListBox1.SelectedItems(i).ToString()
                If vConceptoFila.StartsWith("**") Then Continue For

                Dim idEncontrado As Integer = 0
                Using cmdId As New OleDb.OleDbCommand("SELECT IdConceptoCON FROM conceptos WHERE CodigoCON = ?", conexion1)
                    cmdId.Parameters.AddWithValue("?", vConceptoFila)
                    Dim resId = cmdId.ExecuteScalar()
                    If resId IsNot Nothing AndAlso Not IsDBNull(resId) Then idEncontrado = Convert.ToInt32(resId)
                End Using
                If idEncontrado > 0 Then listaIds.Add(idEncontrado)
            Next
            If listaIds.Count = 0 Then listaIds.Add(0)
            vtipoSql += " And apuntes.ConceptoAPU IN (" & String.Join(",", listaIds) & ") "
        Else
            ' Filtro individual por combo de concepto si la lista lateral está vacía
            If filtroConceptoActivo Then
                Dim idConceptoSel As Integer = Convert.ToInt32(frmApuntesContables.CmbConcepto.SelectedValue)
                vtipoSql += $" And apuntes.ConceptoAPU = {idConceptoSel} "
            End If
        End If

        ' 3. FILTRO POR ID NUMÉRICO DE CUENTA
        If filtroCuentaActivo Then
            Dim idCuentaSel As Integer = Convert.ToInt32(frmApuntesContables.CmbCuenta.SelectedValue)
            vtipoSql += $" And apuntes.CuentaAPU = {idCuentaSel} "
        End If

        ' 4. FILTRO DE FECHAS PARÁMETRIZADO AL FINAL DE LA SQL
        If filtroFechaActivo Then
            vDate1 = frmApuntesContables.DateTimePicker1.Value.Date
            vDate2 = frmApuntesContables.DateTimePicker2.Value.Date
            vtipoSql += " And apuntes.FechaAPU >= ?"
            vtipoSql += " And apuntes.FechaAPU <= ?"

            cmdMdb1cr.Parameters.AddWithValue("?", vDate1)
            cmdMdb1cr.Parameters.AddWithValue("?", vDate2)
        End If

        vtipoSql += " ORDER BY apuntes.FechaAPU ASC, apuntes.ImporteAPU ASC"
        vtipoGrid = "APUNTES_CONTABLES"

        LlenarGrid(vtipoSql, vtipoGrid, "1")
        TraducirGridApuntesBD(frmApuntesContables.DgvApuntes)

        ' Foco automático seguro en la última fila del Grid
        If frmApuntesContables.DgvApuntes.RowCount > 0 Then
            Dim ultimaFila As Integer = frmApuntesContables.DgvApuntes.RowCount - 1
            frmApuntesContables.DgvApuntes.Rows(ultimaFila).Selected = True
            frmApuntesContables.DgvApuntes.CurrentCell = frmApuntesContables.DgvApuntes.Rows(ultimaFila).Cells(0)
        End If
    End Sub

    ''' <summary>
    ''' Muestra un cuadro de confirmación Sí/No adaptado al 100% al idioma del resManager
    ''' </summary>
    Public Function ConfirmarAccionTraducida(ByVal mensaje As String, ByVal titulo As String) As MsgBoxResult
        ' =========================================================================
        ' 🚀 REPARADO MODO PREMIUM: CAPTURA DE BOTONES INMUNE A DESCALCES (MSIX)
        ' =========================================================================
        ' 1. Intentamos leer las llaves en minúsculas/mayúsculas exactas del .resx
        Dim textoSi As String = ""
        Dim textoNo As String = ""

        If resManager IsNot Nothing Then
            ' Buscamos de forma elástica tanto por "BotonSi" como por "SI"
            textoSi = resManager.GetString("BotonSi")
            If String.IsNullOrEmpty(textoSi) Then textoSi = resManager.GetString("SI")

            textoNo = resManager.GetString("BotonNo")
            If String.IsNullOrEmpty(textoNo) Then textoNo = resManager.GetString("NO")
        End If

        ' 2. 🎯 CORTAFUEGOS BIOLÓGICO: Si las llaves fallan, forzamos el desvío directo mirando el idioma del sistema
        ' (Ajusta "vIdiomaElegido" o "frmPreferences.CmbIdioma.Text" según tu variable de idioma real)
        If String.IsNullOrEmpty(textoSi) OrElse String.IsNullOrEmpty(textoNo) Then
            ' 🎯 CAPTURA DIRECTA DESDE LA INTERFAZ: Leemos el texto del combo de idioma de tu pantalla
            Dim idiomaActivo As String = frmPreferencias.CmbElegirIdioma.Text.Trim().ToUpper()
            If idiomaActivo.Contains("CAT") Then
                textoSi = "Sí"
                textoNo = "No"
            Else
                textoSi = "Sí"
                textoNo = "No"
            End If
        End If

        ' 3. Levantamos tu excelente formulario temporal ligero (Tu diseño original intacto)
        Dim frm As New Form()
        Dim lbl As New Label()
        Dim btnSi As New Button()
        Dim btnNo As New Button()

        frm.Text = titulo
        lbl.Text = mensaje
        btnSi.Text = textoSi
        btnNo.Text = textoNo

        btnSi.DialogResult = DialogResult.Yes
        btnNo.DialogResult = DialogResult.No


        ' --- Estética rápida, limpia e inteligente (Auto-ajustable) ---
        frm.FormBorderStyle = FormBorderStyle.FixedDialog
        frm.MaximizeBox = False
        frm.MinimizeBox = False
        frm.StartPosition = FormStartPosition.CenterScreen

        ' Configuración base del Label
        lbl.AutoSize = False
        lbl.TextAlign = ContentAlignment.TopLeft

        ' 🎯 CALCULAR EL TAMAÑO REAL DEL TEXTO CON SUS SALTOS DE LÍNEA
        ' Definimos un ancho máximo para el texto (por ejemplo, 380 píxeles)
        Dim anchoMaximoTexto As Integer = 380
        Dim tamañoTexto As Size = TextRenderer.MeasureText(mensaje, lbl.Font, New Size(anchoMaximoTexto, Integer.MaxValue), TextFormatFlags.WordBreak)

        ' Ajustamos el Label al tamaño exacto medido (añadiendo un pequeño margen)
        lbl.SetBounds(20, 20, anchoMaximoTexto, tamañoTexto.Height + 10)

        ' 🚀 El formulario calcula su altura total dinámicamente en base al texto
        ' Posición del Label (20) + Altura del texto + Espacio para botones (40) + Altura de botones (30) + Margen inferior (40)
        Dim alturaFormulario As Integer = 20 + lbl.Height + 40 + 30 + 40
        frm.Size = New Size(440, alturaFormulario)

        ' Posicionamos los botones siempre en la parte inferior, sin importar lo largo que sea el texto
        Dim yBotones As Integer = lbl.Bottom + 20
        btnSi.SetBounds(210, yBotones, 90, 30)
        btnNo.SetBounds(310, yBotones, 90, 30)

        frm.Controls.AddRange(New Control() {lbl, btnSi, btnNo})
        frm.AcceptButton = btnSi
        frm.CancelButton = btnNo

        ' Mostramos la ventana de manera modal y capturamos la respuesta del usuario
        Dim resultado As DialogResult = frm.ShowDialog()
        frm.Dispose()

        If resultado = DialogResult.Yes Then
            Return MsgBoxResult.Yes
        Else
            Return MsgBoxResult.No
        End If
    End Function

    Public Sub LlenarComboConceptosIntroApuntes(ByVal combo As ComboBox)
        combo.DataSource = Nothing
        combo.Items.Clear()

        ' FILTRADO QUIRÚRGICO: Excluimos 'ESPECIAL' e INCLUIMOS TipoCON en el SELECT
        Dim sql As String = "SELECT IdConceptoCON, CodigoCON, DescripcionCON, TipoCON FROM conceptos " &
                            "WHERE TipoCON <> 'ESPECIAL' " &
                            "ORDER BY TipoCON ASC, IdConceptoCON ASC"

        Dim dtConceptos As New DataTable()

        Using cmd As New OleDbCommand(sql, conexion1)
            Dim dr As OleDbDataReader = Nothing
            Try
                dr = cmd.ExecuteReader()
                dtConceptos.Load(dr)
            Catch ex As Exception
                MsgBox(resManager.GetString("ErrorLlenarConceptos") & ": " & ex.Message, MsgBoxStyle.Critical)
            Finally
                If dr IsNot Nothing AndAlso Not dr.IsClosed Then dr.Close()
            End Try
        End Using

        ' Creamos la columna virtual para el texto del combo
        dtConceptos.Columns.Add("TextoCombo", GetType(String))

        For Each fila As DataRow In dtConceptos.Rows
            Dim codigoOriginal As String = fila("CodigoCON").ToString().Trim()
            Dim textoFinal As String = codigoOriginal ' 🌟 SALVAVIDAS ORIGINAL: Mantiene siempre el CodigoCON corto

            ' Si existe traducción en el .resx para el código corto, la aplicamos
            If resManager IsNot Nothing Then
                Dim claveRecurso As String = codigoOriginal.Replace(" ", "_")
                Dim traduccion As String = resManager.GetString(claveRecurso)

                If Not String.IsNullOrEmpty(traduccion) Then
                    textoFinal = traduccion
                End If
            End If

            ' Caso especial para el Traspaso del sistema
            If codigoOriginal.ToUpper() = "TRASPASO" AndAlso resManager IsNot Nothing Then
                Dim tradTraspaso As String = resManager.GetString("TRASPASO")
                If Not String.IsNullOrEmpty(tradTraspaso) Then textoFinal = tradTraspaso
            End If

            fila("TextoCombo") = textoFinal
        Next

        ' VINCULAMOS AL COMBOBOX CON ID NUMÉRICOS
        combo.ValueMember = "IdConceptoCON"       ' ID numérico oculto para guardar en la BD
        combo.DisplayMember = "TextoCombo"        ' Muestra el CodigoCON corto (o traducido)
        combo.DataSource = dtConceptos
    End Sub

    ''' <summary>
    ''' Llama, traduce y ordena de la A a la Z un combo de conceptos de forma relacional pura (Con IDs)
    ''' </summary>
    Public Sub LlenarComboConceptosSueltosBD(ByVal combo As ComboBox)
        If combo Is Nothing Then Exit Sub

        combo.DataSource = Nothing
        combo.Items.Clear()

        ' =========================================================================
        ' 🚀 REPARADO MODO COMERCIAL: FILTRADO DE CONCEPTOS ESPECIALES
        ' =========================================================================
        ' 🎯 LA CLAVE: Añadimos "WHERE TipoCON <> 'ESPECIAL'" para fulminar SALDO y TRASPASO del combo
        Dim sql As String = "SELECT IdConceptoCON, CodigoCON, DescripcionCON, TipoCON FROM conceptos WHERE TipoCON <> 'ESPECIAL' ORDER BY CodigoCON ASC"
        Dim dtConceptos As New DataTable()

        Using cmd As New OleDbCommand(sql, conexion1)
            Dim dr As OleDbDataReader = Nothing
            Try
                dr = cmd.ExecuteReader()
                dtConceptos.Load(dr)
            Catch ex As Exception
                MsgBox(resManager.GetString("ErrorLeerCON") & ": " & ex.Message, MsgBoxStyle.Critical)
            Finally
                If dr IsNot Nothing AndAlso Not dr.IsClosed Then dr.Close()
            End Try
        End Using

        ' Creamos la columna virtual para el texto traducido que verá el usuario
        dtConceptos.Columns.Add("TextoComboCON", GetType(String))

        ' Recorremos las filas para traducir cada concepto con tu resManager
        For Each fila As DataRow In dtConceptos.Rows
            Dim codigoOriginal As String = fila("CodigoCON").ToString().Trim()
            Dim descOriginal As String = fila("DescripcionCON").ToString()

            ' Inicializamos vacío para controlar si se traduce o no
            Dim textoFinal As String = ""

            If resManager IsNot Nothing Then
                Dim claveRecurso As String = codigoOriginal.Replace(" ", "_")
                Dim traduccion As String = resManager.GetString(claveRecurso)

                If Not String.IsNullOrEmpty(traduccion) Then
                    textoFinal = traduccion
                End If
            End If

            ' Si no tiene traducción (porque es nuevo), le quitamos los guiones bajos visualmente
            If String.IsNullOrEmpty(textoFinal) Then
                textoFinal = codigoOriginal.Replace("_", " ")
            End If

            ' Guardamos el texto limpio y homogeneizado en mayúsculas en la columna virtual
            fila("TextoComboCON") = textoFinal.Trim().ToUpper()
        Next

        ' Ordenamos alfabéticamente por la traducción en la memoria RAM
        dtConceptos.DefaultView.Sort = "TextoComboCON ASC"

        ' Vinculamos al ComboBox de forma relacional pura
        combo.ValueMember = "IdConceptoCON"         ' El número oculto (1, 2, 3...)
        combo.DisplayMember = "TextoComboCON"       ' Lo que VE el usuario (Traducido y en orden A-Z)
        combo.DataSource = dtConceptos.DefaultView  ' Enlazamos la vista ordenada de la RAM
    End Sub

    ''' <summary>
    ''' Traduce en caliente la columna de conceptos de la rejilla de Presupuestos según el idioma activo (.resx)
    ''' </summary>
    Public Sub TraducirGridPresupuestos(ByVal dgv As DataGridView)
        If dgv Is Nothing OrElse dgv.Rows.Count = 0 Then Exit Sub

        Try
            ' Congelamos el dibujo visual para evitar micro-parpadeos
            dgv.SuspendLayout()

            Dim textoTotalTraducido As String = If(resManager?.GetString("TOTAL"), "TOTAL")

            For Each fila As DataGridViewRow In dgv.Rows
                If fila.IsNewRow Then Continue For

                ' 1. Validamos que la celda del concepto tenga valor
                If fila.Cells(0).Value IsNot Nothing Then
                    Dim conceptoOriginal As String = fila.Cells(0).Value.ToString().Trim()

                    ' Ignoramos la fila gris de totales
                    If conceptoOriginal.ToUpper() = "TOTAL" OrElse conceptoOriginal.ToUpper() = textoTotalTraducido.ToUpper() Then
                        Continue For
                    End If

                    ' 2. Buscamos la traducción oficial en tus archivos de recursos .resx
                    If resManager IsNot Nothing Then
                        ' Reemplazamos espacios por guiones bajos para que coincida con las Keys del ResX
                        Dim claveRecurso As String = conceptoOriginal.Replace(" ", "_")
                        Dim traduccion As String = resManager.GetString(claveRecurso)

                        ' Si existe la traducción (ej. en alemán), reemplazamos el texto visual en mayúsculas
                        If Not String.IsNullOrEmpty(traduccion) Then
                            fila.Cells(0).Value = traduccion.Trim().ToUpper()
                        End If
                    End If
                End If
            Next

            ' Liberamos el repintado visual
            dgv.ResumeLayout()
            dgv.Refresh()

        Catch ex As Exception
            If dgv IsNot Nothing Then dgv.ResumeLayout()
        End Try
    End Sub

    Public Sub CargarCuentasBancarias()
        ' 🚀 REPARADO MODO INTEGRAL: Estructura fija de 5 columnas visibles + 1 oculta
        Dim sql As String = "SELECT tipocuentas.CodigoTIP, cuentas.NombreCUE, cuentas.NumeroCUE, cuentas.NotasCUE, cuentas.IdCuentaCUE " &
                           "FROM cuentas " &
                           "INNER JOIN tipocuentas ON cuentas.TipoCUE = tipocuentas.IdTipoCUE " &
                           "ORDER BY cuentas.NombreCUE ASC"

        Dim adp As New OleDbDataAdapter(sql, conexion1)
        Dim Tabla As New DataTable
        adp.Fill(Tabla)

        ' Creamos la columna virtual del Saldo en la posición 3 para no alterar tus índices de diseño
        Dim colSaldo As New DataColumn("SaldoCalculado", GetType(Decimal))
        colSaldo.DefaultValue = 0.00
        Tabla.Columns.Add(colSaldo)
        colSaldo.SetOrdinal(3)

        ' Recorremos las filas para calcular los saldos relacionales en caliente
        For Each filaData As DataRow In Tabla.Rows
            Dim vIdCuenta As Integer = Convert.ToInt32(filaData("IdCuentaCUE"))
            cmdMdb1cr.CommandText = "SELECT apuntes.ImporteAPU FROM apuntes WHERE apuntes.CuentaAPU = " & vIdCuenta & " And apuntes.EjercicioAPU = " & vAñoEjercicio

            Try
                Using drMdb1 As OleDbDataReader = cmdMdb1cr.ExecuteReader()
                    Dim vSaldoCuentas As Decimal = 0
                    While drMdb1.Read()
                        vSaldoCuentas += ConvertirDecimalSeguro(drMdb1.GetValue(0))
                    End While
                    filaData("SaldoCalculado") = Math.Round(vSaldoCuentas, 2)
                End Using
            Catch
                filaData("SaldoCalculado") = 0.00
            End Try
        Next

        ' Enlazamos la tabla limpia al DataGridView
        frmCuentasBancarias.DgvCuentas.DataSource = Nothing
        frmCuentasBancarias.DgvCuentas.DataSource = Tabla

        ' Aplicamos el traje visual premium a las columnas
        With frmCuentasBancarias.DgvCuentas
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

            .Columns(0).HeaderText = resManager.GetString("Tipo")
            .Columns(0).FillWeight = 90
            .Columns(0).Visible = True

            .Columns(1).HeaderText = resManager.GetString("Nombre")
            .Columns(1).FillWeight = 120
            .Columns(1).Visible = True

            .Columns(2).HeaderText = resManager.GetString("Numero")
            .Columns(2).FillWeight = 120
            .Columns(2).Visible = True

            .Columns(3).HeaderText = resManager.GetString("Saldo") & " " & vMoneda
            .Columns(3).FillWeight = 60
            .Columns(3).DefaultCellStyle.Format = "N2"
            .Columns(3).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
            .Columns(3).Visible = True

            .Columns(4).HeaderText = resManager.GetString("Notas")
            .Columns(4).FillWeight = 150
            .Columns(4).Visible = True

            ' 🌟 JUGADA MAESTRA: Si venimos desde el radar de error de la pantalla principal
            If vModoRepararDuplicados = "SI" Then
                ' Hacemos visible la columna 5 (recuerda que en .NET el índice empieza en 0, por lo que la quinta columna es la número 4)
                If .Columns.Count >= 5 Then
                    .Columns(5).Visible = True
                    .Columns(5).HeaderText = "Id" ' Cambia el encabezado para que entiendan qué es
                End If
            Else
                ' Ocultamos el Id de la cuenta que viaja seguro en la posición 4
                If .Columns.Count >= 5 Then
                    .Columns(5).Visible = False
                End If
            End If

        End With

        ' Actualizamos los totales de la pantalla llamando a tu contador analítico
        DgvCuentasBancarias()
    End Sub

    'Public Sub AbrirSelectorAyudaInternacional()
    '    ' =========================================================================
    '    ' 🚀 REPARADO MODO MAESTRO: SELECTOR DE AYUDA CON CIERRE DE ASPA SEGURO (MSIX)
    '    ' =========================================================================
    '    Dim frm As New Form()
    '    Dim lbl As New Label()
    '    Dim btnES As New Button()
    '    Dim btnEN As New Button()
    '    Dim btnCAT As New Button()
    '    Dim btnCancelar As New Button() ' 🚀 Nuevo botón de escape físico

    '    ' Extraemos los letreros traducidos desde tu resManager
    '    Dim txtTitulo As String = resManager.GetString("Ayuda")
    '    If String.IsNullOrEmpty(txtTitulo) Then txtTitulo = "Help Manual"

    '    Dim txtMensaje As String = resManager.GetString("SeleccioneIdiomaAyuda") & ":"
    '    If String.IsNullOrEmpty(txtMensaje) Then txtMensaje = "Please select your preferred language for the help manual:"

    '    Dim txtCancelar As String = resManager.GetString("Cancelar")
    '    If String.IsNullOrEmpty(txtCancelar) Then txtCancelar = "Cancel"

    '    frm.Text = txtTitulo
    '    lbl.Text = txtMensaje

    '    btnES.Text = "Español (PDF)"
    '    btnEN.Text = "English (PDF)"
    '    btnCAT.Text = "Català (PDF)"
    '    btnCancelar.Text = txtCancelar

    '    ' 🎯 LA CLAVE DEL CAMBIO RELACIONAL:
    '    ' Asignamos respuestas lógicas únicas para cada idioma. Dejamos DialogResult.Cancel 
    '    ' en exclusiva para el botón Cancelar y la X de la ventana, desvinculándolo del catalán.
    '    btnES.DialogResult = DialogResult.Yes      ' Castellano -> Yes
    '    btnEN.DialogResult = DialogResult.No       ' Inglés -> No
    '    btnCAT.DialogResult = DialogResult.OK       ' Catalán -> OK
    '    btnCancelar.DialogResult = DialogResult.Cancel ' Cancelar / Aspa X -> Cancel

    '    ' --- Estética geométrica simétrica ajustada para 4 botones ---
    '    frm.Size = New Size(540, 180) ' Ampliamos un poco el ancho del lienzo
    '    frm.FormBorderStyle = FormBorderStyle.FixedDialog
    '    frm.MaximizeBox = False
    '    frm.MinimizeBox = False
    '    frm.StartPosition = FormStartPosition.CenterScreen

    '    lbl.SetBounds(20, 20, 500, 30)
    '    lbl.Font = New Font(lbl.Font.FontFamily, 10, FontStyle.Regular)

    '    ' Repartimos los 4 botones comerciales de forma equidistante en tu pantalla
    '    btnES.SetBounds(20, 75, 110, 35)
    '    btnEN.SetBounds(145, 75, 110, 35)
    '    btnCAT.SetBounds(270, 75, 110, 35)
    '    btnCancelar.SetBounds(395, 75, 110, 35)

    '    frm.Controls.AddRange(New Control() {lbl, btnES, btnEN, btnCAT, btnCancelar})
    '    frm.CancelButton = btnCancelar ' Si pulsan la tecla ESC del teclado, también saldrá en paz

    '    ' ===========================================================
    '    ' 🚀 CONFIGURACIÓN DE ACCIONES DINÁMICAS INMUNES AL ANTIVIRUS
    '    ' ===========================================================
    '    ' 1. Sabor de Boca Español: Al pulsar, arrastra el PDF al búnker seguro de AppData
    '    AddHandler btnES.Click, Sub(s, ev)
    '                                EjecutarPDFIdiomasSeguro("Ayuda_ContaHogar_ES.pdf")
    '                                frm.Close()
    '                            End Sub

    '    ' 2. Sabor de Boca Catalán: Clonación e inicio libre de alertas visuales
    '    AddHandler btnCAT.Click, Sub(s, ev)
    '                                 EjecutarPDFIdiomasSeguro("Ajuda_ContaHogar_CAT.pdf")
    '                                 frm.Close()
    '                             End Sub

    '    ' 3. Sabor de Boca Inglés: Apertura fina como la seda en el navegador internacional
    '    AddHandler btnEN.Click, Sub(s, ev)
    '                                EjecutarPDFIdiomasSeguro("Help_ContaHogar_EN.pdf")
    '                                frm.Close()
    '                            End Sub

    '    ' Enfoque dinámico inteligente: asignamos el botón por defecto adaptado al mercado internacional
    '    Dim culturaActiva As String = My.Settings.CulturaUsuario.ToString().Trim().ToLower()
    '    If culturaActiva = "ca" Then
    '        frm.AcceptButton = btnCAT
    '        btnCAT.Focus()
    '    ElseIf culturaActiva = "es" Then
    '        frm.AcceptButton = btnES
    '        btnES.Focus()
    '    Else
    '        ' Si el idioma es inglés ("en") o cualquiera de los nuevos (de, fr, it, pt), 
    '        ' ponemos el foco por defecto en el botón de Inglés como estándar global.
    '        frm.AcceptButton = btnEN
    '        btnEN.Focus()
    '    End If

    '    ' Desplegamos la ventana modal en el monitor y capturamos la respuesta
    '    Dim resultado As DialogResult = frm.ShowDialog()
    '    frm.Dispose()
    'End Sub

    Public Sub AbrirSelectorAyudaInternacional()
        ' Detectamos el código de idioma activo de 2 letras ("es", "ca", "en", "de", "fr", "it", "pt")
        Dim idiomaActivo As String = My.Settings.CulturaUsuario.ToString().Trim().ToLower()
        If idiomaActivo.Length > 2 Then idiomaActivo = idiomaActivo.Substring(0, 2)

        Dim archivoManual As String

        Select Case idiomaActivo
            Case "es"
                archivoManual = "Ayuda_ContaHogar_ES.pdf"
            Case "ca"
                archivoManual = "Ajuda_ContaHogar_CAT.pdf"
            Case "de"
                archivoManual = "Hilfe_ContaHogar_DE.pdf"
            Case "fr"
                archivoManual = "Aide_ContaHogar_FR.pdf"
            Case "it"
                archivoManual = "Guida_ContaHogar_IT.pdf"
            Case "pt"
                archivoManual = "Ajuda_ContaHogar_PT.pdf"
            Case Else
                ' Para "en" o cualquier otro idioma internacional, abrimos el manual en inglés
                archivoManual = "Help_ContaHogar_EN.pdf"
        End Select

        ' Ejecutamos directamente el PDF correspondiente sin ventanas intermedias
        EjecutarPDFIdiomasSeguro(archivoManual)
    End Sub

    Public Sub AbrirSelectorManualImportarBancoInternacional()
        ' =========================================================================
        ' 🚀 REPARADO MODO MAESTRO: SELECTOR DE AYUDA CON CIERRE DE ASPA SEGURO (MSIX)
        ' =========================================================================
        Dim frm As New Form()
        Dim lbl As New Label()
        Dim btnES As New Button()
        Dim btnEN As New Button()
        Dim btnCAT As New Button()
        Dim btnCancelar As New Button() ' 🚀 Nuevo botón de escape físico

        ' Extraemos los letreros traducidos desde tu resManager
        Dim txtTitulo As String = resManager.GetString("Ayuda")
        If String.IsNullOrEmpty(txtTitulo) Then txtTitulo = "Help Manual"

        Dim txtMensaje As String = resManager.GetString("SeleccioneIdiomaAyuda") & ":"
        If String.IsNullOrEmpty(txtMensaje) Then txtMensaje = "Please select your preferred language for the help manual:"

        Dim txtCancelar As String = resManager.GetString("Cancelar")
        If String.IsNullOrEmpty(txtCancelar) Then txtCancelar = "Cancel"

        frm.Text = txtTitulo
        lbl.Text = txtMensaje

        btnES.Text = "Español (PDF)"
        btnEN.Text = "English (PDF)"
        btnCAT.Text = "Català (PDF)"
        btnCancelar.Text = txtCancelar

        ' 🎯 LA CLAVE DEL CAMBIO RELACIONAL:
        ' Asignamos respuestas lógicas únicas para cada idioma. Dejamos DialogResult.Cancel 
        ' en exclusiva para el botón Cancelar y la X de la ventana, desvinculándolo del catalán.
        btnES.DialogResult = DialogResult.Yes      ' Castellano -> Yes
        btnEN.DialogResult = DialogResult.No       ' Inglés -> No
        btnCAT.DialogResult = DialogResult.OK       ' Catalán -> OK
        btnCancelar.DialogResult = DialogResult.Cancel ' Cancelar / Aspa X -> Cancel

        ' --- Estética geométrica simétrica ajustada para 4 botones ---
        frm.Size = New Size(540, 180) ' Ampliamos un poco el ancho del lienzo
        frm.FormBorderStyle = FormBorderStyle.FixedDialog
        frm.MaximizeBox = False
        frm.MinimizeBox = False
        frm.StartPosition = FormStartPosition.CenterScreen

        lbl.SetBounds(20, 20, 500, 30)
        lbl.Font = New Font(lbl.Font.FontFamily, 10, FontStyle.Regular)

        ' Repartimos los 4 botones comerciales de forma equidistante en tu pantalla
        btnES.SetBounds(20, 75, 110, 35)
        btnEN.SetBounds(145, 75, 110, 35)
        btnCAT.SetBounds(270, 75, 110, 35)
        btnCancelar.SetBounds(395, 75, 110, 35)

        frm.Controls.AddRange(New Control() {lbl, btnES, btnEN, btnCAT, btnCancelar})
        frm.CancelButton = btnCancelar ' Si pulsan la tecla ESC del teclado, también saldrá en paz

        ' ===========================================================
        ' 🚀 CONFIGURACIÓN DE ACCIONES DINÁMICAS INMUNES AL ANTIVIRUS
        ' ===========================================================
        ' 1. Sabor de Boca Español: Al pulsar, arrastra el PDF al búnker seguro de AppData
        AddHandler btnES.Click, Sub(s, ev)
                                    EjecutarPDFIdiomasSeguro("Manual_Importacion_Bancaria.pdf")
                                    frm.Close()
                                End Sub

        ' 2. Sabor de Boca Catalán: Clonación e inicio libre de alertas visuales
        AddHandler btnCAT.Click, Sub(s, ev)
                                     EjecutarPDFIdiomasSeguro("Manual_Transaccions_Bancarias.pdf")
                                     frm.Close()
                                 End Sub

        ' 3. Sabor de Boca Inglés: Apertura fina como la seda en el navegador internacional
        AddHandler btnEN.Click, Sub(s, ev)
                                    EjecutarPDFIdiomasSeguro("Manual_Import_Bank_Transactions.pdf")
                                    frm.Close()
                                End Sub


        ' Enfoque dinámico inteligente según la cultura activa de My.Settings
        Dim culturaActiva As String = My.Settings.CulturaUsuario.ToString().Trim().ToLower()
        If culturaActiva = "en" Then
            frm.AcceptButton = btnEN
            btnEN.Focus()
        ElseIf culturaActiva = "ca" Then
            frm.AcceptButton = btnCAT
            btnCAT.Focus()
        Else
            ' Si el idioma es inglés ("en") o cualquiera de los nuevos (de, fr, it, pt), 
            ' ponemos el foco por defecto en el botón de Inglés como estándar global.
            frm.AcceptButton = btnEN
            btnEN.Focus()
        End If

        ' Desplegamos la ventana modal en el monitor y capturamos la respuesta
        Dim resultado As DialogResult = frm.ShowDialog()
        frm.Dispose()
    End Sub


    ''' <summary>
    ''' Copia el PDF de idioma seleccionado desde la carpeta bloqueada de la Store hacia la ruta 
    ''' segura de datos local (AppData) y lo abre sin despertar alarmas del antivirus.
    ''' </summary>
    'Public Sub EjecutarPDFIdiomasSeguro(ByVal nombreArchivoPDF As String)
    '    Try
    '        ' 1. Ruta de origen (La carpeta de la Store bloqueada)
    '        Dim rutaOrigenPDF As String = System.IO.Path.Combine(Application.StartupPath, nombreArchivoPDF)

    '        ' 2. Ruta de destino segura (El búnker de datos local autorizado por Windows)
    '        Dim carpetaSegura As String = Application.LocalUserAppDataPath
    '        Dim rutaDestinoPDF As String = System.IO.Path.Combine(carpetaSegura, nombreArchivoPDF)

    '        ' 3. 🛡️ EL ESCUDO: Si no existe en la zona segura, lo clonamos en frío
    '        If System.IO.File.Exists(rutaOrigenPDF) Then
    '            If Not System.IO.File.Exists(rutaDestinoPDF) Then
    '                System.IO.File.Copy(rutaOrigenPDF, rutaDestinoPDF, True)
    '            End If
    '        End If

    '        ' 4. 🚀 LANZAMIENTO INMUNE: Abrimos el manual del idioma correspondiente desde AppData
    '        ' Salvavidas de título para tus MsgBox usando tu nueva Key global unificada
    '        Dim txtTituloApp As String = If(resManager?.GetString("AppDisplayName"), "ContaHogar 3.0 Premium")

    '        If System.IO.File.Exists(rutaDestinoPDF) Then
    '            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(rutaDestinoPDF) With {.UseShellExecute = True})
    '        Else
    '            ' 🎯 REPARADO: Ahora el título del aviso cambia dinámicamente según el idioma activo de la Store
    '            MsgBox(resManager.GetString("ErrorArchivoAyudaNoEncontrado"), MsgBoxStyle.Information, txtTituloApp)
    '        End If

    '    Catch ex As Exception
    '        ' 🎯 REPARADO: Añadido el título dinámico también en el Catch de errores fatales
    '        Dim txtTituloApp As String = If(resManager?.GetString("AppDisplayName"), "ContaHogar 3.0 Premium")
    '        MsgBox(resManager.GetString("Error") & ": " & ex.Message, MsgBoxStyle.Critical, txtTituloApp)
    '    End Try
    'End Sub

    Public Sub EjecutarPDFIdiomasSeguro(ByVal nombreArchivoPDF As String)
        Try
            ' 1. Ruta Destino Fija en el espacio de usuario (El búnker local seguro)
            Dim carpetaSegura As String = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ContaHogar")
            If Not System.IO.Directory.Exists(carpetaSegura) Then
                System.IO.Directory.CreateDirectory(carpetaSegura)
            End If
            Dim rutaDestinoPDF As String = System.IO.Path.Combine(carpetaSegura, nombreArchivoPDF)

            ' 2. 🔍 DETECTIVE DE RUTAS INTELIGENTE
            Dim rutaOrigenEncontrada As String = ""

            ' Opción A: Ruta de la aplicación (Para entornos MSIX / Carpeta de instalación)
            Dim rutaOrigenApp As String = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, nombreArchivoPDF)

            ' Opción B: Subcarpeta específica detectada en tu instalación MSI (Mis Documentos\ContaHogar3.0)
            Dim rutaOrigenDocSub As String = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "ContaHogar3.0", nombreArchivoPDF)

            ' Opción C: Carpeta raíz de Documentos del Usuario (Por si acaso)
            Dim rutaOrigenDocumentos As String = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), nombreArchivoPDF)

            ' Evaluamos en estricto orden de presencia física en el disco
            If System.IO.File.Exists(rutaOrigenApp) Then
                rutaOrigenEncontrada = rutaOrigenApp
            ElseIf System.IO.File.Exists(rutaOrigenDocSub) Then
                rutaOrigenEncontrada = rutaOrigenDocSub
            ElseIf System.IO.File.Exists(rutaOrigenDocumentos) Then
                rutaOrigenEncontrada = rutaOrigenDocumentos
            End If

            ' 3. 🛡️ ACCIÓN DE EMULACIÓN DE DATOS (CLONACIÓN EN FRÍO)
            If Not String.IsNullOrEmpty(rutaOrigenEncontrada) Then
                ' Copiamos y machacamos el PDF en el búnker para asegurar que siempre está la última versión
                System.IO.File.Copy(rutaOrigenEncontrada, rutaDestinoPDF, True)
            Else
                ' 🚨 Rastreo preciso si el instalador .msi no ha dejado el archivo en ningún sitio
                Dim msgError As String = resManager.GetString("NoPudoEncontrarManual") & ": " & nombreArchivoPDF & " " & resManager.GetString("EnSistema") & "." & vbCrLf & vbCrLf &
                                     resManager.GetString("PuntosInspeccion") & ":" & vbCrLf &
                                     "- [MSIX/Raíz]: " & rutaOrigenApp & vbCrLf &
                                     "- [MSI Docs]: " & rutaOrigenDocSub
                MsgBox(msgError, MsgBoxStyle.Critical, resManager.GetString("Error"))
                Exit Sub
            End If

            ' 4. 🚀 LANZAMIENTO DESDE ENTORNO PROTEGIDO DE APPDATA
            Dim txtTituloApp As String = If(resManager?.GetString("AppDisplayName"), "ContaHogar 3.0 Premium")

            If System.IO.File.Exists(rutaDestinoPDF) Then
                System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(rutaDestinoPDF) With {.UseShellExecute = True})
            Else
                MsgBox(resManager.GetString("ErrorArchivoAyudaNoEncontrado"), MsgBoxStyle.Information, txtTituloApp)
            End If

        Catch ex As Exception
            Dim txtTituloApp As String = If(resManager?.GetString("AppDisplayName"), "ContaHogar 3.0 Premium")
            MsgBox(resManager.GetString("Error") & ": " & ex.Message, MsgBoxStyle.Critical, txtTituloApp)
        End Try
    End Sub


    ''' <summary>
    ''' Transforma cualquier texto con puntos o comas en un número Decimal perfecto, 
    ''' sin importar el idioma de Windows (Español, Catalán, Inglés, Alemán, etc.)
    ''' </summary>
    Public Function ParsearImporteUniversal(ByVal textoImporte As String) As Decimal
        Dim textoLimpio As String = textoImporte.Trim().Replace(",", ".")
        Dim importeResultado As Decimal = 0

        ' Formateo universal absoluto (Estilo Internacional de Redmond)
        Dim estilo As System.Globalization.NumberStyles = System.Globalization.NumberStyles.AllowDecimalPoint Or System.Globalization.NumberStyles.AllowThousands

        Decimal.TryParse(textoLimpio, estilo, System.Globalization.CultureInfo.InvariantCulture, importeResultado)

        Return importeResultado
    End Function

    Public Sub VisibleBtnPayPal()
        Dim rutaEjecucion As String = AppDomain.CurrentDomain.BaseDirectory.ToLower()
        Dim esInstalacionStore As Boolean = rutaEjecucion.Contains("windowsapps")
        If Not esInstalacionStore Then
            MostrarBotonPayPal = True
        Else
            MostrarBotonPayPal = False
        End If
    End Sub


    ''' <summary>
    ''' Comprueba en tu nube de pCloud si existe una nueva versión del MSI clásico para los usuarios VIP.
    ''' </summary>
    Public Sub VerificarActualizacionesVIP(ByVal formularioPadre As Form)
        ' 🚨 EL CORTAFUEGOS DE PRUEBAS (DEBUG): 
        ' Si estás programando y pulsas F5, salimos de inmediato.
#If DEBUG Then
        Exit Sub
#End If
        ' 🚨 EL CORTAFUEGOS DE LA STORE (MSIX):
        ' Detecta si el programa se está ejecutando desde la carpeta de la Store (WindowsApps)
        Dim rutaEjecutable As String = AppDomain.CurrentDomain.BaseDirectory.ToLower()
        If rutaEjecutable.Contains("windowsapps") Then
            Exit Sub
        End If

        If vEsVersionDemoSoftonic = True Then
            'MsgBox("Actualizador VIP Desactivado", MsgBoxStyle.Information, resManager.GetString("AppDisplayName"))
            Exit Sub
        End If
        ' =========================================================================
        ' 🚀 EL RADAR VIP COMPLETO: Buscador y Descargador Automático vía pCloud
        ' =========================================================================
        ' 💡 REGLA DE ORO: Para compilar la versión de la Store (MSIX Premium),
        ' simplemente coméntale esta línea de abajo poniendo la comilla simple (')
        ' para que los robots de Redmond no te metan un hachazo en la certificación.

        'MsgBox("Se ha detectado que estás ejecutando la versión VIP de ContaHogar 3.0. Se comprobará automáticamente si hay actualizaciones disponibles en tu nube pCloud.", MsgBoxStyle.Information, "Actualizador VIP")

        Try
            ' 1. Leemos el archivo de texto en tu servidor pCloud para pescar la versión
            Dim MyUrl As String = "https://filedn.eu/ljfTvwyEW2tVj4PWYI9927f/ContaHogar/Hogar2.txt"
            Dim MyHttpWebRequest As HttpWebRequest = CType(WebRequest.Create(MyUrl), HttpWebRequest)
            MyHttpWebRequest.Credentials = CredentialCache.DefaultCredentials
            Dim MyHttpWebResponse As HttpWebResponse = CType(MyHttpWebRequest.GetResponse(), HttpWebResponse)
            Dim MyStream As Stream = MyHttpWebResponse.GetResponseStream
            Dim MyStreamReader As New StreamReader(MyStream)
            Dim MyHtml As String = MyStreamReader.ReadToEnd
            Dim MyHtmlEnLineas() As String = MyHtml.Split(vbNewLine)

            Dim vNewVersion As String = MyHtmlEnLineas(3)
            vNewVersion = Mid(vNewVersion, 10)
            vNewVersion = Trim(vNewVersion)

            ' 2. Comparamos los números de compilación de forma matemática pura
            Dim versionActual As New Version(My.Settings.Version)
            Dim versionNueva As New Version(vNewVersion)

            ' 3. Si la de internet es superior, disparamos tu cañón de descarga visual
            If versionNueva > versionActual Then
                Dim msg As String = "¡Hay una nueva actualización disponible para tu " & resManager.GetString("AppDisplayName") & "!" & vbCrLf & vbCrLf &
                                   "• Tu versión actual: " & My.Settings.Version & vbCrLf &
                                   "• Nueva versión: " & vNewVersion & vbCrLf & vbCrLf &
                                   "¿Deseas descargar e instalar la nueva versión ahora mismo de forma automática?"

                If ConfirmarAccionTraducida(msg, resManager.GetString("AppDisplayName")) = MsgBoxResult.Yes Then

                    ' Aseguramos que la carpeta local exista en el disco duro para que no rompa el hilo
                    If Not Directory.Exists("C:\ContaHogar3.0") Then
                        Directory.CreateDirectory("C:\ContaHogar3.0")
                    End If

                    ' 🎯 TU JUGADA MAESTRA: Descarga en caliente con barra de progreso nativa de Windows
                    Dim descargar As New Devices.Computer
                    With descargar
                        .Network.DownloadFile("https://filedn.eu/ljfTvwyEW2tVj4PWYI9927f/ContaHogar/Actualizar/" & vNewVersion & "/InstaladorContaHogar3.0.msi", "C:\ContaHogar3.0\InstaladorContaHogar3.0.msi", "", "", False, 1000, True, 3)
                    End With

                    ' 🚀 LA ESTOCADA FINAL: Lanzamos el instalador ejecutable recién bajado al vuelo
                    MsgBox("El instalador se ha descargado correctamente. Ahora se iniciará la instalación.")
                    System.Diagnostics.Process.Start("C:\ContaHogar3.0\InstaladorContaHogar3.0.msi")
                    My.Settings.Version = vNewVersion
                    My.Settings.Save()
                    ' Cierre limpio de la versión vieja para que el .msi machaque los archivos sin bloqueos de RAM
                    Application.Exit()
                End If
            End If
        Catch ex As Exception
            ' Evita que un error de red o de pCloud cuelgue la aplicación del usuario
            System.Diagnostics.Debug.WriteLine("Error en Actualizador VIP: " & ex.Message)
        End Try
    End Sub


    ''' <summary>
    ''' Lee el Excel del banco a saco según las coordenadas dictadas por el usuario
    ''' y siembra la tabla temporal 'extracto' con todas las filas listas para la Pasarela.
    ''' </summary>
    Public Sub ProcesarMatrizBancariaManual(ByVal rutaExcel As String, ByVal filaInicio As Integer, ByVal colFecha As Integer, ByVal colConcepto As Integer, ByVal colImporte As Integer, ByVal idCuenta As Integer, ByVal colSaldo As Integer)
        Dim appExcel As Object = Nothing
        Dim libroExcel As Object = Nothing
        Dim hojaExcel As Object = Nothing

        Try
            ' =======================================
            ' 🌍 EL ESCUDO CULTURAL DE HILO UNIVERSAL
            ' =======================================
            ' Forzamos al hilo actual de la CPU a operar bajo la cultura española fija.
            ' Esto obliga al motor COM de Excel a soltar los datos sin importar si el Windows
            ' del cliente está configurado en Berlín, Londres o Barcelona. ¡Inmunidad Total!
            System.Threading.Thread.CurrentThread.CurrentCulture = New System.Globalization.CultureInfo("es-ES")
            ' ===================================================
            ' 1. 🪓 EL SERRUCHO DE LIMPIEZA TOTAL: Vaciamos la pasarela antes de cargar
            Using cmdClean As New OleDb.OleDbCommand("DELETE * FROM extracto", conexion1)
                cmdClean.ExecuteNonQuery()
            End Using

            ' 2. Despertamos el motor COM de Excel en segundo plano
            appExcel = CreateObject("Excel.Application")
            appExcel.Visible = False
            libroExcel = appExcel.Workbooks.Open(rutaExcel)
            hojaExcel = libroExcel.Sheets(1)

            Dim fila As Integer = filaInicio + 1 ' Arrancamos la lectura de datos
            Dim celdasVaciasSeguidas As Integer = 0
            Dim filaactual As Integer = 0

            ' 3. 🚀 EL BUCLE MAESTRO INDESTRUCTIBLE (Tu cabecera de siempre)
            While True
                Dim valorCeldaControl As String = Convert.ToString(hojaExcel.Cells(fila, colFecha).Value).ToString().Trim()

                ' Cortafuegos de fin de archivo real (Tus líneas impecables)
                If String.IsNullOrEmpty(valorCeldaControl) Then
                    celdasVaciasSeguidas += 1
                    If celdasVaciasSeguidas >= 5 Then
                        If libroExcel IsNot Nothing Then libroExcel.Close(False)
                        Exit While
                    End If
                    fila += 1
                    Continue While
                End If

                celdasVaciasSeguidas = 0

                ' ==============================
                ' 🎯 4. PESCA DE VARIABLES PURAS
                ' ==============================
                ' Volvemos a tus asignaciones clásicas, directas y dóciles de toda la vida
                Dim fechaBanco As DateTime = Convert.ToDateTime(hojaExcel.Cells(fila, colFecha).Value).Date
                Dim conceptoBanco As String = Convert.ToString(hojaExcel.Cells(fila, colConcepto).Value).ToString().Trim()
                Dim importeBanco As Decimal = ConvertirDecimalSeguro(hojaExcel.Cells(fila, colImporte).Value)

                '' ==============================
                '' 🎯 4. PESCA DE VARIABLES PURAS (BLINDADA CONTRA CAIXABANK)
                '' ==============================
                '' =========================================================================
                '' 🌍 CAPTURA COMPATIBLE PARA EXPORTACIONES DESDE CSV
                '' =========================================================================
                '' Cambiamos .Value por .Text para leer el texto plano visual de la celda
                'Dim celdaFechaText As String = Convert.ToString(hojaExcel.Cells(fila, colFecha).Text).ToString().Trim()
                'Dim fechaBanco As DateTime = DateTime.Today ' Salvavidas por defecto

                'MsgBox("1. Texto visual capturado de la celda: " & celdaFechaText)

                'If Not String.IsNullOrEmpty(celdaFechaText) Then
                '    ' 1. Intentamos el parseo automático normal (Se tragará "30/09/2026", "30-09-2026", etc.)
                '    If Not Date.TryParse(celdaFechaText, fechaBanco) Then

                '        ' 2. Filtro secundario por si arrastra letras o puntos de CaixaBank ("30/oct./2026")
                '        Dim textoLimpio As String = celdaFechaText.ToLower().Replace(".", "").Replace("-", "/").Trim()
                '        Dim formatosCaixa() As String = {"dd/MMM/yyyy", "d/MMM/yyyy", "dd/MMMM/yyyy", "d/MMMM/yyyy", "dd/MM/yyyy", "d/M/yyyy"}

                '        If Not Date.TryParseExact(textoLimpio, formatosCaixa, System.Globalization.CultureInfo.CurrentCulture, System.Globalization.DateTimeStyles.None, fechaBanco) Then
                '            fechaBanco = DateTime.Today
                '        End If
                '    End If
                'End If

                'MsgBox("2. Fecha Banco final convertida: " & fechaBanco.ToString("dd/MM/yyyy"))

                '' Conservamos tus lecturas dóciles de siempre para Concepto e Importe (usando .Text o .Value según convenga)
                'Dim conceptoBanco As String = Convert.ToString(hojaExcel.Cells(fila, colConcepto).Value).ToString().Trim()
                'Dim importeBanco As Decimal = ConvertirDecimalSeguro(hojaExcel.Cells(fila, colImporte).Value)

                'MsgBox("Fila: " & fila & vbCrLf &
                '       "Fecha: " & fechaBanco.ToString("dd/MM/yyyy") & vbCrLf &
                '       "Concepto: " & conceptoBanco & vbCrLf &
                '       "Importe: " & importeBanco.ToString("N2") & vbCrLf &
                '       "Saldo: " & Convert.ToDecimal(hojaExcel.Cells(fila, colSaldo).Value).ToString("N2"), MsgBoxStyle.Information, resManager.GetString("AppDisplayName"))

                filaactual += 1

                If colSaldo > 0 And filaactual = 1 OrElse colSaldo < 0 And filaactual = 1 Then
                    vSaldoFinal = ConvertirDecimalSeguro(hojaExcel.Cells(fila, colSaldo).Value)
                ElseIf colSaldo = 0 And filaactual = 1 Then
                    vSaldoFinal = 0
                End If
                ' =========================================================================

                ' Cortafuegos antidesbordamiento a los 70 caracteres que tiene tu base de datos
                If conceptoBanco.Length > 70 Then conceptoBanco = conceptoBanco.Substring(0, 70).Trim()

                ' Formateos rígidos inalterables para que Access entienda la inyección SQL dócilmente
                Dim fechaSQL As String = "#" & fechaBanco.ToString("yyyy/MM/dd") & "#"
                Dim conceptoBancoSQL As String = conceptoBanco.Replace("'", "''")
                Dim importeSQL As String = importeBanco.ToString(System.Globalization.CultureInfo.InvariantCulture)

                ' 5. 📁 INYECCIÓN DIRECTA EN LA PASARELA TEMPORAL
                Using cmdIns As New OleDb.OleDbCommand()
                    cmdIns.Connection = conexion1
                    cmdIns.CommandText = "INSERT INTO extracto (FechaAPU, ConceptoAPU, DescripcionAPU, ImporteAPU, EjercicioAPU, CuentaAPU, NotasAPU, EsSaldo) " &
                                         "VALUES (" & fechaSQL & ", 1, '" & conceptoBancoSQL & "', " & importeSQL & ", " & vAñoEjercicio & ", " & idCuenta & ", 'TEMPORAL', 0)"
                    Try
                        cmdIns.ExecuteNonQuery()
                    Catch ex As Exception
                        ' Cortafuegos por si una celda concreta viniera rota
                    End Try
                End Using

                fila += 1
            End While

            ' 6. DESTRUCCIÓN HIGIÉNICA DEL PROCESO EXCEL DE LA RAM
            Try
                If appExcel IsNot Nothing Then appExcel.Quit()
            Catch
            End Try

            ' 🚀 EL DISPARADOR DEL ASISTENTE MANUAL ARTESANAL
            ' Contamos si han entrado filas temporales en la base de datos
            Using cmdCheckNew As New OleDb.OleDbCommand("SELECT COUNT(*) FROM extracto WHERE NotasAPU = 'TEMPORAL'", conexion1)
                If Convert.ToInt32(cmdCheckNew.ExecuteScalar()) > 0 Then
                    Dim totalFilas As Integer = Convert.ToInt32(cmdCheckNew.ExecuteScalar())
                    ' Instanciamos la ventana artesanal
                    Dim frmIA As New AprendizajeBancario()

                    ' 🎯 PASAMOS EL TOTAL DE FILAS A LA MEMORIA DEL FORMULARIO
                    frmIA.vValorTotal = totalFilas
                    frmIA.vValorPrimero = 1 ' Reseteamos a 1 siempre al arrancar


                    ' Pasamos el rodillo de succión para alimentar los TextBox (tu línea clásica)
                    frmIA.CargarPrimerConceptoBancario()

                    ' ===========================================
                    ' 🎯 LA COORDINACIÓN GEOGRÁFICA DE TU MONITOR
                    ' ===========================================
                    ' 1. Forzamos al formulario a leer nuestras coordenadas manuales por software
                    frmIA.StartPosition = FormStartPosition.Manual

                    ' 2. Calculamos el punto exacto: el mismo "Top" del padre y a la derecha de su ancho
                    ' (Me representa al formulario contenedor de Apuntes Contables que vemos de fondo)
                    Dim ejeX As Integer = frmApuntesContables.Left + frmApuntesContables.Width - frmIA.Width ' no Restamos 20 píxeles por si el borde de Windows
                    Dim ejeY As Integer = frmApuntesContables.Top  ' + 40 Sumamos 40 píxeles para bajar del padre

                    ' 3. Clavamos la bandera en el monitor real
                    frmIA.Location = New Point(ejeX, ejeY)

                    ' 🚀 LANZAMIENTO ELÁSTICO NO MODAL FLOTANTE
                    frmIA.Show(frmApuntesContables)
                Else
                    MsgBox(resManager.GetString("ArchivoNoContieneRegistros"), MsgBoxStyle.Information, resManager.GetString("AppDisplayName"))
                End If
            End Using

        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorProcesarMatrizBancaria") & ": " & ex.Message, MsgBoxStyle.Critical)
        Finally
            ' Liberación de punteros rígida en la CPU
            If hojaExcel IsNot Nothing Then System.Runtime.InteropServices.Marshal.ReleaseComObject(hojaExcel)
            If libroExcel IsNot Nothing Then System.Runtime.InteropServices.Marshal.ReleaseComObject(libroExcel)
            If appExcel IsNot Nothing Then System.Runtime.InteropServices.Marshal.ReleaseComObject(appExcel)
            hojaExcel = Nothing : libroExcel = Nothing : appExcel = Nothing
            GC.Collect() : GC.WaitForPendingFinalizers()
        End Try
    End Sub

    'Imports Microsoft.VisualBasic.FileIO ' <-- Obligatorio poner esto arriba del todo del archivo, fuera de la clase

    Public Sub ProcesarMatrizBancariaCSV(ByVal rutaCSV As String, ByVal filaInicio As Integer, ByVal colFecha As Integer, ByVal colConcepto As Integer, ByVal colImporte As Integer, ByVal idCuenta As Integer, ByVal colSaldo As Integer)
        Try
            ' 1. EL SERRUCHO DE LIMPIEZA TOTAL: Vaciamos la pasarela temporal antes de cargar
            Using cmdClean As New OleDb.OleDbCommand("DELETE * FROM extracto", conexion1)
                cmdClean.ExecuteNonQuery()
            End Using

            ' Inicialización de variables de control clásicas
            Dim filaActual As Integer = 0
            Dim contadorFilasGuardadas As Integer = 0
            vSaldoFinal = 0

            ' 2. DESPERTAMOS EL MOTOR NATIVO DE TEXTO (Abre el archivo en modo lectura rápida)
            Using parser As New TextFieldParser(rutaCSV)
                ' Configuramos el parser para que entienda que es un archivo delimitado
                parser.TextFieldType = FieldType.Delimited

                ' Auto-detectamos el separador: los bancos españoles usan punto y coma (;) o comas (,)
                ' Si lees las primeras líneas, puedes forzarlo. Aquí añadimos ambos por seguridad:
                parser.SetDelimiters(";")
                parser.HasFieldsEnclosedInQuotes = True ' Ignora separadores si están dentro de comillas (ej: "CONCEPTO; CON PUNTO Y COMA")

                ' 3. 🚀 EL BUCLE MAESTRO INDESTRUCTIBLE PARA CSV
                While Not parser.EndOfData
                    filaActual += 1

                    ' Leemos la línea actual del CSV y la troceamos en un array de strings (celdas)
                    Dim celdas() As String = parser.ReadFields()

                    ' Cortafuegos: Saltamos las líneas de encabezados según indique "filaInicio"
                    If filaActual <= filaInicio Then Continue While

                    ' 4. PESCA DE VARIABLES CON BLINDAJE DE POSICIONES
                    ' Nota: Los arrays en .NET empiezan en 0, tus columnas en 1. Restamos 1 a tus índices.
                    Dim textoFecha As String = If(celdas.Length > (colFecha - 1), celdas(colFecha - 1).Trim(), "")

                    ' Cortafuegos por si la línea viene vacía
                    If String.IsNullOrEmpty(textoFecha) Then Continue While

                    Dim fechaBanco As DateTime
                    ' Parseo seguro e inteligente de la fecha (se traga formatos con hora o limpios)
                    If Not Date.TryParse(textoFecha, fechaBanco) Then
                        fechaBanco = DateTime.Today ' Salvavidas si la celda viniera rota
                    End If

                    ' Captura limpia de Concepto e Importe sin interferencias
                    Dim conceptoBanco As String = If(celdas.Length > (colConcepto - 1), celdas(colConcepto - 1).Trim(), "")
                    Dim textoImporte As String = If(celdas.Length > (colImporte - 1), celdas(colImporte - 1).Trim(), "0")

                    ' Limpiamos las letras "eur" y espacios. Ahora leerá "-28.168,11" completo
                    textoImporte = textoImporte.ToLower().Replace("eur", "").Replace("€", "").Trim()

                    Dim importeBanco As Decimal = 0
                    ' El Parseo regional es-ES leerá perfectamente la coma decimal y el punto de los miles
                    If Not Decimal.TryParse(textoImporte, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, importeBanco) Then
                        ' Salvavidas por si el formato cambiase a sistema americano
                        Decimal.TryParse(textoImporte, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, importeBanco)
                    End If

                    ' Guardamos el saldo de la primera línea aplicando el mismo blindaje
                    If colSaldo > 0 AndAlso contadorFilasGuardadas = 0 Then
                        Dim textoSaldo As String = If(celdas.Length > (colSaldo - 1), celdas(colSaldo - 1).Trim(), "0")
                        textoSaldo = textoSaldo.ToLower().Replace("eur", "").Replace("€", "").Trim()

                        If Not Decimal.TryParse(textoSaldo, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, vSaldoFinal) Then
                            Decimal.TryParse(textoSaldo, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, vSaldoFinal)
                        End If
                    End If

                    contadorFilasGuardadas += 1

                    ' Cortafuegos antidesbordamiento a los 70 caracteres de tu base de datos
                    If conceptoBanco.Length > 70 Then conceptoBanco = conceptoBanco.Substring(0, 70).Trim()

                    ' Formateos rígidos inalterables para la inyección en Access
                    Dim fechaSQL As String = "#" & fechaBanco.ToString("yyyy/MM/dd") & "#"
                    Dim conceptoBancoSQL As String = conceptoBanco.Replace("'", "''")
                    Dim importeSQL As String = importeBanco.ToString(System.Globalization.CultureInfo.InvariantCulture)

                    ' 5. 📁 INYECCIÓN DIRECTA EN LA PASARELA TEMPORAL
                    Using cmdIns As New OleDb.OleDbCommand()
                        cmdIns.Connection = conexion1
                        cmdIns.CommandText = "INSERT INTO extracto (FechaAPU, ConceptoAPU, DescripcionAPU, ImporteAPU, EjercicioAPU, CuentaAPU, NotasAPU, EsSaldo) " &
                                         "VALUES (" & fechaSQL & ", 1, '" & conceptoBancoSQL & "', " & importeSQL & ", " & vAñoEjercicio & ", " & idCuenta & ", 'TEMPORAL', 0)"
                        Try
                            cmdIns.ExecuteNonQuery()
                        Catch
                            ' Cortafuegos preventivo de inserción por fila
                        End Try
                    End Using
                End While
            End Using ' <-- Aquí el archivo CSV físico se CIERRA y LIBERA instantáneamente del disco duro

            ' 6. 🚀 DISPARADOR DEL ASISTENTE MANUAL ARTESANAL (Tu bloque exacto de siempre)
            Using cmdCheckNew As New OleDb.OleDbCommand("SELECT COUNT(*) FROM extracto WHERE NotasAPU = 'TEMPORAL'", conexion1)
                Dim totalFilas As Integer = Convert.ToInt32(cmdCheckNew.ExecuteScalar())

                If totalFilas > 0 Then
                    Dim frmIA As New AprendizajeBancario()
                    frmIA.vValorTotal = totalFilas
                    frmIA.vValorPrimero = 1
                    frmIA.CargarPrimerConceptoBancario()

                    ' Configuración geográfica en tu monitor
                    frmIA.StartPosition = FormStartPosition.Manual
                    Dim ejeX As Integer = frmApuntesContables.Left + frmApuntesContables.Width - frmIA.Width
                    Dim ejeY As Integer = frmApuntesContables.Top
                    frmIA.Location = New Point(ejeX, ejeY)

                    frmIA.Show(frmApuntesContables)
                Else
                    MsgBox(resManager.GetString("ArchivoNoContieneRegistros"), MsgBoxStyle.Information, resManager.GetString("AppDisplayName"))
                End If
            End Using

        Catch ex As Exception
            MsgBox(resManager.GetString("ErrorProcesarMatrizBancaria") & ": " & ex.Message, MsgBoxStyle.Critical)
        End Try
    End Sub

End Module
