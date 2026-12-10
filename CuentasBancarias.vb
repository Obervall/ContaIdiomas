Imports System.Collections.Generic
Imports System.Data
Imports System.Data.OleDb
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Windows.Forms
Imports ToolTip = System.Windows.Forms.ToolTip

Public Class CuentasBancarias

    Public vtipoSql, vtipoGrid, vTxtNombre, filaActual As String
    Public vRow, vRowSeguir, vCampo, vContador, vCantidadFilas, PrintLine, Contador, filaSelec As Integer
    Public TL(14) As ToolTip
    Public rmse As New System.ComponentModel.ComponentResourceManager(Me.GetType())

    Private Sub CuentasBancarias_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.KeyPreview = True

        TL(0) = New ToolTip
        TL(0).SetToolTip(Me.BtnFiltroTipoCuenta, resManager.GetString("ToolTipAplicarFiltro"))
        TL(1) = New ToolTip
        TL(1).SetToolTip(Me.BtnSinFiltroTipoCuenta, resManager.GetString("ToolTipQuitarFiltro"))
        TL(2) = New ToolTip
        TL(2).SetToolTip(Me.BtnAñadirRegistro, resManager.GetString("ToolTipAñadir"))
        TL(3) = New ToolTip
        TL(3).SetToolTip(Me.BtnEditarRegistro, resManager.GetString("ToolTipEditar"))
        TL(4) = New ToolTip
        TL(4).SetToolTip(Me.BtnEliminarRegistro, resManager.GetString("ToolTipEliminar"))
        TL(5) = New ToolTip
        TL(5).SetToolTip(Me.BtnBuscarRegistro, resManager.GetString("ToolTipBuscar"))
        TL(6) = New ToolTip
        TL(6).SetToolTip(Me.BtnSeguirBuscando, resManager.GetString("ToolTipSeguirBuscando"))
        TL(7) = New ToolTip
        TL(7).SetToolTip(Me.BtnImprimir, resManager.GetString("ToolTipImprimir"))
        TL(8) = New ToolTip
        TL(8).SetToolTip(Me.BtnSalir, resManager.GetString("ToolTipSalir"))
        TL(9) = New ToolTip
        TL(9).SetToolTip(Me.BtnEliminaSeleccion, resManager.GetString("ToolTipEliminaSeleccion"))
        TL(10) = New ToolTip
        TL(10).SetToolTip(Me.BtnPrimero, resManager.GetString("ToolTipPrimero"))
        TL(11) = New ToolTip
        TL(11).SetToolTip(Me.BtnAnterior, resManager.GetString("ToolTipAnterior"))
        TL(12) = New ToolTip
        TL(12).SetToolTip(Me.BtnSiguiente, resManager.GetString("ToolTipSiguiente"))
        TL(13) = New ToolTip
        TL(13).SetToolTip(Me.BtnUltimo, resManager.GetString("ToolTipUltimo"))
        TL(14) = New ToolTip
		TL(14).SetToolTip(Me.BtnF6, resManager.GetString("ToolTipF6"))

        TxtLabelAyuda()  'Pinta el label de ayuda F3 en la parte superior del dgvCuentas

        ' Añade una línea por cada GroupBox donde tengas estos botones:
        AddHandler Me.GroupBox3.MouseMove, AddressOf VerificarFiltrosDesactivados
        AddHandler Me.GroupBox4.MouseMove, AddressOf VerificarFiltrosDesactivados

        ' 1. Carga inicial de desplegables
        CargarComboTipoCuentaGlobal(Me.CmbTipoCuenta)
        CmbTipoCuenta.DropDownStyle = ComboBoxStyle.DropDownList
        CmbTipoCuenta.SelectedIndex = 0

        CargarCuentasBancarias()

        ' Llenar el Combo Campos
        '***********************
        frmBuscar.CmbCampos.Items.Clear()
        frmBuscar.CmbCampos.Items.Add(resManager.GetString("Todos_Los_Campos"))
        For i As Integer = 0 To DgvCuentas.Columns.Count - 2
            Dim col As DataGridViewColumn = DgvCuentas.Columns(i)
            ' Filtramos por nombre de columna para saltarnos las que no quieres ver
            If col.Name <> "NotasCUE1" AndAlso col.Name <> "Expr1003" Then
                frmBuscar.CmbCampos.Items.Add(col.HeaderText)
            End If
        Next

        ' 🌟 JUGADA MAESTRA: Si venimos desde el radar de error de la pantalla principal
        If vModoRepararDuplicados = "SI" Then
            ' Hacemos visible la columna 5 (recuerda que en .NET el índice empieza en 0, por lo que la quinta columna es la número 4)
            If DgvCuentas.Columns.Count >= 5 Then
                DgvCuentas.Columns(5).Visible = True
                DgvCuentas.Columns(5).HeaderText = "Id" ' Cambia el encabezado para que entiendan qué es
            End If
        Else
            ' Ocultamos el Id de la cuenta que viaja seguro en la posición 4
            If DgvCuentas.Columns.Count >= 5 Then
                DgvCuentas.Columns(5).Visible = False
            End If
        End If

        ' Lanzamos tu rutina de traducción de siempre sobre los textos (CodigoTIP)
        TraducirColumnasGridCuentas(DgvCuentas)
    End Sub

    Private Sub DgvCuentas_CellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs) Handles DgvCuentas.CellFormatting
        ' Verificamos que sea la columna del Saldo (índice 3) y que tenga un valor válido
        If e.ColumnIndex = 3 AndAlso e.Value IsNot Nothing AndAlso Not IsDBNull(e.Value) Then
            Try
                ' Convertimos el valor interno a Decimal de forma segura
                Dim valorNumerico As Decimal = ConvertirDecimalSeguro(e.Value)

                ' Formateamos el texto final que verá el usuario con sus puntos de miles y comas
                e.Value = valorNumerico.ToString("N2")

                ' 🌟 SOLUCIÓN AL ORDENAR: Pintamos la celda en tiempo real según su valor matemático
                If valorNumerico >= 0 Then
                    e.CellStyle.ForeColor = System.Drawing.Color.DarkBlue
                Else
                    e.CellStyle.ForeColor = System.Drawing.Color.IndianRed
                End If

                ' Le indicamos al Grid que la visualización ya está controlada
                e.FormattingApplied = True
            Catch
                ' Si falla la conversión por ser una fila vacía, no hacemos nada
            End Try
        End If
    End Sub


    Private Sub BtnFiltroTipoCuenta_Click(sender As Object, e As EventArgs) Handles BtnFiltroTipoCuenta.Click
        BtnFiltroTipoCuenta.Enabled = False
        BtnSinFiltroTipoCuenta.Enabled = True

        ' 1. Capturamos el texto exacto que el usuario ve en el Combo (Ej: "Current Account" o "Efectivo")
        Dim textoSeleccionado As String = CmbTipoCuenta.Text.Trim()

        Try
            ' 2. Accedemos a la tabla de datos que está enlazada al Grid
            Dim tabla As DataTable = TryCast(frmCuentasBancarias.DgvCuentas.DataSource, DataTable)

            If tabla IsNot Nothing Then
                ' 3. ¡EL TRUCO MAESTRO!: Le decimos a la tabla que se filtre por la primera columna
                ' Usamos el nombre real de la primera columna de tu DataTable (que es CodigoTIP)
                ' Usamos 'LIKE' para evitar problemas con espacios invisibles
                tabla.DefaultView.RowFilter = $"[CodigoTIP] LIKE '{textoSeleccionado}'"

                ' 4. Actualizamos el contador de registros visibles en tu formulario
                Dim vNumRegistros As String = frmCuentasBancarias.DgvCuentas.Rows.Count.ToString()
                frmCuentasBancarias.TxtNumRegistros.Text = vNumRegistros
                frmCuentasBancarias.LblNumRegistros.Text = resManager.GetString("Filtrado")

                ' 5. Recalculamos los totales (Ingresos, Gastos, Saldo) de las filas que han quedado visibles
                DgvCuentasBancarias()
            End If

        Catch ex As Exception
            MessageBox.Show($"{resManager.GetString("ErrorFiltrar")}: {ex.Message}", resManager.GetString("Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnSinFiltroTipoCuenta_Click(sender As Object, e As EventArgs) Handles BtnSinFiltroTipoCuenta.Click
        BtnSinFiltroTipoCuenta.Enabled = False
        BtnFiltroTipoCuenta.Enabled = True

        Dim tabla As DataTable = CType(frmCuentasBancarias.DgvCuentas.DataSource, DataTable)
        If tabla IsNot Nothing Then
            ' Limpiamos el filtro para mostrar todo de nuevo
            tabla.DefaultView.RowFilter = ""

            ' Actualizamos contadores y recalculamos totales de toda la lista
            frmCuentasBancarias.TxtNumRegistros.Text = frmCuentasBancarias.DgvCuentas.Rows.Count.ToString()
            frmCuentasBancarias.LblNumRegistros.Text = resManager.GetString("SinFiltrar")
            DgvCuentasBancarias()
        End If
    End Sub

    ' BOTÓN BUSCAR: Abre la ventana para configurar los parámetros y busca desde el principio
    Private Sub BtnBuscarRegistro_Click(sender As Object, e As EventArgs) Handles BtnBuscarRegistro.Click
        frmBuscar.ShowDialog()
        BtnSeguirBuscando.Enabled = True

        ' Llamamos al motor pasándole True para que respete si el usuario marcó "Desde el primer registro"
        EjecutarBusqueda(forzarDesdeInicio:=True)
    End Sub

    ' BOTÓN SEGUIR BUSCANDO: No abre ventana, busca directamente la siguiente coincidencia
    Private Sub BtnSeguirBuscando_Click(sender As Object, e As EventArgs) Handles BtnSeguirBuscando.Click
        ' Llamamos al motor pasándole False para obligarle a saltar a la siguiente fila desde donde esté parado
        EjecutarBusqueda(forzarDesdeInicio:=False)
    End Sub

    Private Sub ApuntesContables_KeyDown(sender As Object, e As KeyEventArgs) Handles MyBase.KeyDown
        If BtnSeguirBuscando.Enabled = True Then
            If e.KeyCode = Keys.F3 Then
                EjecutarBusqueda(forzarDesdeInicio:=False)
            End If
        End If
    End Sub

    Private Sub EjecutarBusqueda(ByVal forzarDesdeInicio As Boolean)
        vBuscar = frmBuscar.CmbTextoBuscar.Text.ToLower()
        vCampo = frmBuscar.CmbCampos.SelectedIndex
        Dim buscarExacto As Boolean = frmBuscar.ChkExacta.Checked
        Dim desdePrimerRegistro As Boolean = frmBuscar.ChkPrimerRegistro.Checked

        ' CORRECCIÓN AQUÍ: Determinamos el punto de inicio real combinando los estados
        Dim filaInicio As Integer = 0

        ' Si se pulsa "Seguir Buscando" O si el usuario NO quiere empezar desde el primer registro
        If (Not forzarDesdeInicio OrElse Not desdePrimerRegistro) AndAlso DgvCuentas.CurrentRow IsNot Nothing Then
            filaInicio = DgvCuentas.CurrentRow.Index + 1
        End If

        ' Si al avanzar nos salimos del total de filas, avisamos y salimos
        If filaInicio >= DgvCuentas.Rows.Count Then
            MsgBox(resManager.GetString("FinalTabla"), MsgBoxStyle.Information, rmse.GetString("$this.Text"))
            Exit Sub
        End If

        ' Mapeamos los índices de las celdas
        Dim columnasEvaluar As Integer()
        Select Case vCampo
            Case 0 : columnasEvaluar = {0, 1, 2, 4}
            Case 1 : columnasEvaluar = {0}
            Case 2 : columnasEvaluar = {1}
            Case 3 : columnasEvaluar = {2}
            Case 4 : columnasEvaluar = {4}
            Case Else : columnasEvaluar = {}
        End Select

        vRow = -1

        ' Busqueda en el DataGridView
        For i As Integer = filaInicio To DgvCuentas.Rows.Count - 1
            Dim row As DataGridViewRow = DgvCuentas.Rows(i)

            ' Evitamos evaluar la fila nueva vacía que añade DataGridView al final de forma automática
            If row.IsNewRow Then Continue For

            Dim coincide As Boolean = False

            For Each colIdx As Integer In columnasEvaluar
                ' Protección extra por si alguna celda está vacía (Nothing)
                Dim valorCelda As String = ""
                If row.Cells(colIdx).Value IsNot Nothing Then
                    valorCelda = row.Cells(colIdx).Value.ToString().ToLower()
                End If

                If buscarExacto Then
                    coincide = (valorCelda = vBuscar)
                Else
                    coincide = valorCelda.Contains(vBuscar)
                End If

                If coincide Then Exit For
            Next

            If coincide Then
                DgvCuentas.ClearSelection()
                row.Selected = True

                ' Intentamos enfocar la celda para que la cuadrícula se mueva (scrolleé) automáticamente
                Try
                    DgvCuentas.CurrentCell = row.Cells(columnasEvaluar(0))
                Catch
                    DgvCuentas.CurrentCell = row.Cells(0)
                End Try

                vRow = row.Index
                Exit For
            End If
        Next

        ' Avisar al usuario si no encontró nada en todo el recorrido
        If vRow = -1 Then
            MsgBox(resManager.GetString("MsgDatos2"), MsgBoxStyle.Information, rmse.GetString("$this.Text"))
            BtnSeguirBuscando.Enabled = False
        End If
    End Sub

    Private Sub CmbTipoCuenta_SelectedIndexChanged(sender As Object, e As EventArgs) Handles CmbTipoCuenta.SelectedIndexChanged
        ' Si el botón de filtro está deshabilitado (significa que el filtro está actualmente activo)
        If BtnFiltroTipoCuenta.Enabled = False Then
            ' Refrescamos el grid automáticamente con el nuevo tipo seleccionado
            EjecutarFiltroTipoCuenta()
        End If
    End Sub

    Private Sub BtnAñadirRegistro_Click(sender As Object, e As EventArgs) Handles BtnAñadirRegistro.Click
        ' Comprobamos si existe un identificador asociado.
        If ((frmNuevaCuentaBancaria Is Nothing) OrElse (Not frmNuevaCuentaBancaria.IsHandleCreated)) Then
            frmNuevaCuentaBancaria = New NuevaCuentaBancaria
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmNuevaCuentaBancaria)
        ' Llamamos al formulario de manera modal.
        frmNuevaCuentaBancaria.ShowDialog()
        ' Destruimos el formulario.
        frmNuevaCuentaBancaria.Dispose()

        ' =========================================================================
        ' 🚀 REPARADO MODO COMERCIAL: RECARGA INMUNE A DESCALCES (MSIX)
        ' =========================================================================
        ' 🎯 LA CLAVE 1: Eliminamos la columna NotasCUE repetida de la consulta original
        vtipoSql = "SELECT tipocuentas.CodigoTIP, cuentas.NombreCUE, cuentas.NumeroCUE, cuentas.NotasCUE, cuentas.IdCuentaCUE "
        vtipoSql += "FROM cuentas "

        If BtnFiltroTipoCuenta.Enabled = False Then
            vtipoSql += " WHERE "
            vtipoSql += "cuentas.TipoCUE = '" & CmbTipoCuenta.Text & "' "
        End If
        vtipoSql += "INNER JOIN tipocuentas ON cuentas.TipoCUE = tipocuentas.IdTipoCUE "
        vtipoSql += "ORDER BY cuentas.NombreCUE ASC"

        ' 🎯 LA CLAVE 2: Forzamos la carga limpia en la RAM a través de tu OleDbDataAdapter local
        Dim adp As New OleDbDataAdapter(vtipoSql, conexion1)
        Dim Tabla As New DataTable
        adp.Fill(Tabla)

        ' 🎯 LA CLAVE 3: Insertamos la columna virtual del Saldo en la posición 3 del índice
        Dim colSaldo As New DataColumn("SaldoCalculado", GetType(Decimal))
        colSaldo.DefaultValue = 0.00
        Tabla.Columns.Add(colSaldo)
        colSaldo.SetOrdinal(3)

        ' Recorremos las filas para recalcular los saldos reales en caliente tras la inserción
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

        ' Enlazamos la tabla reluciente y calibrada al Grid visual
        DgvCuentas.DataSource = Nothing
        DgvCuentas.DataSource = Tabla

        ' Lanzamos tu rutina de traducción de siempre sobre los textos (CodigoTIP)
        TraducirColumnasGridCuentas(DgvCuentas)

        ' =========================================================================
        ' 🔒 ESCUDO UNIVERSAL INDESTRUCTIBLE: EL ID JAMÁS SE VOLVERÁ A ESCAPAR
        ' =========================================================================
        With DgvCuentas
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

            .Columns(3).HeaderText = resManager.GetString("Importe") & " " & vMoneda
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

        ' Recalculamos los contadores analíticos inferiores de la pantalla de fondo
        DgvCuentasBancarias()
    End Sub

    Private Sub BtnEditarRegistro_Click(sender As Object, e As EventArgs) Handles BtnEditarRegistro.Click
        If frmCuentasBancarias.DgvCuentas.CurrentRow Is Nothing Then
            MsgBox(resManager.GetString("SeleccionaRegistro"), vbExclamation)
            Exit Sub
        End If

        filaActual = frmCuentasBancarias.DgvCuentas.CurrentRow.Index
        vTxtNombre = frmCuentasBancarias.DgvCuentas.Rows(filaActual).Cells(1).Value.ToString

        ' Comprobamos si existe un identificador asociado.
        If ((frmEditarCuentaBancaria Is Nothing) OrElse (Not frmEditarCuentaBancaria.IsHandleCreated)) Then
            frmEditarCuentaBancaria = New EditarCuentaBancaria
        End If
        ' Forzar la traducción y el tamaño correcto antes de mostrar el formulario
        ActualizarTextosFormulario(frmEditarCuentaBancaria)

        ' Llamamos al formulario de manera modal.
        vEditar = "SI"
        frmEditarCuentaBancaria.ShowDialog()
        frmEditarCuentaBancaria.Dispose()

        ' =========================================================================
        ' 🚀 REPARADO MODO COMERCIAL: REFRESCO EN EDICIÓN CON ESCUDO UNIVERSAL
        ' =========================================================================
        CargarCuentasBancarias()

        ' Lanzamos tu rutina de traducción de siempre sobre los textos (CodigoTIP)
        TraducirColumnasGridCuentas(DgvCuentas)

    End Sub

    Private Sub BtnEliminarRegistro_Click(sender As Object, e As EventArgs) Handles BtnEliminarRegistro.Click
        If frmCuentasBancarias.DgvCuentas.CurrentRow Is Nothing Then
            MsgBox(resManager.GetString("SeleccionaRegistro"), vbExclamation)
            Exit Sub
        End If

        ' Comprobamos si existe un identificador asociado.
        If ((frmEditarCuentaBancaria Is Nothing) OrElse (Not frmEditarCuentaBancaria.IsHandleCreated)) Then
            frmEditarCuentaBancaria = New EditarCuentaBancaria
        End If
        ' 3. Forzar la traducción y el tamaño correcto antes de medir la ventana
        ActualizarTextosFormulario(frmEditarCuentaBancaria)

        ' Llamamos al formulario de manera modal.
        vEditar = "NO"
        frmEditarCuentaBancaria.ShowDialog()
        frmEditarCuentaBancaria.Dispose()

        ' =========================================================================
        ' 🚀 REPARADO MODO COMERCIAL: REFRESCO EN BORRADO CON ESCUDO UNIVERSAL
        ' =========================================================================
        CargarCuentasBancarias()

        ' Lanzamos tu rutina de traducción sobre las cabeceras visuales
        TraducirColumnasGridCuentas(DgvCuentas)

    End Sub

    Private Sub BtnEliminaSeleccion_Click(sender As Object, e As EventArgs) Handles BtnEliminaSeleccion.Click
        'Elimina las Filas Seleccionadas
        '*******************************
        For Each r As DataGridViewRow In DgvCuentas.SelectedRows
            If DgvCuentas.Rows.Count > 1 Then
                DgvCuentas.Rows.Remove(r)
            End If
        Next
        filaSelec = DgvCuentas.CurrentRow.Index
        For i = 0 To DgvCuentas.Rows.Count - 1
            DgvCuentas.Rows(i).Selected = False
        Next
        'Variable que guardara el valor
        'Dim iTotal As Integer = Me.DgvCuentas.Rows.Count 'ITotal toma el valor del numero de registros que tiene la tabla
        'Definimos la variable i para controlar el ciclo for
        'Definimos del ciclo que va desde que i vale cero hasta que i valga itotal menos uno, osea el penultimo regsitro de la tabla
        DgvCuentasBancarias()
        DgvCuentas.Select()
        DgvCuentas.CurrentRow.Selected = True
        DgvCuentas.Refresh()
    End Sub

    Private Sub DgvCuentas_KeyDown(sender As Object, e As KeyEventArgs) Handles DgvCuentas.KeyDown
        'MsgBox(e.KeyCode)
        'Elimina las Filas Seleccionadas
        '*******************************
        If e.KeyCode = 46 Then  'Tecla Supr
            For Each r As DataGridViewRow In DgvCuentas.SelectedRows
                If DgvCuentas.Rows.Count > 1 Then
                    DgvCuentas.Rows.Remove(r)
                End If
            Next
            filaSelec = DgvCuentas.CurrentRow.Index
            For i = 0 To DgvCuentas.Rows.Count - 1
                DgvCuentas.Rows(i).Selected = False
            Next
            'Variable que guardara el valor
            'Dim iTotal As Integer = Me.DgvCuentas.Rows.Count 'ITotal toma el valor del numero de registros que tiene la tabla
            'Definimos la variable i para controlar el ciclo for
            'Definimos del ciclo que va desde que i vale cero hasta que i valga itotal menos uno, osea el penultimo regsitro de la tabla
            DgvCuentasBancarias()
            DgvCuentas.Select()
            DgvCuentas.CurrentRow.Selected = True
            DgvCuentas.Refresh()
        End If
        If e.KeyCode = 117 Then 'Tecla F6
            'Vuelve a Refrecar el DataGrid y dejar los Btn de los Filtros sin Filtrar
            '************************************************************************
            CargarCuentasBancarias()

            ' 🌟 JUGADA MAESTRA: Si venimos desde el radar de error de la pantalla principal
            If vModoRepararDuplicados = "SI" Then
                ' Hacemos visible la columna 5 (recuerda que en .NET el índice empieza en 0, por lo que la quinta columna es la número 4)
                If DgvCuentas.Columns.Count >= 5 Then
                    DgvCuentas.Columns(5).Visible = True
                    DgvCuentas.Columns(5).HeaderText = "Id" ' Cambia el encabezado para que entiendan qué es
                End If
            Else
                ' Ocultamos el Id de la cuenta que viaja seguro en la posición 4
                If DgvCuentas.Columns.Count >= 5 Then
                    DgvCuentas.Columns(5).Visible = False
                End If
            End If

            ' Lanzamos tu rutina de traducción de siempre sobre los textos (CodigoTIP)
            TraducirColumnasGridCuentas(DgvCuentas)

            BtnFiltroTipoCuenta.Enabled = True
            BtnSinFiltroTipoCuenta.Enabled = False
        End If

        If e.KeyCode = Keys.F3 Then
            e.Handled = True
            e.SuppressKeyPress = True

            ' Validamos que haya una fila seleccionada real
            If DgvCuentas.CurrentRow IsNot Nothing AndAlso DgvCuentas.Rows.Count > 0 Then

                ' Pescamos el nombre de la cuenta usando el índice original seguro (Celda 1 = NombreCUE)
                Dim nombreCuenta As String = DgvCuentas.CurrentRow.Cells(1).Value.ToString().Trim()

                ' 2. Recuperamos el molde de texto desde tu archivo de recursos
                Dim plantillaMensajeCuenta As String = resManager.GetString("EstaCuentaPreferida")

                ' 🎯 REPARADO: Clavamos la llave de cierre {0} correctamente en el salvavidas & vbCrLf &
                If String.IsNullOrEmpty(plantillaMensajeCuenta) Then
                    plantillaMensajeCuenta = "Esta Cuenta - {0} - será configurada como la Predeterminada" & vbCrLf &
                                             "y saldrá la primera en todos los desplegables del programa."
                End If

                ' 3. FUSIÓN DINÁMICA: Inyectamos el nombre en el marcador {0} de forma dócil
                Dim mensajeFinalExito As String = String.Format(plantillaMensajeCuenta, nombreCuenta.ToUpper())

                Dim tituloVentanaCuentaPredeterminada As String = resManager.GetString("CuentaPredeterminadaF3")
                If String.IsNullOrEmpty(tituloVentanaCuentaPredeterminada) Then tituloVentanaCuentaPredeterminada = "Cuenta Predeterminada (F3)"

                ' 4. Avisamos al usuario
                MsgBox(mensajeFinalExito, MsgBoxStyle.Information, tituloVentanaCuentaPredeterminada)

                ' =========================================================================
                ' 🚀 ASENTAMOS LA PREFERIDA EN "CONCEPTOSLINEAS" (Blindado contra Nulls)
                ' =========================================================================
                Try
                    Using cmdFav As New OleDb.OleDbCommand()
                        cmdFav.Connection = conexion1
                        If conexion1.State = ConnectionState.Closed Then conexion1.Open()

                        ' 1. Vaciamos la tabla de control conceptoslineas (Como siempre)
                        cmdFav.CommandText = "DELETE FROM conceptoslineas"
                        cmdFav.ExecuteNonQuery()

                        ' 2. 🎯 REPARADO: Sembramos el registro inyectando un valor en 'ReferenciaCONL'
                        ' Añadimos la tercera columna y le pasamos un parámetro de texto vacío para burlar el 'Required = True'
                        cmdFav.CommandText = "INSERT INTO conceptoslineas (ConceptoCONL, CuentaCONL, ReferenciaCONL) VALUES ('FAVORITA', ?, '-')"
                        cmdFav.Parameters.Clear()
                        cmdFav.Parameters.Add("@cta", OleDbType.VarChar).Value = nombreCuenta
                        cmdFav.ExecuteNonQuery()
                    End Using

                    ' 2. Recuperamos el molde de texto desde tu archivo de recursos
                    Dim plantillaMensajeCuentaEstablecida As String = resManager.GetString("CuentaEstablecida")

                    ' 🎯 REPARADO: Clavamos la llave de cierre {0} correctamente en el salvavidas & vbCrLf &
                    If String.IsNullOrEmpty(plantillaMensajeCuentaEstablecida) Then
                        plantillaMensajeCuentaEstablecida = "Cuenta - {0} - establecida correctamente" & vbCrLf &
                                             "como Predeterminada con la tecla F3."
                    End If

                    ' 3. FUSIÓN DINÁMICA: Inyectamos el nombre en el marcador {0} de forma dócil
                    Dim mensajeFinalEstablecida As String = String.Format(plantillaMensajeCuentaEstablecida, nombreCuenta.ToUpper())

                    Dim tituloVentanaCuentaEstablecida As String = resManager.GetString("ExitoEstablecidaF3")
                    If String.IsNullOrEmpty(tituloVentanaCuentaEstablecida) Then tituloVentanaCuentaEstablecida = "Cuenta Establecida (F3)"

                    ' 4. Avisamos al usuario
                    MsgBox(mensajeFinalEstablecida, MsgBoxStyle.Information, tituloVentanaCuentaEstablecida)

                    ' Refrescamos la rejilla y el label de ayuda instantáneamente en el monitor
                    TxtLabelAyuda()

                Catch ex As Exception
                    MsgBox(resManager.GetString("ErrorGuardarPredeterminada") & ": " & ex.Message, MsgBoxStyle.Critical)
                End Try
            End If
        End If

    End Sub

    Private Sub DgvCuentas_DoubleClick(sender As Object, e As EventArgs) Handles DgvCuentas.DoubleClick
        BtnEditarRegistro.PerformClick()
    End Sub

    Private Sub BtnF6_Click(sender As Object, e As EventArgs) Handles BtnF6.Click
        'Vuelve a Refrecar el DataGrid y dejar los Btn de los Filtros sin Filtrar
        '************************************************************************
        CargarCuentasBancarias()

        ' 🌟 JUGADA MAESTRA: Si venimos desde el radar de error de la pantalla principal
        If vModoRepararDuplicados = "SI" Then
            ' Hacemos visible la columna 5 (recuerda que en .NET el índice empieza en 0, por lo que la quinta columna es la número 4)
            If DgvCuentas.Columns.Count >= 5 Then
                DgvCuentas.Columns(5).Visible = True
                DgvCuentas.Columns(5).HeaderText = "Id" ' Cambia el encabezado para que entiendan qué es
            End If
        Else
            ' Ocultamos el Id de la cuenta que viaja seguro en la posición 4
            If DgvCuentas.Columns.Count >= 5 Then
                DgvCuentas.Columns(5).Visible = False
            End If
        End If

        ' Lanzamos tu rutina de traducción de siempre sobre los textos (CodigoTIP)
        TraducirColumnasGridCuentas(DgvCuentas)

        BtnFiltroTipoCuenta.Enabled = True
        BtnSinFiltroTipoCuenta.Enabled = False

    End Sub

    Private Sub Main_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
        ' Se verifica si la razón para cerrar es la 3, es decir, el botón X.
        If e.CloseReason = 3 Then
            e.Cancel = False ' NO Se cancela la solicitud de cerrar
        End If
        BtnFiltroTipoCuenta.Enabled = True
        BtnSinFiltroTipoCuenta.Enabled = False
        Try
            ' 1. Pasamos el radar una última vez antes de irnos para verificar si el usuario cumplió las instrucciones
            cmdMdb1cr.CommandText =
                "SELECT COUNT(*) FROM (" &
                "  SELECT IdCuentaCUE FROM cuentas " &
                "  GROUP BY IdCuentaCUE " &
                "  HAVING COUNT(*) > 1" &
                ")"

            Dim idsDuplicadosEncontrados As Integer = Convert.ToInt32(cmdMdb1cr.ExecuteScalar())

            ' 2. Si ya NO quedan duplicados (es igual a 0), limpiamos la bandera de emergencia por seguridad
            If idsDuplicadosEncontrados = 0 Then
                vModoRepararDuplicados = "NO"
            End If

        Catch ex As Exception
            ' Cortafuegos silencioso
        End Try
    End Sub

    Private Sub BtnSalir_Click(sender As Object, e As EventArgs) Handles BtnSalir.Click
        BtnFiltroTipoCuenta.Enabled = True
        BtnSinFiltroTipoCuenta.Enabled = False
        Try
            ' 1. Pasamos el radar una última vez antes de irnos para verificar si el usuario cumplió las instrucciones
            cmdMdb1cr.CommandText =
            "SELECT COUNT(*) FROM (" &
            "  SELECT IdCuentaCUE FROM cuentas " &
            "  GROUP BY IdCuentaCUE " &
            "  HAVING COUNT(*) > 1" &
            ")"

            Dim idsDuplicadosEncontrados As Integer = Convert.ToInt32(cmdMdb1cr.ExecuteScalar())

            ' 2. Si ya NO quedan duplicados (es igual a 0), limpiamos la bandera de emergencia por seguridad
            If idsDuplicadosEncontrados = 0 Then
                vModoRepararDuplicados = "NO"
            End If

        Catch ex As Exception
            ' Cortafuegos silencioso
        End Try
        Me.Close()
    End Sub

    Private Sub BtnPrimero_Click(sender As Object, e As EventArgs) Handles BtnPrimero.Click
        vFilaActual = DgvCuentas.CurrentRow.Index
        If vFilaActual = 0 Then
            MsgBox(resManager.GetString("MsgFila1"))
        Else
            vFila = 0
            DgvCuentas.Rows(vFila).Selected = True
            DgvCuentas.CurrentCell = DgvCuentas.Rows(vFila).Cells(0)
        End If
    End Sub

    Private Sub BtnAnterior_Click(sender As Object, e As EventArgs) Handles BtnAnterior.Click
        vFilaActual = DgvCuentas.CurrentRow.Index
        If vFilaActual = 0 Then
            MsgBox(resManager.GetString("MsgFila1"))
        Else
            vFila = vFilaActual - 1
            DgvCuentas.Rows(vFila).Selected = True
            DgvCuentas.CurrentCell = DgvCuentas.Rows(vFila).Cells(0)
        End If
    End Sub

    Private Sub BtnSiguiente_Click(sender As Object, e As EventArgs) Handles BtnSiguiente.Click
        vFilaActual = DgvCuentas.CurrentRow.Index
        If vFilaActual = DgvCuentas.RowCount - 1 Then
            MsgBox(resManager.GetString("MsgFila2"))
        Else
            vFila = vFilaActual + 1
            DgvCuentas.Rows(vFila).Selected = True
            DgvCuentas.CurrentCell = DgvCuentas.Rows(vFila).Cells(0)
        End If
    End Sub

    Private Sub BtnUltimo_Click(sender As Object, e As EventArgs) Handles BtnUltimo.Click
        vFilaActual = DgvCuentas.CurrentRow.Index
        If vFilaActual = DgvCuentas.RowCount - 1 Then
            MsgBox(resManager.GetString("MsgFila2"))
        Else
            vFila = DgvCuentas.RowCount - 1
            DgvCuentas.Rows(vFila).Selected = True
            DgvCuentas.CurrentCell = DgvCuentas.Rows(vFila).Cells(0)
        End If
    End Sub

    Private Sub VerificarFiltrosDesactivados(sender As Object, e As MouseEventArgs)
        ' Diccionario con tus botones deshabilitados y sus ToolTips correspondientes
        Dim botonesBloqueados As New Dictionary(Of Button, ToolTip) From {
            {Me.BtnSinFiltroTipoCuenta, TL(1)},
            {Me.BtnSeguirBuscando, TL(6)}
        }

        For Each par In botonesBloqueados
            Dim boton As Button = par.Key
            Dim tool As ToolTip = par.Value

            If Not boton.Enabled Then
                ' Traducimos la posición del ratón al contenedor nativo del botón (su GroupBox)
                Dim posRatonRelativaAlBoton As Point = boton.Parent.PointToClient(Cursor.Position)

                ' Si el ratón está sobre el botón desactivado
                If boton.Bounds.Contains(posRatonRelativaAlBoton) Then
                    ' Calculamos la posición respecto al formulario para dibujar el cartelito en el lugar correcto
                    Dim posRatonRelativaAlForm As Point = Me.PointToClient(Cursor.Position)
                    'tool.Show(resManager.GetString("ToolTipQuitarFiltro"), Me, posRatonRelativaAlForm.X + 15, posRatonRelativaAlForm.Y + 15)
                    ' Cargamos dinámicamente su texto correspondiente desde tu recurso
                    Dim textoKey As String = If(boton Is Me.BtnSeguirBuscando, "ToolTipSeguirBuscando", "ToolTipQuitarFiltro")
                    tool.Show(resManager.GetString(textoKey), Me, posRatonRelativaAlForm.X + 15, posRatonRelativaAlForm.Y + 15)
                    Exit Sub
                End If
            End If
        Next

        ' Si el ratón no está sobre ningún botón bloqueado, ocultamos los tres
        TL(1).Hide(Me)
        TL(6).Hide(Me)
    End Sub

    Private Sub EjecutarFiltroTipoCuenta()
        ' 1. Capturamos el texto del Combo
        ' Capturamos el texto del combo y duplicamos las comillas simples para proteger el catalán
        Dim textoSeleccionado As String = CmbTipoCuenta.Text.Trim().Replace("'", "''")
        ' 2. Obtenemos la tabla de datos de forma segura
        Dim tabla As System.Data.DataTable = TryCast(frmCuentasBancarias.DgvCuentas.DataSource, System.Data.DataTable)

        If tabla IsNot Nothing Then
            ' 3. Aplicamos el filtro en memoria usando tu gran lógica
            tabla.DefaultView.RowFilter = $"[CodigoTIP] LIKE '{textoSeleccionado}'"

            ' 4. Actualizamos contadores y recalculamos totales visibles
            Dim vNumRegistros As String = frmCuentasBancarias.DgvCuentas.Rows.Count.ToString()
            frmCuentasBancarias.TxtNumRegistros.Text = vNumRegistros
            frmCuentasBancarias.LblNumRegistros.Text = resManager.GetString("Filtrado")

            DgvCuentasBancarias()
        End If
    End Sub

    Private Sub BtnImprimir_Click(sender As Object, e As EventArgs) Handles BtnImprimir.Click
        'Llenamos la tabla de ImprimirForm con los cálculos realizados
        '*************************************************************
        vValor = 0
        frmImprimirForm.LblTotal.Text = resManager.GetString("TOTAL") & ": 0.00 " & vMoneda
        For Each fila As DataGridViewRow In frmCuentasBancarias.DgvCuentas.Rows
            ' Saltamos la fila vacía automática si existiera al final
            If fila.IsNewRow Then Continue For

            ' Protección si el valor de la celda de saldo está vacío
            If fila.Cells(3).Value IsNot Nothing AndAlso IsNumeric(fila.Cells(3).Value) Then
                vValor += Convert.ToDouble(fila.Cells(3).Value)
            End If
            frmImprimirForm.LblTotal.Text = String.Format("{0}: {1} {2}", resManager.GetString("TOTAL"), vValor.ToString("N2"), vMoneda)
        Next

        frmImprimirForm.LblFecha.Text = Date.Today.ToLongDateString

        PrintLine = 0
        Contador = 0
        frmImprimirForm.LblNumeroPagina.Text = "0"

        If BtnSinFiltroTipoCuenta.Enabled = True Then
            PrintDocument1.DocumentName = rmse.GetString("ListadoCuentasBancariasFiltrado") & " " & CmbTipoCuenta.Text
        Else
            PrintDocument1.DocumentName = rmse.GetString("ListadoCuentasBancarias")
        End If

        If My.Settings.Previsualizar = True Then
            PrintPreviewDialog1.Document = PrintDocument1
            PrintPreviewDialog1.WindowState = FormWindowState.Maximized
            PrintPreviewDialog1.ShowDialog()
        End If

        If My.Settings.ElegirImpresora = True Then
            PrintDialog1.Document = PrintDocument1
            PrintDialog1.PrinterSettings = PrintDocument1.PrinterSettings
            PrintDialog1.AllowSomePages = True
            If PrintDialog1.ShowDialog = DialogResult.OK Then
                PrintDocument1.PrinterSettings = PrintDialog1.PrinterSettings
                PrintDocument1.Print()
            End If
        End If

        If My.Settings.DirectoImpresora = True Then
            PrintDocument1.Print()
        End If
    End Sub

    Private Sub PrintDocument1_PrintPage(sender As Object, e As PrintPageEventArgs) Handles PrintDocument1.PrintPage
        Dim FuenteTitulo As New Font("Microsoft Sans Serif", 15)
        Dim FuenteSubtitulo As New Font("Microsoft Sans Serif", 16)
        Dim FuenteNegrita As New Font("Microsoft Sans Serif", 9, FontStyle.Bold)
        Dim FuenteDetalles As New Font("Microsoft Sans Serif", 9)
        Dim FuenteSubrayada As New Font("Microsoft Sans Serif", 9, FontStyle.Underline Xor FontStyle.Bold)
        Dim sf As New StringFormat With {.Alignment = StringAlignment.Far}

        If BtnSinFiltroTipoCuenta.Enabled = True Then
            frmImprimirForm.LblTitulo.Text = rmse.GetString("ListadoCuentasBancariasFiltrado") & " " & CmbTipoCuenta.Text
        Else
            frmImprimirForm.LblTitulo.Text = rmse.GetString("ListadoCuentasBancarias")
        End If

        'Imprimimos el encabezado
        e.Graphics.DrawString(frmImprimirForm.LblFecha.Text, FuenteNegrita, Brushes.Black, frmImprimirForm.LblFecha.Right, frmImprimirForm.LblFecha.Top)
        e.Graphics.DrawString(frmImprimirForm.LblTitulo.Text, FuenteTitulo, Brushes.Black, frmImprimirForm.LblTitulo.Left, frmImprimirForm.LblTitulo.Top)
        Dim newImage As Image = frmImprimirForm.PictureBox1.Image : e.Graphics.DrawImage(newImage, frmImprimirForm.PictureBox1.Left, frmImprimirForm.PictureBox1.Top, frmImprimirForm.PictureBox1.Width, frmImprimirForm.PictureBox1.Height)
        'Imprimimos los títulos de columnas
        e.Graphics.DrawString(resManager.GetString("Tipo") & ":", FuenteSubrayada, Brushes.Black, frmImprimirForm.Punto1.Left, frmImprimirForm.Punto1.Top - 30)
        e.Graphics.DrawString(resManager.GetString("Nombre") & ":", FuenteSubrayada, Brushes.Black, frmImprimirForm.Punto2.Left, frmImprimirForm.Punto2.Top - 30)
        e.Graphics.DrawString(resManager.GetString("Numero") & ":", FuenteSubrayada, Brushes.Black, frmImprimirForm.Punto3.Left, frmImprimirForm.Punto3.Top - 30)
        e.Graphics.DrawString(resManager.GetString("Saldo") & "(" & vMoneda & "):", FuenteSubrayada, Brushes.Black, frmImprimirForm.Punto5.Left, frmImprimirForm.Punto5.Top - 30)

        e.Graphics.DrawString(frmImprimirForm.LineaTop.Text, FuenteDetalles, Brushes.Black, frmImprimirForm.LineaTop.Left, frmImprimirForm.LineaTop.Top)

        Dim startX As Integer = frmImprimirForm.Punto1.Left
        Dim startY As Integer = frmImprimirForm.Punto1.Top

        Do While PrintLine < frmCuentasBancarias.DgvCuentas.Rows.Count
            ' Evitamos procesar la fila vacía automática si existe al final
            If frmCuentasBancarias.DgvCuentas.Rows(PrintLine).IsNewRow Then
                PrintLine += 1
                Contador += 1
                Continue Do
            End If

            If startY + frmImprimirForm.Punto1.Height > e.MarginBounds.Bottom Then
                e.HasMorePages = True
                Exit Do
            End If

            ' ✨ EL ÚNICO TRUCO: Leemos el nombre de la celda (1) y buscamos su traducción Desc_
            Dim nombreCelda As String = frmCuentasBancarias.DgvCuentas.Rows(PrintLine).Cells(1).Value.ToString().Trim()
            Dim tradNombre As String = resManager.GetString("Desc_" & nombreCelda.Replace(" ", "_"))
            Dim nombreFinal As String = If(Not String.IsNullOrEmpty(tradNombre), tradNombre, nombreCelda)

            ' Imprimimos los datos de las columnas principales (Usamos 'nombreFinal' en la celda 1)
            e.Graphics.DrawString(frmCuentasBancarias.DgvCuentas.Rows(PrintLine).Cells(0).Value.ToString, FuenteDetalles, Brushes.Black, frmImprimirForm.Punto1.Left, startY)
            e.Graphics.DrawString(nombreFinal, FuenteDetalles, Brushes.Black, frmImprimirForm.Punto2.Left, startY)
            e.Graphics.DrawString(frmCuentasBancarias.DgvCuentas.Rows(PrintLine).Cells(2).Value.ToString, FuenteDetalles, Brushes.Black, frmImprimirForm.Punto3.Left, startY)
            'e.Graphics.DrawString(frmCuentasBancarias.DgvCuentas.Rows(PrintLine).Cells(3).Value.ToString, FuenteDetalles, Brushes.Black, frmImprimirForm.Punto5.Right + 40, startY, sf)
            Dim valorCelda As Object = frmCuentasBancarias.DgvCuentas.Rows(PrintLine).Cells(3).Value
            Dim saldoFinalTexto As String = If(valorCelda IsNot Nothing AndAlso Not IsDBNull(valorCelda), ConvertirDecimalSeguro(valorCelda).ToString("N2"), CeroFormateado)

            e.Graphics.DrawString(saldoFinalTexto, FuenteDetalles, Brushes.Black, frmImprimirForm.Punto5.Right + 40, startY, sf)

            ' Avanzamos la coordenada vertical para pintar la fila de Notas
            startY += frmImprimirForm.LblFecha.Height

            ' 1. Obtener y limpiar el texto de Notas
            Dim textoNotas As String = ""
            If frmCuentasBancarias.DgvCuentas.Rows(PrintLine).Cells(4).Value IsNot Nothing Then
                textoNotas = frmCuentasBancarias.DgvCuentas.Rows(PrintLine).Cells(4).Value.ToString()
            End If
            textoNotas = textoNotas.Replace(ControlChars.Cr, " ").Replace(ControlChars.Lf, " ")

            While textoNotas.Contains("  ")
                textoNotas = textoNotas.Replace("  ", " ")
            End While

            ' 2. Ajuste estricto a un máximo de 100 caracteres
            If textoNotas.Length > 100 Then
                textoNotas = textoNotas.Substring(0, 95) & "..."
            End If

            ' 3. Cálculo dinámico de coordenadas para evitar solapamientos
            Dim etiquetaNotas As String = resManager.GetString("Notas") & ": "
            Dim tamañoEtiqueta As SizeF = e.Graphics.MeasureString(etiquetaNotas, FuenteSubrayada)
            Dim posicionXTexto As Integer = frmImprimirForm.Punto1.Left + CInt(tamañoEtiqueta.Width) + 10

            ' 4. Imprimir la fila de Notas
            e.Graphics.DrawString(etiquetaNotas, FuenteSubrayada, Brushes.Black, frmImprimirForm.Punto1.Left, startY)
            e.Graphics.DrawString(textoNotas, FuenteDetalles, Brushes.Black, posicionXTexto, startY)

            ' Avanzamos espacio vertical para la siguiente iteración de fila
            startY += frmImprimirForm.LblFecha.Height
            PrintLine += 1
            Contador += 1
        Loop

        If Contador >= frmCuentasBancarias.DgvCuentas.Rows.Count Then
            e.Graphics.DrawString(frmImprimirForm.LineaFondo.Text, FuenteDetalles, Brushes.Black, frmImprimirForm.LineaFondo.Left, startY)
            e.Graphics.DrawString(frmImprimirForm.LblTotal.Text, FuenteSubrayada, Brushes.Black, frmImprimirForm.Punto5.Right + 40, startY + 15, sf)
        End If

        ' Contador de páginas
        frmImprimirForm.LblNumeroPagina.Text = (CInt(frmImprimirForm.LblNumeroPagina.Text) + 1).ToString()
        e.Graphics.DrawString(resManager.GetString("Pagina"), FuenteDetalles, Brushes.Black, frmImprimirForm.Label2.Left, e.MarginBounds.Bottom)
        e.Graphics.DrawString(frmImprimirForm.LblNumeroPagina.Text, FuenteDetalles, Brushes.Black, frmImprimirForm.LblNumeroPagina.Left, e.MarginBounds.Bottom)
    End Sub

    Private Sub CuentasBancarias_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown
        ' 🌟 ¡LA CLAVE AQUÍ! Este evento se dispara cuando la ventana ya se ve en el monitor
        If vModoRepararDuplicados = "SI" Then
            ' Lanzamos el mensaje con las instrucciones exactas de reparación sobre la ventana ya abierta
            MessageBox.Show(resManager.GetString("InstruccionesRepararCuentas"),
                        resManager.GetString("Atencion"),
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information)
        End If
    End Sub

    Private Sub TxtLabelAyuda()

        ' =========================================================================
        ' 🎯 ROTULACIÓN DINÁMICA DE LA AYUDA PREDETERMINADA (Toque Premium F3)
        ' =========================================================================
        Dim cuentaFavoritaActual As String = ""

        ' 1. Interrogamos al búnker conceptoslineas para rescatar el nombre de la favorita real
        cmdMdb1cr.CommandText = "SELECT CuentaCONL FROM conceptoslineas WHERE ConceptoCONL = 'FAVORITA'"
        Try
            cuentaFavoritaActual = Convert.ToString(cmdMdb1cr.ExecuteScalar()).Trim()
        Catch
            cuentaFavoritaActual = ""
        End Try

        ' 2. Recuperamos el molde traducido desde tu archivo de recursos .resx
        Dim plantillaAyuda As String = resManager.GetString("LblAyudaPredeterminada")

        ' Salvavidas por si acaso la clave no se hubiera actualizado todavía en el .resx
        If String.IsNullOrEmpty(plantillaAyuda) Then
            plantillaAyuda = "F3: Establecer Cuenta como Predeterminada. Actualmente es: {0}"
        End If

        ' 3. FUSIÓN DINÁMICA: Si no hay ninguna favorita en la BD, ponemos un aviso dócil
        If String.IsNullOrEmpty(cuentaFavoritaActual) Then
            ' Puedes meter esta palabra también en el .resx si lo deseas
            cuentaFavoritaActual = resManager.GetString("NINGUNA")
        End If

        ' Machacamos el comodín {0} con el nombre de la cuenta corriente real en la RAM
        Me.LblAyudaPredeterminada.Text = String.Format(plantillaAyuda, cuentaFavoritaActual)
    End Sub

End Class