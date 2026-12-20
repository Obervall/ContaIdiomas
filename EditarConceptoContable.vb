Imports System.Data
Imports System.Windows.Forms

Public Class EditarConceptoContable

    Public vtipoSql, vtipoGrid, vConcepto, tipoSql, vTxtNombre, vTxtDescripcion, vTxtNotas As String
    Public filaActual As Integer
    Public TL(4) As ToolTip
    Public rmse As New System.ComponentModel.ComponentResourceManager(Me.GetType())

    Private Sub EditarConceptoContable_Load(sender As Object, e As EventArgs) Handles MyBase.Load

        Me.KeyPreview = True

        TL(0) = New ToolTip
        TL(0).SetToolTip(Me.BtnAceptar, resManager.GetString("ToolTipAceptar"))
        TL(1) = New ToolTip
        TL(1).SetToolTip(Me.BtnCancelar, resManager.GetString("ToolTipCancelar"))
        TL(2) = New ToolTip
        TL(2).SetToolTip(Me.TxtDescripcion, rmse.GetString("ToolTipDescripcion"))
        TL(3) = New ToolTip
        TL(3).SetToolTip(Me.CmbClasificacion, frmNuevoConceptoContable.rmse.GetString("SeleccionarClasificacion"))
        TL(4) = New ToolTip
        TL(4).SetToolTip(Me.TxtNombre, frmNuevoConceptoContable.rmse.GetString("MsgNombre"))

        ' 1. Capturar datos actuales del Grid buscando por el campo real (DataPropertyName)
        filaActual = frmConceptosContables.DgvConceptos.CurrentRow.Index
        Dim filaGrid As DataGridViewRow = frmConceptosContables.DgvConceptos.Rows(filaActual)

        Dim idxTipo As Integer = ObtenerIndiceColumnaGrid(frmConceptosContables.DgvConceptos, "TipoCON")
        Dim idxCodigo As Integer = ObtenerIndiceColumnaGrid(frmConceptosContables.DgvConceptos, "CodigoCON")
        Dim idxDesc As Integer = ObtenerIndiceColumnaGrid(frmConceptosContables.DgvConceptos, "DescripcionCON")
        Dim idxNat As Integer = ObtenerIndiceColumnaGrid(frmConceptosContables.DgvConceptos, "ClasificacionCON")
        Dim idxNotas As Integer = ObtenerIndiceColumnaGrid(frmConceptosContables.DgvConceptos, "NotasCON")

        Dim tipoTextoGrid As String = If(filaGrid.Cells(idxTipo).Value, "").ToString().Trim().ToUpper()
        TxtNombre.Text = If(filaGrid.Cells(idxCodigo).Value, "").ToString()
        TxtDescripcion.Text = If(filaGrid.Cells(idxDesc).Value, "").ToString()
        TxtNota.Text = If(idxNotas >= 0 AndAlso filaGrid.Cells(idxNotas).Value IsNot Nothing, filaGrid.Cells(idxNotas).Value.ToString(), "")

        ' 1. Capturamos el valor numérico guardado en ClasificacionCON
        Dim valorClasificacion As Integer = 0
        If idxNat >= 0 AndAlso filaGrid.Cells(idxNat).Value IsNot Nothing Then
            Integer.TryParse(filaGrid.Cells(idxNat).Value.ToString(), valorClasificacion)
        End If

        ' ======================================================================
        ' 2. SINCRONIZAR EL TEXTBOX Y DETERMINAR EL TIPO ORIGINAL (BD)
        ' ======================================================================
        Dim tipoOriginalBD As String
        Dim textoEspecialRecurso As String = resManager.GetString("Tipo_Especial").Trim().ToUpper()
        Dim textoGastoRecurso As String = resManager.GetString("Tipo_Gasto").Trim().ToUpper()
        Dim textoIngresoRecurso As String = resManager.GetString("Tipo_Ingreso").Trim().ToUpper()

        If tipoTextoGrid = textoEspecialRecurso Then
            TxtTipoConcepto.Text = tipoTextoGrid
            tipoOriginalBD = "ESPECIAL"
        ElseIf tipoTextoGrid = textoGastoRecurso OrElse tipoTextoGrid = "GASTO" Then
            TxtTipoConcepto.Text = tipoTextoGrid
            tipoOriginalBD = "GASTO"
        ElseIf tipoTextoGrid = textoIngresoRecurso OrElse tipoTextoGrid = "INGRESO" Then
            TxtTipoConcepto.Text = tipoTextoGrid
            tipoOriginalBD = "INGRESO"
        Else
            TxtTipoConcepto.Text = tipoTextoGrid
            tipoOriginalBD = tipoTextoGrid
        End If

        ' ======================================================================
        ' 3. LLENAR EL COMBO SEGÚN SI ES INGRESO O GASTO Y POSICIONARLO
        ' ======================================================================
        Dim esIngreso As Boolean = (tipoOriginalBD = "INGRESO")
        CmbClasificacion.DropDownStyle = ComboBoxStyle.DropDownList
        ActualizarIdiomaComboClasificacion(CmbClasificacion, esIngreso)

        If esIngreso Then
            CmbClasificacion.SelectedIndex = If(valorClasificacion >= 1, 1, 0)
        ElseIf tipoOriginalBD = "GASTO" Then
            CmbClasificacion.SelectedIndex = If(valorClasificacion >= 0 AndAlso valorClasificacion <= 4, valorClasificacion, 1)
        Else
            CmbClasificacion.SelectedIndex = 0
        End If

        ' Comprobamos si es un concepto protegido del sistema
        Dim baseCodigo As String = If(String.IsNullOrEmpty(codigoEnEspañol), TxtNombre.Text, codigoEnEspañol)
        Dim textoValidarLimpio As String = baseCodigo.Replace("_", "").Replace(" ", "").Trim().ToUpper()
        Dim esConceptoSistema As Boolean = ConceptosMuestraSistema.Contains(baseCodigo) OrElse ConceptosMuestraSistema.Contains(textoValidarLimpio)

        ' ======================================================================
        ' 3. EVALUAR MODO (Editar o Eliminar) CON EXCEPCIÓN PARA "ESPECIAL"
        ' ======================================================================
        If vEditar = "SI" Then
            If tipoOriginalBD = "ESPECIAL" Then
                TxtNombre.Enabled = False
                TxtDescripcion.Enabled = False
                TxtNota.Enabled = False
                CmbClasificacion.Enabled = False
                BtnAceptar.Enabled = False
                BtnEliminar.Enabled = False
                LblEditando.Text = rmse.GetString("Concepto_No_Editable")
                BtnCancelar.Select()
            ElseIf esConceptoSistema Then
                ' Conceptos del sistema (GASTO o INGRESO): solo permitimos cambiar su Clasificación
                TxtNombre.Enabled = False
                TxtDescripcion.Enabled = False
                TxtNota.Enabled = False
                CmbClasificacion.Enabled = True
                BtnAceptar.Enabled = True
                BtnEliminar.Enabled = False
                CmbClasificacion.Select()
            Else
                ' Conceptos del usuario: edición completa
                TxtNombre.Enabled = True
                TxtDescripcion.Enabled = True
                TxtNota.Enabled = True
                CmbClasificacion.Enabled = True
                BtnAceptar.Enabled = True
                BtnEliminar.Enabled = False
                TxtNombre.Select()
            End If
        Else
            ' MODO ELIMINAR (Todo bloqueado para confirmar el borrado)
            LblEditando.Text = rmse.GetString("LblEliminando")
            TxtNombre.Enabled = False
            TxtDescripcion.Enabled = False
            TxtNota.Enabled = False
            CmbClasificacion.Enabled = False
            BtnAceptar.Enabled = False

            If tipoOriginalBD = "ESPECIAL" Then
                BtnEliminar.Enabled = False
                LblEditando.Text = rmse.GetString("Concepto_No_Editable")
                BtnCancelar.Select()
            Else
                BtnEliminar.Select()
            End If
            vEditar = "SI"
        End If
    End Sub

    Private Sub TxtNombre_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TxtNombre.KeyPress
        If e.KeyChar = ChrW(Keys.Enter) Then
            TxtDescripcion.Select()
        End If
    End Sub

    Private Sub TxtDescripcion_KeyPress(sender As Object, e As KeyPressEventArgs) Handles TxtDescripcion.KeyPress
        If e.KeyChar = ChrW(Keys.Enter) Then
            TxtNota.Select()
        End If
    End Sub

    Private Sub TxtNota_KeyDown(sender As Object, e As KeyEventArgs) Handles TxtNota.KeyDown
        ' Verificamos si la tecla presionada es Intro (Enter)
        If e.KeyCode = Keys.Enter Then
            ' Suprimimos el comportamiento por defecto para que no borre ni procese la tecla
            e.SuppressKeyPress = True

            ' (Opcional) Deselecciona el texto y coloca el cursor al final
            TxtNota.SelectionLength = 0
            TxtNota.SelectionStart = TxtNota.Text.Length

            ' (Opcional) Si quieres que ejecute alguna acción al pulsar Intro, hazlo aquí
            ' EjecutarMiAccion()
            If BtnAceptar.Enabled Then BtnAceptar.Select()
        End If
    End Sub

    Private Sub BtnAceptar_Click(sender As Object, e As EventArgs) Handles BtnAceptar.Click
        ' 1. Capturamos los textos y la clasificación numérica (1..4 si está habilitado, 0 si no)
        vTxtNombre = TxtNombre.Text.Trim()
        vTxtDescripcion = TxtDescripcion.Text.Trim()
        vTxtNotas = TxtNota.Text.Trim()

        Dim valorClasificacion As Integer = 0
        If CmbClasificacion.Enabled AndAlso CmbClasificacion.SelectedIndex >= 0 Then
            valorClasificacion = CmbClasificacion.SelectedIndex
        End If

        ' 2. OBTENER EL ID NUMÉRICO REAL BUSCANDO POR CAMPO (Inmune a cambios de orden de columnas)
        Dim idConceptoModificar As Integer
        Try
            Dim filaActual As Integer = frmConceptosContables.DgvConceptos.CurrentRow.Index
            Dim idxId As Integer = ObtenerIndiceColumnaGrid(frmConceptosContables.DgvConceptos, "IdConceptoCON")
            idConceptoModificar = Convert.ToInt32(frmConceptosContables.DgvConceptos.Rows(filaActual).Cells(idxId).Value)
        Catch ex As Exception
            MessageBox.Show(resManager.GetString("ErrorRecuperarID"), resManager.GetString("Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End Try

        ' 3. CONFIGURAR EL UPDATE SEGÚN SI ES CONCEPTO DEL SISTEMA O DEL USUARIO
        cmdMdb1cr.Parameters.Clear()

        If Not TxtNombre.Enabled Then
            ' Concepto protegido del sistema: actualizamos ÚNICAMENTE ClasificacionCON
            ' (Evita sobrescribir CodigoCON/DescripcionCON con textos traducidos del grid)
            vtipoSql = "UPDATE conceptos SET ClasificacionCON = ? WHERE IdConceptoCON = ?"
            cmdMdb1cr.CommandText = vtipoSql
            cmdMdb1cr.Parameters.Add("@ClasificacionCON", OleDb.OleDbType.Integer).Value = valorClasificacion
            cmdMdb1cr.Parameters.Add("@IdConceptoCON", OleDb.OleDbType.Integer).Value = idConceptoModificar
        Else
            ' Concepto editable del usuario: actualizamos todos los campos
            vtipoSql = "UPDATE conceptos SET CodigoCON = ?, DescripcionCON = ?, NotasCON = ?, ClasificacionCON = ? WHERE IdConceptoCON = ?"
            cmdMdb1cr.CommandText = vtipoSql
            cmdMdb1cr.Parameters.AddWithValue("@CodigoCON", vTxtNombre)
            cmdMdb1cr.Parameters.AddWithValue("@DescripcionCON", vTxtDescripcion)
            cmdMdb1cr.Parameters.AddWithValue("@NotasCON", vTxtNotas)
            cmdMdb1cr.Parameters.Add("@ClasificacionCON", OleDb.OleDbType.Integer).Value = valorClasificacion
            cmdMdb1cr.Parameters.Add("@IdConceptoCON", OleDb.OleDbType.Integer).Value = idConceptoModificar
        End If

        Try
            Dim filasAfectadas As Integer = cmdMdb1cr.ExecuteNonQuery()

            If filasAfectadas > 0 Then
                MessageBox.Show(resManager.GetString("ConceptoActualizado"), resManager.GetString("Mantenimiento"), MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.Close()
            Else
                MessageBox.Show(resManager.GetString("NoEncuentraRegistro"), resManager.GetString("Atencion"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
            End If
        Catch ex As Exception
            MessageBox.Show(resManager.GetString("ErrorModificarRegistro") & vbNewLine & ex.Message,
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnEliminar_Click(sender As Object, e As EventArgs) Handles BtnEliminar.Click
        ' 1. Capturamos el texto visual solo para los mensajes de la pantalla
        vTxtNombre = TxtNombre.Text.Trim()

        ' =========================================================================
        ' 2. OBTENER EL ID NUMÉRICO DIRECTO DESDE EL GRID DE LA PANTALLA ANTERIOR
        ' =========================================================================
        Dim idConcepto As Integer
        Try
            Dim filaActual As Integer = frmConceptosContables.DgvConceptos.CurrentRow.Index
            Dim idxId As Integer = ObtenerIndiceColumnaGrid(frmConceptosContables.DgvConceptos, "IdConceptoCON")
            idConcepto = Convert.ToInt32(frmConceptosContables.DgvConceptos.Rows(filaActual).Cells(idxId).Value)
        Catch ex As Exception
            MessageBox.Show(resManager.GetString("ErrorRecuperarID"), resManager.GetString("Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End Try

        ' =========================================================================
        ' 3. VALIDACIÓN DE PROTECCIÓN: CONCEPTOS "ESPECIAL"
        ' =========================================================================
        ' Consultamos el TipoCON directamente a través de su ID numérico estable
        Dim vSqlVerificarEspecial As String = "SELECT TipoCON FROM conceptos WHERE IdConceptoCON = ?"
        cmdMdb1cr.CommandText = vSqlVerificarEspecial
        cmdMdb1cr.Parameters.Clear()
        cmdMdb1cr.Parameters.AddWithValue("?", idConcepto)

        Dim tipoOrigen As String = ""
        Try
            Dim resultado As Object = cmdMdb1cr.ExecuteScalar()
            If resultado IsNot Nothing Then
                tipoOrigen = resultado.ToString().Trim().ToUpper()
            End If

            ' Bloqueo absoluto si es de fábrica/sistema
            If tipoOrigen = "ESPECIAL" Then
                MessageBox.Show(rmse.GetString("ConceptoSistemaNoBorrar"),
                resManager.GetString("AccionCancelada"),
                MessageBoxButtons.OK,
                MessageBoxIcon.Exclamation)
                Exit Sub
            End If
        Catch ex As Exception
            MessageBox.Show(rmse.GetString("ConceptoSistemaNoBorrar"),
                resManager.GetString("$this.Text"),
                MessageBoxButtons.OK,
                MessageBoxIcon.Information)
            Exit Sub
        End Try

        ' =========================================================================
        ' 4. MENSAJE DE CONFIRMACIÓN ÚNICO MULTIIDIOMA REAL (CORREGIDO)
        ' =========================================================================
        ' Combinamos el mensaje base traducido con la advertencia en cascada del .resx
        Dim mensajeAlerta As String = rmse.GetString("EliminarConcepto") & " [" & vTxtNombre & "] " & rmse.GetString("EliminarConcepto2") & vbNewLine & vbNewLine &
                                  rmse.GetString("AdvertenciaBorradoCascada")

        Dim respuesta As MsgBoxResult = ConfirmarAccionTraducida(mensajeAlerta, rmse.GetString("LblEliminando"))

        ' =========================================================================
        ' 5. EJECUCIÓN DEL BORRADO INTEGRAL POR ID NUMÉRICO
        ' =========================================================================
        If respuesta = vbYes Then
            Try
                ' A. Tabla: conceptos (¡CORREGIDO! Ahora filtra por ID numérico)
                cmdMdb1cr.CommandText = "DELETE FROM conceptos WHERE IdConceptoCON = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", idConcepto)
                cmdMdb1cr.ExecuteNonQuery()

                ' B. Tabla: apuntes
                cmdMdb1cr.CommandText = "DELETE FROM apuntes WHERE ConceptoAPU = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", idConcepto)
                cmdMdb1cr.ExecuteNonQuery()

                ' C. Tabla: apuper
                cmdMdb1cr.CommandText = "DELETE FROM apuper WHERE ConceptoAPP = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", idConcepto)
                cmdMdb1cr.ExecuteNonQuery()

                ' D. Tabla: presupuesto
                cmdMdb1cr.CommandText = "DELETE FROM presupuesto WHERE ConceptoPRE = ?"
                cmdMdb1cr.Parameters.Clear()
                cmdMdb1cr.Parameters.AddWithValue("?", idConcepto)
                cmdMdb1cr.ExecuteNonQuery()

                ' Un único mensaje final de éxito limpio, sin interrumpir con cuatro ventanas seguidas
                MessageBox.Show(resManager.GetString("ConceptoYRegistrosEliminados"),
                resManager.GetString("$this.Text"),
                MessageBoxButtons.OK,
                MessageBoxIcon.Information)
                Me.Close() ' Cierra el formulario modal con éxito
            Catch ex As Exception
                MessageBox.Show(resManager.GetString("ErrorConceptoYRegistrosEliminados") & ": " & vbNewLine & ex.Message,
                resManager.GetString("Error"),
                MessageBoxButtons.OK,
                MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub BtnCancelar_Click(sender As Object, e As EventArgs) Handles BtnCancelar.Click
        Me.Close()
    End Sub

    Private Sub Main_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
        ' Se verifica si la razón para cerrar es la 3, es decir, el botón X.
        If e.CloseReason = 3 Then
            e.Cancel = False ' NO Se cancela la solicitud de cerrar
        End If
    End Sub

End Class