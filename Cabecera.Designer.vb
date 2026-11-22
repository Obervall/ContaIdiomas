<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Cabecera
	Inherits System.Windows.Forms.Form

	'Form reemplaza a Dispose para limpiar la lista de componentes.
	<System.Diagnostics.DebuggerNonUserCode()> _
	Protected Overrides Sub Dispose(ByVal disposing As Boolean)
		Try
			If disposing AndAlso components IsNot Nothing Then
				components.Dispose()
			End If
		Finally
			MyBase.Dispose(disposing)
		End Try
	End Sub

	'Requerido por el Diseñador de Windows Forms
	Private components As System.ComponentModel.IContainer

	'NOTA: el Diseñador de Windows Forms necesita el siguiente procedimiento
	'Se puede modificar usando el Diseñador de Windows Forms.  
	'No lo modifique con el editor de código.
	<System.Diagnostics.DebuggerStepThrough()> _
	Private Sub InitializeComponent()
		Dim DataGridViewCellStyle6 As System.Windows.Forms.DataGridViewCellStyle = New System.Windows.Forms.DataGridViewCellStyle()
		Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(Cabecera))
		Me.DgvUsuarios = New System.Windows.Forms.DataGridView()
		Me.LblTitulo = New System.Windows.Forms.Label()
		Me.BtnSalir = New System.Windows.Forms.Button()
		CType(Me.DgvUsuarios, System.ComponentModel.ISupportInitialize).BeginInit()
		Me.SuspendLayout()
		'
		'DgvUsuarios
		'
		Me.DgvUsuarios.AllowUserToAddRows = False
		Me.DgvUsuarios.AllowUserToDeleteRows = False
		Me.DgvUsuarios.AllowUserToResizeRows = False
		DataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft
		DataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control
		DataGridViewCellStyle6.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
		DataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText
		DataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Info
		DataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText
		DataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.[True]
		Me.DgvUsuarios.ColumnHeadersDefaultCellStyle = DataGridViewCellStyle6
		Me.DgvUsuarios.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
		resources.ApplyResources(Me.DgvUsuarios, "DgvUsuarios")
		Me.DgvUsuarios.Name = "DgvUsuarios"
		Me.DgvUsuarios.ReadOnly = True
		Me.DgvUsuarios.RowTemplate.Height = 24
		'
		'LblTitulo
		'
		Me.LblTitulo.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
		resources.ApplyResources(Me.LblTitulo, "LblTitulo")
		Me.LblTitulo.Name = "LblTitulo"
		'
		'BtnSalir
		'
		resources.ApplyResources(Me.BtnSalir, "BtnSalir")
		Me.BtnSalir.Name = "BtnSalir"
		Me.BtnSalir.UseVisualStyleBackColor = True
		'
		'Cabecera
		'
		resources.ApplyResources(Me, "$this")
		Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
		Me.Controls.Add(Me.BtnSalir)
		Me.Controls.Add(Me.LblTitulo)
		Me.Controls.Add(Me.DgvUsuarios)
		Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
		Me.MaximizeBox = False
		Me.MinimizeBox = False
		Me.Name = "Cabecera"
		CType(Me.DgvUsuarios, System.ComponentModel.ISupportInitialize).EndInit()
		Me.ResumeLayout(False)

	End Sub

	Friend WithEvents DgvUsuarios As Windows.Forms.DataGridView
	Friend WithEvents LblTitulo As Windows.Forms.Label
	Friend WithEvents BtnSalir As Windows.Forms.Button
End Class
