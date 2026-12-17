<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class AnalisisGastos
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
		Dim ChartArea4 As System.Windows.Forms.DataVisualization.Charting.ChartArea = New System.Windows.Forms.DataVisualization.Charting.ChartArea()
		Dim Legend4 As System.Windows.Forms.DataVisualization.Charting.Legend = New System.Windows.Forms.DataVisualization.Charting.Legend()
		Dim Series4 As System.Windows.Forms.DataVisualization.Charting.Series = New System.Windows.Forms.DataVisualization.Charting.Series()
		Dim ChartArea5 As System.Windows.Forms.DataVisualization.Charting.ChartArea = New System.Windows.Forms.DataVisualization.Charting.ChartArea()
		Dim Legend5 As System.Windows.Forms.DataVisualization.Charting.Legend = New System.Windows.Forms.DataVisualization.Charting.Legend()
		Dim Series5 As System.Windows.Forms.DataVisualization.Charting.Series = New System.Windows.Forms.DataVisualization.Charting.Series()
		Dim ChartArea6 As System.Windows.Forms.DataVisualization.Charting.ChartArea = New System.Windows.Forms.DataVisualization.Charting.ChartArea()
		Dim Legend6 As System.Windows.Forms.DataVisualization.Charting.Legend = New System.Windows.Forms.DataVisualization.Charting.Legend()
		Dim Series6 As System.Windows.Forms.DataVisualization.Charting.Series = New System.Windows.Forms.DataVisualization.Charting.Series()
		Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(AnalisisGastos))
		Me.CmbEjercicio = New System.Windows.Forms.ComboBox()
		Me.CmbMes = New System.Windows.Forms.ComboBox()
		Me.CmbCuenta = New System.Windows.Forms.ComboBox()
		Me.BtnActualizar = New System.Windows.Forms.Button()
		Me.GroupBox1 = New System.Windows.Forms.GroupBox()
		Me.LblSubGastosPeriodo = New System.Windows.Forms.Label()
		Me.LblSumaGastos = New System.Windows.Forms.Label()
		Me.GroupBox2 = New System.Windows.Forms.GroupBox()
		Me.LblSubRitmoGasto = New System.Windows.Forms.Label()
		Me.LblMediaMensual = New System.Windows.Forms.Label()
		Me.GroupBox3 = New System.Windows.Forms.GroupBox()
		Me.LblSubTasaAhorro = New System.Windows.Forms.Label()
		Me.LblTasaAhorro = New System.Windows.Forms.Label()
		Me.GroupBox4 = New System.Windows.Forms.GroupBox()
		Me.LblSubMayorGasto = New System.Windows.Forms.Label()
		Me.LblMayorGasto = New System.Windows.Forms.Label()
		Me.GroupBox5 = New System.Windows.Forms.GroupBox()
		Me.LblCuentaBancaria = New System.Windows.Forms.Label()
		Me.LblMes = New System.Windows.Forms.Label()
		Me.LblEjercicio = New System.Windows.Forms.Label()
		Me.Chart2 = New System.Windows.Forms.DataVisualization.Charting.Chart()
		Me.Chart1 = New System.Windows.Forms.DataVisualization.Charting.Chart()
		Me.Chart3 = New System.Windows.Forms.DataVisualization.Charting.Chart()
		Me.GroupBox1.SuspendLayout()
		Me.GroupBox2.SuspendLayout()
		Me.GroupBox3.SuspendLayout()
		Me.GroupBox4.SuspendLayout()
		Me.GroupBox5.SuspendLayout()
		CType(Me.Chart2, System.ComponentModel.ISupportInitialize).BeginInit()
		CType(Me.Chart1, System.ComponentModel.ISupportInitialize).BeginInit()
		CType(Me.Chart3, System.ComponentModel.ISupportInitialize).BeginInit()
		Me.SuspendLayout()
		'
		'CmbEjercicio
		'
		Me.CmbEjercicio.FormattingEnabled = True
		Me.CmbEjercicio.Location = New System.Drawing.Point(20, 54)
		Me.CmbEjercicio.Name = "CmbEjercicio"
		Me.CmbEjercicio.Size = New System.Drawing.Size(227, 24)
		Me.CmbEjercicio.TabIndex = 0
		'
		'CmbMes
		'
		Me.CmbMes.FormattingEnabled = True
		Me.CmbMes.Location = New System.Drawing.Point(253, 54)
		Me.CmbMes.Name = "CmbMes"
		Me.CmbMes.Size = New System.Drawing.Size(227, 24)
		Me.CmbMes.TabIndex = 1
		'
		'CmbCuenta
		'
		Me.CmbCuenta.FormattingEnabled = True
		Me.CmbCuenta.Location = New System.Drawing.Point(486, 54)
		Me.CmbCuenta.Name = "CmbCuenta"
		Me.CmbCuenta.Size = New System.Drawing.Size(227, 24)
		Me.CmbCuenta.TabIndex = 2
		'
		'BtnActualizar
		'
		Me.BtnActualizar.Location = New System.Drawing.Point(744, 51)
		Me.BtnActualizar.Name = "BtnActualizar"
		Me.BtnActualizar.Size = New System.Drawing.Size(242, 27)
		Me.BtnActualizar.TabIndex = 3
		Me.BtnActualizar.Text = "Actualizar/Limpiar"
		Me.BtnActualizar.UseVisualStyleBackColor = True
		'
		'GroupBox1
		'
		Me.GroupBox1.Controls.Add(Me.LblSubGastosPeriodo)
		Me.GroupBox1.Controls.Add(Me.LblSumaGastos)
		Me.GroupBox1.Location = New System.Drawing.Point(50, 167)
		Me.GroupBox1.Name = "GroupBox1"
		Me.GroupBox1.Size = New System.Drawing.Size(275, 118)
		Me.GroupBox1.TabIndex = 4
		Me.GroupBox1.TabStop = False
		Me.GroupBox1.Text = "Gastos del Periodo"
		'
		'LblSubGastosPeriodo
		'
		Me.LblSubGastosPeriodo.AutoSize = True
		Me.LblSubGastosPeriodo.Location = New System.Drawing.Point(19, 89)
		Me.LblSubGastosPeriodo.Name = "LblSubGastosPeriodo"
		Me.LblSubGastosPeriodo.Size = New System.Drawing.Size(205, 16)
		Me.LblSubGastosPeriodo.TabIndex = 6
		Me.LblSubGastosPeriodo.Text = "Comparativa vs mes/año anterior"
		'
		'LblSumaGastos
		'
		Me.LblSumaGastos.AutoSize = True
		Me.LblSumaGastos.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
		Me.LblSumaGastos.Location = New System.Drawing.Point(17, 40)
		Me.LblSumaGastos.Name = "LblSumaGastos"
		Me.LblSumaGastos.Size = New System.Drawing.Size(114, 25)
		Me.LblSumaGastos.TabIndex = 5
		Me.LblSumaGastos.Text = "2.700,00 €"
		'
		'GroupBox2
		'
		Me.GroupBox2.Controls.Add(Me.LblSubRitmoGasto)
		Me.GroupBox2.Controls.Add(Me.LblMediaMensual)
		Me.GroupBox2.Location = New System.Drawing.Point(331, 167)
		Me.GroupBox2.Name = "GroupBox2"
		Me.GroupBox2.Size = New System.Drawing.Size(275, 118)
		Me.GroupBox2.TabIndex = 5
		Me.GroupBox2.TabStop = False
		Me.GroupBox2.Text = "Media Mensual (6m)"
		'
		'LblSubRitmoGasto
		'
		Me.LblSubRitmoGasto.AutoSize = True
		Me.LblSubRitmoGasto.Location = New System.Drawing.Point(6, 89)
		Me.LblSubRitmoGasto.Name = "LblSubRitmoGasto"
		Me.LblSubRitmoGasto.Size = New System.Drawing.Size(148, 16)
		Me.LblSubRitmoGasto.TabIndex = 7
		Me.LblSubRitmoGasto.Text = "Ritmo habitual de gasto"
		'
		'LblMediaMensual
		'
		Me.LblMediaMensual.AutoSize = True
		Me.LblMediaMensual.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
		Me.LblMediaMensual.Location = New System.Drawing.Point(6, 40)
		Me.LblMediaMensual.Name = "LblMediaMensual"
		Me.LblMediaMensual.Size = New System.Drawing.Size(114, 25)
		Me.LblMediaMensual.TabIndex = 6
		Me.LblMediaMensual.Text = "2.700,00 €"
		'
		'GroupBox3
		'
		Me.GroupBox3.Controls.Add(Me.LblSubTasaAhorro)
		Me.GroupBox3.Controls.Add(Me.LblTasaAhorro)
		Me.GroupBox3.Location = New System.Drawing.Point(612, 167)
		Me.GroupBox3.Name = "GroupBox3"
		Me.GroupBox3.Size = New System.Drawing.Size(275, 118)
		Me.GroupBox3.TabIndex = 5
		Me.GroupBox3.TabStop = False
		Me.GroupBox3.Text = "Tasa de Ahorro"
		'
		'LblSubTasaAhorro
		'
		Me.LblSubTasaAhorro.AutoSize = True
		Me.LblSubTasaAhorro.Location = New System.Drawing.Point(8, 89)
		Me.LblSubTasaAhorro.Name = "LblSubTasaAhorro"
		Me.LblSubTasaAhorro.Size = New System.Drawing.Size(133, 16)
		Me.LblSubTasaAhorro.TabIndex = 8
		Me.LblSubTasaAhorro.Text = "Ratio Gasto / Ingreso"
		'
		'LblTasaAhorro
		'
		Me.LblTasaAhorro.AutoSize = True
		Me.LblTasaAhorro.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
		Me.LblTasaAhorro.Location = New System.Drawing.Point(6, 40)
		Me.LblTasaAhorro.Name = "LblTasaAhorro"
		Me.LblTasaAhorro.Size = New System.Drawing.Size(114, 25)
		Me.LblTasaAhorro.TabIndex = 6
		Me.LblTasaAhorro.Text = "2.700,00 €"
		'
		'GroupBox4
		'
		Me.GroupBox4.Controls.Add(Me.LblSubMayorGasto)
		Me.GroupBox4.Controls.Add(Me.LblMayorGasto)
		Me.GroupBox4.Location = New System.Drawing.Point(893, 167)
		Me.GroupBox4.Name = "GroupBox4"
		Me.GroupBox4.Size = New System.Drawing.Size(275, 118)
		Me.GroupBox4.TabIndex = 5
		Me.GroupBox4.TabStop = False
		Me.GroupBox4.Text = "Mayor Gasto"
		'
		'LblSubMayorGasto
		'
		Me.LblSubMayorGasto.AutoSize = True
		Me.LblSubMayorGasto.Location = New System.Drawing.Point(10, 89)
		Me.LblSubMayorGasto.Name = "LblSubMayorGasto"
		Me.LblSubMayorGasto.Size = New System.Drawing.Size(119, 16)
		Me.LblSubMayorGasto.TabIndex = 9
		Me.LblSubMayorGasto.Text = "Peso sobre el total"
		'
		'LblMayorGasto
		'
		Me.LblMayorGasto.AutoSize = True
		Me.LblMayorGasto.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
		Me.LblMayorGasto.Location = New System.Drawing.Point(6, 40)
		Me.LblMayorGasto.Name = "LblMayorGasto"
		Me.LblMayorGasto.Size = New System.Drawing.Size(135, 25)
		Me.LblMayorGasto.TabIndex = 7
		Me.LblMayorGasto.Text = "Mayor Gasto"
		'
		'GroupBox5
		'
		Me.GroupBox5.Controls.Add(Me.LblCuentaBancaria)
		Me.GroupBox5.Controls.Add(Me.LblMes)
		Me.GroupBox5.Controls.Add(Me.LblEjercicio)
		Me.GroupBox5.Controls.Add(Me.CmbMes)
		Me.GroupBox5.Controls.Add(Me.CmbEjercicio)
		Me.GroupBox5.Controls.Add(Me.CmbCuenta)
		Me.GroupBox5.Controls.Add(Me.BtnActualizar)
		Me.GroupBox5.Location = New System.Drawing.Point(50, 26)
		Me.GroupBox5.Name = "GroupBox5"
		Me.GroupBox5.Size = New System.Drawing.Size(1007, 96)
		Me.GroupBox5.TabIndex = 5
		Me.GroupBox5.TabStop = False
		Me.GroupBox5.Text = "Gastos del Periodo"
		'
		'LblCuentaBancaria
		'
		Me.LblCuentaBancaria.AutoSize = True
		Me.LblCuentaBancaria.Location = New System.Drawing.Point(483, 35)
		Me.LblCuentaBancaria.Name = "LblCuentaBancaria"
		Me.LblCuentaBancaria.Size = New System.Drawing.Size(106, 16)
		Me.LblCuentaBancaria.TabIndex = 6
		Me.LblCuentaBancaria.Text = "Cuenta Bancaria"
		'
		'LblMes
		'
		Me.LblMes.AutoSize = True
		Me.LblMes.Location = New System.Drawing.Point(250, 35)
		Me.LblMes.Name = "LblMes"
		Me.LblMes.Size = New System.Drawing.Size(33, 16)
		Me.LblMes.TabIndex = 5
		Me.LblMes.Text = "Mes"
		'
		'LblEjercicio
		'
		Me.LblEjercicio.AutoSize = True
		Me.LblEjercicio.Location = New System.Drawing.Point(17, 35)
		Me.LblEjercicio.Name = "LblEjercicio"
		Me.LblEjercicio.Size = New System.Drawing.Size(59, 16)
		Me.LblEjercicio.TabIndex = 4
		Me.LblEjercicio.Text = "Ejercicio"
		'
		'Chart2
		'
		ChartArea4.Name = "ChartArea1"
		Me.Chart2.ChartAreas.Add(ChartArea4)
		Legend4.Name = "Legend1"
		Me.Chart2.Legends.Add(Legend4)
		Me.Chart2.Location = New System.Drawing.Point(464, 313)
		Me.Chart2.Name = "Chart2"
		Series4.ChartArea = "ChartArea1"
		Series4.Legend = "Legend1"
		Series4.Name = "Series1"
		Me.Chart2.Series.Add(Series4)
		Me.Chart2.Size = New System.Drawing.Size(400, 400)
		Me.Chart2.TabIndex = 7
		Me.Chart2.Text = "Chart2"
		'
		'Chart1
		'
		ChartArea5.Name = "ChartArea1"
		Me.Chart1.ChartAreas.Add(ChartArea5)
		Legend5.Name = "Legend1"
		Me.Chart1.Legends.Add(Legend5)
		Me.Chart1.Location = New System.Drawing.Point(58, 313)
		Me.Chart1.Name = "Chart1"
		Series5.ChartArea = "ChartArea1"
		Series5.Legend = "Legend1"
		Series5.Name = "Series1"
		Me.Chart1.Series.Add(Series5)
		Me.Chart1.Size = New System.Drawing.Size(400, 400)
		Me.Chart1.TabIndex = 8
		Me.Chart1.Text = "Chart1"
		'
		'Chart3
		'
		ChartArea6.Name = "ChartArea1"
		Me.Chart3.ChartAreas.Add(ChartArea6)
		Legend6.Name = "Legend1"
		Me.Chart3.Legends.Add(Legend6)
		Me.Chart3.Location = New System.Drawing.Point(870, 313)
		Me.Chart3.Name = "Chart3"
		Series6.ChartArea = "ChartArea1"
		Series6.Legend = "Legend1"
		Series6.Name = "Series1"
		Me.Chart3.Series.Add(Series6)
		Me.Chart3.Size = New System.Drawing.Size(400, 400)
		Me.Chart3.TabIndex = 9
		Me.Chart3.Text = "Chart3"
		'
		'AnalisisGastos
		'
		Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 16.0!)
		Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
		Me.ClientSize = New System.Drawing.Size(1375, 724)
		Me.Controls.Add(Me.Chart3)
		Me.Controls.Add(Me.Chart1)
		Me.Controls.Add(Me.Chart2)
		Me.Controls.Add(Me.GroupBox5)
		Me.Controls.Add(Me.GroupBox4)
		Me.Controls.Add(Me.GroupBox3)
		Me.Controls.Add(Me.GroupBox2)
		Me.Controls.Add(Me.GroupBox1)
		Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
		Me.Name = "AnalisisGastos"
		Me.Text = "Analisis Gastos"
		Me.GroupBox1.ResumeLayout(False)
		Me.GroupBox1.PerformLayout()
		Me.GroupBox2.ResumeLayout(False)
		Me.GroupBox2.PerformLayout()
		Me.GroupBox3.ResumeLayout(False)
		Me.GroupBox3.PerformLayout()
		Me.GroupBox4.ResumeLayout(False)
		Me.GroupBox4.PerformLayout()
		Me.GroupBox5.ResumeLayout(False)
		Me.GroupBox5.PerformLayout()
		CType(Me.Chart2, System.ComponentModel.ISupportInitialize).EndInit()
		CType(Me.Chart1, System.ComponentModel.ISupportInitialize).EndInit()
		CType(Me.Chart3, System.ComponentModel.ISupportInitialize).EndInit()
		Me.ResumeLayout(False)

	End Sub

	Friend WithEvents CmbEjercicio As Windows.Forms.ComboBox
	Friend WithEvents CmbMes As Windows.Forms.ComboBox
	Friend WithEvents CmbCuenta As Windows.Forms.ComboBox
	Friend WithEvents BtnActualizar As Windows.Forms.Button
	Friend WithEvents GroupBox1 As Windows.Forms.GroupBox
	Friend WithEvents GroupBox2 As Windows.Forms.GroupBox
	Friend WithEvents GroupBox3 As Windows.Forms.GroupBox
	Friend WithEvents GroupBox4 As Windows.Forms.GroupBox
	Friend WithEvents GroupBox5 As Windows.Forms.GroupBox
	Friend WithEvents LblMes As Windows.Forms.Label
	Friend WithEvents LblEjercicio As Windows.Forms.Label
	Friend WithEvents LblCuentaBancaria As Windows.Forms.Label
	Friend WithEvents LblSubGastosPeriodo As Windows.Forms.Label
	Friend WithEvents LblSumaGastos As Windows.Forms.Label
	Friend WithEvents LblMediaMensual As Windows.Forms.Label
	Friend WithEvents LblTasaAhorro As Windows.Forms.Label
	Friend WithEvents LblSubRitmoGasto As Windows.Forms.Label
	Friend WithEvents LblSubTasaAhorro As Windows.Forms.Label
	Friend WithEvents LblMayorGasto As Windows.Forms.Label
	Friend WithEvents LblSubMayorGasto As Windows.Forms.Label
	Friend WithEvents Chart2 As Windows.Forms.DataVisualization.Charting.Chart
	Friend WithEvents Chart1 As Windows.Forms.DataVisualization.Charting.Chart
	Friend WithEvents Chart3 As Windows.Forms.DataVisualization.Charting.Chart
End Class
