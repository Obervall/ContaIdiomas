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
		Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(AnalisisGastos))
		Dim ChartArea4 As System.Windows.Forms.DataVisualization.Charting.ChartArea = New System.Windows.Forms.DataVisualization.Charting.ChartArea()
		Dim Legend4 As System.Windows.Forms.DataVisualization.Charting.Legend = New System.Windows.Forms.DataVisualization.Charting.Legend()
		Dim Series4 As System.Windows.Forms.DataVisualization.Charting.Series = New System.Windows.Forms.DataVisualization.Charting.Series()
		Dim ChartArea5 As System.Windows.Forms.DataVisualization.Charting.ChartArea = New System.Windows.Forms.DataVisualization.Charting.ChartArea()
		Dim Legend5 As System.Windows.Forms.DataVisualization.Charting.Legend = New System.Windows.Forms.DataVisualization.Charting.Legend()
		Dim Series5 As System.Windows.Forms.DataVisualization.Charting.Series = New System.Windows.Forms.DataVisualization.Charting.Series()
		Dim ChartArea6 As System.Windows.Forms.DataVisualization.Charting.ChartArea = New System.Windows.Forms.DataVisualization.Charting.ChartArea()
		Dim Legend6 As System.Windows.Forms.DataVisualization.Charting.Legend = New System.Windows.Forms.DataVisualization.Charting.Legend()
		Dim Series6 As System.Windows.Forms.DataVisualization.Charting.Series = New System.Windows.Forms.DataVisualization.Charting.Series()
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
		Me.NudColumnas = New System.Windows.Forms.NumericUpDown()
		Me.LblCantidadColumnas = New System.Windows.Forms.Label()
		Me.LblClasificacion = New System.Windows.Forms.Label()
		Me.CmbClasificacion = New System.Windows.Forms.ComboBox()
		Me.BtnSalir = New System.Windows.Forms.Button()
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
		CType(Me.NudColumnas, System.ComponentModel.ISupportInitialize).BeginInit()
		CType(Me.Chart2, System.ComponentModel.ISupportInitialize).BeginInit()
		CType(Me.Chart1, System.ComponentModel.ISupportInitialize).BeginInit()
		CType(Me.Chart3, System.ComponentModel.ISupportInitialize).BeginInit()
		Me.SuspendLayout()
		'
		'CmbEjercicio
		'
		Me.CmbEjercicio.FormattingEnabled = True
		resources.ApplyResources(Me.CmbEjercicio, "CmbEjercicio")
		Me.CmbEjercicio.Name = "CmbEjercicio"
		'
		'CmbMes
		'
		Me.CmbMes.FormattingEnabled = True
		resources.ApplyResources(Me.CmbMes, "CmbMes")
		Me.CmbMes.Name = "CmbMes"
		'
		'CmbCuenta
		'
		Me.CmbCuenta.FormattingEnabled = True
		resources.ApplyResources(Me.CmbCuenta, "CmbCuenta")
		Me.CmbCuenta.Name = "CmbCuenta"
		'
		'BtnActualizar
		'
		resources.ApplyResources(Me.BtnActualizar, "BtnActualizar")
		Me.BtnActualizar.Name = "BtnActualizar"
		Me.BtnActualizar.UseVisualStyleBackColor = True
		'
		'GroupBox1
		'
		Me.GroupBox1.Controls.Add(Me.LblSubGastosPeriodo)
		Me.GroupBox1.Controls.Add(Me.LblSumaGastos)
		resources.ApplyResources(Me.GroupBox1, "GroupBox1")
		Me.GroupBox1.Name = "GroupBox1"
		Me.GroupBox1.TabStop = False
		'
		'LblSubGastosPeriodo
		'
		resources.ApplyResources(Me.LblSubGastosPeriodo, "LblSubGastosPeriodo")
		Me.LblSubGastosPeriodo.Name = "LblSubGastosPeriodo"
		'
		'LblSumaGastos
		'
		resources.ApplyResources(Me.LblSumaGastos, "LblSumaGastos")
		Me.LblSumaGastos.Name = "LblSumaGastos"
		'
		'GroupBox2
		'
		Me.GroupBox2.Controls.Add(Me.LblSubRitmoGasto)
		Me.GroupBox2.Controls.Add(Me.LblMediaMensual)
		resources.ApplyResources(Me.GroupBox2, "GroupBox2")
		Me.GroupBox2.Name = "GroupBox2"
		Me.GroupBox2.TabStop = False
		'
		'LblSubRitmoGasto
		'
		resources.ApplyResources(Me.LblSubRitmoGasto, "LblSubRitmoGasto")
		Me.LblSubRitmoGasto.Name = "LblSubRitmoGasto"
		'
		'LblMediaMensual
		'
		resources.ApplyResources(Me.LblMediaMensual, "LblMediaMensual")
		Me.LblMediaMensual.Name = "LblMediaMensual"
		'
		'GroupBox3
		'
		Me.GroupBox3.Controls.Add(Me.LblSubTasaAhorro)
		Me.GroupBox3.Controls.Add(Me.LblTasaAhorro)
		resources.ApplyResources(Me.GroupBox3, "GroupBox3")
		Me.GroupBox3.Name = "GroupBox3"
		Me.GroupBox3.TabStop = False
		'
		'LblSubTasaAhorro
		'
		resources.ApplyResources(Me.LblSubTasaAhorro, "LblSubTasaAhorro")
		Me.LblSubTasaAhorro.Name = "LblSubTasaAhorro"
		'
		'LblTasaAhorro
		'
		resources.ApplyResources(Me.LblTasaAhorro, "LblTasaAhorro")
		Me.LblTasaAhorro.Name = "LblTasaAhorro"
		'
		'GroupBox4
		'
		Me.GroupBox4.Controls.Add(Me.LblSubMayorGasto)
		Me.GroupBox4.Controls.Add(Me.LblMayorGasto)
		resources.ApplyResources(Me.GroupBox4, "GroupBox4")
		Me.GroupBox4.Name = "GroupBox4"
		Me.GroupBox4.TabStop = False
		'
		'LblSubMayorGasto
		'
		resources.ApplyResources(Me.LblSubMayorGasto, "LblSubMayorGasto")
		Me.LblSubMayorGasto.Name = "LblSubMayorGasto"
		'
		'LblMayorGasto
		'
		resources.ApplyResources(Me.LblMayorGasto, "LblMayorGasto")
		Me.LblMayorGasto.Name = "LblMayorGasto"
		'
		'GroupBox5
		'
		Me.GroupBox5.Controls.Add(Me.NudColumnas)
		Me.GroupBox5.Controls.Add(Me.LblCantidadColumnas)
		Me.GroupBox5.Controls.Add(Me.LblClasificacion)
		Me.GroupBox5.Controls.Add(Me.CmbClasificacion)
		Me.GroupBox5.Controls.Add(Me.BtnSalir)
		Me.GroupBox5.Controls.Add(Me.LblCuentaBancaria)
		Me.GroupBox5.Controls.Add(Me.LblMes)
		Me.GroupBox5.Controls.Add(Me.LblEjercicio)
		Me.GroupBox5.Controls.Add(Me.CmbMes)
		Me.GroupBox5.Controls.Add(Me.CmbEjercicio)
		Me.GroupBox5.Controls.Add(Me.CmbCuenta)
		Me.GroupBox5.Controls.Add(Me.BtnActualizar)
		resources.ApplyResources(Me.GroupBox5, "GroupBox5")
		Me.GroupBox5.Name = "GroupBox5"
		Me.GroupBox5.TabStop = False
		'
		'NudColumnas
		'
		resources.ApplyResources(Me.NudColumnas, "NudColumnas")
		Me.NudColumnas.Maximum = New Decimal(New Integer() {25, 0, 0, 0})
		Me.NudColumnas.Minimum = New Decimal(New Integer() {3, 0, 0, 0})
		Me.NudColumnas.Name = "NudColumnas"
		Me.NudColumnas.Value = New Decimal(New Integer() {10, 0, 0, 0})
		'
		'LblCantidadColumnas
		'
		resources.ApplyResources(Me.LblCantidadColumnas, "LblCantidadColumnas")
		Me.LblCantidadColumnas.Name = "LblCantidadColumnas"
		'
		'LblClasificacion
		'
		resources.ApplyResources(Me.LblClasificacion, "LblClasificacion")
		Me.LblClasificacion.Name = "LblClasificacion"
		'
		'CmbClasificacion
		'
		Me.CmbClasificacion.FormattingEnabled = True
		resources.ApplyResources(Me.CmbClasificacion, "CmbClasificacion")
		Me.CmbClasificacion.Name = "CmbClasificacion"
		'
		'BtnSalir
		'
		resources.ApplyResources(Me.BtnSalir, "BtnSalir")
		Me.BtnSalir.Name = "BtnSalir"
		Me.BtnSalir.UseVisualStyleBackColor = True
		'
		'LblCuentaBancaria
		'
		resources.ApplyResources(Me.LblCuentaBancaria, "LblCuentaBancaria")
		Me.LblCuentaBancaria.Name = "LblCuentaBancaria"
		'
		'LblMes
		'
		resources.ApplyResources(Me.LblMes, "LblMes")
		Me.LblMes.Name = "LblMes"
		'
		'LblEjercicio
		'
		resources.ApplyResources(Me.LblEjercicio, "LblEjercicio")
		Me.LblEjercicio.Name = "LblEjercicio"
		'
		'Chart2
		'
		ChartArea4.Name = "ChartArea1"
		Me.Chart2.ChartAreas.Add(ChartArea4)
		Legend4.Name = "Legend1"
		Me.Chart2.Legends.Add(Legend4)
		resources.ApplyResources(Me.Chart2, "Chart2")
		Me.Chart2.Name = "Chart2"
		Series4.ChartArea = "ChartArea1"
		Series4.Legend = "Legend1"
		Series4.Name = "Series1"
		Me.Chart2.Series.Add(Series4)
		'
		'Chart1
		'
		ChartArea5.Name = "ChartArea1"
		Me.Chart1.ChartAreas.Add(ChartArea5)
		Legend5.Name = "Legend1"
		Me.Chart1.Legends.Add(Legend5)
		resources.ApplyResources(Me.Chart1, "Chart1")
		Me.Chart1.Name = "Chart1"
		Series5.ChartArea = "ChartArea1"
		Series5.Legend = "Legend1"
		Series5.Name = "Series1"
		Me.Chart1.Series.Add(Series5)
		'
		'Chart3
		'
		ChartArea6.Name = "ChartArea1"
		Me.Chart3.ChartAreas.Add(ChartArea6)
		Legend6.Name = "Legend1"
		Me.Chart3.Legends.Add(Legend6)
		resources.ApplyResources(Me.Chart3, "Chart3")
		Me.Chart3.Name = "Chart3"
		Series6.ChartArea = "ChartArea1"
		Series6.Legend = "Legend1"
		Series6.Name = "Series1"
		Me.Chart3.Series.Add(Series6)
		'
		'AnalisisGastos
		'
		Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None
		resources.ApplyResources(Me, "$this")
		Me.Controls.Add(Me.Chart3)
		Me.Controls.Add(Me.Chart1)
		Me.Controls.Add(Me.Chart2)
		Me.Controls.Add(Me.GroupBox5)
		Me.Controls.Add(Me.GroupBox4)
		Me.Controls.Add(Me.GroupBox3)
		Me.Controls.Add(Me.GroupBox2)
		Me.Controls.Add(Me.GroupBox1)
		Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle
		Me.MaximizeBox = False
		Me.MinimizeBox = False
		Me.Name = "AnalisisGastos"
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
		CType(Me.NudColumnas, System.ComponentModel.ISupportInitialize).EndInit()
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
	Friend WithEvents BtnSalir As Windows.Forms.Button
	Friend WithEvents LblClasificacion As Windows.Forms.Label
	Friend WithEvents CmbClasificacion As Windows.Forms.ComboBox
	Friend WithEvents LblCantidadColumnas As Windows.Forms.Label
	Friend WithEvents NudColumnas As Windows.Forms.NumericUpDown
End Class
