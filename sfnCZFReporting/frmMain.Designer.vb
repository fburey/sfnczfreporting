<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class frmReport
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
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

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(frmReport))
        Me.mcntrForm = New System.Windows.Forms.SplitContainer()
        Me.mtvwForm = New System.Windows.Forms.TreeView()
        Me.mimglstForm = New System.Windows.Forms.ImageList(Me.components)
        Me.mBtnAcerca = New System.Windows.Forms.Button()
        Me.mlbMes = New System.Windows.Forms.ListBox()
        Me.mBtnClosed = New System.Windows.Forms.Button()
        Me.mBtnPrint = New System.Windows.Forms.Button()
        Me.mtxtYear = New System.Windows.Forms.MaskedTextBox()
        Me.mlblMes = New System.Windows.Forms.Label()
        Me.mlblYear = New System.Windows.Forms.Label()
        Me.tipForm = New System.Windows.Forms.ToolTip(Me.components)
        Me.mcntrForm.Panel1.SuspendLayout()
        Me.mcntrForm.Panel2.SuspendLayout()
        Me.mcntrForm.SuspendLayout()
        Me.SuspendLayout()
        '
        'mcntrForm
        '
        Me.mcntrForm.Dock = System.Windows.Forms.DockStyle.Fill
        Me.mcntrForm.Location = New System.Drawing.Point(0, 0)
        Me.mcntrForm.Name = "mcntrForm"
        '
        'mcntrForm.Panel1
        '
        Me.mcntrForm.Panel1.Controls.Add(Me.mtvwForm)
        '
        'mcntrForm.Panel2
        '
        Me.mcntrForm.Panel2.Controls.Add(Me.mBtnAcerca)
        Me.mcntrForm.Panel2.Controls.Add(Me.mlbMes)
        Me.mcntrForm.Panel2.Controls.Add(Me.mBtnClosed)
        Me.mcntrForm.Panel2.Controls.Add(Me.mBtnPrint)
        Me.mcntrForm.Panel2.Controls.Add(Me.mtxtYear)
        Me.mcntrForm.Panel2.Controls.Add(Me.mlblMes)
        Me.mcntrForm.Panel2.Controls.Add(Me.mlblYear)
        Me.mcntrForm.Size = New System.Drawing.Size(517, 379)
        Me.mcntrForm.SplitterDistance = 275
        Me.mcntrForm.TabIndex = 0
        '
        'mtvwForm
        '
        Me.mtvwForm.Dock = System.Windows.Forms.DockStyle.Fill
        Me.mtvwForm.ImageIndex = 0
        Me.mtvwForm.ImageList = Me.mimglstForm
        Me.mtvwForm.Location = New System.Drawing.Point(0, 0)
        Me.mtvwForm.Name = "mtvwForm"
        Me.mtvwForm.SelectedImageIndex = 0
        Me.mtvwForm.Size = New System.Drawing.Size(275, 379)
        Me.mtvwForm.TabIndex = 0
        '
        'mimglstForm
        '
        Me.mimglstForm.ImageStream = CType(resources.GetObject("mimglstForm.ImageStream"), System.Windows.Forms.ImageListStreamer)
        Me.mimglstForm.TransparentColor = System.Drawing.Color.Transparent
        Me.mimglstForm.Images.SetKeyName(0, "report1_tb.png")
        Me.mimglstForm.Images.SetKeyName(1, "report2_tb.png")
        '
        'mBtnAcerca
        '
        Me.mBtnAcerca.Anchor = CType((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.mBtnAcerca.Location = New System.Drawing.Point(11, 332)
        Me.mBtnAcerca.Name = "mBtnAcerca"
        Me.mBtnAcerca.Size = New System.Drawing.Size(87, 23)
        Me.mBtnAcerca.TabIndex = 6
        Me.mBtnAcerca.Text = "Acerca de..."
        Me.tipForm.SetToolTip(Me.mBtnAcerca, "Acerca de...")
        Me.mBtnAcerca.UseVisualStyleBackColor = True
        '
        'mlbMes
        '
        Me.mlbMes.FormattingEnabled = True
        Me.mlbMes.Items.AddRange(New Object() {"Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"})
        Me.mlbMes.Location = New System.Drawing.Point(10, 76)
        Me.mlbMes.Name = "mlbMes"
        Me.mlbMes.Size = New System.Drawing.Size(157, 173)
        Me.mlbMes.TabIndex = 3
        '
        'mBtnClosed
        '
        Me.mBtnClosed.Anchor = CType((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.mBtnClosed.Image = Global.sfnCZFReporting.My.Resources.Resources.btnexit
        Me.mBtnClosed.Location = New System.Drawing.Point(85, 265)
        Me.mBtnClosed.Name = "mBtnClosed"
        Me.mBtnClosed.Size = New System.Drawing.Size(68, 61)
        Me.mBtnClosed.TabIndex = 5
        Me.tipForm.SetToolTip(Me.mBtnClosed, "Salir")
        Me.mBtnClosed.UseVisualStyleBackColor = True
        '
        'mBtnPrint
        '
        Me.mBtnPrint.Anchor = CType((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.mBtnPrint.Image = CType(resources.GetObject("mBtnPrint.Image"), System.Drawing.Image)
        Me.mBtnPrint.Location = New System.Drawing.Point(11, 265)
        Me.mBtnPrint.Name = "mBtnPrint"
        Me.mBtnPrint.Size = New System.Drawing.Size(68, 61)
        Me.mBtnPrint.TabIndex = 4
        Me.tipForm.SetToolTip(Me.mBtnPrint, "Imprimir")
        Me.mBtnPrint.UseVisualStyleBackColor = True
        '
        'mtxtYear
        '
        Me.mtxtYear.Location = New System.Drawing.Point(58, 19)
        Me.mtxtYear.Mask = "9999"
        Me.mtxtYear.Name = "mtxtYear"
        Me.mtxtYear.Size = New System.Drawing.Size(54, 20)
        Me.mtxtYear.TabIndex = 1
        '
        'mlblMes
        '
        Me.mlblMes.AutoSize = True
        Me.mlblMes.Location = New System.Drawing.Point(7, 52)
        Me.mlblMes.Name = "mlblMes"
        Me.mlblMes.Size = New System.Drawing.Size(30, 13)
        Me.mlblMes.TabIndex = 2
        Me.mlblMes.Text = "Mes:"
        '
        'mlblYear
        '
        Me.mlblYear.AutoSize = True
        Me.mlblYear.Location = New System.Drawing.Point(8, 22)
        Me.mlblYear.Name = "mlblYear"
        Me.mlblYear.Size = New System.Drawing.Size(29, 13)
        Me.mlblYear.TabIndex = 0
        Me.mlblYear.Text = "Año:"
        '
        'frmReport
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(517, 379)
        Me.Controls.Add(Me.mcntrForm)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "frmReport"
        Me.Text = "Sistema de Reporteria"
        Me.mcntrForm.Panel1.ResumeLayout(False)
        Me.mcntrForm.Panel2.ResumeLayout(False)
        Me.mcntrForm.Panel2.PerformLayout()
        Me.mcntrForm.ResumeLayout(False)
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents mcntrForm As System.Windows.Forms.SplitContainer
    Friend WithEvents mtvwForm As System.Windows.Forms.TreeView
    Friend WithEvents mimglstForm As System.Windows.Forms.ImageList
    Friend WithEvents mBtnClosed As System.Windows.Forms.Button
    Friend WithEvents mBtnPrint As System.Windows.Forms.Button
    Friend WithEvents mtxtYear As System.Windows.Forms.MaskedTextBox
    Friend WithEvents mlblMes As System.Windows.Forms.Label
    Friend WithEvents mlblYear As System.Windows.Forms.Label
    Friend WithEvents mlbMes As System.Windows.Forms.ListBox
    Friend WithEvents tipForm As System.Windows.Forms.ToolTip
    Friend WithEvents mBtnAcerca As System.Windows.Forms.Button

End Class
