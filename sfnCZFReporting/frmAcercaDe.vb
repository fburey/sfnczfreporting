Imports System.IO

Public NotInheritable Class frmAcercaDe

    Private Sub frmAcercaDe_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        ' Establezca el título del formulario.
        Dim ApplicationTitle As String = String.Empty
        Dim aoFI As New FileInfo(Windows.Forms.Application.ExecutablePath)

        If My.Application.Info.Title <> "" Then
            ApplicationTitle = My.Application.Info.Title
        Else
            ApplicationTitle = System.IO.Path.GetFileNameWithoutExtension(My.Application.Info.AssemblyName)
        End If

        Me.Text = String.Format("Acerca de {0}", ApplicationTitle)
        ' Inicialice todo el texto mostrado en el cuadro Acerca de.
        ' TODO: personalice la información del ensamblado de la aplicación en el panel "Aplicación" del 
        '    cuadro de diálogo propiedades del proyecto (bajo el menú "Proyecto").
        Me.LabelProductName.Text = My.Application.Info.ProductName
        'Me.LabelVersion.Text = String.Format("Versión {0}", Assembly.GetExecutingAssembly().GetName().Version.ToString())
        Me.LabelVersion.Text = String.Format("Version {0}", My.Application.Info.Version.ToString())
        'Me.LabelCopyright.Text = My.Application.Info.Copyright
        Me.LabelCopyright.Text = String.Format("Fecha de Creación: {0}", aoFI.CreationTime.ToString)
        Me.LabelCompanyName.Text = String.Format("Company Name: {0}", My.Application.Info.CompanyName)
        Me.TextBoxDescription.Text = String.Format("Ruta:{0}{1}{2}{3}Tamaño del Archivo:{4} (Bytes)", Environment.NewLine, Windows.Forms.Application.ExecutablePath, Environment.NewLine, Environment.NewLine, aoFI.Length)
    End Sub

    Private Sub OKButton_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles OKButton.Click
        Me.Close()
    End Sub

End Class
