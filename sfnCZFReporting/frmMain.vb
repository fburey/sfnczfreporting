Imports CrystalDecisions.CrystalReports.Engine
Imports CrystalDecisions.ReportSource
Imports CrystalDecisions.Shared

Public Class frmReport
    Private mFormDS As DataSet

#Region "Controladores de Eventos"
    Private Sub frmReport_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Dim aResult As New sfn_resultErr
        aResult = Me.sfnPoblarTree

        If Not aResult.IsOk Then
            MessageBox.Show(aResult.mcErrMsg, "Error Poblando el Arbol", MessageBoxButtons.OK)
        End If

        'Setear valores por defecto
        Me.mtxtYear.Text = Now.Year.ToString
        Me.mlbMes.SelectedIndex = 0

    End Sub

    Private Sub mBtnClosed_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles mBtnClosed.Click
        Me.Close()
    End Sub

    Private Sub mBtnPrint_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles mBtnPrint.Click
        Dim aPP As New sfn_ParaPrint
        Dim aResult As New sfn_resultErr

        'Determinar Nodo Seleccionado
        Dim aItemTN As TreeNode = Me.mtvwForm.SelectedNode


        'Validar Selección del Usuario
        'Determinar que seleccionó el usuario
        If aItemTN Is Nothing Then
            aResult.AppendMsg(1, "No ha seleccionado ningún reporte")
        Else
            'Si el nivel es 0, no ha seleccionado ningun reporte
            If aItemTN.Level = 0 Then
                aResult.AppendMsg(2, String.Format("Debe seleccionar un reporte del nodo: {0} ", aItemTN.Name))
            ElseIf aItemTN.Nodes.Count > 0 Then
                aResult.AppendMsg(4, String.Format("Debe seleccionar un reporte del nodo: {0} ", aItemTN.Name))
            End If
        End If

        'Obtener Año
        If Me.mtxtYear.Text.Trim.Length <> 0 Then
            aPP.mnYear = CType(Me.mtxtYear.Text, Integer)
        Else
            aResult.AppendMsg(16, String.Format("Año es invalido", aItemTN.Name))
        End If

        'Validar si están los archivos
        If aResult.IsOk Then
            aResult = sfnValidFile(aPP)
        Else
            aResult.AppendMsg(16, String.Format("Año {0} no está registrado", aPP.mnYear))
        End If

        If aResult.IsOk Then
            Try
                'Obtener Código del Reporte
                aPP.mcCodRep = aItemTN.Name.Trim
                aPP.mcNamRep = aItemTN.Text.Trim

                Me.Cursor = Cursors.WaitCursor
                aResult = sfnExtraData(aPP)
                If aResult.IsOk Then
                    aResult = sfnPrintReport(aPP)
                End If

                If Not aResult.IsOk Then
                    MessageBox.Show(aResult.mcErrMsg, "Generación de Reportes", MessageBoxButtons.OK)
                End If

            Catch ex As Exception
                MessageBox.Show("Error de Conexón:" & ControlChars.NewLine & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Finally
                Me.Cursor = Cursors.Default
            End Try
        Else
            MessageBox.Show(aResult.mcErrMsg, "Criterios de Selección", MessageBoxButtons.OK)
        End If

    End Sub

#End Region

#Region "Funciones Soporte"

    Private Function sfnValidFile(ByRef topp As sfn_ParaPrint) As sfn_resultErr
        Dim aResult As New sfn_resultErr
        Dim aOleDA As System.Data.OleDb.OleDbDataAdapter 'DataAdapter
        Dim aOleCnx As System.Data.OleDb.OleDbConnection 'Objeto de conexión
        Dim aPathFileDt As New DataTable 'DataTable

        Dim acPFileN As String = ""
        Dim acPFileNPre As String = ""

        aOleCnx = New System.Data.OleDb.OleDbConnection(String.Format(My.Resources.cnxString, Application.StartupPath & "\Datos\"))
        aOleCnx.Open()

        topp.mcSql = String.Format("SELECT * FROM sfnPATHFILE WHERE (NUMYEAR = {0})", topp.mnYear)
        'topp.mcSql = "SELECT * FROM sfnPATHFILE"
        aOleDA = New System.Data.OleDb.OleDbDataAdapter(topp.mcSql, aOleCnx)
        aOleDA.Fill(aPathFileDt)
        'aPathFileDt.WriteXml("c:\temporal\ingreso00c.xml")
        aOleCnx.Close()

        If aPathFileDt.Rows.Count > 0 Then
            acPFileN = aPathFileDt.Rows(0).Item("PATHFILE")
            acPFileNPre = aPathFileDt.Rows(0).Item("PFILECLOSE")
            'Recuperar Cadena de Conexión
            topp.mcCnx = String.Format(My.Resources.cnxString, aPathFileDt.Rows(0).Item("PATHFILE"))
            topp.mcCnxPre = String.Format(My.Resources.cnxString, aPathFileDt.Rows(0).Item("PFILECLOSE"))

            'Obtener Mes
            topp.mnMes = Me.mlbMes.SelectedIndex + 1
            topp.mcMes = mlbMes.Items(mlbMes.SelectedIndex).ToString

            'Determinar si el archivo existe
            With topp
                .mcFileName = New String("0"c, 4) & .mnYear.ToString.Trim
                .mcFileName = My.Resources.SufMaestro.Trim & .mcFileName.Substring(.mcFileName.Length - 4) 'Extraer 4 ultimos

                .mcFullFileName = aPathFileDt.Rows(0).Item("PATHFILE") & .mcFileName & ".dbf"

                If Not My.Computer.FileSystem.FileExists(.mcFullFileName) Then
                    aResult.AppendMsg(16, String.Format("El archivo de la Base de Datos: {0} no existe", .mcFullFileName))
                End If

                If .mnMes = 1 Then
                    .mcFNamePre = New String("0"c, 4) & (.mnYear - 1).ToString.Trim
                    .mcFNamePre = My.Resources.SufMaestro.Trim & .mcFNamePre.Substring(.mcFNamePre.Length - 4) 'Extraer 4 ultimos
                    .mcFullFNamePre = aPathFileDt.Rows(0).Item("PFILECLOSE") & .mcFNamePre & ".dbf"
                    If Not My.Computer.FileSystem.FileExists(.mcFullFNamePre) Then
                        aResult.AppendMsg(16, String.Format("El archivo de la Base de Datos: {0} no existe", .mcFullFNamePre))
                    End If
                End If
            End With
        End If

        aOleDA.Dispose()
        aPathFileDt.Dispose()

        Return aResult
    End Function

    Private Function sfnPoblarTree() As sfn_resultErr
        Dim aResult As New sfn_resultErr
        Dim aItemTN As TreeNode
        Dim aSItemTN As TreeNode

        Try
            With Me.mtvwForm
                .BeginUpdate()
                'Agregar nodos y subnodos
                aItemTN = .Nodes.Add("RP30000", "Anexos Financieros Balance", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30010", "Caja y Banco", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30020", "Doctos y Cuentas por Cobrar", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30030", "Inventarios", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30040", "Gastos Pagados por Anticipados", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30042", "Inversiones Temporales", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30044", "Planta, Equipos, Depreciacion", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30048", "Inversiones", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30050", "Otros Activos", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30060", "Documentos y Cuentas por Pagar", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30065", "Documentos y Cuentas por Pagar L.P.", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30068", "Prestamos a Largo Plazo", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30069", "Préstamo a Corto Plazo", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30070", "Prestamos Bancarios", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30080", "Capital", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP30090", "Estado de Cambio en el Patrimonio", 0, 1)

                aItemTN = .Nodes.Add("RP20000", "Anexos Financieros - Resultados", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP20020", "Ingresos", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP20010", "Otros Ingresos", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP20015", "Otros Gastos", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP20030", "Costos y Gastos - Mensual", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP20035", "Costos y Gastos - Anual", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP20040", "Costos y Gastos - Acumulados", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP40020", "Ingresos - Anual", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP40010", "Otros Ingresos - Anual", 0, 1)
                aSItemTN = aItemTN.Nodes.Add("RP40015", "Otros Gastos - Anual", 0, 1)

                .EndUpdate()
            End With
        Catch ex As Exception
            aResult.AppendMsg(1, ex.ToString)
        End Try

        Return aResult
    End Function

    Private Function sfnExtraData(ByRef tPP As sfn_ParaPrint) As sfn_resultErr
        Dim aResult As New sfn_resultErr
        'Declarar Objetos de Datos

        Dim aOleDA As System.Data.OleDb.OleDbDataAdapter
        Dim aOleDsc As System.Data.OleDb.OleDbDataAdapter
        Dim aMstCtaDt As DataTable
        Dim aDscCta As DataTable
        Dim aDataSet As DataSet

        Dim acSql As String = ""
        Dim acWhere As String = ""
        Dim acFileXML As String = ""


        Dim acTemp As String = ""

        aDataSet = New DataSet
        aMstCtaDt = New DataTable("MstCta")
        aDscCta = New DataTable("DscCta")

        If tPP.mcCodRep = "RP20030" Then   'Costos y Gastos Mensuales
            acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                    ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                    ",sdo.NIV3, sdo.NIV4 " &
                    ",sdo.NIV3 + sdo.NIV4 as nivX " &
                    ",MAX(sdo.DESCRIP) as Descrip "
            acSql = acSql & String.Format(" ,SUM(sdo.debe{0}) as 'Debe' ,SUM(sdo.haber{0}) as 'Haber' ", tPP.mnMes)
            acSql = acSql & String.Format(" ,SUM(sdo.debe{0} - sdo.haber{0}) as 'Movnet' ,SUM(sdo.saldo{0}) as 'Saldo' ", tPP.mnMes)
            acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
            acWhere = String.Format(" AND (ABS(sdo.debe{0}) + ABS(sdo.haber{0})) <> 0 ", tPP.mnMes)
            acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
            acFileXML = "dsMstCtaV2.XML"
        ElseIf tPP.mcCodRep = "RP20035" Then 'Costos y Gastos Anuales
            acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                    ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                    ",sdo.NIV3, sdo.NIV4 " &
                    ",sdo.NIV3 + sdo.NIV4 as nivX " &
                    ",MAX(sdo.DESCRIP) as Descrip " &
                    " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9 + sdo.debe10 + sdo.debe11 + sdo.debe12) as 'debe' " &
                    " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9 + sdo.haber10 + sdo.haber11 + sdo.haber12) as 'haber' " &
                    " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9 + sdo.debe10 + sdo.debe11 + sdo.debe12) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9 + sdo.haber10 + sdo.haber11 + sdo.haber12)) as 'MovNet' " &
                    " ,SUM(sdo.saldo12) as 'Saldo' "
            acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
            acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0) OR (sdo.debe8 <> 0) OR (sdo.debe9 <> 0) OR (sdo.debe10 <> 0) OR (sdo.debe11 <> 0) OR (sdo.debe12 <> 0) "
            acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0) OR (sdo.haber8 <> 0) OR (sdo.haber9 <> 0) OR (sdo.haber10 <> 0) OR (sdo.haber11 <> 0) OR (sdo.haber12 <> 0) ) "
            acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
            acFileXML = "dsMstCtaV2.XML"
            'RP40015
        ElseIf tPP.mcCodRep = "RP20040" Then 'Costos y Gastos Acumulados
            If tPP.mnMes = 1 Then
#Region "Enero"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                    ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                    ",sdo.NIV3, sdo.NIV4 " &
                    ",sdo.NIV3 + sdo.NIV4 as nivX " &
                    ",MAX(sdo.DESCRIP) as Descrip " &
                    " ,SUM(sdo.debe1) as 'debe' " &
                    " ,SUM(sdo.haber1) as 'haber' " &
                    " ,SUM((sdo.debe1) - (sdo.haber1)) as 'MovNet' " &
                    " ,SUM(sdo.saldo1) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region

            ElseIf tPP.mnMes = 2 Then
#Region "Enero + Febrero"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                    ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                    ",sdo.NIV3, sdo.NIV4 " &
                    ",sdo.NIV3 + sdo.NIV4 as nivX " &
                    ",MAX(sdo.DESCRIP) as Descrip " &
                    " ,SUM(sdo.debe1 + sdo.debe2) as 'debe' " &
                    " ,SUM(sdo.haber1 + sdo.haber2) as 'haber' " &
                    " ,SUM((sdo.debe1 + sdo.debe2) - (sdo.haber1 + sdo.haber2)) as 'MovNet' " &
                    " ,SUM(sdo.saldo2) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 3 Then
#Region "Enero + Febrero + Marzo"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                    ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                    ",sdo.NIV3, sdo.NIV4 " &
                    ",sdo.NIV3 + sdo.NIV4 as nivX " &
                    ",MAX(sdo.DESCRIP) as Descrip " &
                    " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3) as 'debe' " &
                    " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3) as 'haber' " &
                    " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3) - (sdo.haber1 + sdo.haber2 + sdo.haber3)) as 'MovNet' " &
                    " ,SUM(sdo.saldo3) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 4 Then
#Region "Enero + Febrero + Marzo + Abril"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                    ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                    ",sdo.NIV3, sdo.NIV4 " &
                    ",sdo.NIV3 + sdo.NIV4 as nivX " &
                    ",MAX(sdo.DESCRIP) as Descrip " &
                    " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4) as 'debe' " &
                    " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4) as 'haber' " &
                    " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4)) as 'MovNet' " &
                    " ,SUM(sdo.saldo4) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 5 Then
#Region "Enero + Febrero + Marzo + Abril + Mayo"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                   ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                   ",sdo.NIV3, sdo.NIV4 " &
                   ",sdo.NIV3 + sdo.NIV4 as nivX " &
                   ",MAX(sdo.DESCRIP) as Descrip " &
                   " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5) as 'debe' " &
                   " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5) as 'haber' " &
                   " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5)) as 'MovNet' " &
                   " ,SUM(sdo.saldo5) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 6 Then
#Region "Enero + Febrero + Marzo + Abril + Mayo + Junio"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                   ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                   ",sdo.NIV3, sdo.NIV4 " &
                   ",sdo.NIV3 + sdo.NIV4 as nivX " &
                   ",MAX(sdo.DESCRIP) as Descrip " &
                   " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6) as 'debe' " &
                   " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6) as 'haber' " &
                   " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6)) as 'MovNet' " &
                   " ,SUM(sdo.saldo6) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 7 Then
#Region "Enero + Febrero + Marzo + Abril + Mayo + Junio + Julio"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                   ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                   ",sdo.NIV3, sdo.NIV4 " &
                   ",sdo.NIV3 + sdo.NIV4 as nivX " &
                   ",MAX(sdo.DESCRIP) as Descrip " &
                   " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7) as 'debe' " &
                   " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7) as 'haber' " &
                   " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7)) as 'MovNet' " &
                   " ,SUM(sdo.saldo7) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 8 Then
#Region "Enero + Febrero + Marzo + Abril + Mayo + Junio + Julio + Agosto"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                   ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                   ",sdo.NIV3, sdo.NIV4 " &
                   ",sdo.NIV3 + sdo.NIV4 as nivX " &
                   ",MAX(sdo.DESCRIP) as Descrip " &
                   " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8) as 'debe' " &
                   " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8) as 'haber' " &
                   " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8)) as 'MovNet' " &
                   " ,SUM(sdo.saldo8) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0) OR (sdo.debe8 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0) OR (sdo.haber8 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 9 Then
#Region "Enero + Febrero + Marzo + Abril + Mayo + Junio + Julio + Agosto + Septiembre"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                   ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                   ",sdo.NIV3, sdo.NIV4 " &
                   ",sdo.NIV3 + sdo.NIV4 as nivX " &
                   ",MAX(sdo.DESCRIP) as Descrip " &
                   " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9) as 'debe' " &
                   " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9) as 'haber' " &
                   " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9)) as 'MovNet' " &
                   " ,SUM(sdo.saldo9) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0) OR (sdo.debe8 <> 0) OR (sdo.debe9 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0) OR (sdo.haber8 <> 0) OR (sdo.haber9 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 10 Then
#Region "Enero + Febrero + Marzo + Abril + Mayo + Junio + Julio + Agosto + Septiembre + Octubre"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                   ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                   ",sdo.NIV3, sdo.NIV4 " &
                   ",sdo.NIV3 + sdo.NIV4 as nivX " &
                   ",MAX(sdo.DESCRIP) as Descrip " &
                   " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9 + sdo.debe10) as 'debe' " &
                   " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9 + sdo.haber10) as 'haber' " &
                   " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9 + sdo.debe10) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9 + sdo.haber10)) as 'MovNet' " &
                   " ,SUM(sdo.saldo10) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0) OR (sdo.debe8 <> 0) OR (sdo.debe9 <> 0) OR (sdo.debe10 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0) OR (sdo.haber8 <> 0) OR (sdo.haber9 <> 0) OR (sdo.haber10 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 11 Then
#Region "Enero + Febrero + Marzo + Abril + Mayo + Junio + Julio + Agosto + Septiembre + Octubre + Noviembre"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                        ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                        ",sdo.NIV3, sdo.NIV4 " &
                        ",sdo.NIV3 + sdo.NIV4 as nivX " &
                        ",MAX(sdo.DESCRIP) as Descrip " &
                        " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9 + sdo.debe10 + sdo.debe11) as 'debe' " &
                        " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9 + sdo.haber10 + sdo.haber11) as 'haber' " &
                        " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9 + sdo.debe10 + sdo.debe11) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9 + sdo.haber10 + sdo.haber11)) as 'MovNet' " &
                        " ,SUM(sdo.saldo11) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0) OR (sdo.debe8 <> 0) OR (sdo.debe9 <> 0) OR (sdo.debe10 <> 0) OR (sdo.debe11 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0) OR (sdo.haber8 <> 0) OR (sdo.haber9 <> 0) OR (sdo.haber10 <> 0) OR (sdo.haber11 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            ElseIf tPP.mnMes = 12 Then
#Region "Enero + Febrero + Marzo + Abril + Mayo + Junio + Julio + Agosto + Septiembre + Octubre + Noviembre + Diciembre"
                acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as niv0 " &
                        ",RIGHT(ALLTRIM(sdo.niv1),1) AS CodZon " &
                        ",sdo.NIV3, sdo.NIV4 " &
                        ",sdo.NIV3 + sdo.NIV4 as nivX " &
                        ",MAX(sdo.DESCRIP) as Descrip " &
                        " ,SUM(sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9 + sdo.debe10 + sdo.debe11 + sdo.debe12) as 'debe' " &
                        " ,SUM(sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9 + sdo.haber10 + sdo.haber11 + sdo.haber12) as 'haber' " &
                        " ,SUM((sdo.debe1 + sdo.debe2 + sdo.debe3 + sdo.debe4 + sdo.debe5 + sdo.debe6 + sdo.debe7 + sdo.debe8 + sdo.debe9 + sdo.debe10 + sdo.debe11 + sdo.debe12) - (sdo.haber1 + sdo.haber2 + sdo.haber3 + sdo.haber4 + sdo.haber5 + sdo.haber6 + sdo.haber7 + sdo.haber8 + sdo.haber9 + sdo.haber10 + sdo.haber11 + sdo.haber12)) as 'MovNet' " &
                        " ,SUM(sdo.saldo12) as 'Saldo' "
                acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0) OR (sdo.debe8 <> 0) OR (sdo.debe9 <> 0) OR (sdo.debe10 <> 0) OR (sdo.debe11 <> 0) OR (sdo.debe12 <> 0)"
                acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0) OR (sdo.haber8 <> 0) OR (sdo.haber9 <> 0) OR (sdo.haber10 <> 0) OR (sdo.haber11 <> 0) OR (sdo.haber12 <> 0))"
                acWhere = acWhere & " GROUP BY niv0, CodZon, NIV3, NIV4 ,nivX"
                acFileXML = "dsMstCtaV2.XML"
#End Region
            End If
        ElseIf (tPP.mcCodRep = "RP40020") Or (tPP.mcCodRep = "RP40010") Then
            acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as 'niv0' " &
                    " ,RIGHT(sdo.niv1,1) AS 'CodZon' " &
                    " ,LEFT(sdo.niv1,LEN(sdo.niv1)-1) + '*-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + sdo.niv4 +  '-' +  sdo.niv5 AS 'CodCta' " &
                    " ,sdo.niv1 +  '-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + sdo.niv4 +  '-' + sdo.niv5 AS 'NumCta' " &
                    " ,sdo.niv1 +  '-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + '000-000' AS 'CodGrpCta' " &
                    " ,sdo.descrip AS 'DscGrpCta'" &
                    " ,sdo.niv1 ,sdo.descrip " &
                    " ,0 as 'MNetAn' " &
                    " ,0 as 'sdoini' " &
                    " ,(sdo.debe1+sdo.debe2+sdo.debe3+sdo.debe4+sdo.debe5+sdo.debe6+sdo.debe7+sdo.debe8+sdo.debe9+sdo.debe10+sdo.debe11+sdo.debe12) as 'debe' " &
                    " ,(sdo.haber1+sdo.haber2+sdo.haber3+sdo.haber4+sdo.haber5+sdo.haber6+sdo.haber7+sdo.haber8+sdo.haber9+sdo.haber10+sdo.haber11+sdo.haber12) as 'haber' " &
                    " ,(sdo.haber1+sdo.haber2+sdo.haber3+sdo.haber4+sdo.haber5+sdo.haber6+sdo.haber7+sdo.haber8+sdo.haber9+sdo.haber10+sdo.haber11+sdo.haber12)-(sdo.debe1+sdo.debe2+sdo.debe3+sdo.debe4+sdo.debe5+sdo.debe6+sdo.debe7+sdo.debe8+sdo.debe9+sdo.debe10+sdo.debe11+sdo.debe12) as 'MovNet' " &
                    " ,sdo.saldo12 as 'saldo'"
            acSql = acSql & String.Format(" From {0} as sdo", tPP.mcFileName)
            acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0) OR (sdo.debe8 <> 0) OR (sdo.debe9 <> 0) OR (sdo.debe10 <> 0) OR (sdo.debe11 <> 0) OR (sdo.debe12 <> 0) "
            acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0) OR (sdo.haber8 <> 0) OR (sdo.haber9 <> 0) OR (sdo.haber10 <> 0) OR (sdo.haber11 <> 0) OR (sdo.haber12 <> 0)) "
            acFileXML = "dsMstCtaV1.XML"
        ElseIf (tPP.mcCodRep = "RP40015") Then
            acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as 'niv0' " &
                    " ,RIGHT(sdo.niv1,1) AS 'CodZon' " &
                    " ,LEFT(sdo.niv1,LEN(sdo.niv1)-1) + '*-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + sdo.niv4 +  '-' +  sdo.niv5 AS 'CodCta' " &
                    " ,sdo.niv1 +  '-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + sdo.niv4 +  '-' + sdo.niv5 AS 'NumCta' " &
                    " ,sdo.niv1 +  '-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + '000-000' AS 'CodGrpCta' " &
                    " ,sdo.descrip AS 'DscGrpCta'" &
                    " ,sdo.niv1 ,sdo.descrip " &
                    " ,0 as 'MNetAn' " &
                    " ,0 as 'sdoini' " &
                    " ,(sdo.debe1+sdo.debe2+sdo.debe3+sdo.debe4+sdo.debe5+sdo.debe6+sdo.debe7+sdo.debe8+sdo.debe9+sdo.debe10+sdo.debe11+sdo.debe12) as 'debe' " &
                    " ,(sdo.haber1+sdo.haber2+sdo.haber3+sdo.haber4+sdo.haber5+sdo.haber6+sdo.haber7+sdo.haber8+sdo.haber9+sdo.haber10+sdo.haber11+sdo.haber12) as 'haber' " &
                    " ,(sdo.debe1+sdo.debe2+sdo.debe3+sdo.debe4+sdo.debe5+sdo.debe6+sdo.debe7+sdo.debe8+sdo.debe9+sdo.debe10+sdo.debe11+sdo.debe12) - (sdo.haber1+sdo.haber2+sdo.haber3+sdo.haber4+sdo.haber5+sdo.haber6+sdo.haber7+sdo.haber8+sdo.haber9+sdo.haber10+sdo.haber11+sdo.haber12) as 'MovNet' " &
                    " ,sdo.saldo12 as 'saldo'"
            acSql = acSql & String.Format(" From {0} as sdo", tPP.mcFileName)
            acWhere = " AND ((sdo.debe1 <> 0) OR (sdo.debe2 <> 0) OR (sdo.debe3 <> 0) OR (sdo.debe4 <> 0) OR (sdo.debe5 <> 0) OR (sdo.debe6 <> 0) OR (sdo.debe7 <> 0) OR (sdo.debe8 <> 0) OR (sdo.debe9 <> 0) OR (sdo.debe10 <> 0) OR (sdo.debe11 <> 0) OR (sdo.debe12 <> 0) "
            acWhere = acWhere & " OR (sdo.haber1 <> 0) OR (sdo.haber2 <> 0) OR (sdo.haber3 <> 0) OR (sdo.haber4 <> 0) OR (sdo.haber5 <> 0) OR (sdo.haber6 <> 0) OR (sdo.haber7 <> 0) OR (sdo.haber8 <> 0) OR (sdo.haber9 <> 0) OR (sdo.haber10 <> 0) OR (sdo.haber11 <> 0) OR (sdo.haber12 <> 0)) "
            acFileXML = "dsMstCtaV1.XML"
        Else
            Select Case True
                Case tPP.mnMes > 1
                    acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as 'niv0' " & _
                            " ,RIGHT(sdo.niv1,1) AS 'CodZon' " & _
                            " ,LEFT(sdo.niv1,LEN(sdo.niv1)-1) + '*-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + sdo.niv4 +  '-' +  sdo.niv5 AS 'CodCta' " & _
                            " ,sdo.niv1 +  '-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + sdo.niv4 +  '-' + sdo.niv5 AS 'NumCta' " & _
                            " ,sdo.niv1 +  '-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + '000-000' AS 'CodGrpCta' " & _
                            " ,sdo.descrip AS 'DscGrpCta'" & _
                            " ,sdo.niv1 ,sdo.descrip "
                    acSql = acSql & String.Format(" ,IIF(INLIST(SUBSTR(sdo.niv1,2,1),'5','1'),sdo.debe{0}-sdo.haber{0},sdo.haber{0}-sdo.debe{0}) as 'MNetAn' ", tPP.mnMes - 1)
                    acSql = acSql & String.Format(" ,sdo.saldo{0} as 'sdoini' ", tPP.mnMes - 1)
                    acSql = acSql & String.Format(" ,sdo.debe{0} as 'debe' ,sdo.haber{0} as 'haber'", tPP.mnMes)
                    acSql = acSql & String.Format(" ,IIF(INLIST(SUBSTR(sdo.niv1,2,1),'5','1'),sdo.debe{0}-sdo.haber{0},sdo.haber{0}-sdo.debe{0}) as 'MovNet' ", tPP.mnMes)
                    acSql = acSql & String.Format(" ,sdo.saldo{0} as 'saldo'", tPP.mnMes)
                    acSql = acSql & String.Format(" From {0} as sdo ", tPP.mcFileName)
                    acWhere = String.Format(" and ((sdo.saldo{0} <> 0) OR (sdo.saldo{1} <> 0) OR ((sdo.debe{0} + sdo.haber{0}) <> 0) ) ", tPP.mnMes, tPP.mnMes - 1)
                Case Else
                    acSql = "SELECT LEFT(sdo.niv1,LEN(sdo.niv1)-1) as 'niv0' " & _
                            " ,RIGHT(sdo.niv1,1) AS 'CodZon' " & _
                            " ,LEFT(sdo.niv1,LEN(sdo.niv1)-1) + '*-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + sdo.niv4 +  '-' +  sdo.niv5 AS 'CodCta' " & _
                            " ,sdo.niv1 +  '-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + sdo.niv4 +  '-' + sdo.niv5 AS 'NumCta' " & _
                            " ,sdo.niv1 +  '-' + sdo.niv2 + '-' + sdo.niv3 +  '-' + '000-000' AS 'CodGrpCta' " & _
                            " ,sdo.descrip AS 'DscGrpCta'" & _
                            " ,sdo.niv1 ,sdo.descrip " & _
                            " ,IIF(INLIST(SUBSTR(sdo.niv1,2,1),'5','1'),sda.debe12-sda.haber12,sda.haber12-sda.debe12) as 'MNetAn' " & _
                            " ,sda.saldo12 as 'sdoini' " & _
                            " ,sdo.debe1 as 'debe' ,sdo.haber1 as 'haber'" & _
                            " ,IIF(INLIST(SUBSTR(sdo.niv1,2,1),'5','1'),sdo.debe1-sdo.haber1,sdo.haber1-sdo.debe1) as 'MovNet' " & _
                            " ,sdo.saldo1 as 'saldo'"
                    acSql = acSql & String.Format(" From {0} as sdo LEFT JOIN {1} as sda ", tPP.mcFileName, tPP.mcFNamePre) & _
                             " ON (sdo.niv1 = sda.niv1) AND (sdo.niv2 = sda.niv2) AND (sdo.niv3 = sda.niv3) " & _
                             "AND (sdo.niv4 = sda.niv4) AND (sdo.niv5 = sda.niv5) "
                    acWhere = " and ( (sdo.saldo1 <> 0) OR (sda.saldo12 <> 0) OR (sdo.debe1 <> 0) OR (sdo.haber1<> 0) )"
            End Select
            acFileXML = "dsMstCtaV1.XML"
        End If

        Select Case True
            Case tPP.mcCodRep = "RP30010" 'Caja y Banco
                acWhere = " Where INLIST(sdo.niv1,'0111') " & acWhere
            Case tPP.mcCodRep = "RP30020" 'Documentos y Cuentas por Cobrar
                acWhere = " Where INLIST(sdo.niv1,'0112') " & acWhere
            Case tPP.mcCodRep = "RP30030" 'Inventarios
                acWhere = " Where INLIST(sdo.niv1,'0113') " & acWhere
            Case tPP.mcCodRep = "RP30040" 'Gastos Pagados por Anticipados
                acWhere = " Where INLIST(sdo.niv1,'0114') " & acWhere
            Case tPP.mcCodRep = "RP30042" 'Inversiones Temporales
                acWhere = " Where INLIST(sdo.niv1,'0115') " & acWhere
            Case tPP.mcCodRep = "RP30044" 'Planta y Equipo / Depreciación
                acWhere = " Where INLIST(sdo.niv1,'0121','0122')  " & acWhere
            Case tPP.mcCodRep = "RP30048" 'Inversiones
                acWhere = " Where INLIST(sdo.niv1,'0131') " & acWhere
            Case tPP.mcCodRep = "RP30050" 'Otros Activos
                acWhere = " Where INLIST(sdo.niv1,'0132') " & acWhere
            Case tPP.mcCodRep = "RP30060" 'Documentos y Cuentas por Pagar
                acWhere = " Where INLIST(sdo.niv1,'0211') " & acWhere
            Case tPP.mcCodRep = "RP30065" 'Documentos y Cuentas por Pagar L.P.
                acWhere = " Where INLIST(sdo.niv1,'0232') " & acWhere
            Case tPP.mcCodRep = "RP30068" 'Prestamos Bancarios a Largo Plazo
                acWhere = " Where INLIST(sdo.niv1,'0220') " & acWhere

            Case tPP.mcCodRep = "RP30069" 'Préstamo a Corto Plazo
                acWhere = " Where INLIST(sdo.niv1,'0212') " & acWhere

            Case tPP.mcCodRep = "RP30070" 'Prestamos Bancarios
                acWhere = " Where INLIST(sdo.niv1,'0221','0231') " & acWhere
            Case (tPP.mcCodRep = "RP30080") Or (tPP.mcCodRep = "RP30090") 'Capital
                acWhere = " Where INLIST(sdo.niv1,'0311','0312','0313') " & acWhere
            Case tPP.mcCodRep = "RP20010"
                acWhere = " Where ((sdo.niv1 like '042%') or (sdo.niv1 like '046%')) " & _
                String.Format(" and ((sdo.debe{0} <> 0) or (sdo.haber{0} <> 0) ) ", tPP.mnMes)
            Case tPP.mcCodRep = "RP20015"
                acWhere = " Where ((sdo.niv1 like '054%') or (sdo.niv1 like '056%')) " & _
                String.Format(" and ((sdo.debe{0} <> 0) or (sdo.haber{0} <> 0) ) ", tPP.mnMes)
            Case (tPP.mcCodRep = "RP20020")
                acWhere = " Where ((sdo.niv1 like '041%')) " & _
                String.Format(" and ((sdo.debe{0} <> 0) or (sdo.haber{0} <> 0)) ", tPP.mnMes)
            Case (tPP.mcCodRep = "RP40020")
                acWhere = " Where ((sdo.niv1 like '041%')) " & acWhere
            Case (tPP.mcCodRep = "RP40010")
                acWhere = " Where ((sdo.niv1 like '042%') or (sdo.niv1 like '046%')) " & acWhere
            Case tPP.mcCodRep = "RP40015"
                acWhere = " Where ((sdo.niv1 like '054%') or (sdo.niv1 like '056%')) " & acWhere
            Case tPP.mcCodRep = "RP20030" 'Costos y Gastos Mensuales
                acWhere = " Where ((sdo.niv1 like '052%') OR (sdo.niv1 like '051%') OR (sdo.niv1 like '053%')) " & acWhere
            Case tPP.mcCodRep = "RP20035" 'Costos y Gastos Anuales
                acWhere = " Where ((sdo.niv1 like '052%') OR (sdo.niv1 like '051%') OR (sdo.niv1 like '053%')) " & acWhere
            Case tPP.mcCodRep = "RP20040" 'Costos y Gastos Acumulados
                acWhere = " Where ((sdo.niv1 like '052%') OR (sdo.niv1 like '051%') OR (sdo.niv1 like '053%')) " & acWhere
        End Select
        tPP.mcSql = acSql & acWhere

        'Traer los Datos
        If tPP.mcSql.Trim.Length <> 0 Then
            Using aOleCnx As New System.Data.OleDb.OleDbConnection(tPP.mcCnx)
                Try
                    aOleCnx.Open()
                    aOleDA = New System.Data.OleDb.OleDbDataAdapter(tPP.mcSql, aOleCnx)
                    aOleDA.Fill(aMstCtaDt)
                    'aMstCtaDt.WriteXml("c:\temporal\ingreso00c.xml")
                    aDataSet.Tables.Add(aMstCtaDt)
                    aDataSet.WriteXmlSchema(Application.StartupPath & "\Datos\" & acFileXML)
                    tPP.moDatSet = aDataSet

                    If aMstCtaDt.Rows.Count = 0 Then
                        aResult.AppendMsg(1, String.Format("Para el periodo contable Año: {0}, Mes: {1} no existen datos que mostrar", tPP.mnYear, tPP.mcMes))
                    Else
                        'Recorrer el DataTable para obtener el código
                        Dim acCodGrpCta As String = ""
                        Dim acDscGrpCta As String = ""
                        Dim acSql2 As String = ""

                        If (tPP.mcCodRep <> "RP20030") And (tPP.mcCodRep <> "RP20035") And (tPP.mcCodRep <> "RP20040") Then
                            For Each aoRow As DataRow In aDataSet.Tables(0).Rows
                                'Traer la descripción
                                If aoRow("CodGrpCta").ToString <> acCodGrpCta Then
                                    acCodGrpCta = aoRow("CodGrpCta").ToString
                                    acSql2 = String.Format("SELECT cta.descrip FROM {0} as cta", tPP.mcFileName)
                                    acSql2 = acSql2 & String.Format(" WHERE (cta.niv1='{0}') ", acCodGrpCta.Substring(0, 4))
                                    acSql2 = acSql2 & String.Format(" AND (cta.niv2='{0}') ", acCodGrpCta.Substring(5, 2))
                                    acSql2 = acSql2 & String.Format(" AND (cta.niv3='{0}') ", acCodGrpCta.Substring(8, 2))
                                    acSql2 = acSql2 & String.Format(" AND (cta.niv4='{0}') ", acCodGrpCta.Substring(11, 3))
                                    acSql2 = acSql2 & String.Format(" AND (cta.niv5='{0}') ", acCodGrpCta.Substring(15, 3))
                                    'acSql2 = acSql2 & String.Format(" WHERE (cta.niv1+'-'+cta.niv2+'-'+cta.niv3+'-'+cta.niv4+'-'+cta.niv5 = '{0}')", acCodGrpCta)

                                    aOleDsc = New System.Data.OleDb.OleDbDataAdapter(acSql2, aOleCnx)
                                    aDscCta.Clear()
                                    aOleDsc.Fill(aDscCta)
                                    If aDscCta.Rows.Count > 0 Then
                                        acDscGrpCta = aDscCta.Rows(aDscCta.Rows.Count - 1)("descrip").ToString
                                    End If

                                End If

                                'Se encontró la descripción
                                If aDscCta.Rows.Count > 0 Then
                                    aoRow("DscGrpCta") = acDscGrpCta
                                End If
                            Next
                        End If
                    End If

                Catch ex As Exception
                    aResult.AppendMsg(1, ex.ToString)
                End Try
            End Using
        Else
            aResult.AppendMsg(2, String.Format("No hay cadena de conexión para el reporte : {0}", tPP.mcNamRep))
        End If

        Return aResult
    End Function

    Private Function sfnPrintReport(ByVal tPP As sfn_ParaPrint) As sfn_resultErr
        Dim aResult As New sfn_resultErr
        Dim aReport As New ReportClass
        Dim afrmCRP As New frmVisorReport
        Dim aTextObject As TextObject

        'Set parameter via Viewer object model
        Dim aoParaValue01 As New ParameterDiscreteValue

        Select Case tPP.mcCodRep
            Case "RP20030", "RP20035", "RP20040"
                aReport = New rptAnexo1N0
                aReport.SetDataSource(tPP.moDatSet)
                aTextObject = aReport.ReportDefinition.ReportObjects("mtxtTitle3")
                aTextObject.Text = tPP.mcNamRep
                afrmCRP.Text = String.Format("{0}-{1}", afrmCRP.Text, aTextObject.Text)
                aTextObject = aReport.ReportDefinition.ReportObjects("mtxtTitle4")
                aTextObject.Text = String.Format("Año: {0} Mes: {1} ", tPP.mnYear, tPP.mcMes)
                afrmCRP.Text = String.Format("{0}-{1}", afrmCRP.Text, aTextObject.Text)

            Case "RP20010", "RP20015", "RP20020", "RP20030", "RP40020", "RP40010", "RP40015"
                aReport = New rptAnexo0N0
                aReport.SetDataSource(tPP.moDatSet)
                aTextObject = aReport.ReportDefinition.ReportObjects("mtxtTitle3")
                aTextObject.Text = tPP.mcNamRep
                afrmCRP.Text = String.Format("{0}-{1}", afrmCRP.Text, aTextObject.Text)
                aTextObject = aReport.ReportDefinition.ReportObjects("mtxtTitle4")
                aTextObject.Text = String.Format("Año: {0} Mes: {1} ", tPP.mnYear, tPP.mcMes)
                afrmCRP.Text = String.Format("{0}-{1}", afrmCRP.Text, aTextObject.Text)
            Case "RP30010", "RP30020", "RP30030", "RP30040", "RP30042", _
                 "RP30044", "RP30048", "RP30050", "RP30060", "RP30065", _
                 "RP30068", "RP30070", "RP30080", "RP30069"
                aReport = New rptAnexo3N0
                aReport.SetDataSource(tPP.moDatSet)

                If "RP30044;RP30020;RP30060;RP30065;RP30050;RP30010".Contains(tPP.mcCodRep) Then
                    aoParaValue01.Value = Convert.ToBoolean(1)
                Else
                    aoParaValue01.Value = Convert.ToBoolean(0)
                End If

                aReport.ParameterFields("parFlgImp").CurrentValues.Add(aoParaValue01)

                aTextObject = aReport.ReportDefinition.ReportObjects("mtxtTitle3")
                aTextObject.Text = tPP.mcNamRep
                afrmCRP.Text = String.Format("{0}-{1}", afrmCRP.Text, aTextObject.Text)
                aTextObject = aReport.ReportDefinition.ReportObjects("mtxtTitle4")
                aTextObject.Text = String.Format("Año: {0} Mes: {1} ", tPP.mnYear, tPP.mcMes)
                afrmCRP.Text = String.Format("{0}-{1}", afrmCRP.Text, aTextObject.Text)
            Case Else
                aResult.AppendMsg(1, String.Format("No existe reporte definido para {0}", tPP.mcNamRep))
        End Select

        If aResult.IsOk Then
            afrmCRP.mcrvForm.ReportSource = aReport
            afrmCRP.mcrvForm.ToolPanelView = CrystalDecisions.Windows.Forms.ToolPanelViewType.GroupTree
            afrmCRP.Show()
        End If

        Return aResult
    End Function

#End Region
    Private Sub mBtnAcerca_Click(sender As System.Object, e As System.EventArgs) Handles mBtnAcerca.Click
        Dim frmChild As New frmAcercaDe
        frmChild.ShowDialog()
    End Sub
End Class
