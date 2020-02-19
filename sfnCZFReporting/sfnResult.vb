''' <summary>
''' Clase Utilizada para retornar los errores encontrados
''' </summary>
''' <remarks></remarks>
Public Class sfn_resultErr

    Private _nError As Integer
    Private _cErrMsg As String

    Public ReadOnly Property mcErrMsg() As String
        Get
            Return Me._cErrMsg
        End Get
    End Property

    Public Property mnError() As Integer
        Get
            Return Me._nError
        End Get
        Set(ByVal value As Integer)
            Me._nError = value
        End Set
    End Property

    Public ReadOnly Property IsOk() As Boolean
        Get
            Return (Me._nError = 0)
        End Get
    End Property

    Public ReadOnly Property IsWarning() As Boolean
        Get
            Return (Me._nError < 0)
        End Get
    End Property

    Public ReadOnly Property IsError() As Boolean
        Get
            Return (Me._nError > 0)
        End Get
    End Property

    Public Sub New()
        _nError = 0
        _cErrMsg = String.Empty
    End Sub

    ''' <summary>
    ''' Agregar Mensaje
    ''' </summary>
    ''' <param name="pcMsg"></param>
    ''' <remarks></remarks>
    Public Sub AppendMsg(ByVal pcMsg As String)
        Me._cErrMsg = Me._cErrMsg & pcMsg
    End Sub

    ''' <summary>
    ''' Agregar Error y Mensaje
    ''' </summary>
    ''' <param name="pnError"></param>
    ''' <param name="pcMsg"></param>
    ''' <remarks></remarks>
    Public Sub AppendMsg(ByVal pnError As Integer, ByVal pcMsg As String)
        If Not Me.IsOk Then

            Me._cErrMsg = Me._cErrMsg & Environment.NewLine
        End If

        'Incrementar el número de error
        Me._nError += pnError

        'Anexar Error
        Me.AppendMsg(pcMsg)
    End Sub


End Class

''' <summary>
''' Clase para parametros de Impresion
''' </summary>
''' <remarks></remarks>
Public Class sfn_ParaPrint
    Private _nYear As Integer = 0
    Private _nMes As Integer = 0
    Private _cMes As String = ""
    Private _cFullFileName As String = ""
    Private _cFullFNamePre As String = ""
    Private _cFileName As String = ""
    Private _cFNamePre As String = ""
    Private _cCnxString As String = ""
    Private _cCnxPre As String = ""
    Private _cSql As String = ""
    Private _oDatSet As DataSet
    Private _cCodRep As String = ""
    Private _cNamRep As String = ""

    Public Property mcMes() As String
        Get
            Return _cMes
        End Get
        Set(ByVal value As String)
            _cMes = value
        End Set
    End Property

    Public Property mcNamRep() As String
        Get
            Return _cNamRep
        End Get
        Set(ByVal value As String)
            _cNamRep = value
        End Set
    End Property
    Public Property moDatSet() As DataSet
        Get
            Return _oDatSet
        End Get
        Set(ByVal value As DataSet)
            _oDatSet = value
        End Set
    End Property

    Public Property mcCodRep() As String
        Get
            Return _cCodRep
        End Get
        Set(ByVal value As String)
            _cCodRep = value
        End Set
    End Property


    Public Property mcCnx() As String
        Get
            Return _cCnxString
        End Get
        Set(ByVal value As String)
            _cCnxString = value
        End Set
    End Property

    Public Property mcCnxPre() As String
        Get
            Return _cCnxPre
        End Get
        Set(ByVal value As String)
            _cCnxPre = value
        End Set
    End Property


    Public Property mcSql() As String
        Get
            Return _cSql
        End Get
        Set(ByVal value As String)
            _cSql = value
        End Set
    End Property

    Public Property mnYear() As Integer
        Get
            Return _nYear
        End Get
        Set(ByVal value As Integer)
            _nYear = value
        End Set
    End Property

    Public Property mnMes() As Integer
        Get
            Return _nMes
        End Get
        Set(ByVal value As Integer)
            _nMes = value
        End Set
    End Property

    Public Property mcFullFileName() As String
        Get
            Return _cFullFileName
        End Get
        Set(ByVal value As String)
            _cFullFileName = value
        End Set
    End Property

    Public Property mcFullFNamePre() As String
        Get
            Return _cFullFNamePre
        End Get
        Set(ByVal value As String)
            _cFullFNamePre = value
        End Set
    End Property


    Public Property mcFileName() As String
        Get
            Return _cFileName
        End Get
        Set(ByVal value As String)
            _cFileName = value
        End Set
    End Property

    Public Property mcFNamePre() As String
        Get
            Return _cFNamePre
        End Get
        Set(ByVal value As String)
            _cFNamePre = value
        End Set
    End Property

End Class