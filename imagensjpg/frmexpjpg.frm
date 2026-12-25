VERSION 5.00
Object = "{BDF6FCF6-E2A0-4DA6-8DF8-FA27594705C8}#26.1#0"; "XpControls.ocx"
Object = "{379157C5-E9BD-43F1-9F83-B037496BED42}#1.4#0"; "vbccr18.ocx"
Begin VB.Form Frmexpjpg 
   Caption         =   "Exportando "
   ClientHeight    =   5952
   ClientLeft      =   60
   ClientTop       =   456
   ClientWidth     =   8376
   Icon            =   "frmexpjpg.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5952
   ScaleWidth      =   8376
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      Height          =   1935
      Left            =   120
      ScaleHeight     =   1884
      ScaleWidth      =   1524
      TabIndex        =   10
      Top             =   2880
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VBCCR18.SpinBox QtdeDigitos 
      Height          =   375
      Left            =   3000
      TabIndex        =   5
      Top             =   480
      Width           =   615
      _ExtentX        =   1080
      _ExtentY        =   656
      Min             =   1
      Max             =   20
      Value           =   8
      TextAlignment   =   1
   End
   Begin VBCCR18.FrameW FrameW1 
      Height          =   2055
      Left            =   240
      TabIndex        =   11
      Top             =   120
      Width           =   4455
      _ExtentX        =   7853
      _ExtentY        =   3620
      Caption         =   "Exportar Usando"
      Begin VB.CheckBox SepararEmpresa 
         Caption         =   "Codigo contem empresa"
         Height          =   375
         Left            =   240
         TabIndex        =   9
         Top             =   1320
         Width           =   2295
      End
      Begin VBCCR18.CheckBoxW TiraCaracter 
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   840
         Width           =   2415
         _ExtentX        =   4255
         _ExtentY        =   656
         Value           =   1
         Caption         =   "Tira Caracters Pontuacao"
      End
      Begin VBCCR18.OptionButtonW PorNumero 
         Height          =   375
         Left            =   1560
         TabIndex        =   4
         Top             =   360
         Width           =   1095
         _ExtentX        =   1926
         _ExtentY        =   656
         Caption         =   "Numero"
      End
      Begin VBCCR18.OptionButtonW PorCodigo 
         Height          =   375
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   1095
         _ExtentX        =   1926
         _ExtentY        =   656
         Caption         =   "Codigo"
      End
   End
   Begin XPControls.XPButton Cmdiniciar 
      Height          =   495
      Left            =   5040
      TabIndex        =   2
      Top             =   240
      Width           =   1455
      _ExtentX        =   2561
      _ExtentY        =   868
      Picture         =   "frmexpjpg.frx":038A
      Caption         =   "&Exportar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin XPControls.XPButton CmdImportar 
      Height          =   495
      Left            =   5040
      TabIndex        =   8
      Top             =   840
      Width           =   1455
      _ExtentX        =   2561
      _ExtentY        =   868
      Picture         =   "frmexpjpg.frx":0724
      Caption         =   "&Importar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin XPControls.XPButton cmdBrowseFolder 
      Height          =   675
      Left            =   6720
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   2160
      Width           =   1575
      _ExtentX        =   2773
      _ExtentY        =   1185
      Picture         =   "frmexpjpg.frx":0ABE
      Caption         =   "Buscar Pasta"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   7.8
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VBCCR18.CommandButtonW cmdencerrar 
      Height          =   612
      Left            =   7080
      TabIndex        =   13
      Top             =   240
      Width           =   972
      _ExtentX        =   1715
      _ExtentY        =   1080
      Appearance      =   0
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      ImageListAlignment=   1
      Caption         =   "Retornar"
      Alignment       =   0
      VerticalAlignment=   0
      Picture         =   "frmexpjpg.frx":1058
      PictureAndCaption=   -1  'True
      WordWrap        =   0   'False
      Style           =   1
   End
   Begin VB.Label Caminho 
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   2280
      Width           =   6255
   End
   Begin VB.Label ccodigo 
      Height          =   315
      Left            =   3960
      TabIndex        =   1
      Top             =   5280
      Width           =   3675
   End
   Begin VB.Label Label1 
      Caption         =   "Aguarde Exportação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   5040
      Width           =   3375
   End
End
Attribute VB_Name = "Frmexpjpg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Const nFORMID = 1108
Const cFORMID = "expjpg"

Option Explicit
Dim cCAMJPG As String

Private Sub cmdBrowseFolder_Click()
  Dim PICBROWSE As String
  PICBROWSE = BrowseFolders(CLng(Me.hWnd), "Choose a location picture", BrowseForFolders, CSIDL_DESKTOP)
  If PICBROWSE <> "" Then
    Caminho.Caption = PICBROWSE & "\"
    cCAMJPG = PICBROWSE & "\"
  End If
End Sub


Private Sub CmdEncerrar_Click()
  Unload Me
End Sub

Private Sub CmdImportar_Click()
  Dim OBJCONN As ADODB.connection
  Dim OBJRSGLOB As ADODB.Recordset
  Dim strSQL As String
  Dim DBCONNSTR As String
  Dim iFileNum As Integer
  Dim lFileLength As Long
  Dim abBytes() As Byte
  Dim sTEMPFILE As String
  Dim cCAMPO As String
  Set OBJCONN = New ADODB.connection           'Create a new object
  Set OBJRSGLOB = New ADODB.Recordset


  cCAMPO = "IMAGEM"
  DBCONNSTR = GeracArq(cARQRTF)
  OBJCONN.Open DBCONNSTR
  If InStr(cARQRTF, "PF.MDB") > 0 Then
    strSQL = "SELECT CODINT AS NUMERO,FIG01 FROM PFS where (codint is not null) and codint<>''"
    cCAMPO = "FIG01"
  Else
    strSQL = "SELECT * FROM imagens where numero>0"
  End If
  OBJRSGLOB.Open strSQL, OBJCONN, adOpenForwardOnly, adLockOptimistic

  If Not OBJRSGLOB.RecordCount = 0 Then
    Do While (Not OBJRSGLOB.EOF)
      If IsNull(OBJRSGLOB(cCAMPO)) Then
        lFileLength = 0
      Else
        lFileLength = LenB(OBJRSGLOB(cCAMPO))
      End If
      If lFileLength > 1 Then              ' Ja carregado
      Else
        If PorCodigo.Value = True Then
          If TiraCaracter.Value = vbChecked Then
            sTEMPFILE = cCAMJPG & Trim(TiraOut(OBJRSGLOB.fields("codigo"))) + ".JPG"
          Else
            sTEMPFILE = cCAMJPG & Trim(OBJRSGLOB.fields("codigo")) + ".JPG"
          End If
        Else
          sTEMPFILE = cCAMJPG & Trim(StrZero(OBJRSGLOB.fields("NUMERO"), QtdeDigitos.Value)) + ".JPG"
        End If
        If FileConnExist(sTEMPFILE) Then
          ccodigo.Caption = OBJRSGLOB.fields("CODIGO")
          iFileNum = FreeFile
          Open sTEMPFILE For Binary Access Read As #iFileNum
          lFileLength = LOF(iFileNum)
          ReDim abBytes(lFileLength)
          Get #iFileNum, , abBytes()
          Close #iFileNum
          OBJRSGLOB.fields(cCAMPO).AppendChunk abBytes()
          OBJRSGLOB.Update
        End If
      End If
      OBJRSGLOB.MoveNext
    Loop
  End If
  ccodigo.Caption = ""
  Alert ("Importacao Concluida")

End Sub

Private Sub Cmdiniciar_Click()
  Dim OBJCONN As ADODB.connection
  Dim OBJRSGLOB As ADODB.Recordset
  Dim strSQL As String
  Dim CSQLI As String
  Dim DBCONNSTR As String
  Dim iFileNum As Integer
  Dim lFileLength As Long
  Dim abBytes() As Byte
  Dim sTEMPFILE As String
  Dim cCAMPO As String
  Dim cTable As String
  Dim cWhere As String
  Dim cCODIGOGRV As String
  Set OBJCONN = New ADODB.connection           'Create a new object
  Set OBJRSGLOB = New ADODB.Recordset
  Dim imgObj As Object
  
  cCAMPO = "IMAGEM"
  cTable = ""
  cWhere = ""
  DBCONNSTR = GeracArq(cARQRTF, , False)
  OBJCONN.Open DBCONNSTR
  If InStr(UCase(cARQRTF), "PF.MDB") > 0 Or InStr(UCase(cARQRTF), "PF.SQLITE") > 0 Then
    strSQL = "SELECT CODINT AS NUMERO,FIG01 FROM PFS where (codint is not null) and codint<>''"
    cTable = "PFS"
    cCAMPO = "FIG01"
    cWhere = "(codint is not null) and codint<>''"
    strSQL = cTable
  Else
    If PorCodigo.Value = True Then
       strSQL = "SELECT CODIGO,NUMERO FROM imagens where (codigo is not null) and codigo<>''"
       cWhere = "(codigo is not null) and codigo<>''"
    Else
       strSQL = "SELECT CODIGO,NUMERO FROM imagens where numero>0"
       cWhere = "numero>0"
    End If
    cTable = "imagens"
    cCAMPO = "imagem"
  End If
  If InStr(UCase(cARQRTF), "OL_LOGIX") > 0 Then
    cTable = ""
    cWhere = ""
    strSQL = " SELECT CAST(EMPRESA || TRIM(STRZERO(MATRICULA,8)) AS CHAR(10)) AS CODIGO, empresa, matricula as numero from rhu_funcio_foto"
  End If
  If InStr(UCase(cARQRTF), "DATAMACE") > 0 Then
    cTable = ""
    cWhere = ""
    strSQL = " SELECT"
    strSQL = strSQL & " RIGHT(TAB_CADFUN.FUN_COD_EMP,2) + RIGHT(FORMAT(TAB_CADFUN.FUN_REGISTRO,'00000000'),8) AS CODIGO"
    strSQL = strSQL & " ,FUN_REGISTRO as numero"
    strSQL = strSQL & " ,fotos.BN_FOTO as FOTO "
    strSQL = strSQL & " FROM gip.fotos AS gip"
    strSQL = strSQL & " LEFT JOIN Arquivos.FOTOS  AS fotos oN gip.cd_foto=FOTOS.cd_foto"
    strSQL = strSQL & " LEFT JOIN TAB_CADFUN ON gip.CD_FUN_KEY_NUMERO = TAB_CADFUN.FUN_KEY_NUMERO"
    strSQL = strSQL & " Where TAB_CADFUN.FUN_REGISTRO Is Not Null "
    cCAMPO = "FOTO"
  End If

'  OBJRSGLOB.Open strSQL, OBJCONN, adOpenForwardOnly, adLockReadOnly
  ' sqlite nao tem adOpenForwardOnly mudado para static
  If InStr(UCase(cARQRTF), ".SQLITE") > 0 Then
     OBJRSGLOB.Open strSQL, OBJCONN, adOpenStatic, adLockReadOnly
  Else
     OBJRSGLOB.Open strSQL, OBJCONN, adOpenForwardOnly, adLockReadOnly
  
  End If
  If Not OBJRSGLOB.RecordCount = 0 Then        'not Have
    Do While (Not OBJRSGLOB.EOF)
      ccodigo.Caption = OBJRSGLOB.fields("CODIGO")
      sTEMPFILE = cCAMJPG
      If SepararEmpresa.Value = True Or SepararEmpresa.Value = 1 Then
        sTEMPFILE = sTEMPFILE & Left(ccodigo, 2) & "\"
      End If
      If PorCodigo.Value = True Then
        If TiraCaracter.Value = vbChecked Then
          cCODIGOGRV = FixStr(OBJRSGLOB.fields("codigo").Value)
          cCODIGOGRV = TiraOut(cCODIGOGRV)
          cCODIGOGRV = Trim(cCODIGOGRV)
        Else
          cCODIGOGRV = FixStr(OBJRSGLOB.fields("CODIGO").Value)
          cCODIGOGRV = Trim(cCODIGOGRV)
        End If
        If SepararEmpresa.Value = True Or SepararEmpresa.Value = 1 Then
          cCODIGOGRV = Mid(cCODIGOGRV, 3)
        End If
      Else
        cCODIGOGRV = Trim(StrZero(OBJRSGLOB.fields("NUMERO"), QtdeDigitos.Value))
      End If
      sTEMPFILE = sTEMPFILE & cCODIGOGRV + ".JPG"
      If InStr(UCase(cARQRTF), "OL_LOGIX") > 0 Then
        CSQLI = "SELECT FOTO AS IMAGEM FROM rhu_funcio_foto  WHERE MATRICULA=" & OBJRSGLOB.fields("NUMERO")
        CSQLI = CSQLI & " and empresa=" & OBJRSGLOB.fields("EMPRESA")
        If ADOPegBlob(Picture1, cARQRTF, CSQLI, "", "IMAGEM") Then 'ADOPegBlob(cARQRTF, CSQLI, Picture1) Then
          'PicSaveLoad.SavePicture Picture1.Picture, sTEMPFILE, fmtJPEG, 70
          Set imgObj = stdImage.CreateFromStdPicture(Picture1.Picture)
          imgObj.ToFile sTEMPFILE, stdImgFormatJPEG, 70
        End If
      Else
        If InStr(UCase(cARQRTF), ".SQLITE") > 0 Then
           If PorCodigo.Value = True Then
              cWhere = "codigo='" & cCODIGOGRV & "'"
           Else
              cWhere = "numero=" & cCODIGOGRV
           End If
           ADOPegBlob Picture1, cARQRTF, cTable, cWhere, cCAMPO
           'PicSaveLoad.SavePicture Picture1.Picture, sTEMPFILE, fmtJPEG, 70
            Set imgObj = stdImage.CreateFromStdPicture(Picture1.Picture)
          imgObj.ToFile sTEMPFILE, stdImgFormatJPEG, 70
        Else
          If Not IsNull(OBJRSGLOB.fields(cCAMPO)) Then
            lFileLength = FixInt(LenB(OBJRSGLOB(cCAMPO)))
            If lFileLength > 0 Then
              iFileNum = FreeFile
              Open sTEMPFILE For Binary As #iFileNum
              abBytes = OBJRSGLOB(cCAMPO).GetChunk(lFileLength)
              Put #iFileNum, , abBytes()
              Close #iFileNum
            End If
          End If
        End If
      End If
      OBJRSGLOB.MoveNext
    Loop
  End If
  Alert ("Exportacao Concluida")
End Sub
Private Sub Form_Load()
  CenterFormToScreen Me
  Me.Caption = cFORMID
  HelpContextID = nFORMID

  cCAMJPG = PegPath("PATH", "IMGJPG")
  Caminho.Caption = cCAMJPG
End Sub

