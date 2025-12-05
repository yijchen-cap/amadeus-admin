unit General;

interface

uses InvokeRegistry, SOAPHTTPClient, Types, XSBuiltIns;

type
  VerificarCIF         = class;
  GetDocumentMandatoDatos = class;
  Texto                = class;
  HomeNews             = class;
  NewsWhitePaper       = class;
  WebMenu              = class;
  WebMenuResponse      = class;
  EnvioCorreo          = class;
  Cuerpo_Email         = class;
  AuthSoapHeader       = class;
  DesplegablesDireccionResult = class;
  DesplegablesDireccionResponse = class;
  NewsWhitePaperResult = class;
  NewsWhitePaperResponse = class;
  HomeNewsResponse     = class;
  TimeResponse         = class;
  TextoResponse        = class;
  GetDocumentMandato   = class;
  AltaMandato          = class;
  AltaMandatoResponse  = class;
  GetDocumentMandatoDatosResponse = class;
  GetDocumentMandatoResponse = class;
  VerificarCIFResponse = class;

  VerificarCIF = class(TRemotable)
  private
    FCIF: WideString;
  public
    constructor Create; override;
  published
    property CIF: WideString read FCIF write FCIF;
  end;

  GetDocumentMandatoDatos = class(TRemotable)
  private
    FnumMandato: WideString;
  public
    constructor Create; override;
  published
    property numMandato: WideString read FnumMandato write FnumMandato;
  end;

  Texto = class(TRemotable)
  private
    FId: WideString;
  public
    constructor Create; override;
  published
    property Id: WideString read FId write FId;
  end;

  HomeNews = class(TRemotable)
  private
    FUsuario_ID: WideString;
  public
    constructor Create; override;
  published
    property Usuario_ID: WideString read FUsuario_ID write FUsuario_ID;
  end;

  NewsWhitePaper = class(TRemotable)
  private
    FUsuario_ID: WideString;
    FBusTitulo: WideString;
    FBusNoticia: WideString;
    FBusFechaInicio: WideString;
    FBusFechaFin: WideString;
    FnumeroFilas: WideString;
  public
    constructor Create; override;
  published
    property Usuario_ID: WideString read FUsuario_ID write FUsuario_ID;
    property BusTitulo: WideString read FBusTitulo write FBusTitulo;
    property BusNoticia: WideString read FBusNoticia write FBusNoticia;
    property BusFechaInicio: WideString read FBusFechaInicio write FBusFechaInicio;
    property BusFechaFin: WideString read FBusFechaFin write FBusFechaFin;
    property numeroFilas: WideString read FnumeroFilas write FnumeroFilas;
  end;

  WebMenu = class(TRemotable)
  private
    FUsuario_ID: WideString;
    FCu_cust_id: WideString;
  public
    constructor Create; override;
  published
    property Usuario_ID: WideString read FUsuario_ID write FUsuario_ID;
    property Cu_cust_id: WideString read FCu_cust_id write FCu_cust_id;
  end;

  WebMenuResult = array of Variant;

  WebMenuResponse = class(TRemotable)
  private
    FWebMenuResult: WebMenuResult;
  public
    constructor Create; override;
  published
    property WebMenuResult: WebMenuResult read FWebMenuResult write FWebMenuResult;
  end;

  EnvioCorreoResponse = array of Variant;
  Cuerpo_EmailResponse = array of Variant;
  Time       = array of Variant;
  DesplegablesDireccion = array of Variant;

  EnvioCorreo = class(TRemotable)
  private
    Ftipo: Integer;
    Fuser_id: Integer;
    Ftitulo: WideString;
    Fbody: WideString;
  public
    constructor Create; override;
  published
    property tipo: Integer read Ftipo write Ftipo;
    property user_id: Integer read Fuser_id write Fuser_id;
    property titulo: WideString read Ftitulo write Ftitulo;
    property body: WideString read Fbody write Fbody;
  end;

  Cuerpo_Email = class(TRemotable)
  private
    Ftipo: Integer;
    Fuser_id: Integer;
    Fcabecera_id: Integer;
    Fcust_id: Integer;
    FAsist_Conv_Id: Integer;
    Fcomentario: WideString;
    FSignInId: Integer;
  public
    constructor Create; override;
  published
    property tipo: Integer read Ftipo write Ftipo;
    property user_id: Integer read Fuser_id write Fuser_id;
    property cabecera_id: Integer read Fcabecera_id write Fcabecera_id;
    property cust_id: Integer read Fcust_id write Fcust_id;
    property Asist_Conv_Id: Integer read FAsist_Conv_Id write FAsist_Conv_Id;
    property comentario: WideString read Fcomentario write Fcomentario;
    property SignInId: Integer read FSignInId write FSignInId;
  end;

  AuthSoapHeader = class(TSOAPHeader)
  private
    FUserName: WideString;
    FPassword: WideString;
    FLoginEmail: WideString;
    FUserId: Integer;
  published
    property UserName: WideString read FUserName write FUserName;
    property Password: WideString read FPassword write FPassword;
    property LoginEmail: WideString read FLoginEmail write FLoginEmail;
    property UserId: Integer read FUserId write FUserId;
  end;

  DesplegablesDireccionResult = class(TRemotable)
  private
    Fschema: WideString;
  published
    property schema: WideString read Fschema write Fschema;
  end;

  DesplegablesDireccionResponse = class(TRemotable)
  private
    FDesplegablesDireccionResult: DesplegablesDireccionResult;
  public
    constructor Create; override;
    destructor Destroy; override;
  published
    property DesplegablesDireccionResult: DesplegablesDireccionResult read FDesplegablesDireccionResult write FDesplegablesDireccionResult;
  end;

  NewsWhitePaperResult = class(TRemotable)
  private
    Fschema: WideString;
  published
    property schema: WideString read Fschema write Fschema;
  end;

  NewsWhitePaperResponse = class(TRemotable)
  private
    FNewsWhitePaperResult: NewsWhitePaperResult;
  public
    constructor Create; override;
    destructor Destroy; override;
  published
    property NewsWhitePaperResult: NewsWhitePaperResult read FNewsWhitePaperResult write FNewsWhitePaperResult;
  end;

  HomeNewsResult = array of Variant;

  HomeNewsResponse = class(TRemotable)
  private
    FHomeNewsResult: HomeNewsResult;
  public
    constructor Create; override;
  published
    property HomeNewsResult: HomeNewsResult read FHomeNewsResult write FHomeNewsResult;
  end;

  TimeResponse = class(TRemotable)
  private
    FTimeResult: TXSDateTime;
  public
    constructor Create; override;
    destructor Destroy; override;
  published
    property TimeResult: TXSDateTime read FTimeResult write FTimeResult;
  end;

  TextoResult = array of Variant;

  TextoResponse = class(TRemotable)
  private
    FTextoResult: TextoResult;
  public
    constructor Create; override;
  published
    property TextoResult: TextoResult read FTextoResult write FTextoResult;
  end;

  GetDocumentMandato = class(TRemotable)
  private
    FPlantilla: Integer;
    FFicheroSalida: WideString;
    Fcargo: WideString;
    FIBAN: WideString;
    FSWIFT: WideString;
    FtxtNombre: WideString;
    FtxtRazonSocial: WideString;
    FtxtCIF: WideString;
    FtxtTitulo: WideString;
    FtxtDireccion: WideString;
    FtxtTlf: WideString;
    FtxtFax: WideString;
    FRBSi: Boolean;
    FRBNo: Boolean;
    FtxtNombreResponsable: WideString;
    FtxtApellidoResponsable: WideString;
    FtxtCorreoResponsable: WideString;
    FtxtEmpresa3: WideString;
    FRBAgente2: Boolean;
    FRBAdministrativo2: Boolean;
    FRBResponsable2: Boolean;
    FRBGente2: Boolean;
    FtxtEmail: WideString;
    FtxtNombreDireccion: WideString;
    FtxtNumeroDireccion: WideString;
    FtxtPortal: WideString;
    FtxtEscalera: WideString;
    FtxtPiso: WideString;
    FtxtPuerta: WideString;
    FtxtProvincia: WideString;
    FtxtPoblacion: WideString;
    FtxtCodPostal: WideString;
    FtxtFirmante: WideString;
    FtxtGrupo: WideString;
    FRBdomicilioIgualSi: Boolean;
    FtxtTlf2: WideString;
    FtxtFax2: WideString;
    FtxtEmail2: WideString;
    FtxtNombreDireccion2: WideString;
    FtxtNumeroDireccion2: WideString;
    FtxtEscalera2: WideString;
    FtxtPortal2: WideString;
    FtxtPiso2: WideString;
    FtxtPuerta2: WideString;
    FtxtProvincia2: WideString;
    FtxtPoblacion2: WideString;
    FtxtCodPostal2: WideString;
    FtxtEmpresa2: WideString;
    FtxtNombreContacto2: WideString;
    FtxtTlf3: WideString;
    FEmailContacto2: WideString;
    FRBPremiunSi: Boolean;
    FRBProfesionalSi: Boolean;
    FtxtNumLicencia: WideString;
    FtxtOrdenadoresAmadeus: WideString;
    FtxtOrdenadoresAgencia: WideString;
    FtxtNumeroOrdenadores: WideString;
    FtxtIATA: WideString;
    FRBAFASi: Boolean;
    FtxtBanco: WideString;
    FtxtOficina: WideString;
    FtxtDigitoC: WideString;
    FtxtCuenta: WideString;
    Fmandato: WideString;
  public
    constructor Create; override;
  published
    property Plantilla: Integer read FPlantilla write FPlantilla;
    property FicheroSalida: WideString read FFicheroSalida write FFicheroSalida;
    property cargo: WideString read Fcargo write Fcargo;
    property IBAN: WideString read FIBAN write FIBAN;
    property SWIFT: WideString read FSWIFT write FSWIFT;
    property txtNombre: WideString read FtxtNombre write FtxtNombre;
    property txtRazonSocial: WideString read FtxtRazonSocial write FtxtRazonSocial;
    property txtCIF: WideString read FtxtCIF write FtxtCIF;
    property txtTitulo: WideString read FtxtTitulo write FtxtTitulo;
    property txtDireccion: WideString read FtxtDireccion write FtxtDireccion;
    property txtTlf: WideString read FtxtTlf write FtxtTlf;
    property txtFax: WideString read FtxtFax write FtxtFax;
    property RBSi: Boolean read FRBSi write FRBSi;
    property RBNo: Boolean read FRBNo write FRBNo;
    property txtNombreResponsable: WideString read FtxtNombreResponsable write FtxtNombreResponsable;
    property txtApellidoResponsable: WideString read FtxtApellidoResponsable write FtxtApellidoResponsable;
    property txtCorreoResponsable: WideString read FtxtCorreoResponsable write FtxtCorreoResponsable;
    property txtEmpresa3: WideString read FtxtEmpresa3 write FtxtEmpresa3;
    property RBAgente2: Boolean read FRBAgente2 write FRBAgente2;
    property RBAdministrativo2: Boolean read FRBAdministrativo2 write FRBAdministrativo2;
    property RBResponsable2: Boolean read FRBResponsable2 write FRBResponsable2;
    property RBGente2: Boolean read FRBGente2 write FRBGente2;
    property txtEmail: WideString read FtxtEmail write FtxtEmail;
    property txtNombreDireccion: WideString read FtxtNombreDireccion write FtxtNombreDireccion;
    property txtNumeroDireccion: WideString read FtxtNumeroDireccion write FtxtNumeroDireccion;
    property txtPortal: WideString read FtxtPortal write FtxtPortal;
    property txtEscalera: WideString read FtxtEscalera write FtxtEscalera;
    property txtPiso: WideString read FtxtPiso write FtxtPiso;
    property txtPuerta: WideString read FtxtPuerta write FtxtPuerta;
    property txtProvincia: WideString read FtxtProvincia write FtxtProvincia;
    property txtPoblacion: WideString read FtxtPoblacion write FtxtPoblacion;
    property txtCodPostal: WideString read FtxtCodPostal write FtxtCodPostal;
    property txtFirmante: WideString read FtxtFirmante write FtxtFirmante;
    property txtGrupo: WideString read FtxtGrupo write FtxtGrupo;
    property RBdomicilioIgualSi: Boolean read FRBdomicilioIgualSi write FRBdomicilioIgualSi;
    property txtTlf2: WideString read FtxtTlf2 write FtxtTlf2;
    property txtTlf2: WideString read FtxtTlf2 write FtxtTlf2;
    property txtFax2: WideString read FtxtFax2 write FtxtFax2;
    property txtEmail2: WideString read FtxtEmail2 write FtxtEmail2;
    property txtNombreDireccion2: WideString read FtxtNombreDireccion2 write FtxtNombreDireccion2;
    property txtNumeroDireccion2: WideString read FtxtNumeroDireccion2 write FtxtNumeroDireccion2;
    property txtEscalera2: WideString read FtxtEscalera2 write FtxtEscalera2;
    property txtPortal2: WideString read FtxtPortal2 write FtxtPortal2;
    property txtPiso2: WideString read FtxtPiso2 write FtxtPiso2;
    property txtPuerta2: WideString read FtxtPuerta2 write FtxtPuerta2;
    property txtProvincia2: WideString read FtxtProvincia2 write FtxtProvincia2;
    property txtPoblacion2: WideString read FtxtPoblacion2 write FtxtPoblacion2;
    property txtCodPostal2: WideString read FtxtCodPostal2 write FtxtCodPostal2;
    property txtEmpresa2: WideString read FtxtEmpresa2 write FtxtEmpresa2;
    property txtNombreContacto2: WideString read FtxtNombreContacto2 write FtxtNombreContacto2;
    property txtTlf3: WideString read FtxtTlf3 write FtxtTlf3;
    property EmailContacto2: WideString read FEmailContacto2 write FEmailContacto2;
    property RBPremiunSi: Boolean read FRBPremiunSi write FRBPremiunSi;
    property RBProfesionalSi: Boolean read FRBProfesionalSi write FRBProfesionalSi;
    property txtNumLicencia: WideString read FtxtNumLicencia write FtxtNumLicencia;
    property txtOrdenadoresAmadeus: WideString read FtxtOrdenadoresAmadeus write FtxtOrdenadoresAmadeus;
    property txtOrdenadoresAgencia: WideString read FtxtOrdenadoresAgencia write FtxtOrdenadoresAgencia;
    property txtNumeroOrdenadores: WideString read FtxtNumeroOrdenadores write FtxtNumeroOrdenadores;
    property txtIATA: WideString read FtxtIATA write FtxtIATA;
    property RBAFASi: Boolean read FRBAFASi write FRBAFASi;
    property txtBanco: WideString read FtxtBanco write FtxtBanco;
    property txtOficina: WideString read FtxtOficina write FtxtOficina;
    property txtDigitoC: WideString read FtxtDigitoC write FtxtDigitoC;
    property txtCuenta: WideString read FtxtCuenta write FtxtCuenta;
    property mandato: WideString read Fmandato write Fmandato;
  end;

  AltaMandato = class(TRemotable)
  private
    Faction: WideString;
    FCU_CUST_ADMIN_NAME: WideString;
    FCU_CUST_ADMIN_ADDR: WideString;
    FCU_CUST_ADMIN_TYPE_VIA_ID_ID: Integer;
    FCU_CUST_ADMIN_ADDRESS_NAME: WideString;
    FCU_CUST_ADMIN_ADDRESS_NUMBER: WideString;
    FCU_CUST_ADMIN_ADDRESS_PORTAL: WideString;
    FCU_CUST_ADMIN_ADDRESS_STAIRS: WideString;
    FCU_CUST_ADMIN_ADDRESS_FLOOR: WideString;
    FCU_CUST_ADMIN_ADDRESS_DOOR: WideString;
    FCU_CUST_ADMIN_ADDRESS_ADDITTIONAL: WideString;
    FCU_CUST_ADMIN_CIUDAD: WideString;
    FCU_CUST_ADMIN_ZIP_CODE: WideString;
    FCU_CUST_ADMIN_CONTACT_NAME: WideString;
    FCU_CUST_ADMIN_CONTACT_SURNAME: WideString;
    FCU_CUST_ADMIN_CONTACT_CARGO: WideString;
    FCU_CUST_ACCOUNT: WideString;
    FCU_CUST_NIF: WideString;
    FCU_CUST_GAT: WideString;
    FCU_CUST_PRO_ADDR: WideString;
    FCU_CUST_PRO_CIUDAD: WideString;
    FCU_CUST_PRO_ZIP_CODE: WideString;
    FCU_PRO_PHONE: WideString;
    FCU_PROSPECT_MISMO_DOMICILIO_INSTALACION: Boolean;
    FCU_ADMINISTRADOR_NAME: WideString;
    FCU_ADMINISTRADOR_SURNAME: WideString;
    FCU_ADMINISTRADOR_PHONE: WideString;
    FCU_ADMINISTRADOR_FAX: WideString;
    FCU_ADMINISTRADOR_MAIL: WideString;
    FCU_CUST_RESPONSABLE_EXTRANET_NAME: WideString;
    FCU_CUST_RESPONSABLE_EXTRANET_SURNAME: WideString;
    FCU_CUST_RESPONSABLE_EXTRANET_MAIL: WideString;
    FCU_CUST_RESPONSABLE_EXTRANET_CARGO: WideString;
    FCU_CUST_RESPONSABLE_EXTRANET_EMPRESA: WideString;
    FCU_PROSPECT_TYPE_VIA_ID_ID: Integer;
    FCU_PROSPECT_ADDRESS_NAME: WideString;
    FCU_PROSPECT_ADDRESS_NUMBER: WideString;
    FCU_PROSPECT_ADDRESS_PORTAL: WideString;
    FCU_PROSPECT_ADDRESS_STAIRS: WideString;
    FCU_PROSPECT_ADDRESS_FLOOR: WideString;
    FCU_PROSPECT_ADDRESS_DOOR: WideString;
    FCU_PROSPECT_ADDRESS_ADDITTIONAL: WideString;
    FCU_PROSPECT_ESCUELA_ORDENADORESCENTRO: Integer;
    FElearning: Boolean;
    FCU_ADMIN_TYPE_ID: Integer;
    FCU_CITY_ID: WideString;
    FCU_CUST_ADMIN_PHONE: WideString;
    FCU_CUST_ADMIN_FAX: WideString;
    FCU_CUST_ADMIN_MAIL: WideString;
    FCU_PRO_CITY_ID: WideString;
    FCU_CUST_NAME: WideString;
    FCU_CUST_TYPE_ID: Integer;
    FCU_CUST_COMPANY: WideString;
    FCU_CUST_IATA: WideString;
    FIS_SNET: Boolean;
    FSNET: Integer;
    FIS_SAV: Boolean;
    FCRT: Integer;
    FPCP: Integer;
    FINSTALL_ALL_FARES: Boolean;
    FCU_CHAIN_NAME: WideString;
    FPais: WideString;
    FEntidad: WideString;
    FAgencia: WideString;
    FCodigo: WideString;
    FCompte: WideString;
    Fidentity: Integer;
  public
    constructor Create; override;
  published
    property action: WideString read Faction write Faction;
    property CU_CUST_ADMIN_NAME: WideString read FCU_CUST_ADMIN_NAME write FCU_CUST_ADMIN_NAME;
    property CU_CUST_ADMIN_ADDR: WideString read FCU_CUST_ADMIN_ADDR write FCU_CUST_ADMIN_ADDR;
    property CU_CUST_ADMIN_TYPE_VIA_ID_ID: Integer read FCU_CUST_ADMIN_TYPE_VIA_ID_ID write FCU_CUST_ADMIN_TYPE_VIA_ID_ID;
    property CU_CUST_ADMIN_ADDRESS_NAME: WideString read FCU_CUST_ADMIN_ADDRESS_NAME write FCU_CUST_ADMIN_ADDRESS_NAME;
    property CU_CUST_ADMIN_ADDRESS_NUMBER: WideString read FCU_CUST_ADMIN_ADDRESS_NUMBER write FCU_CUST_ADMIN_ADDRESS_NUMBER;
    property CU_CUST_ADMIN_ADDRESS_PORTAL: WideString read FCU_CUST_ADMIN_ADDRESS_PORTAL write FCU_CUST_ADMIN_ADDRESS_PORTAL;
    property CU_CUST_ADMIN_ADDRESS_STAIRS: WideString read FCU_CUST_ADMIN_ADDRESS_STAIRS write FCU_CUST_ADMIN_ADDRESS_STAIRS;
    property CU_CUST_ADMIN_ADDRESS_FLOOR: WideString read FCU_CUST_ADMIN_ADDRESS_FLOOR write FCU_CUST_ADMIN_ADDRESS_FLOOR;
    property CU_CUST_ADMIN_ADDRESS_DOOR: WideString read FCU_CUST_ADMIN_ADDRESS_DOOR write FCU_CUST_ADMIN_ADDRESS_DOOR;
    property CU_CUST_ADMIN_ADDRESS_ADDITTIONAL: WideString read FCU_CUST_ADMIN_ADDRESS_ADDITTIONAL write FCU_CUST_ADMIN_ADDRESS_ADDITTIONAL;
    property CU_CUST_ADMIN_CIUDAD: WideString read FCU_CUST_ADMIN_CIUDAD write FCU_CUST_ADMIN_CIUDAD;
    property CU_CUST_ADMIN_ZIP_CODE: WideString read FCU_CUST_ADMIN_ZIP_CODE write FCU_CUST_ADMIN_ZIP_CODE;
    property CU_CUST_ADMIN_CONTACT_NAME: WideString read FCU_CUST_ADMIN_CONTACT_NAME write FCU_CUST_ADMIN_CONTACT_NAME;
    property CU_CUST_ADMIN_CONTACT_SURNAME: WideString read FCU_CUST_ADMIN_CONTACT_SURNAME write FCU_CUST_ADMIN_CONTACT_SURNAME;
    property CU_CUST_ADMIN_CONTACT_CARGO: WideString read FCU_CUST_ADMIN_CONTACT_CARGO write FCU_CUST_ADMIN_CONTACT_CARGO;
    property CU_CUST_ACCOUNT: WideString read FCU_CUST_ACCOUNT write FCU_CUST_ACCOUNT;
    property CU_CUST_NIF: WideString read FCU_CUST_NIF write FCU_CUST_NIF;
    property CU_CUST_GAT: WideString read FCU_CUST_GAT write FCU_CUST_GAT;
    property CU_CUST_PRO_ADDR: WideString read FCU_CUST_PRO_ADDR write FCU_CUST_PRO_ADDR;
    property CU_CUST_PRO_CIUDAD: WideString read FCU_CUST_PRO_CIUDAD write FCU_CUST_PRO_CIUDAD;
    property CU_CUST_PRO_ZIP_CODE: WideString read FCU_CUST_PRO_ZIP_CODE write FCU_CUST_PRO_ZIP_CODE;
    property CU_PRO_PHONE: WideString read FCU_PRO_PHONE write FCU_PRO_PHONE;
    property CU_PROSPECT_MISMO_DOMICILIO_INSTALACION: Boolean read FCU_PROSPECT_MISMO_DOMICILIO_INSTALACION write FCU_PROSPECT_MISMO_DOMICILIO_INSTALACION;
    property CU_ADMINISTRADOR_NAME: WideString read FCU_ADMINISTRADOR_NAME write FCU_ADMINISTRADOR_NAME;
    property CU_ADMINISTRADOR_SURNAME: WideString read FCU_ADMINISTRADOR_SURNAME write FCU_ADMINISTRADOR_SURNAME;
    property CU_ADMINISTRADOR_PHONE: WideString read FCU_ADMINISTRADOR_PHONE write FCU_ADMINISTRADOR_PHONE;
    property CU_ADMINISTRADOR_FAX: WideString read FCU_ADMINISTRADOR_FAX write FCU_ADMINISTRADOR_FAX;
    property CU_ADMINISTRADOR_MAIL: WideString read FCU_ADMINISTRADOR_MAIL write FCU_ADMINISTRADOR_MAIL;
    property CU_CUST_RESPONSABLE_EXTRANET_NAME: WideString read FCU_CUST_RESPONSABLE_EXTRANET_NAME write FCU_CUST_RESPONSABLE_EXTRANET_NAME;
    property CU_CUST_RESPONSABLE_EXTRANET_SURNAME: WideString read FCU_CUST_RESPONSABLE_EXTRANET_SURNAME write FCU_CUST_RESPONSABLE_EXTRANET_SURNAME;
    property CU_CUST_RESPONSABLE_EXTRANET_MAIL: WideString read FCU_CUST_RESPONSABLE_EXTRANET_MAIL write FCU_CUST_RESPONSABLE_EXTRANET_MAIL;
    property CU_CUST_RESPONSABLE_EXTRANET_CARGO: WideString read FCU_CUST_RESPONSABLE_EXTRANET_CARGO write FCU_CUST_RESPONSABLE_EXTRANET_CARGO;
    property CU_CUST_RESPONSABLE_EXTRANET_EMPRESA: WideString read FCU_CUST_RESPONSABLE_EXTRANET_EMPRESA write FCU_CUST_RESPONSABLE_EXTRANET_EMPRESA;
    property CU_PROSPECT_TYPE_VIA_ID_ID: Integer read FCU_PROSPECT_TYPE_VIA_ID_ID write FCU_PROSPECT_TYPE_VIA_ID_ID;
    property CU_PROSPECT_ADDRESS_NAME: WideString read FCU_PROSPECT_ADDRESS_NAME write FCU_PROSPECT_ADDRESS_NAME;
    property CU_PROSPECT_ADDRESS_NUMBER: WideString read FCU_PROSPECT_ADDRESS_NUMBER write FCU_PROSPECT_ADDRESS_NUMBER;
    property CU_PROSPECT_ADDRESS_PORTAL: WideString read FCU_PROSPECT_ADDRESS_PORTAL write FCU_PROSPECT_ADDRESS_PORTAL;
    property CU_PROSPECT_ADDRESS_STAIRS: WideString read FCU_PROSPECT_ADDRESS_STAIRS write FCU_PROSPECT_ADDRESS_STAIRS;
    property CU_PROSPECT_ADDRESS_FLOOR: WideString read FCU_PROSPECT_ADDRESS_FLOOR write FCU_PROSPECT_ADDRESS_FLOOR;
    property CU_PROSPECT_ADDRESS_DOOR: WideString read FCU_PROSPECT_ADDRESS_DOOR write FCU_PROSPECT_ADDRESS_DOOR;
    property CU_PROSPECT_ADDRESS_ADDITTIONAL: WideString read FCU_PROSPECT_ADDRESS_ADDITTIONAL write FCU_PROSPECT_ADDRESS_ADDITTIONAL;
    property CU_PROSPECT_ESCUELA_ORDENADORESCENTRO: Integer read FCU_PROSPECT_ESCUELA_ORDENADORESCENTRO write FCU_PROSPECT_ESCUELA_ORDENADORESCENTRO;
    property Elearning: Boolean read FElearning write FElearning;
    property CU_ADMIN_TYPE_ID: Integer read FCU_ADMIN_TYPE_ID write FCU_ADMIN_TYPE_ID;
    property CU_CITY_ID: WideString read FCU_CITY_ID write FCU_CITY_ID;
    property CU_CUST_ADMIN_PHONE: WideString read FCU_CUST_ADMIN_PHONE write FCU_CUST_ADMIN_PHONE;
    property CU_CUST_ADMIN_FAX: WideString read FCU_CUST_ADMIN_FAX write FCU_CUST_ADMIN_FAX;
    property CU_CUST_ADMIN_MAIL: WideString read FCU_CUST_ADMIN_MAIL write FCU_CUST_ADMIN_MAIL;
    property CU_PRO_CITY_ID: WideString read FCU_PRO_CITY_ID write FCU_PRO_CITY_ID;
    property CU_CUST_NAME: WideString read FCU_CUST_NAME write FCU_CUST_NAME;
    property CU_CUST_TYPE_ID: Integer read FCU_CUST_TYPE_ID write FCU_CUST_TYPE_ID;
    property CU_CUST_COMPANY: WideString read FCU_CUST_COMPANY write FCU_CUST_COMPANY;
    property CU_CUST_IATA: WideString read FCU_CUST_IATA write FCU_CUST_IATA;
    property IS_SNET: Boolean read FIS_SNET write FIS_SNET;
    property SNET: Integer read FSNET write FSNET;
    property IS_SAV: Boolean read FIS_SAV write FIS_SAV;
    property CRT: Integer read FCRT write FCRT;
    property PCP: Integer read FPCP write FPCP;
    property INSTALL_ALL_FARES: Boolean read FINSTALL_ALL_FARES write FINSTALL_ALL_FARES;
    property CU_CHAIN_NAME: WideString read FCU_CHAIN_NAME write FCU_CHAIN_NAME;
    property Pais: WideString read FPais write FPais;
    property Entidad: WideString read FEntidad write FEntidad;
    property Agencia: WideString read FAgencia write FAgencia;
    property Codigo: WideString read FCodigo write FCodigo;
    property Compte: WideString read FCompte write FCompte;
    property identity: Integer read Fidentity write Fidentity;
  end;

  AltaMandatoResult = array of Variant;

  AltaMandatoResponse = class(TRemotable)
  private
    FAltaMandatoResult: AltaMandatoResult;
  public
    constructor Create; override;
  published
    property AltaMandatoResult: AltaMandatoResult read FAltaMandatoResult write FAltaMandatoResult;
  end;

  GetDocumentMandatoDatosResponse = class(TRemotable)
  private
    FGetDocumentMandatoDatosResult: TByteDynArray;
  public
    constructor Create; override;
  published
    property GetDocumentMandatoDatosResult: TByteDynArray read FGetDocumentMandatoDatosResult write FGetDocumentMandatoDatosResult;
  end;

  GetDocumentMandatoResponse = class(TRemotable)
  private
    FGetDocumentMandatoResult: TByteDynArray;
  public
    constructor Create; override;
  published
    property GetDocumentMandatoResult: TByteDynArray read FGetDocumentMandatoResult write FGetDocumentMandatoResult;
  end;

  VerificarCIFResult = array of Variant;

  VerificarCIFResponse = class(TRemotable)
  private
    FVerificarCIFResult: VerificarCIFResult;
  public
    constructor Create; override;
  published
    property VerificarCIFResult: VerificarCIFResult read FVerificarCIFResult write FVerificarCIFResult;
  end;

  GeneralSoap = interface(IInvokable)
  ['{EF7E9039-9736-D0FE-38A0-76F65E542DD8}']
    function  WebMenu(const parameters: WebMenu): WebMenuResponse; stdcall;
    function  DesplegablesDireccion(const parameters: DesplegablesDireccion): DesplegablesDireccionResponse; stdcall;
    function  NewsWhitePaper(const parameters: NewsWhitePaper): NewsWhitePaperResponse; stdcall;
    function  HomeNews(const parameters: HomeNews): HomeNewsResponse; stdcall;
    function  Time(const parameters: Time): TimeResponse; stdcall;
    function  Texto(const parameters: Texto): TextoResponse; stdcall;
    function  Cuerpo_Email(const parameters: Cuerpo_Email): Cuerpo_EmailResponse; stdcall;
    function  EnvioCorreo(const parameters: EnvioCorreo): EnvioCorreoResponse; stdcall;
    function  AltaMandato(const parameters: AltaMandato): AltaMandatoResponse; stdcall;
    function  GetDocumentMandato(const parameters: GetDocumentMandato): GetDocumentMandatoResponse; stdcall;
    function  GetDocumentMandatoDatos(const parameters: GetDocumentMandatoDatos): GetDocumentMandatoDatosResponse; stdcall;
    function  VerificarCIF(const parameters: VerificarCIF): VerificarCIFResponse; stdcall;
  end;

function GetGeneralSoap(UseWSDL: Boolean=System.False; Addr: string=''; HTTPRIO: THTTPRIO = nil): GeneralSoap;

implementation

function GetGeneralSoap(UseWSDL: Boolean; Addr: string; HTTPRIO: THTTPRIO): GeneralSoap;
const
  defWSDL = 'http://ws2.extranet.savia.es/WSGeneral/General.asmx?WSDL';
  defURL  = 'http://ws2.extranet.savia.es/WSGeneral/General.asmx';
  defSvc  = 'General';
  defPrt  = 'GeneralSoap';
var
  RIO: THTTPRIO;
begin
  Result := nil;
  if (Addr = '') then
  begin
    if UseWSDL then
      Addr := defWSDL
    else
      Addr := defURL;
  end;
  if HTTPRIO = nil then
    RIO := THTTPRIO.Create(nil)
  else
    RIO := HTTPRIO;
  try
    Result := (RIO as GeneralSoap);
    if UseWSDL then
    begin
      RIO.WSDLLocation := Addr;
      RIO.Service := defSvc;
      RIO.Port := defPrt;
    end else
      RIO.URL := Addr;
  finally
    if (Result = nil) and (HTTPRIO = nil) then
      RIO.Free;
  end;
end;

constructor VerificarCIF.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor GetDocumentMandatoDatos.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor Texto.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor HomeNews.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor NewsWhitePaper.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor WebMenu.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor WebMenuResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor EnvioCorreo.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor Cuerpo_Email.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor DesplegablesDireccionResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

destructor DesplegablesDireccionResponse.Destroy;
begin
  if Assigned(FDesplegablesDireccionResult) then
    FDesplegablesDireccionResult.Free;
  inherited Destroy;
end;

constructor NewsWhitePaperResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

destructor NewsWhitePaperResponse.Destroy;
begin
  if Assigned(FNewsWhitePaperResult) then
    FNewsWhitePaperResult.Free;
  inherited Destroy;
end;

constructor HomeNewsResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor TimeResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

destructor TimeResponse.Destroy;
begin
  if Assigned(FTimeResult) then
    FTimeResult.Free;
  inherited Destroy;
end;

constructor TextoResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor GetDocumentMandato.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor AltaMandato.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor AltaMandatoResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor GetDocumentMandatoDatosResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor GetDocumentMandatoResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

constructor VerificarCIFResponse.Create;
begin
  inherited Create;
  FSerializationOptions := [xoLiteralParam];
end;

initialization
  InvRegistry.RegisterInterface(TypeInfo(GeneralSoap), 'http://tempuri.org/', 'utf-8');
  InvRegistry.RegisterDefaultSOAPAction(TypeInfo(GeneralSoap), 'http://tempuri.org/%operationName%');
  InvRegistry.RegisterInvokeOptions(TypeInfo(GeneralSoap), ioDocument);
  InvRegistry.RegisterInvokeOptions(TypeInfo(GeneralSoap), ioLiteral);
  InvRegistry.RegisterHeaderClass(TypeInfo(GeneralSoap), AuthSoapHeader, 'AuthSoapHeader', '');
  RemClassRegistry.RegisterXSClass(VerificarCIF, 'http://tempuri.org/', 'VerificarCIF');
  RemClassRegistry.RegisterSerializeOptions(VerificarCIF, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(GetDocumentMandatoDatos, 'http://tempuri.org/', 'GetDocumentMandatoDatos');
  RemClassRegistry.RegisterSerializeOptions(GetDocumentMandatoDatos, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(Texto, 'http://tempuri.org/', 'Texto');
  RemClassRegistry.RegisterSerializeOptions(Texto, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(HomeNews, 'http://tempuri.org/', 'HomeNews');
  RemClassRegistry.RegisterSerializeOptions(HomeNews, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(NewsWhitePaper, 'http://tempuri.org/', 'NewsWhitePaper');
  RemClassRegistry.RegisterSerializeOptions(NewsWhitePaper, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(WebMenu, 'http://tempuri.org/', 'WebMenu');
  RemClassRegistry.RegisterSerializeOptions(WebMenu, [xoLiteralParam]);
  RemClassRegistry.RegisterXSInfo(TypeInfo(WebMenuResult), 'http://tempuri.org/', 'WebMenuResult');
  RemClassRegistry.RegisterXSClass(WebMenuResponse, 'http://tempuri.org/', 'WebMenuResponse');
  RemClassRegistry.RegisterSerializeOptions(WebMenuResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSInfo(TypeInfo(EnvioCorreoResponse), 'http://tempuri.org/', 'EnvioCorreoResponse');
  RemClassRegistry.RegisterXSInfo(TypeInfo(Cuerpo_EmailResponse), 'http://tempuri.org/', 'Cuerpo_EmailResponse');
  RemClassRegistry.RegisterXSInfo(TypeInfo(Time), 'http://tempuri.org/', 'Time');
  RemClassRegistry.RegisterXSInfo(TypeInfo(DesplegablesDireccion), 'http://tempuri.org/', 'DesplegablesDireccion');
  RemClassRegistry.RegisterXSClass(EnvioCorreo, 'http://tempuri.org/', 'EnvioCorreo');
  RemClassRegistry.RegisterSerializeOptions(EnvioCorreo, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(Cuerpo_Email, 'http://tempuri.org/', 'Cuerpo_Email');
  RemClassRegistry.RegisterSerializeOptions(Cuerpo_Email, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(AuthSoapHeader, 'http://tempuri.org/', 'AuthSoapHeader');
  RemClassRegistry.RegisterXSClass(DesplegablesDireccionResult, 'http://tempuri.org/', 'DesplegablesDireccionResult');
  RemClassRegistry.RegisterXSClass(DesplegablesDireccionResponse, 'http://tempuri.org/', 'DesplegablesDireccionResponse');
  RemClassRegistry.RegisterSerializeOptions(DesplegablesDireccionResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(NewsWhitePaperResult, 'http://tempuri.org/', 'NewsWhitePaperResult');
  RemClassRegistry.RegisterXSClass(NewsWhitePaperResponse, 'http://tempuri.org/', 'NewsWhitePaperResponse');
  RemClassRegistry.RegisterSerializeOptions(NewsWhitePaperResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSInfo(TypeInfo(HomeNewsResult), 'http://tempuri.org/', 'HomeNewsResult');
  RemClassRegistry.RegisterXSClass(HomeNewsResponse, 'http://tempuri.org/', 'HomeNewsResponse');
  RemClassRegistry.RegisterSerializeOptions(HomeNewsResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(TimeResponse, 'http://tempuri.org/', 'TimeResponse');
  RemClassRegistry.RegisterSerializeOptions(TimeResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSInfo(TypeInfo(TextoResult), 'http://tempuri.org/', 'TextoResult');
  RemClassRegistry.RegisterXSClass(TextoResponse, 'http://tempuri.org/', 'TextoResponse');
  RemClassRegistry.RegisterSerializeOptions(TextoResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(GetDocumentMandato, 'http://tempuri.org/', 'GetDocumentMandato');
  RemClassRegistry.RegisterSerializeOptions(GetDocumentMandato, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(AltaMandato, 'http://tempuri.org/', 'AltaMandato');
  RemClassRegistry.RegisterSerializeOptions(AltaMandato, [xoLiteralParam]);
  RemClassRegistry.RegisterXSInfo(TypeInfo(AltaMandatoResult), 'http://tempuri.org/', 'AltaMandatoResult');
  RemClassRegistry.RegisterXSClass(AltaMandatoResponse, 'http://tempuri.org/', 'AltaMandatoResponse');
  RemClassRegistry.RegisterSerializeOptions(AltaMandatoResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(GetDocumentMandatoDatosResponse, 'http://tempuri.org/', 'GetDocumentMandatoDatosResponse');
  RemClassRegistry.RegisterSerializeOptions(GetDocumentMandatoDatosResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSClass(GetDocumentMandatoResponse, 'http://tempuri.org/', 'GetDocumentMandatoResponse');
  RemClassRegistry.RegisterSerializeOptions(GetDocumentMandatoResponse, [xoLiteralParam]);
  RemClassRegistry.RegisterXSInfo(TypeInfo(VerificarCIFResult), 'http://tempuri.org/', 'VerificarCIFResult');
  RemClassRegistry.RegisterXSClass(VerificarCIFResponse, 'http://tempuri.org/', 'VerificarCIFResponse');
  RemClassRegistry.RegisterSerializeOptions(VerificarCIFResponse, [xoLiteralParam]);
end.