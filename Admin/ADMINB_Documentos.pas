unit ADMINB_Documentos;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Buttons, DB, ADODB, Variants, Functions, UDADMINB, ComCtrls, 
  DBCtrls, ExtCtrls, Grids, DBGrids, DbAGrids, Mask, ToolEdit, RXDBCtrl,
  RxDBComb, ImgList, InvokeRegistry, Rio, SOAPHTTPClient, ShellAPI, RxQuery,
  XSBuiltIns, StrUtils, SHDocVw, MSHTML, uwsGeneralExtranet, DragDrop, DropTarget,
  DragDropInternet, DragDropFile, ComObj, CopyPaste, MapiDefs, ArchivarDocuware;

// Déclarations des fonctions exportées
function ArchivarDW(FADMINB: TFADMINB; var ModFic: boolean): integer;
procedure ValidaDocuware(FADMINB: TFADMINB);
procedure ValidaContrato(FADMINB: TFADMINB);
function ValidaContDup(FADMINB: TFADMINB; tipo: string; var mensaje: string): boolean;
procedure CargaContra1A(FADMINB: TFADMINB);
procedure CargaTipoDocumento(FADMINB: TFADMINB; tipo: integer);
procedure CargaTipoDW(FADMINB: TFADMINB; docTypeName: String);
procedure CargaTConDW(FADMINB: TFADMINB; docTypeName: String);
procedure CargaDocSapInvo(FADMINB: TFADMINB);
procedure MostrarDW(FADMINB: TFADMINB; Sender: TObject);
function AccesDW(FADMINB: TFADMINB): boolean;
procedure btnNuevoRSocContClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnEditaRSocContClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnSalvaRSocContClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnCancelRSocContClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnNuevoRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnEditaRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnSalvaRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnCancelRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnBajaRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
procedure btnDWConRSocContClick(FADMINB: TFADMINB; Sender: TObject);
procedure CopyDWKeyUp(FADMINB: TFADMINB; Sender: TObject; var Key: Word; Shift: TShiftState);
procedure DropEmptyTarget1Drop(FADMINB: TFADMINB; Sender: TObject; ShiftState: TShiftState; APoint: TPoint; var Effect: Integer);
procedure dbCbDocTypeExit(FADMINB: TFADMINB; Sender: TObject);
procedure dbCbRSocCont1AExit(FADMINB: TFADMINB; Sender: TObject);
procedure dbRgRSocContAcuerdoExit(FADMINB: TFADMINB; Sender: TObject);
procedure DbCbTipoDocDWDropDown(FADMINB: TFADMINB; Sender: TObject);
procedure DbCbDocDWChange(FADMINB: TFADMINB; Sender: TObject);
procedure DbCbTConDWDropDown(FADMINB: TFADMINB; Sender: TObject);
procedure btnBusFileRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
procedure chkRenovaClick(FADMINB: TFADMINB; Sender: TObject);
procedure cbRenovaExit(FADMINB: TFADMINB; Sender: TObject);

implementation

uses ADMINB, ADMINB_Core;

// Implémentation des fonctions
function ArchivarDW(FADMINB: TFADMINB; var ModFic: boolean): integer;
var
  mC: ContratosDocu;
  DocId: integer;
  fecha: TXSDateTime;
  Admin, Nombre: String;
begin
  ModFic := False;
  if FADMINB.cbAccount.Visible then
    Admin := Trim(FADMINB.cbAccount.Text)
  else
    Admin := trim(FADMINB.cbResProvEd.Text);
  nombre := copy(FADMINB.DbGRsoc.DataSource.DataSet.FieldbyName('CU_CUST_ADMIN_NAME').asstring, 1, 40);

  mC := ContratosDocu.Create;
  mc.CIF := trim(copy(UDADMINB.MDADMINB.spa_admin_busq.FieldByName('cu_cust_nif').AsString, 1, 20));
  mc.Nombre := trim(nombre);
  mc.Usuario := trim(copy(FADMINB.UserName, 1, 40));
  MC.Referencia := trim(copy(UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_REFERENCIA').AsString, 1, 20));
  if trim(UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_NOTAS').AsString) <> '' then
    MC.Notas := trim(UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_NOTAS').AsString);

  fecha := TXSDateTime.Create;
  fecha.AsDateTime := now;
  mc.TipoDocumento := trim(copy(UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_TIPO').AsString, 1, 40));
  mc.Archivador := trim(UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_ARCHIVADOR_NAME').AsString);
  MC.AccountManager := copy(Admin, 1, 50);

  DocId := -1;
  if UDADMINB.MDADMINB.rxDocuware.FieldByName('PDF').AsBoolean then
  begin
    if UDADMINB.MDADMINB.accion = 'U' then
    begin
      mc.DocID := UDADMINB.MDADMINB.rxDocuware.FieldByName('DwDocId').AsInteger;
      if trim(FADMINB.edFileRsocDW.Text) <> '' then
      begin
        mc.FechaDocumento := fecha;
        try
          if ArchivarDocuware.ModificarFichero(FADMINB.urlsWSservices.urlDocuware, UDADMINB.MDADMINB.rxDocuware.FieldByName('DwDocId').AsInteger,
            trim(UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_ARCHIVADOR_NAME').AsString),
            FADMINB.httprio1, trim(FADMINB.edFileRsocDW.Text)) then
          begin
            DocId := UDADMINB.MDADMINB.rxDocuware.FieldByName('DwDocId').AsInteger;
            ModFic := true;
          end
          else
          begin
            ShowMessage('El fichero no fue actualizado correctamente: ' + chr(13) + trim(FADMINB.edFileRsocDW.Text));
            result := -1;
            exit;
          end;
        except
          ShowMessage('El fichero no fue actualizado correctamente, asegurese de que no está abierto: ' + chr(13) + trim(FADMINB.edFileRsocDW.Text));
          result := -1;
          exit;
        end;
      end;
      fecha.AsDateTime := UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA').AsDateTime;
      mc.FechaDocumento := fecha;
      if not ArchivarDocuware.ActualizarDatosContrato(FADMINB.urlsWSservices.urlDocuware, mc, FADMINB.httprio1) then
      begin
        ShowMessage('Los datos no han sido correctamente actualizados');
        result := -1;
        exit;
      end
      else
        DocId := UDADMINB.MDADMINB.rxDocuware.FieldByName('DwDocId').AsInteger;
    end
    else
      ShowMessage('Hay un error en la accion asignada, error en la programación');
  end
  else
  begin
    try
      mc.FechaDocumento := fecha;
      ArchivarDocuware.GuardarContrato(FADMINB.urlsWSservices.urlDocuware, mc, DocID, FADMINB.httprio1, trim(FADMINB.edFileRsocDW.Text));
      ModFic := true;
    except
      ShowMessage('El fichero no fue actualizado correctamente, asegurese de que no está abierto: ' + chr(13) + trim(FADMINB.edFileRsocDW.Text));
    end;
  end;
  result := DocId;
end;

procedure ValidaDocuware(FADMINB: TFADMINB);
begin
  FADMINB.btnSalvaRsocDW.SetFocus;
  if (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'I')
    or (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'U') then
  begin
    if UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_dw_doc_tipo').IsNull then
    begin
      ShowMessage('El NOMBRE ARCHIVO no puede quedar vacío.');
      Abort;
    end;
    if UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA').IsNull then
    begin
      ShowMessage('La FECHA ARCHIVO no puede quedar vacío.');
      Abort;
    end;
  end;
  if not UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_admin_doc_type_id').IsNull
    and UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_admin_doc_id').IsNull then
  begin
    ShowMessage('Si ha elegido un DOCUMENTO, el NOMBRE DOC no puede quedar vacío.');
    Abort;
  end;
end;

procedure ValidaContrato(FADMINB: TFADMINB);
var
  mensaje: string;
  doctype: integer;
begin
  if (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'I')
    or (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'U') then
  begin
    if trim(FADMINB.dbCbDocType.text) = '' then
    begin
      ShowMessage('El DOCUMENTO no puede quedar vacío.');
      abort;
    end;
    doctype := strtoint(CBoxGetSelCodigo(FADMINB.dbCbDocType));
    if (FADMINB.dbRgRSocContAcuerdo.ItemIndex < 0) and (doctype = 1) then
    begin
      ShowMessage('Debe elegir el tipo de contrato ESTANDAR/ACUERDO.');
      UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_ACUERDO').Clear;
      Abort;
    end
    else
    begin
      if FADMINB.dbRgRSocContAcuerdo.ItemIndex = 0 then
        UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_FEC_VTO').Clear;

      if (FADMINB.dbRgRSocContAcuerdo.ItemIndex = 1)
        and (UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_FEC_VTO').IsNull) then
      begin
        ShowMessage('La FECHA DE VENCIMIENTO del contrato no puede quedar vacía para el tipo ACUERDO.');
        Abort;
      end;
    end;

    if doctype = 2 then
      if UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_FEC_VTO').IsNull then
      begin
        ShowMessage('La FECHA DE VENCIMIENTO no puede quedar vacía para un WEIVER.');
        Abort;
      end;

    if UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_NAME').IsNull then
    begin
      ShowMessage('El NOMBRE DE DOCUMENTO no puede quedar vacío.');
      Abort;
    end;

    if not ValidaContDup(FADMINB, FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion, mensaje) then
    begin
      ShowMessage(mensaje);
      Abort;
    end;

    if UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_FEC_ALTA').IsNull then
    begin
      ShowMessage('La FECHA DE ALTA del contrato no puede quedar vacía.');
      Abort;
    end;
    if FADMINB.chkRenova.Checked then
      if (MessageBox(0, 'Se ha modificado la fecha de vencimiento. ¿Está de acuerdo con la nueva fecha?',
        'ATENCION', MB_ICONQUESTION or MB_YESNO or MB_DEFBUTTON1) = idNo) then
        Abort;
  end;
end;

function ValidaContDup(FADMINB: TFADMINB; tipo: string; var mensaje: string): boolean;
begin
  UDADMINB.MDADMINB.spa1.Close;
  UDADMINB.MDADMINB.spa1.Connection := getADOConn;
  setparamsAdo('SPR_CU_ADMIN_DOCUMENTS', UDADMINB.MDADMINB.spa1);
  UDADMINB.MDADMINB.spa1.Parameters.Refresh;
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_all'] := 4;
  if tipo = 'I' then
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_ID'] := null;
  if tipo = 'U' then
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_ID'] :=
      UDADMINB.MDADMINB.rxDocument.FieldValues['CU_ADMIN_DOC_ID'];
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_ID'] := FADMINB.cu_admin_id;

  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_NAME'] :=
    UDADMINB.MDADMINB.rxDocument.FieldValues['CU_ADMIN_DOC_NAME'];

  if UDADMINB.MDADMINB.rxDocument.FieldByName('CU_CUST_ID').IsNull then
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_CUST_ID'] := null
  else
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_CUST_ID'] := UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_ID'];

  if UDADMINB.MDADMINB.rxDocument.FieldByName('CU_CUST_VIR_ID').IsNull then
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_CUST_VIR_ID'] := null
  else
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_CUST_VIR_ID'] := UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_VIR_ID'];

  if UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_TYPE_ID').IsNull then
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_TYPE_ID'] := null
  else
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_TYPE_ID'] := UDADMINB.MDADMINB.rxDocument.FieldValues['CU_ADMIN_DOC_TYPE_ID'];

  UDADMINB.MDADMINB.spa1.Open;
  mensaje := trim(UDADMINB.MDADMINB.spa1.FieldByName('mensaje').AsString);
  if mensaje = '' then
    result := true
  else
    result := false;
  UDADMINB.MDADMINB.spa1.Close;
end;

procedure CargaContra1A(FADMINB: TFADMINB);
begin
  UDADMINB.MDADMINB.spa1.Close;
  UDADMINB.MDADMINB.spa1.Connection := getADOConn;
  setparamsAdo('SPR_CU_ADMIN_DOCUMENTS', UDADMINB.MDADMINB.spa1);
  UDADMINB.MDADMINB.spa1.Parameters.Refresh;
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_all'] := 3;
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_ID'] := FADMINB.cu_admin_id;
  CBoxDropDownAllSpField(FADMINB.dbCbRSocCont1A, UDADMINB.MDADMINB.spa1, 0, 1);
  UDADMINB.MDADMINB.spa1.Close;
end;

procedure CargaTipoDocumento(FADMINB: TFADMINB; tipo: integer);
begin
  UDADMINB.MDADMINB.spa1.Close;
  UDADMINB.MDADMINB.spa1.Connection := getADOConn;
  setparamsAdo('SPR_CU_ADMIN_DOCUMENTS', UDADMINB.MDADMINB.spa1);
  UDADMINB.MDADMINB.spa1.Parameters.Refresh;
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_all'] := 1;
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_ID'] := null;
  if tipo = -99 then
  begin
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_TYPE_ID'] := null;
    CBoxDropDownAllSpField(FADMINB.CbNombreDoc, UDADMINB.MDADMINB.spa1, 0, 0);
  end
  else
  begin
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_TYPE_ID'] := tipo;
    CBoxDropDownAllSpField(FADMINB.dbCbNombreDoc, UDADMINB.MDADMINB.spa1, 0, 0);
    CBoxDropDownAllSpField(FADMINB.CbNombreDoc, UDADMINB.MDADMINB.spa1, 0, 0);
  end;
  UDADMINB.MDADMINB.spa1.Close;
end;

procedure CargaTConDW(FADMINB: TFADMINB; docTypeName: String);
begin
  if docTypeName = '-99' then
  begin
    ClearComboBox(FADMINB.DbCbTConDW);
    FADMINB.DbCbTConDW.ItemIndex := -1;
  end
  else
  begin
    UDADMINB.MDADMINB.spa1.Close;
    UDADMINB.MDADMINB.spa1.Connection := getADOConn;
    setparamsAdo('SPR_CU_DOCUWARE', UDADMINB.MDADMINB.spa1);
    UDADMINB.MDADMINB.spa1.Parameters.Refresh;
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_all'] := 2;
    if FADMINB.cu_admin_id = 0 then
      UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_ID'] := null
    else
      UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_ID'] := FADMINB.cu_admin_id;
    if docTypeName = '' then
      UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_TYPE_NAME'] := null
    else
      UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_TYPE_NAME'] := docTypeName;
    CBoxDropDownAllSpField(FADMINB.DbCbTConDW, UDADMINB.MDADMINB.spa1, 0, 1);
    UDADMINB.MDADMINB.spa1.Close;
  end;
end;

procedure CargaTipoDW(FADMINB: TFADMINB; docTypeName: String);
begin
  UDADMINB.MDADMINB.spa1.Close;
  UDADMINB.MDADMINB.spa1.Connection := getADOConn;
  setparamsAdo('SPR_CU_DOCUWARE', UDADMINB.MDADMINB.spa1);
  UDADMINB.MDADMINB.spa1.Parameters.Refresh;
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_all'] := 1;
  if docTypeName = '' then
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_TYPE_NAME'] := null
  else
    UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_DOC_TYPE_NAME'] := docTypeName;
  CBoxDropDownAllSpField(FADMINB.cbTipoDWBus, UDADMINB.MDADMINB.spa1, 0, 0);
  FADMINB.DbCbTipoDocDW.Items.Add(' ');
  CBoxDropDownAllSpField(FADMINB.DbCbTipoDocDW, UDADMINB.MDADMINB.spa1, 0, 0);
  UDADMINB.MDADMINB.spa1.Close;
end;

procedure CargaDocSapInvo(FADMINB: TFADMINB);
begin
  UDADMINB.MDADMINB.spa1.Close;
  UDADMINB.MDADMINB.spa1.Connection := getADOConn;
  setparamsAdo('SPR_CU_ADMIN_DOCUMENTS', UDADMINB.MDADMINB.spa1);
  UDADMINB.MDADMINB.spa1.Parameters.Refresh;
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_all'] := 6;
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_CUST_ID'] := UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_ID'];
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_CUST_VIR_ID'] := UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_VIR_ID'];
  UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_ID'] := FADMINB.cu_admin_id;
  CBoxDropDownAllSpField(FADMINB.dbCbDocSapInvo, UDADMINB.MDADMINB.spa1, 0, 0);
  UDADMINB.MDADMINB.spa1.Close;
end;

procedure MostrarDW(FADMINB: TFADMINB; Sender: TObject);
var
  filename: string;
  dirDestino, ArchName, dirlog: string;
  DocId, Archivador: integer;
  MAgua: boolean;
begin
  MAgua := ((Sender as TDbAltGrid).Name = 'DbAgRSocFact');
  if (Sender as TDbAltGrid).DataSource.DataSet.Eof then
    exit;
  if (Sender as TDbAltGrid).DataSource.DataSet.IsEmpty then
  begin
    ShowMessage('El grid esta vacio');
    exit;
  end;
  if not AccesDW(FADMINB) then
    exit;
  if ((Sender as TDbAltGrid).Name = 'DbAgRSocFact')
    and ((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('Sap_invo_assign').AsInteger = 0) then
  begin
    Showmessage('No está disponible el PDF de la factura en Docuware. Pongase en contacto con Facturación.');
    exit;
  end;
  if (((Sender as TDbAltGrid).Name = 'DbAgRSocDW') or ((Sender as TDbAltGrid).Name = 'DbAgRSocContDW'))
    and (not ((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('PDF').AsBoolean)
    or not ((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('cu_dw_doc_fecha_obs').IsNull)) then
  begin
    Showmessage('No hay ningun fichero diponible');
    exit;
  end;
  if ((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('DwDocId').Isnull)
    or ((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('cu_dw_archivador_name').IsNull) then
  begin
    ShowMessage('Los campos DWDocId y Archivador no pueden estar vacíos.');
    exit;
  end;
  screen.Cursor := crHourGlass;
  dirDestino := FADMINB.workTmpDir + 'pdf\';
  dirlog := FADMINB.dir + '\';
  if not DirectoryExists(dirDestino) then
    ForceDirectories(dirDestino);

  DocId := (Sender as TDbAltGrid).DataSource.DataSet.FieldValues['DwDocId'];
  ArchName := trim((Sender as TDbAltGrid).DataSource.DataSet.FieldValues['cu_dw_archivador_name']);

  try
    ArchivarDocuware.RecuperarDocumento(FADMINB.urlsWSservices.urlDocuware, DocId,
      ArchName,
      FADMINB.HTTPRIO1,
      dirDestino,
      dirlog,
      filename,
      MAgua);
  except
    on e: exception do
    begin
      tracert(dirlog, e.Message);
      ShowMessage('El archivo no pudo ser recuperado, asugúrese de que no está abierto');
      screen.Cursor := crDefault;
    end;
  end;
  try
    if filename <> '' then
    begin
      ExtOpenHndl := ShellExecute(0, 'Open', pchar(DirDestino + filename), nil, nil, SW_SHOW);
      if ExtOpenHndl < 32 then
      begin
        ShellExecute(0, 'open', 'c:\windows\system32\rundll32.exe',
          pchar('c:\windows\system32\shell32.dll,OpenAs_RunDLL ' + DirDestino + filename),
          nil, SW_SHOW);
      end;
    end
    else
      ShowMessage('El documento no fue encontrado, tras unos segundos, ' + chr(13) +
        'El documento no fue encontrado en el directorio: ' + dirDestino);
  except
    on e: exception do
      screen.Cursor := crDefault;
  end;
  screen.Cursor := crDefault;
end;

function AccesDW(FADMINB: TFADMINB): boolean;
var
  stpTemp: TAdoStoredProc;
begin
  result := False;
  try
    stpTemp := TAdoStoredProc.Create(nil);
    stpTemp.Connection := getADOConn;
    stpTemp.ProcedureName := 'SPR_CU_ADMIN_PERMIT_OPEN_FILE';
    setparamsADO('SPR_CU_ADMIN_PERMIT_OPEN_FILE', stpTemp);
    stpTemp.Parameters.ParamByName('@a_RESULT').Direction := pdOutput;
    stpTemp.Parameters.ParamByName('@a_CU_ADMIN_ID').Value := FADMINB.cu_admin_id;
    stpTemp.Parameters.ParamByName('@a_NM_USER_1A_ID').Value := FADMINB.login_id;
    stpTemp.ExecProc;
    result := (stpTemp.Parameters.ParamByName('@a_RESULT').Value = 'OK');
  except
    on e: Exception do
    begin
      ShowMessage(e.Message);
    end;
  end;
  stpTemp.Close;
  FreeAndNil(stpTemp);
end;

procedure btnNuevoRSocContClick(FADMINB: TFADMINB; Sender: TObject);
var
  DocType: integer;
begin
  if not UDADMINB.MDADMINB.rxDocument.Active then
    UDADMINB.MDADMINB.rxDocument.Open;
  if not FADMINB.DbGRsoc.DataSource.dataset.Eof then
  begin
    UDADMINB.MDADMINB.rxDocument.First;
    UDADMINB.MDADMINB.rxDocument.Insert;
    DocType := 1;
    if FADMINB.pgRSocContrato.ActivePage = FADMINB.tbDocContratos then
      DocType := 1;
    if FADMINB.pgRSocContrato.ActivePage = FADMINB.tbDocWeivers then
      DocType := 2;
    if FADMINB.pgRSocContrato.ActivePage = FADMINB.tbDocNAbono then
      DocType := 3;

    CBoxLookUp(FADMINB.dbCbDocType, inttostr(doctype));
    FADMINB.dbCbNombreDoc.Items.Clear;
    UDADMINB.MDADMINB.rxDocument.FieldByName('NM_USER_1A_ID_MODF').AsInteger := FADMINB.login_id;
    UDADMINB.MDADMINB.rxDocument.FieldByName('NM_USER_NAME_MODF').AsString := FADMINB.UserName;
    UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_DATE_MODF').AsDateTime := now;
    UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_ID').AsInteger := FADMINB.cu_admin_id;
    UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_acuerdo').Clear;
    ADMINB_Core.SetAccion(FADMINB, 'I');
    FADMINB.dbCbDocType.OnExit(FADMINB.dbCbDocType);
    ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
  end;
end;

procedure btnEditaRSocContClick(FADMINB: TFADMINB; Sender: TObject);
begin
  if not FADMINB.DbGRsoc.DataSource.dataset.Eof then
  begin
    UDADMINB.MDADMINB.rxDocument.Edit;
    UDADMINB.MDADMINB.rxDocument.FieldByName('NM_USER_NAME_MODF').AsString := FADMINB.UserName;
    UDADMINB.MDADMINB.rxDocument.FieldByName('NM_USER_1A_ID_MODF').AsInteger := FADMINB.login_id;
    UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_DATE_MODF').AsDateTime := now;
    ADMINB_Core.SetAccion(FADMINB, 'U');
    ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
    dbRgRSocContAcuerdoExit(FADMINB, FADMINB.dbRgRSocContAcuerdo);
  end;
end;

procedure btnSalvaRSocContClick(FADMINB: TFADMINB; Sender: TObject);
var
  doctype, indice: integer;
begin
  ValidaContrato(FADMINB);
  screen.Cursor := crHourGlass;
  UDADMINB.MDADMINB.accion := FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion;
  UDADMINB.MDADMINB.rxDocument.Post;
  ADMINB_Core.SetAccion(FADMINB, 'B');
  doctype := UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_type_id').AsInteger;
  indice := UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_id').AsInteger;
  case doctype of
    1: FADMINB.pgRSocContrato.ActivePage := FADMINB.tbDocContratos;
    2: FADMINB.pgRSocContrato.ActivePage := FADMINB.tbDocWeivers;
    3: FADMINB.pgRSocContrato.ActivePage := FADMINB.tbDocNAbono;
  end;
  UDADMINB.MDADMINB.CargarContratos(FADMINB.cu_admin_id);
  ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
  CargaTipoDocumento(FADMINB, -99);
  CargaTConDW(FADMINB, '');
  FADMINB.chkRenova.Checked := false;
  FADMINB.cbRenova.ItemIndex := -1;
  UDADMINB.MDADMINB.rxDocument.Locate('cu_admin_doc_id', indice, []);
end;

procedure btnCancelRSocContClick(FADMINB: TFADMINB; Sender: TObject);
begin
  UDADMINB.MDADMINB.rxDocument.Cancel;
  ADMINB_Core.SetAccion(FADMINB, 'B');
  ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
  FADMINB.chkRenova.Checked := false;
  FADMINB.cbRenova.ItemIndex := -1;
  CargaTConDW(FADMINB, '');
end;

procedure btnNuevoRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
begin
  if not AccesDW(FADMINB) then
    exit;
  if not UDADMINB.MDADMINB.rxDocuware.Active then
    UDADMINB.MDADMINB.rxDocuware.Open;
  UDADMINB.MDADMINB.rxDocuware.First;
  UDADMINB.MDADMINB.rxDocuware.Insert;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('NM_USER_1A_ID').AsInteger := FADMINB.login_id;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('NM_USER_NAME').AsString := FADMINB.UserName;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA_ALMACEN').AsDateTime := now;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA_MODF').AsDateTime := now;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_dw_doc_fecha').AsDateTime := now;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_ADMIN_ID').AsInteger := FADMINB.cu_admin_id;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('Activo').AsBoolean := true;
  ADMINB_Core.SetAccion(FADMINB, 'I');
  ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
  FADMINB.IsCpyPaste := False;
  FADMINB.IsOlook := False;
end;

procedure btnEditaRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
begin
  if not FADMINB.DbGRsoc.DataSource.dataset.Eof then
  begin
    if not AccesDW(FADMINB) then
      exit;
    UDADMINB.MDADMINB.rxDocuware.Edit;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('NM_USER_1A_ID').AsInteger := FADMINB.login_id;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('NM_USER_NAME').AsString := FADMINB.UserName;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA_MODF').AsDateTime := now;
    ADMINB_Core.SetAccion(FADMINB, 'U');
    ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
    FADMINB.IsCpyPaste := False;
    FADMINB.IsOlook := False;
  end;
end;

procedure btnSalvaRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
var
  SR: TSearchRec;
  DocId: integer;
  modfic: boolean;
  baja: boolean;
begin
  try
    FADMINB.btnSalvaRsocDW.SetFocus;
    screen.Cursor := crHourGlass;
    if FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'D' then
    begin
      baja := false;
      if UDADMINB.MDADMINB.rxDocuware.FieldByName('DwDocId').IsNull then
        baja := true
      else
      begin
        if Application.MessageBox('¿Está seguro de eliminar el archivo de DocuWare?', 'ELIMINAR DocuWare',
          MB_ICONWARNING + MB_YESNO) = IDYES then
          if BorrarDocumento(FADMINB.urlsWSservices.urlDocuware, UDADMINB.MDADMINB.rxDocuware.FieldByName('DwDocId').AsInteger,
            UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_Dw_archivador_name').AsString, FADMINB.httprio1) then
            baja := true;
      end;
      if baja then
        UDADMINB.MDADMINB.rxDocuware.Post
      else
        UDADMINB.MDADMINB.rxDocuware.Cancel;
    end
    else
    begin
      ValidaDocuware(FADMINB);
      UDADMINB.MDADMINB.accion := FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion;
      UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_ADMIN_DOC_NAME_CUST').AsString := trim(FADMINB.DbCbTConDW.Text);
      UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_ADMIN_DOC_TYPE_NAME').AsString := trim(FADMINB.DbCbDocDW.Text);
      if UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_dw_archivador_name').AsString = '' then
      begin
        UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_dw_archivador_name').AsString :=
          UDADMINB.MDADMINB.GetArchivadorName(DocId,
            FADMINB.DbGRsoc.DataSource.DataSet.FieldByName('CU_ADMIN_TYPE_ID').AsInteger,
            UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_ADMIN_DOC_TYPE_ID').AsInteger);
        UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_dw_archivador_id').AsInteger := DocId;
        if DocId = -99 then
        begin
          ShowMessage('El nombre del archivador no existe');
          screen.Cursor := crDefault;
          exit;
        end;
        DocId := -99;
      end;
      if (trim(FADMINB.edFileRsocDW.Text) <> '')
        or ((UDADMINB.MDADMINB.accion = 'U') and UDADMINB.MDADMINB.rxDocuware.FieldByName('PDF').AsBoolean) then
      begin
        modfic := false;
        DocId := ArchivarDW(FADMINB, ModFic);
        if (DocId = -1) then
        begin
          ShowMessage('El archivo de DocuWare no pudo ser archivado correctamente: ' + chr(13) + trim(FADMINB.edFileRsocDW.Text));
          if FADMINB.IsCpyPaste then
          begin
            FADMINB.OpenDialog1.FileName := FADMINB.edFileRsocDW.Text;
            btnBusFileRsocDWClick(FADMINB, FADMINB.btnBusFileRsocDW);
          end;
          screen.Cursor := crDefault;
          exit;
        end
        else
        begin
          UDADMINB.MDADMINB.rxDocuware.FieldByName('DwDocId').AsInteger := DocId;
          UDADMINB.MDADMINB.rxDocuware.FieldByName('PDF').AsBoolean := True;
          if modfic then
            UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA_ALMACEN').AsDateTime := now;
          UDADMINB.MDADMINB.rxDocuware.Post;
          if FADMINB.IsOlook then
            if (FindFirst(pChar(FADMINB.edFileRsocDW.Text), faAnyFile + faArchive, SR) = 0) then
              if not (DeleteFile(FADMINB.edFileRsocDW.Text)) then
                ShowMessage('El archivo no pudo ser eliminado del directorio temporal');
          FADMINB.edFileRsocDW.Clear;
        end;
      end;
    end;
    ADMINB_Core.SetAccion(FADMINB, 'B');
    ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
    CargaTipoDocumento(FADMINB, -99);
    CargaTipoDW(FADMINB, '');
    CargaTConDW(FADMINB, '');
    screen.Cursor := crDefault;
  finally
    screen.Cursor := crDefault;
  end;
end;

procedure btnCancelRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
var
  SR: TSearchRec;
begin
  UDADMINB.MDADMINB.rxDocuware.Cancel;
  ADMINB_Core.SetAccion(FADMINB, 'B');
  ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
  CargaTipoDW(FADMINB, '');
  CargaTConDW(FADMINB, '');
  if FADMINB.IsOlook then
    if (FindFirst(pChar(FADMINB.edFileRsocDW.Text), faAnyFile + faArchive, SR) = 0) then
      if not (DeleteFile(FADMINB.edFileRsocDW.Text)) then
        ShowMessage('El archivo no pudo ser eliminado del directorio temporal');
  FADMINB.edFileRsocDW.Clear;
end;

procedure btnBajaRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
begin
  if not AccesDW(FADMINB) then
    exit;
  UDADMINB.MDADMINB.rxDocuware.Edit;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('NM_USER_1A_ID').AsInteger := FADMINB.login_id;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('NM_USER_NAME').AsString := FADMINB.UserName;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA_MODF').AsDateTime := now;
  UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA_OBS').AsDateTime := now;
  ADMINB_Core.SetAccion(FADMINB, 'D');
  ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
  FADMINB.IsCpyPaste := False;
  FADMINB.IsOlook := False;
end;

procedure btnDWConRSocContClick(FADMINB: TFADMINB; Sender: TObject);
begin
  if not (UDADMINB.MDADMINB.rxDocument.Eof) and not (UDADMINB.MDADMINB.rxDocument.State in [dsInsert, dsEdit]) then
  begin
    FADMINB.pgcRSoc.ActivePage := FADMINB.tbsRSocDW;
    if not UDADMINB.MDADMINB.rxDocuware.Active then
      UDADMINB.MDADMINB.rxDocuware.Open;
    UDADMINB.MDADMINB.rxDocuware.First;
    UDADMINB.MDADMINB.rxDocuware.Insert;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('NM_USER_1A_ID').AsInteger := FADMINB.login_id;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('NM_USER_NAME').AsString := FADMINB.UserName;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA_ALMACEN').AsDateTime := now;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_FECHA_MODF').AsDateTime := now;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_dw_doc_fecha').AsDateTime := now;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_ADMIN_ID').AsInteger := FADMINB.cu_admin_id;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('Activo').AsBoolean := true;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_admin_doc_Type_id').AsInteger := UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_type_id').AsInteger;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_admin_doc_type_name').AsString := UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_type_name').AsString;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_admin_doc_id').AsInteger := UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_id').AsInteger;
    UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_admin_doc_name').AsString := UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_name').AsString;
    ADMINB_Core.SetAccion(FADMINB, 'I');
    ADMINB_Core.ActivaBtnRSoc(FADMINB, false);
    FADMINB.IsCpyPaste := False;
    FADMINB.IsOlook := False;
    FADMINB.DbCbTipoDocDW.SetFocus;
  end;
end;

procedure CopyDWKeyUp(FADMINB: TFADMINB; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (ssCtrl in Shift) and ((key = ord('v')) or (key = ord('V'))) then
    if FADMINB.DropEmptyTarget1.DataFormats.Count <> 0 then
      FADMINB.DropEmptyTarget1.PasteFromClipboard;
end;

procedure DropEmptyTarget1Drop(FADMINB: TFADMINB; Sender: TObject; ShiftState: TShiftState; APoint: TPoint; var Effect: Integer);
var
  OutlookDataFormat: TOutlookDataFormat;
  AMessage: imessage;
  NombreFile: string;
  FCurrentMessage: TMessage;
begin
  if FADMINB.pnlBtnRSocDW.Visible and (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion <> 'D') then
  begin
    FADMINB.IsCpyPaste := False;
    FADMINB.IsOlook := False;
    if FADMINB.btnNuevoRsocDW.Visible then
      FADMINB.btnNuevoRsocDW.Click;
    if UDADMINB.MDADMINB.rxDocuware.State in [dsEdit, dsInsert] then
    begin
      if (FADMINB.DataFormatAdapterOutlook.DataFormat <> nil)
        and (FADMINB.DataFormatAdapterOutlook.DataFormat.HasData) then
      begin
        OutlookDataFormat := FADMINB.DataFormatAdapterOutlook.DataFormat as TOutlookDataFormat;
        OutlookDataFormat.Messages.LockSession;
        if (Supports(OutlookDataFormat.Messages[0], IMessage, AMessage)) then
          FCurrentMessage := TMessage.Create(AMessage, OutlookDataFormat.Storages[0]);
        if not DirectoryExists(FADMINB.workTmpDir + 'CPaste\') then
          ForceDirectories(FADMINB.workTmpDir + 'CPaste\');
        NombreFile := SaveOutLookToFile(FCurrentMessage, FADMINB.workTmpDir + 'CPaste\');
        FADMINB.IsOlook := True;
        OutlookDataFormat.Messages.UnlockSession;
      end
      else
      begin
        if (FADMINB.DataFormatAdapterFile.DataFormat <> nil) then
        begin
          NombreFile := (FADMINB.DataFormatAdapterFile.DataFormat as TFileDataFormat).Files[0];
        end;
      end;
      FADMINB.IsCpyPaste := True;
      FADMINB.edFileRsocDW.Text := NombreFile;
      NombreFile := ReverseString(trim(NombreFile));
      NombreFile := ReverseString(Copy(NombreFile, 0, pos('\', NombreFile) - 1));
      UDADMINB.MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_NAME').AsString := NombreFile;
    end;
  end;
end;

procedure dbCbDocTypeExit(FADMINB: TFADMINB; Sender: TObject);
var
  doctype: integer;
begin
  if (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'I') then
  begin
    ADMINB_Core.ActivaRSocDoc(FADMINB);
    if trim(FADMINB.dbCbDocType.text) <> '' then
    begin
      doctype := strtoint(CBoxGetSelCodigo(FADMINB.dbCbDocType));
      UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_type_id').AsInteger := doctype;
      UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_type_Name').AsString := FADMINB.dbCbDocType.Text;
      if doctype <> 3 then
        UDADMINB.MDADMINB.rxDocument.FieldByName('sap_invo_bill_doc').Clear;
    end
    else
    begin
      UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_type_id').Clear;
      UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_type_id').Clear;
      UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_type_Name').Clear;
      UDADMINB.MDADMINB.rxDocument.FieldByName('sap_invo_bill_doc').Clear;
    end;
  end;
end;

procedure dbCbRSocCont1AExit(FADMINB: TFADMINB; Sender: TObject);
var
  vCus_Id: String;
begin
  if (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'I')
    or (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'U') then
  begin
    UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_ID'] := null;
    UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_VIR_ID'] := null;
    if not UDADMINB.MDADMINB.rxDocument.FieldByName('CodAmadeus').IsNull then
    begin
      vCus_Id := trim(CBoxGetSelCodigo(FADMINB.dbCbRSocCont1A));
      if copy(vCus_Id, 1, 1) = 'C' then
        UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_ID'] := copy(vCus_Id, 3, length(vCus_Id))
      else
        UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_ID'] := null;
      if copy(vCus_Id, 1, 1) = 'V' then
        UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_VIR_ID'] := copy(vCus_Id, 3, length(vCus_Id))
      else
        UDADMINB.MDADMINB.rxDocument.FieldValues['CU_CUST_VIR_ID'] := null;
      CargaDocSapInvo(FADMINB);
    end;
  end;
end;

procedure dbRgRSocContAcuerdoExit(FADMINB: TFADMINB; Sender: TObject);
begin
  if (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'I')
    or (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'U') then
  begin
    if (Sender as TDBRadioGroup).ItemIndex = 0 then
    begin
      FADMINB.DbDeConFecVt.Color := clWindow;
      FADMINB.DbDeConFecVt.Enabled := False;
    end;
    If (Sender as TDBRadioGroup).ItemIndex = 1 then
    begin
      FADMINB.DbDeConFecVt.Color := clYellow;
      FADMINB.DbDeConFecVt.Enabled := True;
    end;
  end;
end;

procedure DbCbTipoDocDWDropDown(FADMINB: TFADMINB; Sender: TObject);
begin
  CargaTipoDW(FADMINB, trim(FADMINB.DbCbDocDW.Text));
end;

procedure DbCbDocDWChange(FADMINB: TFADMINB; Sender: TObject);
begin
  if trim(FADMINB.DbCbDocDW.Text) = '' then
    CargaTConDW(FADMINB, '-99')
  else
    CargaTConDW(FADMINB, trim(FADMINB.DbCbDocDW.Text));
  UDADMINB.MDADMINB.rxDocuware.FieldByName('cu_admin_doc_id').Clear;
end;

procedure DbCbTConDWDropDown(FADMINB: TFADMINB; Sender: TObject);
begin
  if trim(FADMINB.DbCbDocDW.Text) = '' then
    CargaTConDW(FADMINB, '-99')
  else
    CargaTConDW(FADMINB, trim(FADMINB.DbCbDocDW.Text));
end;

procedure btnBusFileRsocDWClick(FADMINB: TFADMINB; Sender: TObject);
var
  rundll, params : pchar;
  NombreFile : string;
begin
  if OpenDialog1.Execute
  then begin
    edFileRsocDW.Text:= OpenDialog1.FileName;
    NombreFile := ReverseString(trim(edFileRsocDW.Text));
    NombreFile := ReverseString(Copy(NombreFile,0, pos('\',NombreFile)-1));
    MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_NAME').AsString := NombreFile;
  end else begin
    edFileRsocDW.Clear;
    MDADMINB.rxDocuware.FieldByName('CU_DW_DOC_NAME').Clear
  end;
end;

procedure chkRenovaClick(FADMINB: TFADMINB;Sender: TObject);
begin
  if (TipoAccion[pgcRSoc.ActivePage.TabIndex].Axion = 'U')
  then begin
    cbRenova.Enabled := chkRenova.Checked;
    if chkRenova.Checked
    then begin
      ConFecRen := MDADMINB.rxDocument.FieldByName('cu_admin_doc_fec_renovacion').AsDateTime;
      ConFecVto := MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_FEC_VTO').AsDateTime;
      ConFecAvi := MDADMINB.rxDocument.FieldByName('cu_admin_doc_fec_aviso_vto').AsDateTime;
    end else begin
      cbRenova.ItemIndex := -1;
      MDADMINB.rxDocument.FieldByName('cu_admin_doc_fec_renovacion').AsDateTime := ConFecRen;
      MDADMINB.rxDocument.FieldByName('CU_ADMIN_doc_FEC_VTO').AsDateTime        := ConFecVto;
      MDADMINB.rxDocument.FieldByName('cu_admin_doc_fec_aviso_vto').AsDateTime  := ConFecAvi;
    end;
  end;
end;

procedure cbRenovaExit(FADMINB: TFADMINB; Sender: TObject);
begin
  if chkRenova.Checked and (TipoAccion[pgcRSoc.ActivePage.TabIndex].Axion = 'U') and (trim(cbRenova.text) <> '')
  then begin
    MDADMINB.rxDocument.FieldByName('cu_admin_doc_fec_renovacion').AsDateTime:= Now;
    MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_FEC_VTO').AsDateTime:=
                                          ConFecVto + strtoint(Cboxgetselcodigo(cbRenova));
    MDADMINB.rxDocument.FieldByName('cu_admin_doc_fec_aviso_vto').Clear;
  end;
end;

