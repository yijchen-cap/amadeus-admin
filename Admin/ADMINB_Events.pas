unit ADMINB_Events;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, StdCtrls, Menus, ExtCtrls, DBCtrls, Buttons, db, dbtables,
  ComCtrls, Mask, udadminb, ADOdb, Variants, Functions, ToolEdit, RXDBCtrl,
  DbAGrids, UADCHAIN, dagTmplt, UASOC, RxMemDS, ToolWin, Clipbrd, uCambiarPrioridad,
  uExcelFact, uCMSPanelWebPermit, RxDBComb, ImgList, InvokeRegistry, Rio, SOAPHTTPClient,
  ShellAPI, RxQuery, XSBuiltIns, StrUtils, SHDocVw, MSHTML, uwsGeneralExtranet,
  DragDrop, DropTarget, DragDropInternet, DragDropFile, ComObj, CopyPaste, MapiDefs;

// Gestionnaires d'événements pour les onglets et pages
procedure pgcRSocChange(Form: TForm; Sender: TObject);
procedure pgcRSocChanging(Form: TForm; Sender: TObject; var AllowChange: Boolean);
procedure pgRSocContratoChange(Form: TForm; Sender: TObject);
procedure pgRSocContratoChanging(Form: TForm; Sender: TObject; var AllowChange: Boolean);
procedure pgAdminChange(Form: TForm; Sender: TObject);
procedure pgAdminChanging(Form: TForm; Sender: TObject; var AllowChange: Boolean);
procedure pgAdminAsociacionChange(Form: TForm; Sender: TObject);
procedure pgAdminCadenasChange(Form: TForm; Sender: TObject);
procedure pgFactProductosChange(Form: TForm; Sender: TObject);
procedure pgFactProductosChanging(Form: TForm; Sender: TObject; var AllowChange: Boolean);
procedure pgFactProductosDrawTab(Form: TForm; Control: TCustomTabControl; TabIndex: Integer; const Rect: TRect; Active: Boolean);

// Gestionnaires d'événements pour les composants CRM
procedure DbCbAccTypeChange(Form: TForm; Sender: TObject);
procedure DbCbAccTypeEnter(Form: TForm; Sender: TObject);
procedure DbCbAccTypeExit(Form: TForm; Sender: TObject);
procedure btnCancelRsocAdicClick(Form: TForm; Sender: TObject);
procedure btnSalvaRsocAdicClick(Form: TForm; Sender: TObject);
procedure btnEditaRsocAdicClick(Form: TForm; Sender: TObject);

// Gestionnaires d'événements pour les documents et DocuWare
procedure chBCancelDWClick(Form: TForm; Sender: TObject);
procedure DbAgRSocGridDocColor(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
procedure dbCbNombreDocDropDown(Form: TForm; Sender: TObject);
procedure cbNombreDocDropDown(Form: TForm; Sender: TObject);
procedure cbTipoDWBusDropDown(Form: TForm; Sender: TObject);
procedure cbTipoDocChange(Form: TForm; Sender: TObject);
procedure DbAgRSocDWDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
procedure DbAgRSocContDWDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
procedure DbAgRSocOficDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);

// Gestionnaires d'événements pour les fonctionnalités externes
procedure NotaFactProtectChange(Form: TForm; Sender: TObject; StartPos, EndPos: Integer; var AllowChange: Boolean);
procedure spdAsocAdminClick(Form: TForm; Sender: TObject);
procedure btnAsexorClick(Form: TForm; Sender: TObject);
procedure btnAxesorImgClick(Form: TForm; Sender: TObject);
procedure edGetMandatoClick(Form: TForm; Sender: TObject);
procedure AbrirComer1Click(Form: TForm; Sender: TObject);
procedure DbAgRSocOficKeyDown(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);

// Gestionnaires d'événements pour les chargements de données
procedure CargaAccType(Form: TForm);
procedure CargaAccActivity(Form: TForm);
procedure CargaDistChan(Form: TForm);
procedure CargaMktRank(Form: TForm);
procedure CargaTipoRSoc(Form: TForm; vTipo: integer);
procedure cbTipoEdExit(Form: TForm; Sender: TObject);
procedure ChBCanceladosClick(Form: TForm; Sender: TObject);
procedure chkBusAvanRsocClick(Form: TForm; Sender: TObject);
procedure chkFProdInactivosClick(Form: TForm; Sender: TObject);
procedure chkRenovaExit(Form: TForm; Sender: TObject);

// Gestionnaires d'événements pour les fonctionnalités d'export
procedure btnExportExcelClick(Form: TForm; Sender: TObject);

// Gestionnaires d'événements pour les grilles et tableaux
procedure dbfactprodhistKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure cbTipoUnidadFactProdKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure edBusProdAcuerdoEspecialKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure edBusProdAcuerdoEspecialExit(Form: TForm; Sender: TObject);
procedure dagCalendar1SetValue(Form: TForm; Sender: TObject; ACol: TColumn; var AValue: Variant; AFont: TFont);
procedure dgFactProdNotesDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
procedure dgFactProdNotesKeyDown(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
procedure dgFactProdNotesKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dgFactProdNotesTitleClick(Form: TForm; Column: TColumn);
procedure db_FactProdTitleClick(Form: TForm; Column: TColumn);
procedure btnFactProdNuevaNotaClick(Form: TForm; Sender: TObject);

implementation

uses ADMINB, IMPORT, srvDocuware;

// Implémentation des gestionnaires d'événements pour les onglets et pages
procedure pgcRSocChange(Form: TForm; Sender: TObject);
var
  Refrescar: boolean;
begin
  with Form as TFADMINB do
  begin
    Refrescar := True;
    If pgcRSoc.ActivePage = tbsRSocOfic then
      busqoficinas;
    if pgcRSoc.ActivePage = tbsRSocHist then
      UDADMINB.MDADMINB.CargarAdminHist(cu_admin_id);
    if pgcRSoc.ActivePage = tbsRSocAdic then
    begin
      CargaMemoAdminAsoc;
      UDADMINB.MDADMINB.CargarCrmSegmentation(cu_admin_id);
    end;
    if pgcRSoc.ActivePage = tbsRSocExtra then
      UDADMINB.mdadminb.CargarPermisosWeb(0, cu_admin_id, 0, 0);
    if pgcRSoc.ActivePage = tbsRSocCont then
    begin
      if not (UDADMINB.mdadminb.rxDocument.State in [dsEdit, dsinsert]) then
      begin
        CargaContra1A;
        CargaDocSapInvo;
        if pgRSocContrato.ActivePage = tbConHistorico then
          UDADMINB.MDADMINB.CargarConHistorico(UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_ID').AsInteger)
        else
          UDADMINB.MDADMINB.CargarContratos(cu_admin_id);
        UDADMINB.MDADMINB.CargarDW(-99, UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_id').AsInteger);
        UDADMINB.MDADMINB.rxDocument.AfterScroll := nil;
        OrdenarTitulo(DbAgRSocCont.ColumnByFieldName('cu_admin_doc_id'), 'D');
        OrdenarTitulo(DbAgRSocWei.ColumnByFieldName('cu_admin_doc_id'), 'D');
        OrdenarTitulo(DbAgRSocNAbono.ColumnByFieldName('cu_admin_doc_id'), 'D');
        UDADMINB.MDADMINB.rxDocument.AfterScroll := UDADMINB.MDADMINB.rxDocumentAfterScroll;
      end
      else
        refrescar := False;
    end;
    if pgcRSoc.ActivePage = tbsRSocDW then
    begin
      if not (UDADMINB.mdadminb.rxDocuware.State in [dsEdit, dsInsert]) then
      begin
        UDADMINB.MDADMINB.CargarDW(cu_admin_id, -99);
        OrdenarTitulo(DbAgRSocDW.ColumnByFieldName('cu_dw_id'), 'D');
      end
      else
        Refrescar := False;
    end;
    if pgcRSoc.ActivePage = tbsRSocFact then
      UDADMINB.mdadminb.CargarFacturas(cu_admin_id);

    if refrescar then
      ActivaBtnRSoc(false);
  end;
end;

procedure pgcRSocChanging(Form: TForm; Sender: TObject; var AllowChange: Boolean);
begin
  with Form as TFADMINB do
  begin
    if HayBloqueRSoc <> -99 then
    begin
      ShowMessage('Debe grabar el registro antes de cambiar de pestaña');
      AllowChange := false;
      exit;
    end;
    if GridVerCampos.Tag = 1 then
      VerCampos.Click;
  end;
end;

procedure pgRSocContratoChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if pgRSocContrato.ActivePage = tbConHistorico then
      UDADMINB.MDADMINB.CargarConHistorico(UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_ID').AsInteger)
    else
      UDADMINB.MDADMINB.CargarContratos(cu_admin_id);
    UDADMINB.MDADMINB.CargarDW(-99, UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_id').AsInteger);
    ActivaBtnRSoc(false);
  end;
end;

procedure pgRSocContratoChanging(Form: TForm; Sender: TObject; var AllowChange: Boolean);
begin
  with Form as TFADMINB do
  begin
    if GridVerCampos.Tag = 1 then
      VerCampos.Click;
  end;
end;

procedure pgAdminChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if pgAdmin.ActivePage = tab_FactProd then
      if not UDADMINB.mdadminb.RxFactProd.IsEmpty then
        btnBuscarFactProdClick(btnBuscarFactProd);
    if pgAdmin.ActivePage = tabAdmin then
      UDADMINB.mdadminb.CargarPermisosWeb(0, cu_admin_id, 0, 0);
    if pgAdmin.ActivePage = tabCadena then
    BEGIN
      if not UDADMINB.mdadminb.dsCu_Chains.DataSet.FieldByName('CU_CHAIN_ID').IsNull then
        UDADMINB.mdadminb.CargarPermisosWeb(0, 0, UDADMINB.mdadminb.dsCu_Chains.DataSet.FieldByName('CU_CHAIN_ID').AsInteger, 0)
      else
        UDADMINB.mdadminb.CargarPermisosWeb(0, 0, 0, 0);
    END;

    if pgAdmin.ActivePage = tabAsoc then
    BEGIN
      if not UDADMINB.mdadminb.dsCu_Asoc.DataSet.FieldByName('CU_ASSOCIATION_ID').IsNull then
        UDADMINB.mdadminb.CargarPermisosWeb(0, 0, 0, UDADMINB.mdadminb.dsCu_Asoc.DataSet.FieldByName('CU_ASSOCIATION_ID').AsInteger)
      else
        UDADMINB.mdadminb.CargarPermisosWeb(0, 0, 0, 0);
    END
  end;
end;

procedure pgAdminChanging(Form: TForm; Sender: TObject; var AllowChange: Boolean);
begin
  with Form as TFADMINB do
  begin
    if (UDADMINB.MDADMINB.accion <> '') then
    begin
      application.MessageBox(pansichar('TERMINE LA OPERACION EN CURSO ANTES DE CAMBIAR'), 'Atencion', MB_ICONWARNING or MB_OK);
      AllowChange := false;
    end;
    if GridVerCamPrincipal.Tag = 1 then
      VerCampos1.Click;
  end;
end;

procedure pgAdminAsociacionChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if (pgAdminAsociacion.ActivePage = ts_AdminAsociacionHist) and (UDADMINB.RxCu_Asoc.RecordCount > 0) then
      UDADMINB.CargarAsocHist(UDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_ID').AsInteger);
  end;
end;

procedure pgAdminCadenasChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if (pgAdminCadenas.ActivePage = tb_Cadena_Hist) and (UDADMINB.RxCu_Chains.RecordCount > 0) then
      UDADMINB.CargarCadenasHist(UDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_ID').AsInteger);
  end;
end;

procedure pgFactProductosChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if not UDADMINB.RxFactProd.IsEmpty then
    begin
      if not UDADMINB.RxFactProd.FieldByName('cu_fact_excep_id').IsNull then
        UDADMINB.CargarFacturaProductosHist(UDADMINB.RxFactProd.FieldByName('cu_fact_excep_id').AsInteger)
      else
        UDADMINB.RxFactProdHist.EmptyTable;
    end;

    if pgFactProductos.ActivePage = ts_FactProdNotas then
    begin
      btnFactProdNuevaNota.Visible := pbtnFactProd.Visible;
    end
    else
      btnFactProdNuevaNota.Visible := false;
  end;
end;

procedure pgFactProductosChanging(Form: TForm; Sender: TObject; var AllowChange: Boolean);
begin
  with Form as TFADMINB do
  begin
    if (UDADMINB.MDADMINB.accion <> '') then
    begin
      application.MessageBox(pansichar('TERMINE LA OPERACION EN CURSO ANTES DE CAMBIAR'), 'Atencion', MB_ICONWARNING or MB_OK);
      AllowChange := false;
    end;
  end;
end;

procedure pgFactProductosDrawTab(Form: TForm; Control: TCustomTabControl; TabIndex: Integer; const Rect: TRect; Active: Boolean);
var
  sCaption: String;
  r: trect;
begin
  with Form as TFADMINB do
  begin
    sCaption := TPageControl(Control).Pages[TabIndex].Caption;
    Control.Canvas.Font.Style := [];
    if assigned(UDADMINB.mdadminb) then
      if not UDADMINB.mdadminb.RxFactProdNotes.IsEmpty then
        if TabIndex = 2 then
        begin
          Control.Canvas.Font.Style := [fsBold];
        end;
    R := Rect;
    Control.Canvas.FillRect(R);
    DrawText(Control.Canvas.Handle, PChar(sCaption), -1, R, DT_SINGLELINE or DT_CENTER or DT_VCENTER);
  end;
end;

// Implémentation des gestionnaires d'événements pour les composants CRM
procedure DbCbAccTypeChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.MDADMINB.rxCrmSegmen.State in [dsInsert, dsEdit] then
      DbCbAccAct.ItemIndex := -1;
  end;
end;

procedure DbCbAccTypeEnter(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    a_crm_account_type := UDADMINB.MDADMINB.rxCrmSegmen.FieldByName('crm_account_type_id').AsInteger;
  end;
end;

procedure DbCbAccTypeExit(Form: TForm; Sender: TObject);
var
  id: string;
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.MDADMINB.rxCrmSegmen.State in [dsInsert, dsEdit] then
    begin
      if a_crm_account_type <> UDADMINB.MDADMINB.rxCrmSegmen.FieldByName('crm_account_type_id').AsInteger then
      begin
        ClearComboBox(DbCbAccAct);
        CargaAccActivity;
        id := UDADMINB.MDADMINB.GetCodeDefault(UDADMINB.MDADMINB.RxAccountActivity,
          UDADMINB.MDADMINB.RxAccountActivityCRM_ACCOUNT_ACTIVITY_VISIBLE,
          UDADMINB.MDADMINB.RxAccountActivityCRM_ACCOUNT_ACTIVITY_ID,
          UDADMINB.MDADMINB.RxAccountActivityCRM_ACCOUNT_TYPE_ID,
          UDADMINB.MDADMINB.rxCrmSegmen.FieldByName('crm_account_type_id').AsString);

        if id <> '' then
          UDADMINB.MDADMINB.rxCrmSegmen.FieldByName('crm_account_activity_id').AsInteger := strtoint(id);
      end;
    end;
  end;
end;

procedure btnCancelRsocAdicClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    UDADMINB.MDADMINB.rxCrmSegmen.Cancel;
    CargaAccActivity;
    SetAccion('B');
    ActivaBtnRSoc(false);
  end;
end;

procedure btnSalvaRsocAdicClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if validadmin(1, Form as TFADMINB, UDADMINB.MDADMINB) then
    begin
      UDADMINB.MDADMINB.rxCrmSegmen.Post;
      CargaAccActivity;
      SetAccion('B');
      ActivaBtnRSoc(false);
    end
    else
      Abort;
  end;
end;

procedure btnEditaRsocAdicClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if not DbGRsoc.DataSource.dataset.Eof then
    begin
      UDADMINB.MDADMINB.VerifCrmSegmen(cu_admin_id);
      UDADMINB.MDADMINB.rxCrmSegmen.Edit;
      UDADMINB.MDADMINB.rxCrmSegmen.FieldByName('NM_USER_1A_ID_MODF').AsInteger := login_id;
      UDADMINB.MDADMINB.rxCrmSegmen.FieldByName('CRM_SEGMENT_DATE_MODF').AsDateTime := now;
      CargaAccActivity;
      SetAccion('U');
      ActivaBtnRSoc(false);
    end;
  end;
end;

// Implémentation des gestionnaires d'événements pour les documents et DocuWare
procedure chBCancelDWClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    UDADMINB.MDADMINB.CargarDW(cu_admin_id, -99);
  end;
end;

procedure DbAgRSocGridDocColor(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  with Form as TFADMINB do
  begin
    if not (TDBAltGrid(Sender).DataSource.DataSet.FieldByName('Activo').AsBoolean) then
      TDBGrid(sender).Canvas.Font.Color := clGray
    else
      TDBGrid(sender).Canvas.Font.Color := clBlack;
    TDBAltGrid(Sender).DefaultDrawColumnCell(rect, DataCol, Column, State);
  end;
end;

procedure dbCbNombreDocDropDown(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    dbCbNombreDoc.Clear;
    if trim(dbCbDocType.Text) <> '' then
      CargaTipoDocumento(strtoint(CBoxGetSelCodigo(dbCbDocType)));
  end;
end;

procedure cbNombreDocDropDown(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    cbNombreDoc.Clear;
    if trim(cbTipoDoc.Text) <> '' then
      CargaTipoDocumento(strtoint(CBoxGetSelCodigo(cbTipoDoc)));
  end;
end;

procedure cbTipoDWBusDropDown(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    cbTipoDWBus.Clear;
    CargaTipoDW(cbTipoDoc.Text);
  end;
end;

procedure cbTipoDocChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    cbTipoDWBus.ItemIndex := -1;
    cbNombreDoc.ItemIndex := -1;
    e_adminnameExit(Form, cbTipoDWBus);
    e_adminnameExit(Form, cbNombreDoc);
  end;
end;

procedure DbAgRSocDWDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  with Form as TFADMINB do
  begin
    (Sender as TDbAltGrid).Canvas.Font.Style := [];
    if not (Sender as TDbAltGrid).DataSource.DataSet.FieldByName('Activo').AsBoolean then
      (Sender as TDbAltGrid).Canvas.Font.Color := clGray;
    if trim((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('color').AsString) <> '' then
    begin
      (Sender as TDbAltGrid).Canvas.Font.Color :=
        StringToColor((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('color').AsString);
      (Sender as TDbAltGrid).Canvas.Font.Style := [fsStrikeOut];
    end;
    TDBAltGrid(Sender).DefaultDrawColumnCell(rect, DataCol, Column, State);
  end;
end;

procedure DbAgRSocContDWDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  with Form as TFADMINB do
  begin
    if not (Sender as TDbAltGrid).DataSource.DataSet.FieldByName('Activo').AsBoolean then
      (Sender as TDbAltGrid).Canvas.Font.Color := clGray;
    if trim((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('color').AsString) <> '' then
      (Sender as TDbAltGrid).Canvas.Font.Color :=
        StringToColor((Sender as TDbAltGrid).DataSource.DataSet.FieldByName('color').AsString);

    TDBAltGrid(Sender).DefaultDrawColumnCell(rect, DataCol, Column, State);
  end;
end;

procedure DbAgRSocOficDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  with Form as TFADMINB do
  begin
    if TDBAltGrid(Sender).DataSource.DataSet.FieldByName('cu_status_id').AsInteger = 2 then
      TDBGrid(sender).Canvas.Font.Color := clGray
    else
      TDBGrid(sender).Canvas.Font.Color := clBlack;
    TDBAltGrid(Sender).DefaultDrawColumnCell(rect, DataCol, Column, State);
  end;
end;

// Implémentation des gestionnaires d'événements pour les fonctionnalités externes
procedure NotaFactProtectChange(Form: TForm; Sender: TObject; StartPos, EndPos: Integer; var AllowChange: Boolean);
begin
  AllowChange := true;
end;

procedure spdAsocAdminClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    callasc;
    CargaMemoAdminAsoc;
  end;
end;

procedure btnAsexorClick(Form: TForm; Sender: TObject);
var
  i: integer;
  Data: String;
  Flags, PostData, Headers: OleVariant;
  AWebBrowser: IWebBrowser2;
  urlvolver: string;
  usuario: string;
  pass: string;
  urllogin: string;
begin
  urllogin := 'https://www.axesor.es/login.asp';
  urlvolver := 'http://www.axesor.es/monitoriza';
  usuario := 'sisaavv';
  pass := '8wzqww4';

  try
    urlvolver := url_encode(urlvolver);
    Flags := navOpenInNewWindow;
    Data := 'CLIENTE=' + usuario + '&PWD=' + pass + '&cvolver=' + urlvolver;
    PostData := VarArrayCreate([0, Length(Data) - 1], varByte);
    for I := 1 to Length(Data) do
      PostData[I - 1] := Ord(Data[I]);
    Headers := 'Content-Type: application/x-www-form-urlencoded' + #10#13;
    AWebBrowser := CreateOleObject('InternetExplorer.Application') as IWebBrowser2;
    AWebBrowser.Navigate(urllogin, Flags, EmptyParam, PostData, Headers);
  except
    on e: exception do
    begin
      showmessage('Imposible abrir la aplicacion');
    end;
  end;
end;

procedure btnAxesorImgClick(Form: TForm; Sender: TObject);
var
  i: integer;
  Data: String;
  Flags, PostData, Headers: OleVariant;
  AWebBrowser: IWebBrowser2;
  urlvolver: string;
  configasexor: TconfigAsexor;
begin
  with Form as TFADMINB do
  begin
    configasexor := TconfigAsexor.Create(login_id);

    if not configasexor.ReadConfigBBDD then
    begin
      showmessage('Imposible obtener la configuracion de acceso a la aplicacion');
      exit;
    end;

    try
      urlvolver := url_encode(configasexor.urlvolver);
      Flags := $00000100;
      Data := 'CLIENTE=' + configasexor.usuario + '&PWD=' + configasexor.pass + '&cvolver=' + urlvolver;
      PostData := VarArrayCreate([0, Length(Data) - 1], varByte);
      for I := 1 to Length(Data) do
        PostData[I - 1] := Ord(Data[I]);
      Headers := 'Content-Type: application/x-www-form-urlencoded' + #10#13;
      AWebBrowser := CreateOleObject('InternetExplorer.Application') as IWebBrowser2;
      AWebBrowser.Visible := true;
      AwebBrowser.Resizable := true;

      AWebBrowser.Navigate(configasexor.urllogin, Flags, EmptyParam, PostData, Headers);

      SetWindowPos(AWebBrowser.HWND, HWND_TOP, 0, 0, 1000, 800, SWP_SHOWWINDOW);

      configasexor.SaveAccessLog;
    except
      on e: exception do
      begin
        showmessage('Imposible abrir la aplicacion');
      end;
    end;
  end;
end;

procedure edGetMandatoClick(Form: TForm; Sender: TObject);
var
  mandato: string;
  path: string;
  filename: string;
begin
  with Form as TFADMINB do
  begin
    mandato := trim(edMandato.Text);
    if (mandato <> '') then
    begin
      path := workTmpDir;

      if not sysutils.DirectoryExists(path) then
        sysutils.CreateDir(path);
      path := path + 'PDF';
      if not sysutils.DirectoryExists(path) then
        sysutils.CreateDir(path);
      filename := path + '\' + mandato + '.pdf';
      uwsGeneralExtranet.RecuperarDocumentoMandato(urlsWSservices.urlGeneral, mandato, HTTPRIO1, path, mandato + '.pdf');
      if sysutils.FileExists(filename) then
        ExtOpenHndl := ShellExecute(0, 'Open', pchar(filename), nil, nil, SW_SHOW)
      else
        Showmessage('Fichero ' + mandato + '.pdf no encontrado');
    end;
  end;
end;

procedure AbrirComer1Click(Form: TForm; Sender: TObject);
type
  tcheckComerCU = procedure(Cu_cust_id: integer);
var
  H: Thandle;
  CheckComerCU: TCheckComerCU;
begin
  with Form as TFADMINB do
  begin
    H := LoadCmsModule('Sgisavia.dll', 'SGISAVIA');
    if H <> 0 then
      @CheckComerCU := GetProcAddress(H, 'CheckComerCU');
    if @CheckComerCU <> nil then
      checkComerCU(DbAgRSocOfic.DataSource.DataSet.FieldByName('cu_cust_id').AsInteger);
  end;
end;

procedure DbAgRSocOficKeyDown(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  with Form as TFADMINB do
  begin
    if (ssCtrl in Shift) and ((key = ord('A')) or (key = ord('a'))) then
      VerCamposClick(Sender);
  end;
end;

// Implémentation des gestionnaires d'événements pour les chargements de données
procedure CargaAccType(Form: TForm);
begin
  with Form as TFADMINB do
  begin
    UDADMINB.MDADMINB.spa1.Close;
    UDADMINB.MDADMINB.spa1.Connection := getADOConn;
    setparamsAdo('SPR_CRM_ACCOUNT_TYPE', UDADMINB.MDADMINB.spa1);
    UDADMINB.MDADMINB.spa1.Parameters.Refresh;
    CBoxDropDownAllSpField(DbCbAccType, UDADMINB.MDADMINB.spa1, 0, 1);
    UDADMINB.MDADMINB.spa1.Close;
  end;
end;

procedure CargaAccActivity(Form: TForm);
var
  hacer, todo: boolean;
begin
  with Form as TFADMINB do
  begin
    UDADMINB.MDADMINB.spa1.Close;
    UDADMINB.MDADMINB.spa1.Connection := getADOConn;
    setparamsAdo('SPR_CRM_ACCOUNT_ACTIVITY', UDADMINB.MDADMINB.spa1);
    UDADMINB.MDADMINB.spa1.Parameters.Refresh;
    ClearComboBox(DbCbAccAct);
    hacer := true;
    if UDADMINB.MDADMINB.rxCrmSegmen.State in [dsinsert, dsEdit] then
    begin
      if UDADMINB.MDADMINB.rxCrmSegmen.FieldByName('crm_account_type_id').IsNull then
        hacer := false
      else
        UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CRM_ACCOUNT_TYPE_ID'] :=
          UDADMINB.MDADMINB.rxCrmSegmen.FieldByName('crm_account_type_id').AsInteger;
    end
    else
      UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CRM_ACCOUNT_TYPE_ID'] := null;

    if hacer then
      CBoxDropDownAllSpField(DbCbAccAct, UDADMINB.MDADMINB.spa1, 0, 1);
    UDADMINB.MDADMINB.spa1.Close;
  end;
end;

procedure CargaDistChan(Form: TForm);
begin
  with Form as TFADMINB do
  begin
    UDADMINB.MDADMINB.spa1.Close;
    UDADMINB.MDADMINB.spa1.Connection := getADOConn;
    setparamsAdo('SPR_CRM_DISTRIBUTION_CHANNEL', UDADMINB.MDADMINB.spa1);
    UDADMINB.MDADMINB.spa1.Parameters.Refresh;
    CBoxDropDownAllSpField(DbCbDistChan, UDADMINB.MDADMINB.spa1, 0, 1);
    UDADMINB.MDADMINB.spa1.Close;
  end;
end;

procedure CargaMktRank(Form: TForm);
begin
  with Form as TFADMINB do
  begin
    UDADMINB.MDADMINB.spa1.Close;
    UDADMINB.MDADMINB.spa1.Connection := getADOConn;
    setparamsAdo('SPR_CRM_RANK_GADES', UDADMINB.MDADMINB.spa1);
    UDADMINB.MDADMINB.spa1.Parameters.Refresh;
    CBoxDropDownAllSpField(DbCbMktRank, UDADMINB.MDADMINB.spa1, 0, 2);
    UDADMINB.MDADMINB.spa1.Close;
  end;
end;

procedure CargaTipoRSoc(Form: TForm; vTipo: integer);
var
  tipoOrig: integer;
begin
  with Form as TFADMINB do
  begin
    tipoOrig := -99;
    if vTipo <> 0 then
    begin
      cbTipoEd.Items.Clear;
      UDADMINB.MDADMINB.spa1.Close;
      UDADMINB.MDADMINB.spa1.Connection := getADOConn;
      setparamsAdo('SPR_CU_ADMIN_TYPE', UDADMINB.MDADMINB.spa1);
      UDADMINB.MDADMINB.spa1.Parameters.Clear;
      UDADMINB.MDADMINB.spa1.Parameters.Refresh;
      if vTipo = -100 then
      begin
        UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_all'] := 2;
        CBoxDropDownAllSp(cbTipoEd, UDADMINB.MDADMINB.spa1);
      end
      else
      begin
        UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_all'] := 1;
        UDADMINB.MDADMINB.spa1.Parameters.ParamValues['@a_CU_ADMIN_TYPE_ID'] := vTipo;
        CBoxDropDownAllSp(cbTipoEd, UDADMINB.MDADMINB.spa1);
        tipoOrig := vtipo;
      end
    end
    else if trim(cbTipoEd.Text) <> '' then
      tipoOrig := strtoint(CBoxGetSelCodigo(cbTipoEd));
    if vTipo = 0 then
      cbTipoEd.Items := cbTipoBus.Items;
    if tipoOrig >= 0 then
      CBoxLookUp(cbTipoEd, inttostr(tipoOrig));

    UDADMINB.MDADMINB.spa1.Close;
  end;
end;

procedure cbTipoEdExit(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if (ActiveControl <> btnCancelRsocDatos) and (btnCancelRsocDatos.Visible) then
    begin
      if trim((Sender as TComboBox).Text) = '' then
      begin
        ShowMessage('Rellene el Tipo de Dato Social, antes de continuar');
        (Sender as TComboBox).SetFocus;
      end
      else
      begin
        VerDatosTipo;
      end;
    end;
  end;
end;

procedure ChBCanceladosClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    UDADMINB.MDADMINB.CargarContratos(cu_admin_id);
    UDADMINB.MDADMINB.CargarDW(-99, UDADMINB.MDADMINB.rxDocument.FieldByName('cu_admin_doc_id').AsInteger);
  end;
end;

procedure chkBusAvanRsocClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if chkBusAvanRsoc.Checked then
    begin
      pnlBuscaRSoc.Height := 180;
    end
    else
    begin
      Limpiar(pnlBusAvanRSoc);
      pnlBuscaRSoc.Height := 100;
    end;
  end;
end;

procedure chkFProdInactivosClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.MDADMINB.accion = '' then
      btnBuscarFactProdClick(btnBuscarFactProd);
  end;
end;

procedure chkRenovaExit(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if (TipoAccion[pgcRSoc.ActivePage.TabIndex].Axion = 'U') and chkRenova.Checked then
    begin
      cbRenova.ItemIndex := 0; // obliga a elegir el primero
      cbRenova.SetFocus;
    end;
  end;
end;

// Implémentation des gestionnaires d'événements pour les fonctionnalités d'export
procedure btnExportExcelClick(Form: TForm; Sender: TObject);
var
  sfilename: string;
  cp_sysuse_code: string;
begin
  with Form as TFADMINB do
  begin
    cp_sysuse_code := '';
    if not UDADMINB.mdadminb.RxFactProd.IsEmpty then
    begin
      cp_sysuse_code := UDADMINB.mdadminb.RxFactProd.FieldByName('cu_sysuse_code').AsString;
    end;

    sdExcel.DefaultExt := 'xls';
    if sdExcel.Execute then
    begin
      screen.Cursor := crHourGlass;
      sfilename := sdExcel.FileName;
      uExcelFact.SendGridToExcelWithColor(db_factprod, sfilename, 'Facturación');
    end;

    // Volvemos a poner el registro en el ultimo seleccionado antes de buscar
    if trim(cp_sysuse_code) <> '' then
    begin
      UDADMINB.mdadminb.RxFactProd.Locate('cu_sysuse_code', cp_sysuse_code, []);
    end;
    screen.Cursor := crDefault;
  end;
end;

// Implémentation des gestionnaires d'événements pour les grilles et tableaux
procedure dbfactprodhistKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if key = #17 then
    begin
      tdbaltgrid(sender).ColumnByFieldName('CU_FACT_EXCEP_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_FACT_EXCEP_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_CUST_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_CUST_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_ADMIN_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_ADMIN_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_CHAIN_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_CHAIN_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_ASSOCIATION_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_ASSOCIATION_ID').Visible;
    end;
  end;
end;

procedure cbTipoUnidadFactProdKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.mdadminb.RxFactProd.State <> dsBrowse then
      if Key = #27 then
      begin
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').Value :=
          UDADMINB.mdadminb.RecuperaInteger('CP_SYSUSE_CODE', 'CU_FACT_TIPO_UNIT_ID', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').value = -1 then
        begin
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').value := null;
          cbTipoUnidadFactProd.ItemIndex := -1;
        end
        else
          CBoxLookUp(cbTipoUnidadFactProd, UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').AsString);
        CambiarColorDbEdit(Form, Sender, 'CU_FACT_TIPO_UNIT_ID', true);
      end;
  end;
end;

procedure edBusProdAcuerdoEspecialKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    IF Key = #13 then
      btnSeleccionarRazonSocialClick(btnSeleccionarRazonSocial);
  end;
end;

procedure edBusProdAcuerdoEspecialExit(Form: TForm; Sender: TObject);
begin
  if (sender is Tedit) then
    if Tedit(sender).text <> '' then
      Tedit(sender).color := clyellow
    else
    begin
      Tedit(sender).color := clwindow;
    end;
end;

procedure dagCalendar1SetValue(Form: TForm; Sender: TObject; ACol: TColumn; var AValue: Variant; AFont: TFont);
var
  s: string;
begin
  with Form as TFADMINB do
  begin
    if dgFactProdNotes.DataSource.DataSet.State in [dsInsert, dsEdit] then
      UDADMINB.mdadminb.RxFactProdNotes.FieldByName('CU_FACT_DATE_OUT').Value := AValue;
  end;
end;

procedure dgFactProdNotesDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  if not (State = [gdSelected, gdFocused]) then
  begin
    if (Column.FieldName = 'NM_USER_NAME') OR (Column.FieldName = 'CU_FACT_DATE_IN') then
      tdbgrid(sender).Canvas.Brush.Color := $00D5D6D9
    else
      tdbgrid(sender).Canvas.Brush.Color := clWindow;
  end;
  TDBAltGrid(Sender).DefaultDrawColumnCell(rect, DataCol, Column, State);
end;

procedure dgFactProdNotesKeyDown(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = 27 then
    Key := 0;
end;

procedure dgFactProdNotesKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if key = #17 then
    begin
      tdbaltgrid(sender).ColumnByFieldName('CU_FACT_NOTES_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_FACT_NOTES_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_CUST_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_CUST_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_ADMIN_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_ADMIN_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_CHAIN_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_CHAIN_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_ASSOCIATION_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_ASSOCIATION_ID').Visible;
    end;
  end;
end;

procedure dgFactProdNotesTitleClick(Form: TForm; Column: TColumn);
begin
  with Form as TFADMINB do
  begin
    Screen.Cursor := crHourGlass;
    Ordenar(dgFactProdNotes, TDagColumn(Column));
    Screen.Cursor := crDefault;
  end;
end;

procedure db_FactProdTitleClick(Form: TForm; Column: TColumn);
begin
  with Form as TFADMINB do
  begin
    Screen.Cursor := crHourGlass;
    Ordenar(db_FactProd, TDagColumn(Column));
    Screen.Cursor := crDefault;
  end;
end;

procedure btnFactProdNuevaNotaClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if pgFactProductos.ActivePage = ts_FactProdNotas then
    begin
      if UDADMINB.mdadminb.RxFactProd.IsEmpty then
        exit;
      DeshabilitarFactProd;
      UDADMINB.mdadminb.RxFactProdNotes.Active := true;
      UDADMINB.mdadminb.RxFactProdNotes.Append;
      UDADMINB.mdadminb.RxFactProdNotes.FieldByName('nm_user_1a_id').Value := login_id;
      UDADMINB.mdadminb.RxFactProdNotes.FieldByName('CU_FACT_DATE_IN').ReadOnly := False;
      UDADMINB.mdadminb.RxFactProdNotes.FieldByName('CU_FACT_DATE_IN').Value := now;
      UDADMINB.mdadminb.RxFactProdNotes.FieldByName('CU_FACT_DATE_IN').ReadOnly := True;
      if cu_admin_id_prod > 0 then
        UDADMINB.mdadminb.RxFactProdNotes.FieldByName('cu_admin_id').Value := cu_admin_id_prod;
      if cu_chain_id_prod > 0 then
        UDADMINB.mdadminb.RxFactProdNotes.FieldByName('cu_chain_id').Value := cu_chain_id_prod;
      if cu_association_id_prod > 0 then
        UDADMINB.mdadminb.RxFactProdNotes.FieldByName('cu_association_id').Value := cu_association_id_prod;
      UDADMINB.MDADMINB.accion := 'I';
      dgFactProdNotes.ColumnByFieldName('CU_FACT_DATE_IN').ReadOnly := true;
      dgFactProdNotes.ColumnByFieldName('NM_USER_NAME').ReadOnly := true;
      dgFactProdNotes.SetFocus;
      dgFactProdNotes.ColumnByFieldName('CU_FACT_NOTES_PTO').Field.FocusControl;
    end;
    dgFactProdNotes.ReadOnly := false;
    dgFactProdNotes.Options := [dgEditing, dgAlwaysShowEditor, dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgAlwaysShowSelection, dgConfirmDelete, dgCancelOnExit];
    btnSalvarFactProd.Visible := true;
    btnCancelFactProd.Visible := true;
  end;
end;

end.
    











