unit ADMINB_Core;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Buttons, DB, ADODB, Variants, Functions, UDADMINB, ComCtrls, 
  DBCtrls, ExtCtrls, Grids, DBGrids, DbAGrids, Mask, ToolEdit, RXDBCtrl,
  RxDBComb, ImgList, InvokeRegistry, Rio, SOAPHTTPClient, ShellAPI, RxQuery,
  XSBuiltIns, StrUtils, SHDocVw, MSHTML, uwsGeneralExtranet, DragDrop, DropTarget,
  DragDropInternet, DragDropFile, ComObj, CopyPaste, MapiDefs;

// Déclarations des fonctions exportées
function GetFileVersion(AFileName: String): string;
function url_encode(const url: string): string;
procedure FormCreate(FADMINB: TFADMINB; Sender: TObject);
procedure FormShow(FADMINB: TFADMINB; Sender: TObject);
procedure FormClose(FADMINB: TFADMINB; Sender: TObject; var Action: TCloseAction);
procedure FormResize(FADMINB: TFADMINB; Sender: TObject);
procedure IniAcciones(FADMINB: TFADMINB);
procedure SetAccion(FADMINB: TFADMINB; vAcc: string);
function HayEditRSoc(FADMINB: TFADMINB): Integer;
function HayBloqueRSoc(FADMINB: TFADMINB): Integer;
procedure ActivaBtnRSoc(FADMINB: TFADMINB; Blk: boolean);
procedure HabilitaComunRSoc(FADMINB: TFADMINB);
procedure ActivaRSocDoc(FADMINB: TFADMINB);
procedure VerCampos(FADMINB: TFADMINB; Sender: TObject);
procedure VerCampos1Click(FADMINB: TFADMINB; Sender: TObject);
procedure TabNegrita(Control: TCustomTabControl; TabSheet: TTabSheet; const Rect: TRect; Active: Boolean);
procedure ColorPanelLeyendas(FADMINB: TFADMINB; aPanel: TPanel);
procedure LimpiarControles(FADMINB: TFADMINB; objPanel: TPanel);
procedure ChangeComboAdminTipo(FADMINB: TFADMINB; comboBox: TCombobox; IsNew: boolean);
procedure CambiarColorDbEdit(FADMINB: TFADMINB; Sender: TObject; campo: string; Isinteger: boolean);

implementation

uses ADMINB;

// Implémentation des fonctions
function GetFileVersion(AFileName: String): string;
var
  Size, Size2: DWord;
  Pt, Pt2: Pointer;
begin
  Size := GetFileVersionInfoSize(PChar(AFileName), Size2);
  if Size > 0 then
  begin
    GetMem(Pt, Size);
    try
      GetFileVersionInfo(PChar(AFileName), 0, Size, Pt);
      VerQueryValue(Pt, '', Pt2, Size2);
      with TVSFixedFileInfo(Pt2^) do
        Result := Format('%d.%d.%d.%d', [HiWord(dwFileVersionMS),
          LoWord(dwFileVersionMS),
          HiWord(dwFileVersionLS),
          LoWord(dwFileVersionLS)]);
    finally
      FreeMem(Pt);
    end;
  end;
end;

function url_encode(const url: string): string;
var
  i: integer;
begin
  result := '';
  for i := 1 to length(url) do
  begin
    case url[i] of
      'a'..'z', 'A'..'Z', '0'..'9', '/', '.', '&', '-'
        (* maybe some more are allowed *)
        : result := result + url[i];
    else
      result := result + '%' + uppercase(inttohex(ord(url[i]), 2));
    end;
  end;
end;

procedure FormCreate(FADMINB: TFADMINB; Sender: TObject);
var
  cl: TControlList;
  MapiInit: record
    Version: ULONG;
    Flags: ULONG;
  end;
begin
  // Initialisation MAPI pour Copy-Paste
  MapiInit.Version := 0; // MAPI_INIT_VERSION
  MapiInit.Flags := 0;
  
  LoadMAPI32;
  try
    OleCheck(MAPIInitialize(@MapiInit));
  except
    on E: Exception do ShowMessage(Format('Failed to initialize MAPI: %s', [E.Message]));
  end;
end;

procedure FormShow(FADMINB: TFADMINB; Sender: TObject);
begin
  FADMINB.Caption := 'Datos Adminitrativos  V.' + GetFileVersion('admin.dll');
  FADMINB.workTmpDir := ExtractFilePath(Application.ExeName) + 'tmp\';
  FADMINB.GridVerCampos := TDbAltGrid.Create(FADMINB);
  FADMINB.GridVerCamPrincipal := TDbAltGrid.Create(FADMINB);

  if not Assigned(FADMINB.urlsWSservices) then
  begin
    FADMINB.urlsWSservices := Turlwebservices.Create;
  end;

  if FADMINB.urlsWSservices.urlDocuware = '' then
    ArchivarDocuware.GetUrlsWebservices(FADMINB.urlsWSservices);
end;

procedure FormClose(FADMINB: TFADMINB; Sender: TObject; var Action: TCloseAction);
begin
  if (validadmin(2, FADMINB, UDADMINB.MDADMINB)) then
  begin
    Action := cafree;
  end
  else
    action := canone;
  FreeAndNil(FADMINB.GridVerCampos);
  FreeAndNil(FADMINB.GridVerCamPrincipal);
end;

procedure FormResize(FADMINB: TFADMINB; Sender: TObject);
begin
  FADMINB.Panel1.Height := 325;
  FADMINB.pAdminChainInput.Height := 200;
  FADMINB.pnlAsocDet.Height := 200;
  FADMINB.pnFactProdDatos.Height := 280;
  FADMINB.Panel2.Width := 200;
  FADMINB.Panel11.Width := 200;
  FADMINB.Panel16.Width := 200;
end;

procedure IniAcciones(FADMINB: TFADMINB);
var
  i: integer;
begin
  for i := 0 to FADMINB.pgcRSoc.PageCount - 1 do
  begin
    FADMINB.TipoAccion[i].Axion := 'B';
    FADMINB.TipoAccion[i].Blokea := False;
  end;
end;

function HayBloqueRSoc(FADMINB: TFADMINB): integer;
var
  i, indz: integer;
begin
  indz := -99;
  for i := 0 to FADMINB.pgcRSoc.PageCount - 1 do
    if FADMINB.TipoAccion[i].Blokea then
      indz := i;
  result := indz;
end;

function HayEditRSoc(FADMINB: TFADMINB): integer;
var
  i, indz: integer;
begin
  indz := -99;
  for i := 0 to FADMINB.pgcRSoc.PageCount - 1 do
  begin
    if (FADMINB.TipoAccion[i].Axion = 'I') or (FADMINB.TipoAccion[i].Axion = 'U') then
    begin
      indz := i;
      break;
    end
  end;
  result := indz;
end;

procedure SetAccion(FADMINB: TFADMINB; vAcc: string);
begin
  FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion := vAcc;
  if vAcc = 'B' then
    UDADMINB.MDADMINB.accion := ''
  else
    UDADMINB.MDADMINB.accion := vAcc;
end;

procedure ActivaBtnRSoc(FADMINB: TFADMINB; Blk: boolean);
var
  indice, indBlo: integer;
  indAux, Editado: integer;
  DbgActivo: boolean;
  cl: TControlList;
begin
  indice := FADMINB.pgcRSoc.ActivePage.TabIndex;
  indBlo := HayBloqueRSoc(FADMINB);
  if blk then
  begin
    if (indice <> indBlo) and (indBlo <> -99) then
    begin
      ShowMessage('La accion solicitada no puede ejecutarse hasta ');
      FADMINB.pgcRSoc.Pages[indBlo].SetFocus;
      FADMINB.TipoAccion[indice].Axion := 'B';
      exit;
    end;
    editado := HayEditRSoc(FADMINB);
    if (editado <> -99) and (indice <> editado) then
    begin
      ShowMessage('Al menos una pestaña que esta siendo editada, no puede ejecutar esta acción hasta confirmar o cancelar los cambios');
      FADMINB.pgcRSoc.Pages[Editado].SetFocus;
      FADMINB.TipoAccion[indice].Axion := 'B';
      exit;
    end;
  end;
  FADMINB.TipoAccion[indice].Blokea := blk;
  DbgActivo := FADMINB.DbGRsoc.DataSource.DataSet.Active;
  indAux := FADMINB.tbsRSocDatos.TabIndex;
  FADMINB.tbsRSocDatos.Enabled := True;
  if blk and (indice <> indAux) then
    FADMINB.tbsRSocDatos.Enabled := false;
  if FADMINB.tbsRSocDatos.Enabled and (indAux = indice) then
  begin
    FADMINB.btnNuevoRsocDatos.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B')
      and (HayEditRSoc(FADMINB) = -99)
      and (FADMINB.DbAgRSocCont.DataSource.DataSet.State <> dsInsert)
      and (FADMINB.DbAgRSocDW.DataSource.DataSet.State <> dsInsert);
    FADMINB.btnEditaRsocDatos.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B') and DbgActivo
      and (FADMINB.DbGRsoc.DataSource.DataSet.RecordCount > 0);
    FADMINB.btnSalvaRsocDatos.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.btnCancelRsocDatos.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.pnlDetRSocDatDer.Enabled := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.pnlDetRSocDatIzq.Enabled := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.Me_Nif.Enabled := (FADMINB.TipoAccion[indAux].Axion = 'I');
    FADMINB.cbFacturacionRS.Enabled := (FADMINB.TipoAccion[indAux].Axion = 'B') or ((FADMINB.TipoAccion[indAux].Axion <> 'B') and (strtointdef(functions.CBoxGetSelCodigo(FADMINB.cb_admin_cadena), 0) = 0));
    FADMINB.cbSistemaRS.Enabled := FADMINB.cbFacturacionRS.Enabled;
  end;

  indAux := FADMINB.tbsRSocAdic.TabIndex;
  FADMINB.tbsRSocAdic.Enabled := True;
  if blk and (indice <> indAux) then
    FADMINB.tbsRSocAdic.Enabled := false;
  if FADMINB.tbsRSocAdic.Enabled and (indAux = indice) then
  begin
    FADMINB.pnlAsocRSocAdic.Enabled := DbgActivo and (FADMINB.DbGRsoc.DataSource.DataSet.RecordCount > 0)
      and (HayEditRSoc(FADMINB) = -99);
    FADMINB.btnEditaRsocAdic.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B') and DbgActivo
      and (FADMINB.DbGRsoc.DataSource.DataSet.RecordCount > 0);
    FADMINB.btnSalvaRsocAdic.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.btnCancelRsocAdic.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.pnlCrmRSocAdic.Enabled := (FADMINB.TipoAccion[indAux].Axion = 'U');
    FADMINB.pnlFacRSocAdic.Enabled := (FADMINB.TipoAccion[indAux].Axion = 'U');
  end;

  indAux := FADMINB.tbsRSocExtra.TabIndex;
  FADMINB.tbsRSocExtra.Enabled := True;
  if blk and (indice <> indAux) then
    FADMINB.tbsRSocExtra.Enabled := false;
  if FADMINB.tbsRSocAdic.Enabled and (indAux = indice) then
  begin
    FADMINB.btnEditaRSocExtra.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B') and DbgActivo
      and (FADMINB.DbGRsoc.DataSource.DataSet.RecordCount > 0);
    FADMINB.btnSalvaRSocExtra.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.btnCancelRSocExtra.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.CMSPanelWebAdmRSoc.Enabled := (FADMINB.TipoAccion[indAux].Axion <> 'B');
  end;

  indAux := FADMINB.tbsRSocCont.TabIndex;
  FADMINB.tbsRSocCont.Enabled := True;
  if blk and (indice <> indAux) then
    FADMINB.tbsRSocCont.Enabled := false;
  if FADMINB.tbsRSocCont.Enabled and (indAux = indice) then
  begin
    FADMINB.btnEditaRSocCont.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B')
      and (FADMINB.DbAgRSocCont.DataSource.DataSet.RecordCount > 0)
      and (FADMINB.DbAgRSocCont.DataSource.DataSet.FieldByName('cu_admin_doc_fec_cancel').IsNull);
    FADMINB.btnNuevoRSocCont.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B') and DbgActivo
      and (FADMINB.DbGRsoc.DataSource.DataSet.RecordCount > 0);
    FADMINB.btnSalvaRSocCont.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.btnCancelRSocCont.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.pnlDetRSocContra.Enabled := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.pgRSocContrato.enabled := (FADMINB.TipoAccion[indAux].Axion = 'B');
    FADMINB.dbCbDocType.Enabled := (FADMINB.TipoAccion[indAux].Axion = 'I');
    FADMINB.ChBCancelados.Enabled := (FADMINB.TipoAccion[indAux].Axion = 'B');
    ActivaRSocDoc(FADMINB);
  end;

  indAux := FADMINB.tbsRSocDW.TabIndex;
  FADMINB.tbsRSocDW.Enabled := True;
  if blk and (indice <> indAux) then
    FADMINB.tbsRSocDW.Enabled := false;
  if FADMINB.tbsRSocDW.Enabled and (indAux = indice) then
  begin
    FADMINB.btnEditaRsocDW.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B')
      and (FADMINB.DbAgRSocDW.DataSource.DataSet.RecordCount > 0)
      and (FADMINB.DbAgRSocDW.DataSource.DataSet.FieldByName('cu_dw_doc_fecha_obs').IsNull);
    FADMINB.btnNuevoRsocDW.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B') and DbgActivo
      and (FADMINB.DbGRsoc.DataSource.DataSet.RecordCount > 0);
    FADMINB.btnBajaRsocDW.Visible := (FADMINB.TipoAccion[indAux].Axion = 'B')
      and (FADMINB.DbAgRSocDW.DataSource.DataSet.RecordCount > 0)
      and (FADMINB.DbAgRSocDW.DataSource.DataSet.FieldByName('cu_dw_doc_fecha_obs').IsNull);
    FADMINB.btnSalvaRsocDW.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.btnCancelRsocDW.Visible := (FADMINB.TipoAccion[indAux].Axion <> 'B');
    FADMINB.pnlDetRSocDW.Enabled := (FADMINB.TipoAccion[indAux].Axion <> 'B') and (FADMINB.TipoAccion[indAux].Axion <> 'D');
    FADMINB.pnlGridRSocDW.Enabled := (FADMINB.TipoAccion[indAux].Axion = 'B');
    FADMINB.DbDeFecDoc.Enabled := (FADMINB.TipoAccion[indAux].Axion = 'I');
  end;

  HabilitaComunRSoc(FADMINB);
end;

procedure ActivaRSocDoc(FADMINB: TFADMINB);
var
  DocType: string;
begin
  DocType := CBoxGetSelCodigo(FADMINB.dbCbDocType);
  FADMINB.dbCbDocSapInvo.Enabled := (DocType = '3');
  FADMINB.dbRgRSocContAcuerdo.Enabled := (DocType = '1');
  FADMINB.DbDeConFecVt.Enabled := (DocType <> '3');
  FADMINB.chkRenova.Enabled := (DocType = '1') and (FADMINB.TipoAccion[FADMINB.pgcRSoc.ActivePage.TabIndex].Axion = 'U')
    and not UDADMINB.MDADMINB.rxDocument.FieldByName('CU_ADMIN_DOC_FEC_VTO').IsNull;
end;

procedure HabilitaComunRSoc(FADMINB: TFADMINB);
var
  editado: integer;
begin
  editado := HayEditRSoc(FADMINB);
  FADMINB.pnlBuscaRSoc.Enabled := (editado = -99);
  FADMINB.DbGRsoc.Enabled := (editado = -99);
  FADMINB.DbGRsoc.Refresh;
end;

procedure VerCampos(FADMINB: TFADMINB; Sender: TObject);
var
  aGrid: TDbAltGrid;
  dGrid: TDbGrid;
begin
  aGrid := nil;
  dGrid := nil;
  if FADMINB.ActiveControl is TDbAltGrid then
    aGrid := (FADMINB.ActiveControl as TDbAltGrid);
  if FADMINB.ActiveControl is TDbGrid then
    dGrid := (FADMINB.ActiveControl as TDbGrid);

  if aGrid <> nil then
  begin
    if aGrid.Tag = 0 then
      FADMINB.GridVerCampos.Columns := aGrid.Columns;
    VerCamposGrid(aGrid, FADMINB.GridVerCampos);
  end
  else
  begin
    if dGrid <> nil then
    begin
      if dGrid.Tag = 0 then
        FADMINB.GridVerCampos.Columns := dGrid.Columns;
      VerCamposGrid(dGrid, FADMINB.GridVerCampos);
    end;
  end;
end;

procedure VerCampos1Click(FADMINB: TFADMINB; Sender: TObject);
var
  aGrid: TDbAltGrid;
  dGrid: TDbGrid;
begin
  aGrid := nil;
  dGrid := nil;
  if FADMINB.ActiveControl is TDbAltGrid then
    aGrid := (FADMINB.ActiveControl as TDbAltGrid);
  if FADMINB.ActiveControl is TDbGrid then
    dGrid := (FADMINB.ActiveControl as TDbGrid);

  if aGrid <> nil then
  begin
    if aGrid.Tag = 0 then
      FADMINB.GridVerCamPrincipal.Columns := aGrid.Columns;
    VerCamposGrid(aGrid, FADMINB.GridVerCamPrincipal);
  end
  else
  begin
    if dGrid <> nil then
    begin
      if dGrid.Tag = 0 then
        FADMINB.GridVerCamPrincipal.Columns := dGrid.Columns;
      VerCamposGrid(dGrid, FADMINB.GridVerCamPrincipal);
    end;
  end;
end;

procedure TabNegrita(Control: TCustomTabControl; TabSheet: TTabSheet; const Rect: TRect; Active: Boolean);
var
  Margen: integer;
  r: trect;
  tabAlias: string;
begin
  TabAlias := Trim(TabSheet.Caption);
  with Control.Canvas do
  begin
    if Active then
    begin
      Font.Color := clBlack;
      Font.Style := [fsBold];
    end
    else
    begin
      Font.Color := clBlack;
      Font.Style := [];
    end;
    FillRect(Rect);
    Margen := 0; // (Rect.Right-Rect.Left- TextWidth(TabAlias)) div 2;
    TextOut(Rect.Left + Margen, Rect.Top + 4, TabAlias);
  end;
  R := Rect;
  Control.Canvas.FillRect(R);
  if Assigned(TabSheet) then
    DrawText(Control.Canvas.Handle, PChar(TabAlias), length(TabAlias), R, DT_SINGLELINE or DT_CENTER or DT_VCENTER);
end;

procedure ColorPanelLeyendas(FADMINB: TFADMINB; aPanel: TPanel);
var
  iIndex: integer;
  aShape: TShape;
begin
  for iIndex := 0 to Apanel.ControlCount - 1 do
  begin
    if Apanel.Controls[iIndex] is TShape then
    begin
      Ashape := TShape(Apanel.Controls[iIndex]);
      if pos('Publico', Ashape.Name) > 0 then
      begin
        Ashape.Brush.Color := ColorPublico;
      end;
      if pos('Agencia', Ashape.Name) > 0 then
      begin
        Ashape.Brush.Color := colorAgencia;
      end;
      if pos('Razon', Ashape.Name) > 0 then
      begin
        Ashape.Brush.Color := colorRazonSocial;
      end;
      if pos('Cadena', Ashape.Name) > 0 then
      begin
        Ashape.Brush.Color := ColorCadena;
      end;
      if pos('Asociacion', Ashape.Name) > 0 then
      begin
        Ashape.Brush.Color := colorAsociacion;
      end;
      if pos('Consolida', Ashape.Name) > 0 then
      begin
        Ashape.Brush.Color := colorConsolida;
      end;
      Ashape.Pen.Color := clBlack;
      Ashape.Repaint;
    end;
  end;
end;

procedure LimpiarControles(FADMINB: TFADMINB; objPanel: TPanel);
var
  iIndex: integer;
begin
  For iIndex := 0 to objPanel.ControlCount - 1 do
  begin
    if (objPanel.Controls[iIndex] is TEdit) then
    begin
      TEdit(objPanel.Controls[iIndex]).Clear;
      TEdit(objPanel.Controls[iIndex]).Color := clWindow;
    end;
    if (objPanel.Controls[iIndex] is TComboBox) then
    begin
      TComboBox(objPanel.Controls[iIndex]).ItemIndex := -1;
      TComboBox(objPanel.Controls[iIndex]).Text := '';
      TComboBox(objPanel.Controls[iIndex]).Color := clWindow;
      if assigned(TComboBox(objPanel.Controls[iIndex]).OnChange) then
        TComboBox(objPanel.Controls[iIndex]).OnChange(objPanel.Controls[iIndex]);
    end;
  end;
end;

procedure ChangeComboAdminTipo(FADMINB: TFADMINB; comboBox: TCombobox; IsNew: boolean);
var
  idTipo: integer;
  sidTipo: string;
  i: integer;
begin
  sidTipo := CBoxGetSelCodigo(comboBox);
  idTipo := StrToIntDef(sidTipo, -1);
  cargarcombo(UDADMINB.MDADMINB.RXAdminType, comboBox.Items, UDADMINB.MDADMINB.RXAdminType.Fields.FieldByName('CU_ADMIN_TYPE_NAME'), '', '', UDADMINB.MDADMINB.RXAdminType.Fields.FieldByName('CU_ADMIN_TYPE_ID'));

  CBoxLookUp(comboBox, inttostr(idTipo));

  if ((idTipo <> 4) or IsNew) then
  begin
    i := comboBox.Items.IndexOfObject(TString.Create('4'));
    comboBox.Items.Delete(i);
  end;
  // De cliente no se puede cambiar a Proveedor
  if (idTipo = 1) then
  begin
    i := comboBox.Items.IndexOfObject(TString.Create('2'));
    comboBox.Items.Delete(i);
  end;

  // De proveedor no se puede cambiar a cliente
  if (idTipo = 2) then
    comboBox.Items.Delete(comboBox.Items.IndexOf('1'));

  if (idTipo = 3) then
  begin
    comboBox.Items.Delete(comboBox.Items.IndexOf('1'));
    comboBox.Items.Delete(comboBox.Items.IndexOf('2'));
  end;
end;

procedure CambiarColorDbEdit(FADMINB: TFADMINB; Sender: TObject; campo: string; Isinteger: boolean);
var
  CambiaColor: boolean;
begin
  if Sender is tdbedit then
  begin
    tdbedit(sender).Color := clYellow;
    tdbedit(sender).Font.Color := clWindowText;
  end;
  if Sender is tCombobox then
  begin
    tCombobox(sender).Color := clYellow;
    tCombobox(sender).Font.Color := clWindowText;
  end;

  CambiaColor := false;
  if (not UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_SYSUSE_CODE').IsNull) and (trim(tdbedit(sender).Text) <> '') then

    if Sender is tdbedit then
    begin
      if Isinteger then
        CambiaColor := UDADMINB.MDADMINB.DifiereInteger('CP_SYSUSE_CODE', campo, UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString, StrToint(tdbedit(sender).Text))
      else
        CambiaColor := UDADMINB.MDADMINB.DifiereDouble('CP_SYSUSE_CODE', campo, UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString, StrToFloat(tdbedit(sender).Text));
    end;

  if (Sender is tCombobox) and (trim(tCombobox(sender).Text) <> '') then
  begin
    if Isinteger then
      CambiaColor := UDADMINB.MDADMINB.DifiereInteger('CP_SYSUSE_CODE', campo, UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString, StrToint(CBoxGetSelCodigo(tcombobox(sender))))
    else
      CambiaColor := UDADMINB.MDADMINB.DifiereDouble('CP_SYSUSE_CODE', campo, UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString, StrToint(CBoxGetSelCodigo(tcombobox(sender))))
  end;
  if CambiaColor then
  begin
    tdbedit(sender).Color := clMaroon;
    tdbedit(sender).Font.Color := clYellow;
  end;
end;

end.