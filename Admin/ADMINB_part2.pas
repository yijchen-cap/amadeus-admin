(*
   Proyect:           	SGI-SAVIA / SAVCMS
   Module:            	ADMINB - Part 2
   Version:           	V2.00a
   Creation date:       10/09/1999
   Last Modification:   04/10/1999
*)

unit ADMINB_Part2;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, StdCtrls, Menus, ExtCtrls, DBCtrls, Buttons, db, dbtables,
  ComCtrls, Mask, udadminb, ADOdb, Variants, Functions, ToolEdit, RXDBCtrl,
  DbAGrids, UADCHAIN, dagTmplt, UASOC, RxMemDS, ToolWin, Clipbrd, uCambiarPrioridad,
  uExcelFact, uCMSPanelWebPermit, RxDBComb, ImgList, InvokeRegistry, Rio, SOAPHTTPClient,
  ShellAPI, RxQuery, XSBuiltIns, StrUtils, SHDocVw, MSHTML, uwsGeneralExtranet,
  DragDrop, DropTarget, DragDropInternet, DragDropFile, ComObj, CopyPaste, MapiDefs,
  ADMINB_Core, ADMINB_RazonSocial, ADMINB_Entidades, ADMINB_Documentos, ADMINB_Facturacion;

// Déclaration des fonctions globales
function calladmin(dir: string; login_id: integer; form: Tform): tform;
procedure CallAdminId(CU_ADMIN_NIF: String);
procedure archadmin(tf1: TFADMINB; dir: pchar; sp: tADOstoredproc; tf2: TMDADMINB);
function validadmin(i: byte; f: TFADMINB; m: TMDADMINB): boolean;
function condiadmin(i: word; f: TFADMINB; m: TMDADMINB): boolean;
function validmsgadmin(i: word; f: TFADMINB; m: TMDADMINB): word;
function ValidaCode(provincia: string; cp: string; prove: boolean): boolean;

implementation

uses IMPORT, srvDocuware, ADMINB;

// Procédures de manipulation de l'interface utilisateur
procedure TFADMINB.Limpiarpestanas;
begin
  ADMINB_Interface.Limpiarpestanas(Self);
end;

procedure TFADMINB.modificado(Sender: TObject);
begin
  ADMINB_Interface.modificado(Self, Sender);
end;

procedure TFADMINB.e_adminnameExit(Sender: TObject);
begin
  ADMINB_Interface.e_adminnameExit(Self, Sender);
end;

procedure TFADMINB.Edit_adaddrEnter(Sender: TObject);
begin
  ADMINB_Interface.Edit_adaddrEnter(Self, Sender);
end;

procedure TFADMINB.Edit_adaddrExit(Sender: TObject);
begin
  ADMINB_Interface.Edit_adaddrExit(Self, Sender);
end;

procedure TFADMINB.Edit_adciudadExit(Sender: TObject);
begin
  ADMINB_Interface.Edit_adciudadExit(Self, Sender);
end;

procedure TFADMINB.CB_adcityExit(Sender: TObject);
begin
  ADMINB_Interface.CB_adcityExit(Self, Sender);
end;

procedure TFADMINB.Me_adzipExit(Sender: TObject);
begin
  ADMINB_Interface.Me_adzipExit(Self, Sender);
end;

procedure TFADMINB.Me_adzipKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Interface.Me_adzipKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.me_socialzipExit(Sender: TObject);
begin
  ADMINB_Interface.me_socialzipExit(Self, Sender);
end;

procedure TFADMINB.me_socialzipKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Interface.me_socialzipKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.ME_accountExit(Sender: TObject);
begin
  ADMINB_Interface.ME_accountExit(Self, Sender);
end;

procedure TFADMINB.edMinimoKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Interface.edMinimoKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.cbBus_ActividadDropDown(Sender: TObject);
begin
  ADMINB_Interface.cbBus_ActividadDropDown(Self, Sender);
end;

procedure TFADMINB.cbBus_TipoCuentaSelect(Sender: TObject);
begin
  ADMINB_Interface.cbBus_TipoCuentaSelect(Self, Sender);
end;

procedure TFADMINB.e_GeneralKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Interface.e_GeneralKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.CB_GeneralKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Interface.CB_GeneralKeyDown(Self, Sender, Key, Shift);
end;

procedure TFADMINB.pnlBuscaRSocDblClick(Sender: TObject);
begin
  ADMINB_Interface.pnlBuscaRSocDblClick(Self, Sender);
end;

procedure TFADMINB.DbGRsocTitleClick(Column: TColumn);
begin
  ADMINB_Interface.DbGRsocTitleClick(Self, Column);
end;

procedure TFADMINB.ColorLocal(Sender: TObject);
begin
  ADMINB_Interface.ColorLocal(Self, Sender);
end;

procedure TFADMINB.OrdenTitulo(Column: TColumn);
begin
  ADMINB_Interface.OrdenTitulo(Self, Column);
end;

procedure TFADMINB.CheckBox1Click(Sender: TObject);
begin
  ADMINB_Interface.CheckBox1Click(Self, Sender);
end;

// Gestionnaires d'événements pour les onglets et pages
procedure TFADMINB.pgcRSocChange(Sender: TObject);
begin
  ADMINB_Events.pgcRSocChange(Self, Sender);
end;

procedure TFADMINB.pgcRSocChanging(Sender: TObject; var AllowChange: Boolean);
begin
  ADMINB_Events.pgcRSocChanging(Self, Sender, AllowChange);
end;

procedure TFADMINB.pgRSocContratoChange(Sender: TObject);
begin
  ADMINB_Events.pgRSocContratoChange(Self, Sender);
end;

procedure TFADMINB.pgRSocContratoChanging(Sender: TObject; var AllowChange: Boolean);
begin
  ADMINB_Events.pgRSocContratoChanging(Self, Sender, AllowChange);
end;

procedure TFADMINB.pgAdminChange(Sender: TObject);
begin
  ADMINB_Events.pgAdminChange(Self, Sender);
end;

procedure TFADMINB.pgAdminChanging(Sender: TObject; var AllowChange: Boolean);
begin
  ADMINB_Events.pgAdminChanging(Self, Sender, AllowChange);
end;

procedure TFADMINB.pgAdminAsociacionChange(Sender: TObject);
begin
  ADMINB_Events.pgAdminAsociacionChange(Self, Sender);
end;

procedure TFADMINB.pgAdminCadenasChange(Sender: TObject);
begin
  ADMINB_Events.pgAdminCadenasChange(Self, Sender);
end;

procedure TFADMINB.pgFactProductosChange(Sender: TObject);
begin
  ADMINB_Events.pgFactProductosChange(Self, Sender);
end;

procedure TFADMINB.pgFactProductosChanging(Sender: TObject; var AllowChange: Boolean);
begin
  ADMINB_Events.pgFactProductosChanging(Self, Sender, AllowChange);
end;

procedure TFADMINB.pgFactProductosDrawTab(Control: TCustomTabControl; TabIndex: Integer; const Rect: TRect; Active: Boolean);
begin
  ADMINB_Events.pgFactProductosDrawTab(Self, Control, TabIndex, Rect, Active);
end;

// Gestionnaires d'événements pour les composants CRM
procedure TFADMINB.DbCbAccTypeChange(Sender: TObject);
begin
  ADMINB_Events.DbCbAccTypeChange(Self, Sender);
end;

procedure TFADMINB.DbCbAccTypeEnter(Sender: TObject);
begin
  ADMINB_Events.DbCbAccTypeEnter(Self, Sender);
end;

procedure TFADMINB.DbCbAccTypeExit(Sender: TObject);
begin
  ADMINB_Events.DbCbAccTypeExit(Self, Sender);
end;

procedure TFADMINB.btnCancelRsocAdicClick(Sender: TObject);
begin
  ADMINB_Events.btnCancelRsocAdicClick(Self, Sender);
end;

procedure TFADMINB.btnSalvaRsocAdicClick(Sender: TObject);
begin
  ADMINB_Events.btnSalvaRsocAdicClick(Self, Sender);
end;

procedure TFADMINB.btnEditaRsocAdicClick(Sender: TObject);
begin
  ADMINB_Events.btnEditaRsocAdicClick(Self, Sender);
end;

// Gestionnaires d'événements pour les documents et DocuWare
procedure TFADMINB.chBCancelDWClick(Sender: TObject);
begin
  ADMINB_Events.chBCancelDWClick(Self, Sender);
end;

procedure TFADMINB.DbAgRSocGridDocColor(Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  ADMINB_Events.DbAgRSocGridDocColor(Self, Sender, Rect, DataCol, Column, State);
end;

procedure TFADMINB.dbCbNombreDocDropDown(Sender: TObject);
begin
  ADMINB_Events.dbCbNombreDocDropDown(Self, Sender);
end;

procedure TFADMINB.cbNombreDocDropDown(Sender: TObject);
begin
  ADMINB_Events.cbNombreDocDropDown(Self, Sender);
end;

procedure TFADMINB.cbTipoDWBusDropDown(Sender: TObject);
begin
  ADMINB_Events.cbTipoDWBusDropDown(Self, Sender);
end;

procedure TFADMINB.cbTipoDocChange(Sender: TObject);
begin
  ADMINB_Events.cbTipoDocChange(Self, Sender);
end;

procedure TFADMINB.DbAgRSocDWDrawColumnCell(Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  ADMINB_Events.DbAgRSocDWDrawColumnCell(Self, Sender, Rect, DataCol, Column, State);
end;

procedure TFADMINB.DbAgRSocContDWDrawColumnCell(Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  ADMINB_Events.DbAgRSocContDWDrawColumnCell(Self, Sender, Rect, DataCol, Column, State);
end;

procedure TFADMINB.DbAgRSocOficDrawColumnCell(Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  ADMINB_Events.DbAgRSocOficDrawColumnCell(Self, Sender, Rect, DataCol, Column, State);
end;

// Gestionnaires d'événements pour les fonctionnalités externes
procedure TFADMINB.NotaFactProtectChange(Sender: TObject; StartPos, EndPos: Integer; var AllowChange: Boolean);
begin
  ADMINB_Events.NotaFactProtectChange(Self, Sender, StartPos, EndPos, AllowChange);
end;

procedure TFADMINB.spdAsocAdminClick(Sender: TObject);
begin
  ADMINB_Events.spdAsocAdminClick(Self, Sender);
end;

procedure TFADMINB.btnAsexorClick(Sender: TObject);
begin
  ADMINB_Events.btnAsexorClick(Self, Sender);
end;

procedure TFADMINB.btnAxesorImgClick(Sender: TObject);
begin
  ADMINB_Events.btnAxesorImgClick(Self, Sender);
end;

procedure TFADMINB.edGetMandatoClick(Sender: TObject);
begin
  ADMINB_Events.edGetMandatoClick(Self, Sender);
end;

procedure TFADMINB.AbrirComer1Click(Sender: TObject);
begin
  ADMINB_Events.AbrirComer1Click(Self, Sender);
end;

procedure TFADMINB.DbAgRSocOficKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Events.DbAgRSocOficKeyDown(Self, Sender, Key, Shift);
end;

// Gestionnaires d'événements pour les chargements de données
procedure TFADMINB.CargaAccType;
begin
  ADMINB_Events.CargaAccType(Self);
end;

procedure TFADMINB.CargaAccActivity;
begin
  ADMINB_Events.CargaAccActivity(Self);
end;

procedure TFADMINB.CargaDistChan;
begin
  ADMINB_Events.CargaDistChan(Self);
end;

procedure TFADMINB.CargaMktRank;
begin
  ADMINB_Events.CargaMktRank(Self);
end;

procedure TFADMINB.CargaTipoRSoc(vTipo: integer);
begin
  ADMINB_Events.CargaTipoRSoc(Self, vTipo);
end;

procedure TFADMINB.cbTipoEdExit(Sender: TObject);
begin
  ADMINB_Events.cbTipoEdExit(Self, Sender);
end;

procedure TFADMINB.ChBCanceladosClick(Sender: TObject);
begin
  ADMINB_Events.ChBCanceladosClick(Self, Sender);
end;

procedure TFADMINB.chkBusAvanRsocClick(Sender: TObject);
begin
  ADMINB_Events.chkBusAvanRsocClick(Self, Sender);
end;

procedure TFADMINB.chkFProdInactivosClick(Sender: TObject);
begin
  ADMINB_Events.chkFProdInactivosClick(Self, Sender);
end;

procedure TFADMINB.chkRenovaExit(Sender: TObject);
begin
  ADMINB_Events.chkRenovaExit(Self, Sender);
end;

// Gestionnaires d'événements pour les fonctionnalités d'export
procedure TFADMINB.btnExportExcelClick(Sender: TObject);
begin
  ADMINB_Events.btnExportExcelClick(Self, Sender);
end;

// Gestionnaires d'événements pour les grilles et tableaux
procedure TFADMINB.dbfactprodhistKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events.dbfactprodhistKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.cbTipoUnidadFactProdKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events.cbTipoUnidadFactProdKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.edBusProdAcuerdoEspecialKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events.edBusProdAcuerdoEspecialKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.edBusProdAcuerdoEspecialExit(Sender: TObject);
begin
  ADMINB_Events.edBusProdAcuerdoEspecialExit(Self, Sender);
end;

procedure TFADMINB.dagCalendar1SetValue(Sender: TObject; ACol: TColumn; var AValue: Variant; AFont: TFont);
begin
  ADMINB_Events.dagCalendar1SetValue(Self, Sender, ACol, AValue, AFont);
end;

procedure TFADMINB.dgFactProdNotesDrawColumnCell(Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  ADMINB_Events.dgFactProdNotesDrawColumnCell(Self, Sender, Rect, DataCol, Column, State);
end;

procedure TFADMINB.dgFactProdNotesKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Events.dgFactProdNotesKeyDown(Self, Sender, Key, Shift);
end;

procedure TFADMINB.dgFactProdNotesKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events.dgFactProdNotesKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dgFactProdNotesTitleClick(Column: TColumn);
begin
  ADMINB_Events.dgFactProdNotesTitleClick(Self, Column);
end;

procedure TFADMINB.db_FactProdTitleClick(Column: TColumn);
begin
  ADMINB_Events.db_FactProdTitleClick(Self, Column);
end;

procedure TFADMINB.btnFactProdNuevaNotaClick(Sender: TObject);
begin
  ADMINB_Events.btnFactProdNuevaNotaClick(Self, Sender);
end;

// Gestionnaires d'événements pour les recherches et filtres
procedure TFADMINB.edbusRazonSocialBusKeyUp(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Events2.edbusRazonSocialBusKeyUp(Self, Sender, Key, Shift);
end;

procedure TFADMINB.cbBusAsociacionFactProdChange(Sender: TObject);
begin
  ADMINB_Events2.cbBusAsociacionFactProdChange(Self, Sender);
end;

procedure TFADMINB.dbProdCantGratuitaKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.dbProdCantGratuitaKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dbProdMaximoKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.dbProdMaximoKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dbProdMinimoKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.dbProdMinimoKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dbProdPrecioPrimeraUnidadKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.dbProdPrecioPrimeraUnidadKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dbProdPrecioUnidadKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.dbProdPrecioUnidadKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dbProdCantGratuitaChange(Sender: TObject);
begin
  ADMINB_Events2.dbProdCantGratuitaChange(Self, Sender);
end;

procedure TFADMINB.cbTipoUnidadFactProdChange(Sender: TObject);
begin
  ADMINB_Events2.cbTipoUnidadFactProdChange(Self, Sender);
end;

procedure TFADMINB.dbProdMaximoChange(Sender: TObject);
begin
  ADMINB_Events2.dbProdMaximoChange(Self, Sender);
end;

procedure TFADMINB.dbProdMinimoChange(Sender: TObject);
begin
  ADMINB_Events2.dbProdMinimoChange(Self, Sender);
end;

procedure TFADMINB.dbProdPrecioPrimeraUnidadChange(Sender: TObject);
begin
  ADMINB_Events2.dbProdPrecioPrimeraUnidadChange(Self, Sender);
end;

procedure TFADMINB.dbProdPrecioUnidadChange(Sender: TObject);
begin
  ADMINB_Events2.dbProdPrecioUnidadChange(Self, Sender);
end;

procedure TFADMINB.dbChkNoFactProdClick(Sender: TObject);
begin
  ADMINB_Events2.dbChkNoFactProdClick(Self, Sender);
end;

procedure TFADMINB.cbBusCadenaFactProdChange(Sender: TObject);
begin
  ADMINB_Events2.cbBusCadenaFactProdChange(Self, Sender);
end;

procedure TFADMINB.edbusRazonSocialBusExit(Sender: TObject);
begin
  ADMINB_Events2.edbusRazonSocialBusExit(Self, Sender);
end;

procedure TFADMINB.edbusRazonSocialBusKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.edbusRazonSocialBusKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.btnFactProdPrioridadClick(Sender: TObject);
begin
  ADMINB_Events2.btnFactProdPrioridadClick(Self, Sender);
end;

// Gestionnaires d'événements pour les champs de remise
procedure TFADMINB.dbDto1PtoTktsChange(Sender: TObject);
begin
  ADMINB_Events2.dbDto1PtoTktsChange(Self, Sender);
end;

procedure TFADMINB.dbDtoPtos1TktChange(Sender: TObject);
begin
  ADMINB_Events2.dbDtoPtos1TktChange(Self, Sender);
end;

procedure TFADMINB.dbDto1PtoBkgsChange(Sender: TObject);
begin
  ADMINB_Events2.dbDto1PtoBkgsChange(Self, Sender);
end;

procedure TFADMINB.dbDtoPtos1BkgChange(Sender: TObject);
begin
  ADMINB_Events2.dbDtoPtos1BkgChange(Self, Sender);
end;

procedure TFADMINB.dbDto1PtoTktsKeyUp(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Events2.dbDto1PtoTktsKeyUp(Self, Sender, Key, Shift);
end;

procedure TFADMINB.dbDtoPtos1TktKeyUp(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Events2.dbDtoPtos1TktKeyUp(Self, Sender, Key, Shift);
end;

procedure TFADMINB.dbDto1PtoBkgsKeyUp(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Events2.dbDto1PtoBkgsKeyUp(Self, Sender, Key, Shift);
end;

procedure TFADMINB.dbDtoPtos1BkgKeyUp(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Events2.dbDtoPtos1BkgKeyUp(Self, Sender, Key, Shift);
end;

// Gestionnaires d'événements pour les grilles de données
procedure TFADMINB.dbCadenasKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.dbCadenasKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dbAsocKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.dbAsocKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dbFactProdRazonSocialKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.dbFactProdRazonSocialKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.db_FactProdDrawColumnCell(Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  ADMINB_Events2.db_FactProdDrawColumnCell(Self, Sender, Rect, DataCol, Column, State);
end;

procedure TFADMINB.db_FactProdKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.db_FactProdKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.cbTipoUnidadFactProdSelect(Sender: TObject);
begin
  ADMINB_Events2.cbTipoUnidadFactProdSelect(Self, Sender);
end;

procedure TFADMINB.cbBusCadenaFactProdKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.cbBusCadenaFactProdKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.dbAsocTitleClick(Column: TColumn);
begin
  ADMINB_Events2.dbAsocTitleClick(Self, Column);
end;

procedure TFADMINB.dbCadenasTitleClick(Column: TColumn);
begin
  ADMINB_Events2.dbCadenasTitleClick(Self, Column);
end;

// Gestionnaires d'événements pour les sélections et combos
procedure TFADMINB.cbSistemasAsocSelect(Sender: TObject);
begin
  ADMINB_Events2.cbSistemasAsocSelect(Self, Sender);
end;

procedure TFADMINB.cbFacturacionAsocSelect(Sender: TObject);
begin
  ADMINB_Events2.cbFacturacionAsocSelect(Self, Sender);
end;

procedure TFADMINB.cb_admin_cadenaKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.cb_admin_cadenaKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.cb_admin_cadenaDropDown(Sender: TObject);
begin
  ADMINB_Events2.cb_admin_cadenaDropDown(Self, Sender);
end;

procedure TFADMINB.cbCadenaAcManagerChange(Sender: TObject);
begin
  ADMINB_Events2.cbCadenaAcManagerChange(Self, Sender);
end;

procedure TFADMINB.cbBusAsociacionesKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.cbBusAsociacionesKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.cbBusCadenaKeyPress(Sender: TObject; var Key: Char);
begin
  ADMINB_Events2.cbBusCadenaKeyPress(Self, Sender, Key);
end;

procedure TFADMINB.btnBuscarAsocClick(Sender: TObject);
begin
  ADMINB_Events2.btnBuscarAsocClick(Self, Sender);
end;

procedure TFADMINB.btnBuscarCadenaClick(Sender: TObject);
begin
  ADMINB_Events2.btnBuscarCadenaClick(Self, Sender);
end;

procedure TFADMINB.btnSeleccionarRazonClick(Sender: TObject);
begin
  ADMINB_Events2.btnSeleccionarRazonClick(Self, Sender);
end;

procedure TFADMINB.cbSistemasSelect(Sender: TObject);
begin
  ADMINB_Events2.cbSistemasSelect(Self, Sender);
end;



procedure TFADMINB.dbCbDocTypeExit(Sender: TObject);
begin
  ADMINB_Documentos.dbCbDocTypeExit(Self, Sender)
end;

procedure TFADMINB.btnBusFileRsocDWClick(Sender: TObject);
begin
  ADMINB_Documentos.dbCbDocTypeExit(Self, Sender)
end;

procedure TFADMINB.dbCbRSocCont1AExit(Sender: TObject);
begin
  ADMINB_Documentos.dbCbRSocCont1AExit(Self, Sender)
end;

procedure TFADMINB.dbRgRSocContAcuerdoExit(Sender: TObject);
begin
  ADMINB_Documentos.dbRgRSocContAcuerdoExit(Self, Sender)
end;

procedure TFADMINB.DbCbTipoDocDWDropDown(Sender: TObject);
begin
  ADMINB_Documentos.DbCbTipoDocDWDropDown(Self, Sender)
end;

procedure TFADMINB.DbCbDocDWChange(Sender: TObject);
begin
  ADMINB_Documentos.DbCbDocDWChange(Self, Sender)
end;


procedure TFADMINB.btnEditaRSocExtraClick(Sender: TObject);
begin
  screen.Cursor := crDefault;
  if UDADMINB.mdadminb.RxCuWebPermit.RecordCount > 0 then
  begin
    UDADMINB.mdadminb.RxCuWebPermit.Edit;
    SetAccion('U');
    ActivaBtnRSoc(false);
  end;
end;

procedure TFADMINB.btnSalvaRSocExtraClick(Sender: TObject);
begin
  UDADMINB.mdadminb.RxCuWebPermit.Post;
  UDADMINB.mdadminb.CargarPermisosWeb(0, FADMINB.cu_admin_id, 0, 0);
  SetAccion('B');
  ActivaBtnRSoc(false);
end;

procedure TFADMINB.btnCancelRSocExtraClick(Sender: TObject);
begin
  UDADMINB.mdadminb.RxCuWebPermit.Cancel;
  SetAccion('B');
  ActivaBtnRSoc(false);
end;


procedure TFADMINB.chkRenovaClick(Sender: TObject);
begin
  ADMINB_Documentos.chkRenovaClick(Self, Sender)
end;

procedure TFADMINB.cbRenovaExit(Sender: TObject);
begin
  ADMINB_Documentos.cbRenovaExit(Self, Sender)
end;

// Implémentation des fonctions globales
function calladmin(dir: string; login_id: integer; form: Tform): tform;
var
  j: integer;
begin
  result := nil;
  if not scrtychk('FADMINB') then
    exit;

  ADMINB.FADMINB := TFADMINB.Create(form);
  application.handle := form.Handle;
  ADMINB.FADMINB.Refresh;

  UDADMINB.MDADMINB := TMDADMINB.Create(ADMINB.FADMINB);
  SetADOSavcmsConnection(UDADMINB.MDADMINB);
  ADMINB.FADMINB.dir := dir;
  ADMINB.FADMINB.login_id := login_id;
  ADMINB.FADMINB.cu_admin_id := 0;
  ADMINB.FADMINB.a_cu_admin_id := 0;
  UDADMINB.MDADMINB.CargarTodosMemoryData;
  archadmin(ADMINB.FADMINB, pchar(dir), UDADMINB.MDADMINB.spa1, UDADMINB.MDADMINB);

  import.scrtymotor(ADMINB.FADMINB);

  j := 0;
  if FADMINB.tbDocContratos.TabVisible then
  begin
    FADMINB.tbDocContratos.PageIndex := j;
    j := j + 1;
  end;

  if FADMINB.tbDocWeivers.TabVisible then
  begin
    FADMINB.tbDocWeivers.PageIndex := j;
    j := j + 1;
  end;

  if FADMINB.tbDocNAbono.TabVisible then
  begin
    FADMINB.tbDocNAbono.PageIndex := j;
    j := j + 1;
  end;

  if FADMINB.tbConHistorico.TabVisible then
  begin
    FADMINB.tbConHistorico.PageIndex := j;
    j := j + 1;
  end;

  result := ADMINB.FADMINB;
end;

procedure CallAdminId(CU_ADMIN_NIF: String);
begin
  If trim(CU_ADMIN_NIF) = '' then
    exit;
  FADMINB.LimpiarControles(FADMINB.pnlBuscaRSoc);
  Limpiar(FADMINB.pnlBusAvanRSoc);

  FADMINB.e_nif.Text := CU_ADMIN_NIF;
  FADMINB.Button_buscar.Click;
end;

procedure archadmin(tf1: TFADMINB; dir: pchar; sp: tADOstoredproc; tf2: TMDADMINB);
var
  visible: integer;
begin
  setparamsADO('spr_cu_chains', sp);
  archcre(tf1.CB_Cadena.items, pchar(dir + '\tmp' + '\kchains.key'), 'CU_CHAIN_NAME', 'CU_CHAIN_ID', sp);

  setparamsAdo('SPR_CU_CHAINS', sp);
  CBoxDropDownAllSpField(tf1.cb_admin_cadena, sp, 0, 2);

  setparamsADO('spr_cu_city_codes', sp);
  archcre(tf1.cb_admincity.items, pchar(dir + '\tmp' + '\kcity.key'), 'CU_CITY_NAME', 'CU_CITY_ID', sp);
  archcre(nil, pchar(dir + '\tmp' + '\kcityregion.key'), 'CU_CITY_NAME', 'CU_REGIONS_ID', sp);
  setparamsADO('SPR_CU_REGIONS', sp);
  archcre(nil, pchar(dir + '\tmp' + '\kregion.key'), 'CU_REGIONS_ID', 'CU_COUNTRY_ID', sp);

  cargarstrname(pchar(dir + '\tmp\kcity.key'), tf1.cb_adcity.Items, 0);
  cargarstrname(pchar(dir + '\tmp\kcity.key'), tf1.cb_socialcity.Items, 0);

  setparamsADO('SPR_NM_1A_USERS', sp);
  CreateKeyFilterFile(pchar(Dir + '\tmp\kaccount.key'), 'NM_USER_NAME', 'NM_USER_1A_ID', 'NM_USER_ACCOUNT', sp);
  CBoxDropDownAllFileFiltered(tf1.cbAccount, pchar(Dir + '\tmp\kaccount.key'), 'True');
  CBoxDropDownAllFileFiltered(tf1.cbAccountBusq, pchar(Dir + '\tmp\kaccount.key'), 'True');
  CBoxDropDownAllFileFiltered(tf1.cbCadenaAcManager, pchar(Dir + '\tmp\kaccount.key'), 'True');
  CBoxDropDownAllFileFiltered(tf1.cbBusCadenaAccManager, pchar(Dir + '\tmp\kaccount.key'), 'True');
  CBoxDropDownAllFileFiltered(tf1.cbBusAsocAccountManager, pchar(Dir + '\tmp\kaccount.key'), 'True');

  CreateKeyFilterFile(pchar(Dir + '\tmp\kRespProv.key'), 'NM_USER_NAME', 'NM_USER_1A_ID', 'NM_USER_RESP_PROVEEDOR', sp);
  CBoxDropDownAllFileFiltered(tf1.cbResProvBus, pchar(Dir + '\tmp\kRespProv.key'), 'True');
  CBoxDropDownAllFileFiltered(tf1.cbResProvEd, pchar(Dir + '\tmp\kRespProv.key'), 'True');

  setparamsADO('spr_cu_association', sp);
  archcre(tf1.cbAsociacion.items, pchar(dir + '\tmp' + '\kasoc.key'), 'CU_ASSOCIATION_NAME', 'CU_ASSOCIATION_ID', sp);

  setparamsAdo('SPR_CU_COUNTRIES', sp);
  CBoxDropDownAllSpField(tf1.cbBusPais, sp, 0, 1);

  setparamsAdo('SPR_CU_ADMIN_DOCUMENTS', sp);
  sp.Parameters.Refresh;
  sp.Parameters.ParamValues['@a_all'] := 2;
  CBoxDropDownAllSpField(tf1.cbRenova, sp, 1, 0); // 1 es el id y el cero el campo de descripcion

  setparamsAdo('SPR_PAYMENTS', sp);
  sp.Parameters.Refresh;
  CBoxDropDownAllSpField(tf1.cbformapago, sp, 0, 1); // 1 es el id y el cero el campo de descripcion

  setparamsAdo('SPR_CU_ADMIN_DOCUMENTS', sp);
  sp.Parameters.Refresh;
  sp.Parameters.ParamValues['@a_all'] := 5;
  CBoxDropDownAllSpField(tf1.cbTipoDoc, sp, 0, 1);
  CBoxDropDownAllSpField(tf1.dbCbDocType, sp, 0, 1);
  CBoxDropDownAllSpField(tf1.DbCbDocDW, sp, 0, 1);

  tf2.CargarAdminType;
  cargarcombo(tf2.RXAdminType, tf1.cbTipoBus.Items, tf2.RXAdminType.Fields.FieldByName('CU_ADMIN_TYPE_NAME'), '', '', tf2.RXAdminType.Fields.FieldByName('CU_ADMIN_TYPE_ID'));
  cargarcombo(tf2.RXAdminType, tf1.cbTipoEd.Items, tf2.RXAdminType.Fields.FieldByName('CU_ADMIN_TYPE_NAME'), '', '', tf2.RXAdminType.Fields.FieldByName('CU_ADMIN_TYPE_ID'));

  tf1.CargaTipoDocumento(-99);
  tf1.CargaTipoDW('');
  tf1.CargaTConDW('');
  tf1.CargaAccType;
  tf1.CargaAccActivity;
  tf1.CargaDistChan;
  tf1.CargaMktRank;

  visible := 0;
  tf2.CargaComboVisible(tf2.RxAccountType,
    tf1.cbBus_TipoCuenta.Items,
    tf2.RxAccountTypeCRM_ACCOUNT_TYPE_NAME,
    tf2.RxAccountTypeCRM_ACCOUNT_TYPE_ID,
    tf2.RxAccountTypeCRM_ACCOUNT_TYPE_VISIBLE,
    visible);

  tf2.CargaComboVisible(tf2.RxAccountActivity,
    tf1.cbBus_Actividad.Items,
    tf2.RxAccountActivityCRM_ACCOUNT_ACTIVITY_NAME,
    tf2.RxAccountActivityCRM_ACCOUNT_ACTIVITY_ID,
    tf2.RxAccountActivityCRM_ACCOUNT_ACTIVITY_VISIBLE,
    visible);

  tf2.CargaComboVisible(tf2.RxDistributionChannel,
    tf1.cbBus_CanalDistribucion.Items,
    tf2.RxDistributionChannelCRM_DISTRIBUTION_CHANNEL_NAME,
    tf2.RxDistributionChannelCRM_DISTRIBUTION_CHANNEL_ID,
    tf2.RxDistributionChannelCRM_DISTRIBUTION_CHANNEL_VISIBLE,
    visible);

  tf2.CargaComboVisible(tf2.RxRankGades,
    tf1.cbBus_RankGades.Items,
    tf2.RxRankGadesCRM_RANK_GADES_NAME,
    tf2.RxRankGadesCRM_RANK_GADES_ID,
    tf2.RxRankGadesCRM_RANK_GADES_VISIBLE,
    visible);

  // Capturamos el nombre de usuario logeado
  tf1.UserName := tf2.NombreUsuario(tf1.login_id);

  tf2.CargarCP_SYSUSE;
  // Establecemos los colores de la pestaña de facturacion
  colorPublico := clBlack;
  colorAgencia := RGB(255, 79, 79); // $004F4FFF;//clRed;
  colorRazonSocial := RGB(102, 179, 255); // $00FFB366;// $00FF5353;//clNavy;
  colorCadena := RGB(253, 164, 74); //$004AA4FD;
  colorAsociacion := RGB(92, 206, 64); //$0040CE5C;//clGreen;
  colorConsolida := RGB(230, 230, 230); //$00E6E6E6;
  ColorPublico := RGB(255, 255, 255); // clWhite

  tf1.ColorPanelLeyendas(tf1.pnLeyenda);
  tf1.ColorPanelLeyendas(tf1.pnLeyendaAdmin);
  tf1.ColorPanelLeyendas(tf1.pnLeyendaAsoc);
  tf1.ColorPanelLeyendas(tf1.pnLeyendaCadena);

  tf2.rxDocument.Open;
  tf2.rxDocuware.Open;
  tf2.rxDocuwareD.Open;
  tf2.RxFacturas.Open;
  tf2.rxDocuHist.Open;
  tf2.rxOficinas.Open;
  tf2.rxCrmSegmen.Open;

  tf1.IniAcciones;
  tf1.ActivaBtnRSoc(false);
end;

function validadmin(i: byte; f: TFADMINB; m: TMDADMINB): boolean;
var
  i1, i2, w: word;
begin
  w := mrOK;
  i1 := 0;
  i2 := 0;
  case i of
    1: begin
        i1 := 1;
        i2 := 10;
      end; // validacion de datos administrativos antes de salir
    2: begin
        i1 := 11;
        i2 := 20;
      end; // validaccion de cierre de ficha
  end;
  while (i1 <= i2) and (w <> mrCancel) and (w <> mrYes) do
  begin
    if condiadmin(i1, f, m) then
      w := validmsgadmin(i1, f, m);
    inc(i1);
  end;
  if (w = mrCancel) or (w = mrYes) then
    result := false
  else
    result := true;
end;

function condiadmin(i: word; f: TFADMINB; m: TMDADMINB): boolean;
var
  k: string;
  prov: boolean;
  AccionI: boolean;
  country, region: STRING;
begin
  result := true;
  prov := (CBoxGetSelCodigo(f.cbTipoEd) = '2');
  region := leerkey(pchar(FADMINB.dir + '\tmp\' + 'kcityregion.key'),
    pchar(FADMINB.cb_socialcity.items[FADMINB.cb_socialcity.itemindex]));
  COUNTRY := leerkey(pchar(FADMINB.dir + '\tmp\' + 'kregion.key'), pchar(region));

  AccionI := (f.TipoAccion[f.pgcRSoc.ActivePage.TabIndex].Axion = 'I');
  case i of
    1: result := (trim(f.Edit_adname.Text) = '');
    2: result := AccionI and (f.me_nif.text = '         ');
    3: result := AccionI and (COUNTRY = 'ES') and (Not Functions.ValidarNIF(trim(f.ME_nif.text), COUNTRY));
    4: result := AccionI and (f.me_account.text <> '    -    -  -           ') and (not IsOkDCCuenta(trim(f.ME_account.text)))
      and (leerkey(pchar(FADMINB.dir + '\tmp\' + 'kcityregion.key'),
      pchar(FADMINB.cb_socialcity.items[FADMINB.cb_socialcity.itemindex])) <> 'POR')
      and (f.CB_adcity.items[f.CB_adcity.itemindex] <> 'ANDORRA');
    5: begin
        k := leerkey(pchar(f.dir + '\tmp\' + 'kcity.key'), pchar(f.CB_adcity.items[f.CB_adcity.itemindex]));
        f.Me_adzip.Text := trim(f.Me_adzip.Text);
        result := AccionI and ValidaCode(k, f.Me_adzip.Text, prov);
      end;
    6: begin
        result := (f.pgcRSoc.ActivePage = f.tbsRSocAdic)
          and ((trim(f.DbCbAccType.Text) = '') or (trim(f.DbCbAccAct.Text) = '')
          or (trim(f.DbCbDistChan.Text) = '') or (trim(f.DbCbMktRank.Text) = ''));
      end;
    7: result := AccionI and (not prov) and (f.me_account.text = '    -    -  -           ');
    8: result := ((not prov) and (f.cbAccount.Text = ''));
    9: result := f.cbResProvEd.Visible and (f.cbResProvEd.Text = '');
    // si no tiene cadena no se puede elegir el tipo de facturacion consolidacion mensual.
    10: result := (f.cb_admin_cadena.ItemIndex = -1) and (functions.CBoxGetSelCodigo(f.cbFacturacionRS) = '3');
    11: result := f.HayEditRSoc <> -99;
    12: result := f.modifi;
  end;
end;

function validmsgadmin(i: word; f: TFADMINB; m: TMDADMINB): word;
var
  s: string;
begin
  result := mrOK;
  case i of
    1: s := 'Debe introducir el NOMBRE SOCIAL';
    2: s := 'Debe introducir el NIF | CIF';
    3: s := 'NIF | CIF no válido';
    4: s := 'CUENTA DE BANCO no válida';
    5: s := 'CÓDIGO POSTAL no válido.';
    6: s := 'Debe introducir los CAMPOS DE CRM';
    7: s := 'Debe introducir el Nº DE CUENTA';
    8: s := 'Debe introducir el ACCOUNT MANAGER';
    9: s := 'Debe introducir el RESPONSABLE PROVEEDOR';
    10: s := 'No se puede elegir consolidacion mensual si no tiene cadena la Razon Social';
    11: s := 'ANTES DE CAMBIAR SALVE O CANCELE OPERACION';
    12: S := 'SI SALE SIN GUARDAR, LOS CAMBIOS REALIZADOS SE PERDERAN.' + #13 + '     PARA ABORTAR Y GUARDAR ANTES DE SALIR PULSE YES';
  end;
  case i of
    1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11: result := MessageDlg(s, mtError, [mbCancel], 0);
    12: result := MessageDlg(s, mtConfirmation, [mbYes, mbNo], 0);
  end;
end;

function ValidaCode(provincia: string; cp: string; prove: boolean): boolean;
var
  i: integer;
  c: string;
  long: integer;
begin
  result := true;
  if prove then
  begin
    if ((trim(cp) = '') or (trim(provincia) = '')) then
    begin
      result := false;
      exit;
    end;
  end
  else
  begin
    if ((trim(cp) = '') or (trim(provincia) = '')) then
    begin
      Result := True;
      exit;
    end;
  end;
  result := false;
  long := length(cp);
  setparamsADO('SPR_CU_CUST_VAL_COUNTRY', UDADMINB.MDADMINB.spa1);
  try
    with UDADMINB.MDADMINB.spa1 do
    begin
      Parameters.Refresh;
      Parameters.ParamValues['@a_CU_CITY_ID'] := Provincia;
      ExecProc;
      if (Parameters.ParamValues['@A_COUNTRY_ID'] <> null) and (TRIM(Parameters.ParamValues['@A_COUNTRY_ID']) = 'ES') then
      begin
        If long <> 5 then
        begin
          result := true;
          exit;
        end;
        i := 1;
        while i <= long do
        begin
          c := copy(cp, i, 1);
          if not ((c >= '0') and (c <= '9')) then
          begin
            result := true;
            exit;
          end;
          inc(i);
        end;
        If trim(cp) = '00000' then
        begin
          result := true;
        end;
      end
      else
      begin
        i := 1;
        while i <= long do
        begin
          c := copy(cp, i, 1);
          if not ((c = '-') OR (c >= '0') and (c <= '9')) then
          begin
            result := true;
            exit;
          end;
          inc(i);
        end;
      end;
    end;
  except
    UDADMINB.MDADMINB.spa1.Cancel;
    result := true;
  end;
end;

end.