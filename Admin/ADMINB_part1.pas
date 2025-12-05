(*
   Proyect:           	SGI-SAVIA / SAVCMS

   Module:
   Version:           	V2.00a
   Creation date:       10/09/1999
   Last Modification:   04/10/1999

   Created by:          DATA OCEAN S.L.
			RG & SM
   Compiler Version:    Delphi 4 / Delphi 5

   External Files:    	Local INI.File

   Data Base backend:	MS SQL Server 7.0 - SAVCMS

   VCL Dependencies:    BDE / Third party components 

   Description:

   Inprovements
:

   LOG History
   -----------
   15/11/1999   RG 	  Module Creation
   13/1/99      RG    Se añade seguridad 'scrtychk'
*)

unit ADMINB;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs, ArchivarDocuware,
  Grids, DBGrids, StdCtrls, Menus, ExtCtrls, DBCtrls, Buttons, db, dbtables,
  ComCtrls, Mask, udadminb, ADOdb, Variants, Functions, ToolEdit, RXDBCtrl,
  DbAGrids, UADCHAIN, dagTmplt, UASOC, RxMemDS, ToolWin, Clipbrd, uCambiarPrioridad,
  uExcelFact, uCMSPanelWebPermit, RxDBComb, ImgList, InvokeRegistry, Rio, SOAPHTTPClient,
  ShellAPI, RxQuery, XSBuiltIns, StrUtils, SHDocVw, MSHTML, uwsGeneralExtranet,
  DragDrop, DropTarget, DragDropInternet, DragDropFile, ComObj, CopyPaste, MapiDefs,
  // Ajoutez ici les nouveaux modules
  ADMINB_Core, ADMINB_RazonSocial, ADMINB_Entidades, ADMINB_Documentos, ADMINB_Facturacion;

implementation

{$R *.DFM}

uses IMPORT, srvDocuware;

// Implémentation des méthodes de TFADMINB qui délèguent aux modules appropriés

procedure TFADMINB.FormCreate(Sender: TObject);
begin
  ADMINB_Core.FormCreate(Self, Sender);
end;

procedure TFADMINB.FormShow(Sender: TObject);
begin
  ADMINB_Core.FormShow(Self, Sender);
end;

procedure TFADMINB.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  ADMINB_Core.FormClose(Self, Sender, Action);
end;

procedure TFADMINB.FormResize(Sender: TObject);
begin
  ADMINB_Core.FormResize(Self, Sender);
end;

procedure TFADMINB.IniAcciones;
begin
  ADMINB_Core.IniAcciones(Self);
end;

function TFADMINB.HayBloqueRSoc: Integer;
begin
  Result := ADMINB_Core.HayBloqueRSoc(Self);
end;

function TFADMINB.HayEditRSoc: Integer;
begin
  Result := ADMINB_Core.HayEditRSoc(Self);
end;

procedure TFADMINB.SetAccion(vAcc: string);
begin
  ADMINB_Core.SetAccion(Self, vAcc);
end;

procedure TFADMINB.ActivaBtnRSoc(blk: boolean);
begin
  ADMINB_Core.ActivaBtnRSoc(Self, blk);
end;

procedure TFADMINB.HabilitaComunRSoc;
begin
  ADMINB_Core.HabilitaComunRSoc(Self);
end;

procedure TFADMINB.ActivaRSocDoc;
begin
  ADMINB_Core.ActivaRSocDoc(Self);
end;

procedure TFADMINB.VerCampos1Click(Sender: TObject);
begin
  ADMINB_Core.VerCampos1Click(Self, Sender);
end;

procedure TFADMINB.VerCamposClick(Sender: TObject);
begin
  ADMINB_Core.VerCampos(Self, Sender);
end;

procedure TFADMINB.pgRSocContratoDrawTab(Control: TCustomTabControl; TabIndex: Integer; const Rect: TRect; Active: Boolean);
begin
  TabSheet := pgRSocContrato.Pages[TabIndex];
  ADMINB_Core.TabNegrita(Control, TabSheet, Rect, Active);
end;

procedure TFADMINB.ColorPanelLeyendas(aPanel: TPanel);
begin
  ADMINB_Core.ColorPanelLeyendas(Self, aPanel);
end;

procedure TFADMINB.LimpiarControles(objPanel: TPanel);
begin
  ADMINB_Core.LimpiarControles(Self, objPanel);
end;

procedure TFADMINB.ChangeComboAdminTipo(comboBox: TCombobox; IsNew: boolean);
begin
  ADMINB_Core.ChangeComboAdminTipo(Self, comboBox, IsNew);
end;

procedure TFADMINB.CambiarColorDbEdit(Sender: TObject; campo: string; Isinteger: boolean);
begin
  ADMINB_Core.CambiarColorDbEdit(Self, Sender, campo, Isinteger);
end;

// Implémentation des fonctions de RazonSocial
procedure TFADMINB.actadmindata;
begin
  ADMINB_RazonSocial.actadmindata(Self);
end;

function TFADMINB.adguardar(a: pchar): variant;
begin
  Result := ADMINB_RazonSocial.adguardar(Self, a);
end;

procedure TFADMINB.adchguardar(a: pchar);
begin
  ADMINB_RazonSocial.adchguardar(Self, a);
end;

procedure TFADMINB.busqueda;
begin
  ADMINB_RazonSocial.busqueda(Self);
end;

procedure TFADMINB.busqpornumofic;
begin
  ADMINB_RazonSocial.busqpornumofic(Self);
end;

procedure TFADMINB.busqoficinas;
begin
  ADMINB_RazonSocial.busqoficinas(Self);
end;

procedure TFADMINB.Button_buscarClick(Sender: TObject);
begin
  ADMINB_RazonSocial.Button_buscarClick(Self, Sender);
end;

procedure TFADMINB.Button_LimpiarClick(Sender: TObject);
begin
  ADMINB_RazonSocial.Button_LimpiarClick(Self, Sender);
end;

procedure TFADMINB.btnNuevoRSocDatosClick(Sender: TObject);
begin
  ADMINB_RazonSocial.btnNuevoRSocDatosClick(Self, Sender);
end;

procedure TFADMINB.btnEditaRSocDatosClick(Sender: TObject);
begin
  ADMINB_RazonSocial.btnEditaRSocDatosClick(Self, Sender);
end;

procedure TFADMINB.btnSalvaRSocDatosClick(Sender: TObject);
begin
  ADMINB_RazonSocial.btnSalvaRSocDatosClick(Self, Sender);
end;

procedure TFADMINB.btnCancelRSocDatosClick(Sender: TObject);
begin
  ADMINB_RazonSocial.btnCancelRSocDatosClick(Self, Sender);
end;

procedure TFADMINB.CargaDefCRM;
begin
  ADMINB_RazonSocial.CargaDefCRM(Self);
end;

procedure TFADMINB.VerDatosTipo;
begin
  ADMINB_RazonSocial.VerDatosTipo(Self);
end;

// Implémentation des fonctions de Entidades
function TFADMINB.ValidarCadena: boolean;
begin
  Result := ADMINB_Entidades.ValidarCadena(Self);
end;

procedure TFADMINB.HabilitarCadenas;
begin
  ADMINB_Entidades.HabilitarCadenas(Self);
end;

procedure TFADMINB.DeshabilitarCadenas;
begin
  ADMINB_Entidades.DeshabilitarCadenas(Self);
end;

function TFADMINB.ValidaCodSapCadena(cu_chain_id: integer; codigo: string): string;
begin
  Result := ADMINB_Entidades.ValidaCodSapCadena(Self, cu_chain_id, codigo);
end;

function TFADMINB.ValidaCodCadena(cu_chain_id: integer; codigo: string): string;
begin
  Result := ADMINB_Entidades.ValidaCodCadena(Self, cu_chain_id, codigo);
end;

procedure TFADMINB.btnNewChainClick(Sender: TObject);
begin
  ADMINB_Entidades.btnNewChainClick(Self, Sender);
end;

procedure TFADMINB.btEditChainClick(Sender: TObject);
begin
  ADMINB_Entidades.btEditChainClick(Self, Sender);
end;

procedure TFADMINB.btnSaveChainClick(Sender: TObject);
begin
  ADMINB_Entidades.btnSaveChainClick(Self, Sender);
end;

procedure TFADMINB.btnCancelChainClick(Sender: TObject);
begin
  ADMINB_Entidades.btnCancelChainClick(Self, Sender);
end;

function TFADMINB.ValidarAsoc: boolean;
begin
  Result := ADMINB_Entidades.ValidarAsoc(Self);
end;

procedure TFADMINB.HabilitarAsoc;
begin
  ADMINB_Entidades.HabilitarAsoc(Self);
end;

procedure TFADMINB.DeshabilitarAsoc;
begin
  ADMINB_Entidades.DeshabilitarAsoc(Self);
end;

function TFADMINB.ValidaCodSapAsoc(cu_assocition_id: integer; codigo: string): string;
begin
  Result := ADMINB_Entidades.ValidaCodSapAsoc(Self, cu_assocition_id, codigo);
end;

function TFADMINB.ValidaCodAsoc(cu_assocition_id: integer; codigo: string): string;
begin
  Result := ADMINB_Entidades.ValidaCodAsoc(Self, cu_assocition_id, codigo);
end;

procedure TFADMINB.btnNewAsocClick(Sender: TObject);
begin
  ADMINB_Entidades.btnNewAsocClick(Self, Sender);
end;

procedure TFADMINB.btnEditAsocClick(Sender: TObject);
begin
  ADMINB_Entidades.btnEditAsocClick(Self, Sender);
end;

procedure TFADMINB.btnSaveAsocClick(Sender: TObject);
begin
  ADMINB_Entidades.btnSaveAsocClick(Self, Sender);
end;

procedure TFADMINB.btnCancelAsocClick(Sender: TObject);
begin
  ADMINB_Entidades.btnCancelAsocClick(Self, Sender);
end;

procedure TFADMINB.CargaMemoAdminAsoc;
begin
  ADMINB_Entidades.CargaMemoAdminAsoc(Self);
end;

// Implémentation des fonctions de Documentos
function TFADMINB.ArchivarDW(var ModFic: boolean): integer;
begin
  Result := ADMINB_Documentos.ArchivarDW(Self, ModFic);
end;

procedure TFADMINB.ValidaDocuware;
begin
  ADMINB_Documentos.ValidaDocuware(Self);
end;

procedure TFADMINB.ValidaContrato;
begin
  ADMINB_Documentos.ValidaContrato(Self);
end;

function TFADMINB.ValidaContDup(tipo: string; var mensaje: string): boolean;
begin
  Result := ADMINB_Documentos.ValidaContDup(Self, tipo, mensaje);
end;

procedure TFADMINB.CargaContra1A;
begin
  ADMINB_Documentos.CargaContra1A(Self);
end;

procedure TFADMINB.CargaTipoDocumento(tipo: integer);
begin
  ADMINB_Documentos.CargaTipoDocumento(Self, tipo);
end;

procedure TFADMINB.CargaTipoDW(docTypeName: String);
begin
  ADMINB_Documentos.CargaTipoDW(Self, docTypeName);
end;

procedure TFADMINB.CargaTConDW(docTypeName: String);
begin
  ADMINB_Documentos.CargaTConDW(Self, docTypeName);
end;

procedure TFADMINB.CargaDocSapInvo;
begin
  ADMINB_Documentos.CargaDocSapInvo(Self);
end;

procedure TFADMINB.MostrarDW(Sender: TObject);
begin
  ADMINB_Documentos.MostrarDW(Self, Sender);
end;

function TFADMINB.AccesDW: boolean;
begin
  Result := ADMINB_Documentos.AccesDW(Self);
end;

procedure TFADMINB.btnNuevoRSocContClick(Sender: TObject);
begin
  ADMINB_Documentos.btnNuevoRSocContClick(Self, Sender);
end;

procedure TFADMINB.btnEditaRSocContClick(Sender: TObject);
begin
  ADMINB_Documentos.btnEditaRSocContClick(Self, Sender);
end;

procedure TFADMINB.btnSalvaRSocContClick(Sender: TObject);
begin
  ADMINB_Documentos.btnSalvaRSocContClick(Self, Sender);
end;

procedure TFADMINB.btnCancelRSocContClick(Sender: TObject);
begin
  ADMINB_Documentos.btnCancelRSocContClick(Self, Sender);
end;

procedure TFADMINB.btnNuevoRsocDWClick(Sender: TObject);
begin
  ADMINB_Documentos.btnNuevoRsocDWClick(Self, Sender);
end;

procedure TFADMINB.btnEditaRsocDWClick(Sender: TObject);
begin
  ADMINB_Documentos.btnEditaRsocDWClick(Self, Sender);
end;

procedure TFADMINB.btnSalvaRsocDWClick(Sender: TObject);
begin
  ADMINB_Documentos.btnSalvaRsocDWClick(Self, Sender);
end;

procedure TFADMINB.btnCancelRsocDWClick(Sender: TObject);
begin
  ADMINB_Documentos.btnCancelRsocDWClick(Self, Sender);
end;

procedure TFADMINB.btnBajaRsocDWClick(Sender: TObject);
begin
  ADMINB_Documentos.btnBajaRsocDWClick(Self, Sender);
end;

procedure TFADMINB.btnDWConRSocContClick(Sender: TObject);
begin
  ADMINB_Documentos.btnDWConRSocContClick(Self, Sender);
end;

procedure TFADMINB.CopyDWKeyUp(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  ADMINB_Documentos.CopyDWKeyUp(Self, Sender, Key, Shift);
end;

procedure TFADMINB.DropEmptyTarget1Drop(Sender: TObject; ShiftState: TShiftState; APoint: TPoint; var Effect: Integer);
begin
  ADMINB_Documentos.DropEmptyTarget1Drop(Self, Sender, ShiftState, APoint, Effect);
end;

// Implémentation des fonctions de Facturacion
procedure TFADMINB.CargarComboSistema(Seleccionar: boolean);
begin
  ADMINB_Facturacion.CargarComboSistema(Self, Seleccionar);
end;

procedure TFADMINB.CargarComboSistemaRazonSocial(Seleccionar: boolean);
begin
  ADMINB_Facturacion.CargarComboSistemaRazonSocial(Self, Seleccionar);
end;

procedure TFADMINB.CargarComboSistemaAsoc(Seleccionar: boolean);
begin
  ADMINB_Facturacion.CargarComboSistemaAsoc(Self, Seleccionar);
end;

procedure TFADMINB.HabilitarFactProd;
begin
  ADMINB_Facturacion.HabilitarFactProd(Self);
end;

procedure TFADMINB.DeshabilitarFactProd;
begin
  ADMINB_Facturacion.DeshabilitarFactProd(Self);
end;

function TFADMINB.beforeGuardarFactProd: integer;
begin
  Result := ADMINB_Facturacion.beforeGuardarFactProd(Self);
end;

procedure TFADMINB.btnEditProdClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnEditProdClick(Self, Sender);
end;

procedure TFADMINB.btnSalvarFactProdClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnSalvarFactProdClick(Self, Sender);
end;

procedure TFADMINB.btnCancelFactProdClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnCancelFactProdClick(Self, Sender);
end;

procedure TFADMINB.btnBuscarFactProdClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnBuscarFactProdClick(Self, Sender);
end;

procedure TFADMINB.btnLimpiarFactProdClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnLimpiarFactProdClick(Self, Sender);
end;

procedure TFADMINB.btnSeleccionarRazonSocialClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnSeleccionarRazonSocialClick(Self, Sender);
end;

function TFADMINB.TieneDescuento: boolean;
begin
  Result := ADMINB_Facturacion.TieneDescuento(Self);
end;

function TFADMINB.SoloUnCampoBusqueda: boolean;
begin
  Result := ADMINB_Facturacion.SoloUnCampoBusqueda(Self);
end;

procedure TFADMINB.ProtegerNotas(Notas: TRichEdit);
begin
  ADMINB_Facturacion.ProtegerNotas(Self, Notas);
end;

procedure TFADMINB.LimpiarNotas(Notas: TRichEdit);
begin
  ADMINB_Facturacion.LimpiarNotas(Self, Notas);
end;

procedure TFADMINB.HabilitarRevistaSavia;
begin
  ADMINB_Facturacion.HabilitarRevistaSavia(Self);
end;

procedure TFADMINB.DeshabilitarRevistaSavia;
begin
  ADMINB_Facturacion.DeshabilitarRevistaSavia(Self);
end;

procedure TFADMINB.btnRecibeRevistaEditClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnRecibeRevistaEditClick(Self, Sender);
end;

procedure TFADMINB.btnRecibeRevistaSaveClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnRecibeRevistaSaveClick(Self, Sender);
end;

procedure TFADMINB.btnRecibeRevistaCancelClick(Sender: TObject);
begin
  ADMINB_Facturacion.btnRecibeRevistaCancelClick(Self, Sender);
end;

procedure TFADMINB.cbFacturacionRSSelect(Sender: TObject);
begin
  ADMINB_Facturacion.cbFacturacionRSSelect(Self, Sender);
end;

procedure TFADMINB.cbSistemaRSSelect(Sender: TObject);
begin
  ADMINB_Facturacion.cbSistemaRSSelect(Self, Sender);
end;