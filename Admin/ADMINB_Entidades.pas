unit ADMINB_Entidades;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Buttons, ExtCtrls, ComCtrls, Mask, DBCtrls, DB, ADMINB, DbAGrids,
  Variants, Functions, ADOdb;

// Function declarations
function ValidarCadena(Form: TFADMINB): boolean;
procedure HabilitarCadenas(Form: TFADMINB);
procedure DeshabilitarCadenas(Form: TFADMINB);
function ValidaCodSapCadena(Form: TFADMINB; cu_chain_id: integer; codigo: string): string;
function ValidaCodCadena(Form: TFADMINB; cu_chain_id: integer; codigo: string): string;
procedure btnNewChainClick(Form: TFADMINB; Sender: TObject);
procedure btEditChainClick(Form: TFADMINB; Sender: TObject);
procedure btnSaveChainClick(Form: TFADMINB; Sender: TObject);
procedure btnCancelChainClick(Form: TFADMINB; Sender: TObject);
function ValidarAsoc(Form: TFADMINB): boolean;
procedure HabilitarAsoc(Form: TFADMINB);
procedure DeshabilitarAsoc(Form: TFADMINB);
function ValidaCodSapAsoc(Form: TFADMINB; cu_assocition_id: integer; codigo: string): string;
function ValidaCodAsoc(Form: TFADMINB; cu_assocition_id: integer; codigo: string): string;
procedure btnNewAsocClick(Form: TFADMINB; Sender: TObject);
procedure btnEditAsocClick(Form: TFADMINB; Sender: TObject);
procedure btnSaveAsocClick(Form: TFADMINB; Sender: TObject);
procedure btnCancelAsocClick(Form: TFADMINB; Sender: TObject);
procedure CargaMemoAdminAsoc(Form: TFADMINB);

implementation
uses ADMINB,
function ValidarCadena(Form: TFADMINB): boolean;
var
  sCadena : string;
begin
   result := false;
  // Validar si Existe un codigo
  sCadena :=   ValidaCodCadena(MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_ID').AsInteger,
                                MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_CODE').AsString);
  if sCadena <> '' then
   begin
    application.MessageBox(pansichar('C�digo de Cadena no valido, ya existe en la cadena '+ sCadena) ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;
  // Comprobar si quedan agencias vivas pertenecientes a la cadena si se va a dar de Baja.
  if not MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_OBS_DATE').IsNull then
  if MDADMINB.AgenciasVivas(MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_ID').AsInteger,0) then
  begin
    application.MessageBox('No se puede dar de baja, la cadena a�n tiene agencias dadas de alta.','Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;
  // Comprobar si el codigo de Sap esta asignado a otra cadena
  sCadena := ValidaCodSapCadena(MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_ID').AsInteger,
                                MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_SAP_ID').AsString);
  if sCadena <> '' then
   begin
    application.MessageBox(pansichar('C�digo de SAP no valido, ya existe en la cadena '+ sCadena) ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;

  // CAMPOS OBLIGATORIOS
  if MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_CODE').IsNull
    OR
    (trim(MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_CODE').AsString) = '')
  then
  begin
    application.MessageBox(pansichar('El C�digo Cadena es obligatorio.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;

   if MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_NAME').IsNull
    OR
    (trim(MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_NAME').AsString) = '')
  then
  begin
    application.MessageBox(pansichar('El Nombre Cadena es obligatorio.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;

  if MDADMINB.RxCu_Chains.FieldByName('CU_FACT_TYPE_ID').IsNull
  then
  begin
    application.MessageBox(pansichar('La Facturaci�n es obligatoria.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;

  if MDADMINB.RxCu_Chains.FieldByName('NM_USERS_1A_ID_MANAGER').IsNull
  then
  begin
    application.MessageBox(pansichar('El Account manager es obligatorio.') ,'Atencion', MB_ICONWARNING or MB_OK);

    exit;
  end;

  if sistema_obligatorio then
  if MDADMINB.RxCu_Chains.FieldByName('CU_OFIC_PROD_ID').IsNull
  then
  begin
    application.MessageBox(pansichar('El Sistema es obligatorio.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;

  if mdadminb.TieneProductosMensualesConsolidados(0,0,MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_ID').AsInteger,0, MDADMINB.RxCu_Chains.FieldByName('CU_FACT_TYPE_ID').AsInteger) then
  begin
    application.MessageBox(pansichar('Existen Productos para esta Cadena que tienen consolidaci�n, modifique los antes de cambiar el tipo de facturaci�n.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;

  if mdadminb.TieneProductosAllSystem (0,0,MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_ID').AsInteger,0) then
  begin
    if (MessageBox(0, 'Existen Productos para esta Cadena que tienen marcado Todos los Sistemas, revise que estan correctos antes de cambiar el tipo de facturaci�n. �ESTA SEGURO DE QUE ESTAN CORRECTOS?', 'ATENCION', MB_ICONQUESTION or MB_YESNO or MB_DEFBUTTON2) = idNo) then
    exit;
  end;
  result := true;
end;
procedure HabilitarCadenas(Form: TFADMINB);
begin
  pAdminChainBusq.Enabled := true;
  pnAdminCadenas.Enabled    := false;
  btnSaveChain.Visible := false;
  btnCancelChain.Visible := false;
  dbCadenas.Enabled             := true;
  dbCodSAP.ReadOnly             := true;
  dbChain_Name.ReadOnly         := true;
  dbcu_chain_code.ReadOnly      := true;
  dbFechaBaja.ReadOnly          := true;
  dbChkGC.ReadOnly              := true;
  dbCodSAP.Color := clYellow;
  CMSPanelWebPermitChain.Enabled := false;
  if (MDADMINB.rxCuWebPermit.State in [dsEdit]) then  MDADMINB.rxCuWebPermit.Cancel;
end;

procedure DeshabilitarCadenas(Form: TFADMINB);
begin
  dbCadenas.Enabled         := false;
  pAdminChainBusq.Enabled   := false;
  btnSaveChain.Visible      := true;
  btnCancelChain.Visible    := true;
  pnAdminCadenas.Enabled    := true;
  dbFechaBaja.ReadOnly := MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_OBS_DATE').IsNull;
  dbCodSAP.ReadOnly := not MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_SAP_ID').IsNull;
  dbChain_Name.ReadOnly  := MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_NAME').IsNull;
  dbcu_chain_code.ReadOnly := MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_CODE').IsNull;

  if MDADMINB.accion = 'I' then
  begin
    dbChain_Name.ReadOnly     := false;
    dbcu_chain_code.ReadOnly  := false;
    dbCodSAP.ReadOnly := false;
    dbCodSAP.Color := clWindow;
  end
  else if MDADMINB.accion ='U' then
  begin
    if mdadminb.RxCuWebPermit.RecordCount > 0 then
    begin
      mdadminb.RxCuWebPermit.Edit;
      CMSPanelWebPermitChain.Enabled := true;
    end;
  end;
  dbChkGC.ReadOnly                  := false;
  dbFechaBaja.ReadOnly              := false;
end;

function ValidaCodSapCadena(Form: TFADMINB; cu_chain_id: integer; codigo: string): string;
begin
  result := '';
  setparamsADO('SPR_CU_CHAINS',MDADMINB.stpGeneral);
  MDADMINB.stpGeneral.Close;
  with MDADMINB.stpGeneral.Parameters do
  begin
    ParamByName('@a_all').Value := 2;
    ParamByName('@A_CU_COD_SAP_ID').Value := codigo;
  end;
  MDADMINB.stpGeneral.Open;
  if MDADMINB.stpGeneral.RecordCount > 0 then
    if MDADMINB.stpGeneral.Fields[0].AsInteger <> cu_chain_id then
      result := MDADMINB.stpGeneral.Fields[1].AsString;
  MDADMINB.stpGeneral.Close;
end;

function ValidaCodCadena(Form: TFADMINB; cu_chain_id: integer; codigo: string): string;
begin
  result := '';
  setparamsADO('SPR_CU_CHAINS',MDADMINB.stpGeneral);
  MDADMINB.stpGeneral.Close;
  with MDADMINB.stpGeneral.Parameters do
  begin
    ParamByName('@a_all').Value := 3;
    ParamByName('@a_CU_CHAIN_CODE').Value := codigo;
  end;
  MDADMINB.stpGeneral.Open;
  if MDADMINB.stpGeneral.RecordCount > 0 then
    if MDADMINB.stpGeneral.Fields[0].AsInteger <> cu_chain_id then
      result := MDADMINB.stpGeneral.Fields[1].AsString;
  MDADMINB.stpGeneral.Close;
end;

procedure btnNewChainClick(Form: TFADMINB; Sender: TObject);
begin
  if pgAdminCadenas.ActivePage = tb_Cadena_Hist then pgAdminCadenas.ActivePage := tb_Cadenas;
  MDADMINB.accion := 'I';
  MDADMINB.RxCu_Chains.Active := true;
  MDADMINB.RxCu_Chains.Append;
  MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_GC').Value := false;
  DeshabilitarCadenas;
end;

procedure btEditChainClick(Form: TFADMINB; Sender: TObject);
begin
 if MDADMINB.RxCu_Chains.RecordCount = 0 then exit;

   if pgAdminCadenas.ActivePage = tb_Cadena_Hist then pgAdminCadenas.ActivePage := tb_Cadenas;

 if not MDADMINB.RxCu_Chains.FieldByName('CU_CHAIN_OBS_DATE').IsNull then
  begin
   application.MessageBox(pansichar('La Cadena esta dada de baja. No se puede editar.') ,'Atencion', MB_ICONWARNING or MB_OK);
  exit;
 end;
  MDADMINB.accion := 'U';
  DeshabilitarCadenas;
  MDADMINB.RxCu_Chains.Active := true;
  MDADMINB.RxCu_Chains.Edit;
end

procedure btnSaveChainClick(Form: TFADMINB; Sender: TObject);
begin
 if not ValidarCadena then exit;
  screen.Cursor := crHourGlass;
 try
  MDADMINB.RxCu_Chains.Post;
  if  (MDADMINB.accion='U')  then
  begin
    mdadminb.RxCuWebPermit.Post;
    mdadminb.CargarPermisosWeb(0,0,mdadminb.dsCu_Chains.DataSet.FieldByName('CU_CHAIN_ID').AsInteger,0);
  end;
 except on e : exception do
  begin
     showmessage (e.Message);
     screen.Cursor := crDefault;
     exit;
   end;
 end;
  HabilitarCadenas;
  if MDADMINB.accion = 'I' then
  begin
   setparamsADO('spr_cu_chains', MDADMINB.stpGeneral);
   CBoxDropDownAllSpField(cbBusCadena,MDADMINB.stpGeneral,0,2);
  end;
  MDADMINB.accion := '';
  screen.Cursor := crDefault;
end;

procedure btnCancelChainClick(Form: TFADMINB; Sender: TObject);
begin
  HabilitarCadenas;
  MDADMINB.accion := '';
  MDADMINB.RxCu_Chains.Cancel;
 MDADMINB.RxCu_ChainsAfterScroll(MDADMINB.RxCu_Chains);
end;

procedure TFADMINB.btnNewAsocClick(Sender: TObject);
begin
 if pgAdminAsociacion.ActivePage = ts_AdminAsociacionHist then pgAdminAsociacion.ActivePage := tb_AdminAsociacion;
  MDADMINB.accion := 'I';
  MDADMINB.RxCu_Asoc.Active := true;
  MDADMINB.RxCu_Asoc.Append;
   DeshabilitarAsoc;
end;
  

procedure HabilitarAsoc(Form: TFADMINB);
begin
  pAsocBusq.Enabled       := false;
  dbAsoc.Enabled          := false;
  btnSaveAsoc.Visible     := true;
  btnCancelAsoc.Visible   := true;
  dbSAPAsoc.Enabled       := MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_SAP_ID').IsNull;
  dbFechaBajaAsoc.Enabled := MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_FEC_OBS').IsNull;
  dbNameAsoc.Enabled      := MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_NAME').IsNull;
  dbCodeAsoc.Enabled      := MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_CODE').IsNull;
  dbSAPAsoc.ReadOnly      := not dbCodSAP.Enabled;
  pAsociacionesIN.Enabled := true;
  if MDADMINB.accion = 'I' then
  begin
    dbNameAsoc.ReadOnly := false;
    dbCodeAsoc.ReadOnly := false;
    dbSAPAsoc.ReadOnly  := false;
    dbSAPAsoc.Color     := clWindow;
  end
  else if mdadminb.accion = 'U' then
 begin
    if mdadminb.RxCuWebPermit.RecordCount > 0 then
    begin
        mdadminb.RxCuWebPermit.Edit;
        CMSPanelWebPermitAsoc.Enabled := true;
    end;
  end;

  dbFechaBajaAsoc.ReadOnly    := false;
  btnSeleccionarRazon.Enabled := true;
end;

procedure DeshabilitarAsoc(Form: TFADMINB);
begin
  pAsocBusq.Enabled       := false;
  dbAsoc.Enabled          := false;
  btnSaveAsoc.Visible     := true;
  btnCancelAsoc.Visible   := true;
  dbSAPAsoc.Enabled       := MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_SAP_ID').IsNull;
  dbFechaBajaAsoc.Enabled := MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_FEC_OBS').IsNull;
  dbNameAsoc.Enabled      := MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_NAME').IsNull;
  dbCodeAsoc.Enabled      := MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_CODE').IsNull;
  dbSAPAsoc.ReadOnly      := not dbCodSAP.Enabled;
  pAsociacionesIN.Enabled := true;
  if MDADMINB.accion = 'I' then
  begin
    dbNameAsoc.ReadOnly := false;
    dbCodeAsoc.ReadOnly := false;
    dbSAPAsoc.ReadOnly  := false;
    dbSAPAsoc.Color     := clWindow;
  end
  else if mdadminb.accion = 'U' then
 begin
    if mdadminb.RxCuWebPermit.RecordCount > 0 then
    begin
        mdadminb.RxCuWebPermit.Edit;
        CMSPanelWebPermitAsoc.Enabled := true;
    end;
  end;

  dbFechaBajaAsoc.ReadOnly    := false;
  btnSeleccionarRazon.Enabled := true;
end;

function ValidaCodSapAsoc(Form: TFADMINB; cu_assocition_id: integer; codigo: string): string;
begin
  result := '';
  setparamsADO('SPR_CU_ASSOCIATION',MDADMINB.stpGeneral);
  MDADMINB.stpGeneral.Close;
  with MDADMINB.stpGeneral.Parameters do
  begin
    ParamByName('@a_all').Value := 1;
    ParamByName('@a_CU_ASSOCIATION_SAP_ID').Value := codigo;
  end;
  MDADMINB.stpGeneral.Open;
  if MDADMINB.stpGeneral.RecordCount > 0 then
    if MDADMINB.stpGeneral.Fields[0].AsInteger <> cu_assocition_id then
      result := MDADMINB.stpGeneral.Fields[1].AsString;
  MDADMINB.stpGeneral.Close;
end;

function ValidaCodAsoc(Form: TFADMINB; cu_assocition_id: integer; codigo: string): string;
begin
 result := '';
  setparamsADO('SPR_CU_ASSOCIATION',MDADMINB.stpGeneral);
  MDADMINB.stpGeneral.Close;
  with MDADMINB.stpGeneral.Parameters do
  begin
    ParamByName('@a_all').Value := 2;
    ParamByName('@A_CU_ASSOCIATION_CODE').Value := codigo;
  end;
  MDADMINB.stpGeneral.Open;
  if MDADMINB.stpGeneral.RecordCount > 0 then
    if MDADMINB.stpGeneral.Fields[0].AsInteger <> cu_assocition_id then
      result := MDADMINB.stpGeneral.Fields[1].AsString;
  MDADMINB.stpGeneral.Close;
end;

procedure btnNewAsocClick(Form: TFADMINB; Sender: TObject);
begin
 if pgAdminAsociacion.ActivePage = ts_AdminAsociacionHist then pgAdminAsociacion.ActivePage := tb_AdminAsociacion;
  MDADMINB.accion := 'I';
  MDADMINB.RxCu_Asoc.Active := true;
  MDADMINB.RxCu_Asoc.Append;
   DeshabilitarAsoc;
end;

procedure btnEditAsocClick(Form: TFADMINB; Sender: TObject);
begin
 if pgAdminAsociacion.ActivePage = ts_AdminAsociacionHist then pgAdminAsociacion.ActivePage := tb_AdminAsociacion;
 if MDADMINB.RxCu_Asoc.RecordCount = 0 then exit;
 if not MDADMINB.RxCu_Asoc.FieldByName('CU_ASSOCIATION_FEC_OBS').IsNull then
 begin
   application.MessageBox(pansichar('La Asociaci�n esta dada de baja. No se puede editar.') ,'Atencion', MB_ICONWARNING or MB_OK);
  exit;
 end;
  MDADMINB.accion := 'U';
  DeshabilitarAsoc;
  MDADMINB.RxCu_Asoc.Active := true;
  MDADMINB.RxCu_Asoc.Edit;
end;

procedure btnSaveAsocClick(Form: TFADMINB; Sender: TObject);
begin
  if not ValidarAsoc then exit;
  screen.Cursor := crHourGlass;
  MDADMINB.RxCu_Asoc.Post;
  if  (MDADMINB.accion='U')  then
  begin
    mdadminb.RxCuWebPermit.Post;
    mdadminb.CargarPermisosWeb(0,0,0,mdadminb.dsCu_Asoc.DataSet.FieldByName('CU_ASSOCIATION_ID').AsInteger);
  end;

  HabilitarAsoc;

  if MDADMINB.accion = 'I' then
  begin
    setparamsADO('SPR_CU_ASSOCIATION', MDADMINB.stpGeneral);
    CBoxDropDownAllSpField(cbBusAsociaciones,MDADMINB.stpGeneral,0,2);
  end;
  MDADMINB.accion := '';
  screen.Cursor := crDefault;
end;

procedure CargaMemoAdminAsoc(Form: TFADMINB);
var
  stpTemp : TAdoStoredProc;
begin
  memoAsocAdmin.Lines.Clear;
  if cu_admin_id = 0 then exit;
  stpTemp := TadoStoredProc.Create(nil);
  try
    stpTemp.Connection := GetAdoConn;
    setparamsADO('SPR_CU_ADMIN_ASOC',stpTemp);
    with stpTemp.Parameters
    do begin
      Clear;
      Refresh;
      stpTemp.parameters.parambyname('@a_CU_ADMIN_ID').value:= cu_admin_id;
    end;
    stpTemp.open;
    while not stpTemp.Eof
    do begin
      memoAsocAdmin.Lines.Add(stpTemp.FieldByName('CU_ASSOCIATION_NAME').AsString);
      stpTemp.Next;
    end;
    stpTemp.Close;
  finally
    stpTemp.Destroy;
  end;
end;
