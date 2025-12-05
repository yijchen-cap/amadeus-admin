unit ADMINB_RazonSocial;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Buttons, ExtCtrls, ComCtrls, Mask, DBCtrls, DB, ADMINB, DbAGrids,
  Variants, Functions, ADOdb;

// Main RazonSocial functions
procedure actadmindata(Form: TFADMINB);
function adguardar(Form: TFADMINB; a: pchar): variant;
procedure adchguardar(Form: TFADMINB; a: pchar);

// Search functions
procedure busqueda(Form: TFADMINB);
procedure busqpornumofic(Form: TFADMINB);
procedure busqoficinas(Form: TFADMINB);

// Button click handlers
procedure Button_buscarClick(Form: TFADMINB; Sender: TObject);
procedure Button_LimpiarClick(Form: TFADMINB; Sender: TObject);
procedure btnNuevoRSocDatosClick(Form: TFADMINB; Sender: TObject);
procedure btnEditaRSocDatosClick(Form: TFADMINB; Sender: TObject);
procedure btnSalvaRSocDatosClick(Form: TFADMINB; Sender: TObject);
procedure btnCancelRSocDatosClick(Form: TFADMINB; Sender: TObject);

// CRM functions
procedure CargaDefCRM(Form: TFADMINB);
procedure VerDatosTipo(Form: TFADMINB);

implementation

uses ADMINB;

// Main RazonSocial functions
procedure actadmindata(Form: TFADMINB);
var
   sp: TADOStoredProc;
   s: string;
begin
     sp:=MDADMINB.spa1;
     setparamsADO('spr_cu_admin', sp);
     sp.parameters.parambyname('@a_CU_ADMIN_ID').value:= cu_admin_id;
     sp.open;
     edit_adname.text:= sp.FieldbyName('CU_CUST_ADMIN_NAME').asstring;
     edit_adaddr.text:=  sp.FieldbyName('CU_CUST_ADMIN_ADDR').asstring;
     edit_adciudad.text:=  sp.FieldbyName('CU_CUST_ADMIN_CIUDAD').asstring;
     ME_adzip.text:=  sp.FieldbyName('CU_CUST_ADMIN_ZIP_CODE').asstring;
//     edAdminFacturacion.Text := sp.FieldByName('FACT_TYPE_NAME').AsString;
//     chkAdminNoFactura.Checked := sp.FieldByName('CU_NO_FACTURABLE').AsBoolean;
     ME_adphone.text:= sp.FieldbyName('CU_CUST_ADMIN_PHONE').asstring ;
     ME_adfax.text:=  sp.FieldbyName('CU_CUST_ADMIN_FAX').asstring ;
     edit_adcontact.text:=  sp.FieldbyName('CU_CUST_ADMIN_CONTACT').asstring ;
     ME_account.text:=  sp.FieldbyName('CU_CUST_ACCOUNT').asstring ;
     ME_nif.text:=  sp.FieldbyName('CU_CUST_NIF').asstring ;
      edCentralAccount.Text :=  sp.FieldbyName('CentralAccount').asstring ;
     fijarcb ( CB_adcity, pchar(dir+'\tmp\kcity.key') , pchar(sp.FieldbyName('CU_CITY_ID').asstring),0);
     s:=copy(sp.FieldbyName('CU_CUST_ADMIN_TYPE').asstring,1,1);

     edMandato.Text := sp.FieldbyName('CU_CUST_MANDATE').asstring ;
     edSwift.Text := sp.FieldbyName('CU_ADMIN_ACCOUNT_SWIFT').asstring ;
     edIBAN.Text := sp.FieldbyName('CU_ADMIN_ACCOUNT_IBAN').asstring ;

     e_socialaddr.Text:= sp.FieldbyName('CU_CUST_SOC_ADDR').asstring;
     e_socialciu.Text:=sp.FieldbyName('CU_CUST_SOC_CIUDAD').asstring;
     me_socialzip.Text:= sp.FieldbyName('CU_CUST_SOC_ZIP_CODE').asstring;
     Edit_administrador.Text:=sp.FieldbyName('CU_ADMINISTRADOR').asstring;

     if (sp.FieldbyName('NM_USER_NAME').IsNull) then
                lbAdminModfPor.Caption := ''
     else lbAdminModfPor.Caption := trim(sp.FieldbyName('NM_USER_NAME').asstring) +  ' el ' + sp.FieldbyName('CU_ADMIN_DATE_MODF').asstring;

     fijarcb (cb_socialcity, pchar(dir+'\tmp\kcity.key') , pchar(sp.FieldbyName('CU_SOC_CITY_ID').asstring),0);


     CBoxLookUp(cbAccount, sp.FieldByName('nm_user_1a_id').AsString);
     CBoxLookUp(cb_admin_cadena, sp.FieldByName('CU_CHAIN_ID').AsString);
     CBoxLookUp(cbResProvEd, sp.FieldByName('nm_user_1a_id_resp').AsString);
     CBoxLookUp(cbformapago, sp.FieldByName('PAYMENT_ID').AsString);

     // Cargamo los valores de facturacion de la razon social //
     FacturacionRazonSocial.CU_FACT_OFIC_PROD_ID :=   sp.FieldbyName('CU_FACT_OFIC_PROD_ID').AsInteger;
     FacturacionRazonSocial.CU_FACT_TYPE_ID :=    sp.FieldbyName('CU_FACT_TYPE_ID').AsInteger;
     FacturacionRazonSocial.CU_NO_FACTURABLE :=    sp.FieldbyName('CU_NO_FACTURABLE').AsBoolean;
     FacturacionRazonSocial.CU_FACT_TYPE_NAME  :=    sp.FieldbyName('CU_FACT_TYPE_NAME').AsString;
     FacturacionRazonSocial.CU_OFIC_PROD_ID  :=    sp.FieldbyName('CU_OFIC_PROD_ID').AsInteger;


     CBoxLookUp(cbFacturacionRS, inttostr(FacturacionRazonSocial.CU_FACT_TYPE_ID) );
     CargarComboSistemaRazonSocial(false);
      CBoxLookUp(FADMINB.cbSistemaRS,inttostr(FacturacionRazonSocial.CU_OFIC_PROD_ID));

     CBoxLookUp(cbTipoEd, sp.FieldByName('CU_ADMIN_TYPE_ID').AsString);
     chkRecibeRevista.Checked :=  sp.FieldByName('CU_REVISTA_SAVIA_RECIBIR').asBoolean;

     sp.close;
     self.modifi:=false;
     VerDatosTipo;
end;


function adguardar(Form: TFADMINB; a: pchar): variant;
var
   k,d : string;
begin
  setparamsADO('SPW_CU_ADMIN', MDADMINB.spa1);
  with  MDADMINB.spa1
  do begin
    Parameters.Clear;
    Parameters.Refresh;
    if a='D'
    then begin
      parameters.parambyname('@a_action').value:=string(a);
      parameters.parambyname('@a_CU_ADMIN_ID').value:= cu_admin_id;
      execproc;
      result:= cu_admin_id;
    end else begin
      if (a='U') and  (cu_admin_id =0) then a:='I';
      d:=dir+'\tmp\';
      k:=leerkey(pchar(d+'kcity.key'),pchar(CB_adcity.items[CB_adcity.itemindex]));
      nullstrADO(k,parameters.parambyname('@a_CU_CITY_ID'));
      k:=leerkey(pchar(d+'kcity.key'),pchar(cb_socialcity.items[cb_socialcity.itemindex]));
      nullstrADO(k,parameters.parambyname('@a_CU_SOC_CITY_ID'));
      parameters.parambyname('@a_action').value:=string(a);
      parameters.parambyname('@a_CU_ADMIN_ID').value:= cu_admin_id;
      nullstrADO(edit_adname.text,parameters.parambyname('@a_CU_CUST_ADMIN_NAME'));
      nullstrADO(edit_adaddr.text,parameters.parambyname('@a_CU_CUST_ADMIN_ADDR'));
      nullstrADO(edit_adciudad.text,parameters.parambyname('@a_CU_CUST_ADMIN_CIUDAD'));
      nullstrADO(trim(ME_adzip.text),parameters.parambyname('@a_CU_CUST_ADMIN_ZIP_CODE'));
      nullstrADO(ME_adphone.text,parameters.parambyname('@a_CU_CUST_ADMIN_PHONE'));
      nullstrADO(ME_adfax.text,parameters.parambyname('@a_CU_CUST_ADMIN_FAX'));
      nullstrADO(edit_adcontact.text,parameters.parambyname('@a_CU_CUST_ADMIN_CONTACT'));
      nullstrADO(ME_account.text,parameters.parambyname('@a_CU_CUST_ACCOUNT'));
      nullstrADO(ME_nif.text,parameters.parambyname('@a_CU_CUST_NIF'));
      nullstrADO(e_socialaddr.text,parameters.parambyname('@a_CU_CUST_SOC_ADDR'));
      nullstrADO(e_socialciu.text,parameters.parambyname('@a_CU_CUST_SOC_CIUDAD'));
      nullstrADO(me_socialzip.text,parameters.parambyname('@a_CU_CUST_SOC_ZIP_CODE'));
      nullstrADO(Edit_administrador.text,parameters.parambyname('@a_CU_ADMINISTRADOR'));
      parameters.parambyname('@a_USER_ID').Value:= login_id;

      IF       FacturacionRazonSocial.CU_FACT_OFIC_PROD_ID > 0 then
      Parameters.parambyname('@A_CU_FACT_OFIC_PROD_ID').Value :=  FacturacionRazonSocial.CU_FACT_OFIC_PROD_ID;


//      Parameters.parambyname('@a_CU_NO_FACTURABLE').Value := chkAdminNoFactura.Checked;
       Parameters.parambyname('@a_CU_REVISTA_SAVIA_RECIBIR').Value := chkRecibeRevista.Checked;
//      nullstrADO(CBoxGetSelCodigo(cbAccountActivity),parameters.parambyname('@a_CRM_ACCOUNT_ACTIVITY_ID'));
//      nullstrADO(CBoxGetSelCodigo(cbDistributionChannel),parameters.parambyname('@a_CRM_DISTRIBUTION_CHANNEL_ID'));
//      nullstrADO(CBoxGetSelCodigo(cbRankGades),parameters.parambyname('@a_CRM_RANK_GADES_ID'));

      if cu_chain_id = 0
      then  parameters.parambyname('@a_CU_CHAIN_ID').Value:= null
      else parameters.parambyname('@a_CU_CHAIN_ID').Value:= cu_chain_id;

      nullstrADO(CBoxGetSelCodigo(cbTipoEd),parameters.parambyname('@a_CU_ADMIN_TYPE_ID'));
      nullstrADO(CBoxGetSelCodigo(cbformapago),parameters.parambyname('@A_PAYMENT_ID'));


      if trim(cbResProvEd.Text) = ''
      then parameters.parambyname('@a_NM_USER_1A_ID_RESP').Value:= NULL
      else parameters.parambyname('@a_NM_USER_1A_ID_RESP').Value:= CBoxGetSelCodigo(cbResProvEd);

      if cbAccount.Text = ''
      then parameters.parambyname('@a_NM_USER_1A_ID').Value:= NULL
      else parameters.parambyname('@a_NM_USER_1A_ID').Value:= CBoxGetSelCodigo(cbAccount);
      parameters.parambyname('@a_identity').value:=0;
      try
        execproc;
        if a='I' then  cu_admin_id:= parameters.parambyname('@a_identity').value;
        result:=cu_admin_id;
      finally
        screen.Cursor := crDefault;
      end;
    end;
  end;
end;

procedure adchguardar(Form: TFADMINB; a: pchar);
begin
  if cu_chain_id=cu_chain_id_org then exit;
  if cu_chain_id_org=0 then a:='I'
     else if cu_chain_id=0 then a:='d';
  setparamsADO('SPW_CU_ADMIN_CHAIN', MDADMINB.spa1);
  with mdadminb.spa1 do
  begin
    parameters.parambyname('@a_action').value:=string(a);
    parameters.parambyname('@a_CU_ADMIN_ID').value:= cu_admin_id;
    if cu_chain_id=0 then parameters.parambyname('@a_CU_CHAIN_ID').value:=null
    else parameters.parambyname('@a_CU_CHAIN_ID').value:= cu_chain_id;
    if cu_chain_id_org=0 then parameters.parambyname('@a_CU_CHAIN_ID_ORG').value:=null
    else parameters.parambyname('@a_CU_CHAIN_ID_ORG').value:= cu_chain_id_org;
    execproc
  end;
end;

// Search functions
procedure busqueda(Form: TFADMINB);
var
    d,k:string;
begin
   screen.Cursor := crHourGlass;
   with  MDADMINB.spa_admin_busq do
   begin
     close;
     nullstrADO(e_adminname.Text, parameters.parambyname('@a_CU_CUST_ADMIN_NAME'));
     nullstrADO(e_nif.Text, parameters.parambyname('@a_CU_CUST_NIF'));
     nullstrADO(e_adminaddr.Text, parameters.parambyname('@a_CU_CUST_ADMIN_ADDR'));
     nullstrADO(e_adminciudad.Text, parameters.parambyname('@a_CU_CUST_ADMIN_CIUDAD'));
     d:=dir+'\tmp\';
     k:=leerkey(pchar(d+'kcity.key'),pchar(cb_admincity.items[cb_admincity.itemindex]));
     nullstrADO(k, parameters.parambyname('@a_CU_CITY_ID'));
     k:=leerkey(pchar(d+'kchains.key'),pchar(CB_Cadena.items[CB_Cadena.itemindex]));
     nullstrADO(k, parameters.parambyname('@a_CU_CHAIN_ID'));
     k:=leerkey(pchar(d+'kasoc.key'),pchar(CBAsociacion.items[cbAsociacion.itemindex]));
     nullstrADO(k, parameters.parambyname('@a_CU_ASSOCIATION_ID'));

     if Trim(cbTipoBus.text) <> ''
     then parameters.ParamByName('@A_CU_ADMIN_TYPE_ID').Value := Cboxgetselcodigo(cbTipoBus)
     else parameters.ParamByName('@A_CU_ADMIN_TYPE_ID').Value := null;

     if Trim(CbNombreDoc.text) <> ''
     then parameters.ParamByName('@A_CU_ADMIN_DOC_NAME').Value := Trim(CbNombreDoc.text)
     else parameters.ParamByName('@A_CU_ADMIN_DOC_NAME').Value := null;

     if Trim(CbTipoDoc.text) <> ''
     then parameters.ParamByName('@a_CU_ADMIN_DOC_TYPE_ID').Value := Cboxgetselcodigo(CbTipoDoc)
     else parameters.ParamByName('@a_CU_ADMIN_DOC_TYPE_ID').Value := null;

     if Trim(cbTipoDWBus.text) <> ''
     then parameters.ParamByName('@a_CU_DW_DOC_TIPO').Value := Trim(cbTipoDWBus.text)
     else parameters.ParamByName('@a_CU_DW_DOC_TIPO').Value := null;

     if trim(cbBus_TipoCuenta.Text) <> ''
     then parameters.ParamByName('@a_CRM_ACCOUNT_TYPE_ID').Value := Cboxgetselcodigo(cbBus_TipoCuenta)
     else parameters.ParamByName('@a_CRM_ACCOUNT_TYPE_ID').Value := null;

     if trim(cbBus_Actividad.Text) <> ''
     then parameters.ParamByName('@a_CRM_ACCOUNT_ACTIVITY_ID').Value := Cboxgetselcodigo(cbBus_Actividad)
     else parameters.ParamByName('@a_CRM_ACCOUNT_ACTIVITY_ID').Value := null;

     if trim(cbBus_CanalDistribucion.Text) <> ''
     then parameters.ParamByName('@a_CRM_DISTRIBUTION_CHANNEL_ID').Value := Cboxgetselcodigo(cbBus_CanalDistribucion)
     else parameters.ParamByName('@a_CRM_DISTRIBUTION_CHANNEL_ID').Value := null;

     if trim(cbBus_RankGades.Text) <> ''
     then parameters.ParamByName('@a_CRM_RANK_GADES_ID').Value := Cboxgetselcodigo(cbBus_RankGades)
     else parameters.ParamByName('@a_CRM_RANK_GADES_ID').Value := null;

     if trim(cbBusFacturacionAdmin.Text) <> ''
     then parameters.ParamByName('@A_CU_FACT_TYPE_ID').Value := Cboxgetselcodigo(cbBusFacturacionAdmin)
     else parameters.ParamByName('@A_CU_FACT_TYPE_ID').Value := null;

     if trim(cbBusSistemasAdmin.Text) <> ''
     then parameters.ParamByName('@A_CU_OFIC_PROD_ID').Value := Cboxgetselcodigo(cbBusSistemasAdmin)
     else parameters.ParamByName('@A_CU_OFIC_PROD_ID').Value := null;

     if trim(cbBusPais.Text) <> ''
     then parameters.parambyname('@a_CU_COUNTRY_ID').Value := Cboxgetselcodigo(cbBusPais)
     else parameters.parambyname('@a_CU_COUNTRY_ID').Value := null;

     if cbAccountBusq.Text <> ''
     then parameters.parambyname('@a_NM_USER_1A_ID').Value := Cboxgetselcodigo(cbAccountbusq)
     else parameters.parambyname('@a_NM_USER_1A_ID').Value := null;

     if trim(cbResProvBus.Text) <> ''
     then parameters.parambyname('@A_NM_USER_1A_ID_RESP').Value := Cboxgetselcodigo(cbResProvBus)
     else parameters.parambyname('@A_NM_USER_1A_ID_RESP').Value := null;

     if CheckBox1.Checked
     then begin
        if trim(edMinimo.Text) = ''
        then parameters.parambyname('@a_NUM_OFICINAS_MIN').value:= 0
        else parameters.parambyname('@a_NUM_OFICINAS_MIN').value:=trim(edMinimo.Text);
        if trim(edMaximo.Text) = ''
        then parameters.parambyname('@a_NUM_OFICINAS_MAX').value:= 0
        else parameters.parambyname('@a_NUM_OFICINAS_MAX').value:=trim(edMaximo.Text);
     end else begin
        parameters.parambyname('@a_NUM_OFICINAS_MIN').value:=NULL;
        parameters.parambyname('@a_NUM_OFICINAS_MAX').value:=NULL;
     end;
     if a_cu_admin_id=0
     then parameters.parambyname('@a_CU_ADMIN_ID').value:=null
     else parameters.parambyname('@a_CU_ADMIN_ID').value:=a_cu_admin_id;

     parameters.parambyname('@A_CU_ADMIN_DOC_FEC_VTO').value:=null;
     if (trim(me_DiasVto.Text)<>'') //and (strtoint(trim(me_DiasVto.Text)) < 0)
     then if (strtoint(trim(me_DiasVto.Text)) >= 0)
          then parameters.parambyname('@A_CU_ADMIN_DOC_FEC_VTO').value:=strtoint(trim(me_DiasVto.Text));
     open;
   end;
  a_cu_admin_id:=0;
  StaticText1.Caption:='N� Ag. Encontradas: '+inttostr(MDADMINB.spa_admin_busq.recordcount);
  StaticText1.Visible:=true;
  if DbGRsoc.CanFocus then activecontrol:=DbGRsoc;
  screen.Cursor := crDefault;
end;

procedure busqpornumofic(Form: TFADMINB);
{var
   min, max: string;
}
begin
{ jsilva - 14/09/2012  ahora el filtro por numero de oficinas se hace con todo el resto
  min := trim(edMinimo.Text);
  max := trim(edMaximo.Text);
  with  MDADMINB.spa_admin_busq do
   begin
    close;
    parameters.parambyname('@a_NUM_OFICINAS_MAX').value:=MAX;
    parameters.parambyname('@a_NUM_OFICINAS_MIN').value:=MIN;
    open;
   end;

//  a_cu_admin_id:=0;
  StaticText1.Caption:='N� Ag. Encontradas: '+inttostr(MDADMINB.spa_admin_busq.recordcount);
  StaticText1.Visible:=true;
  if DbGRsoc.CanFocus then activecontrol:=DbGRsoc;
}
end;

procedure busqoficinas(Form: TFADMINB);
var
   countalta, countbaja: integer;
   sprTmp: TADODataSet;
begin
//jsilva - 02/03/2012: buscar las oficinas
  countalta:=0; countbaja:=0;
  sprTmp:= TADODataSet.Create(Self);
  sprTmp.Connection := getADOConn;
  sprTmp.CommandType := cmdStoredProc;
  sprTmp.CommandText := 'SPR_BUSQ_OFICINAS';
  sprTmp.Parameters.Refresh;
  sprTmp.Parameters.ParamValues['@a_CU_ADMIN_ID'] := cu_admin_id;
  MDADMINB.DS2.Enabled:=false;
  sprTmp.Open;
  sprTmp.first;
  while not sprTmp.Eof
  do begin
    if sprTmp.FieldByName('CU_STATUS_ID').value=2
    then inc(countbaja)
    else inc(countalta);
    sprTmp.Next;
  end;
  sprTmp.first;
  MDADMINB.rxOficinas.EmptyTable;
  MDADMINB.rxOficinas.LoadFromDataSet(sprTmp,0, lmappend);
  MDADMINB.DS2.Enabled:=true;
  MDADMINB.DS2.DataSet:=MDADMINB.rxOficinas;
  MDADMINB.rxOficinas.Open;

  StatusBar1.Panels[0].Text:='N� De Oficinas Encontradas: '+inttostr(sprTmp.recordcount);
  StatusBar1.Panels[1].Text:='N� De Oficinas Alta: '+inttostr(countalta);
  StatusBar1.Panels[2].Text:='N� De Oficinas Baja: '+inttostr(countbaja);

  sprTmp.Free;
end;

// Button click handlers
procedure Button_buscarClick(Form: TFADMINB; Sender: TObject);
begin
{   if self.CheckBox1.Checked
   then busqpornumofic else }
   busqueda;
   IniAcciones;
   ActivaBtnRSoc(false);
end;

procedure Button_LimpiarClick(Form: TFADMINB; Sender: TObject);
var i : integer;
begin
  LimpiarControles(pnlBuscaRSoc);
  Limpiar(pnlBusAvanRSoc);
end;

procedure btnNuevoRSocDatosClick(Form: TFADMINB; Sender: TObject);
begin
//  screen.Cursor := crDefault;
  limpiarpestanas;
//jsilva - 10/04/2012: traido directamente de ineditar
{esto lo voy a poner cuando grabamos si el tipo no es proveedor
  MDADMINB.rxCrmSegmen.Insert;
  CargaDefCRM;
}
  modifi:=false; flag_iguales:=false;
  if cb_admin_cadena.ItemIndex=-1 then cu_chain_id_org:=0
  else cu_chain_id_org:= strtointdef(functions.CBoxGetSelCodigo(cb_admin_cadena),0);
//*****
  SetAccion('I');
  ActivaBtnRSoc(True);
  CargaTipoRSoc(-100);
  cbTipoEd.SetFocus;
end;

procedure btnEditaRSocDatosClick(Form: TFADMINB; Sender: TObject);
begin
//  screen.Cursor := crDefault;
// si es prospect no se pueden modificar los datos por que estan asociados a una solicitud
  if strtoint(CBoxGetSelCodigo(cbTipoEd))=4 then
  begin
       MessageDlg('No se pueden modificar los datos mientra sea PROSPECT' , mtError, [mbOK], 0);
  end
  else
  begin
    SetAccion('U');
    ActivaBtnRSoc(False);
//    ChangeComboAdminTipo(cbTipoEd,false);
    if MDADMINB.spa_admin_busq.FieldValues['cu_admin_type_id'] <> null
    then CargaTipoRSoc(strtoint(CBoxGetSelCodigo(cbTipoEd)))
    else CargaTipoRSoc(1);

      modifi:=false; flag_iguales:=false;
    if cb_admin_cadena.ItemIndex=-1 then cu_chain_id_org:=0
    else cu_chain_id_org:= strtointdef(functions.CBoxGetSelCodigo(cb_admin_cadena),0);
  end;
end;

procedure btnSalvaRSocDatosClick(Form: TFADMINB; Sender: TObject);
var lAdmin: integer;
begin
//jsilva - 13/04/2012:
  if validadmin(1,self, MDADMINB)
  then begin
    if modifi
    then begin
      cu_chain_id := strtointdef(functions.CBoxGetSelCodigo(cb_admin_cadena),0);
      cu_admin_id:= adguardar(pChar(TipoAccion[pgcRSoc.ActivePage.TabIndex].Axion));
      MDADMINB.VerifCrmSegmen(cu_admin_id);
      if TipoAccion[pgcRSoc.ActivePage.TabIndex].Axion='I'
      then begin
        a_cu_admin_id:=cu_admin_id;
        busqueda;
      end; // caso de nueva empresa acontinuacion de salvar se busca
      if TipoAccion[pgcRSoc.ActivePage.TabIndex].Axion='U'
      then begin
        lAdmin := cu_admin_id;
        busqueda;
        DbGRsoc.DataSource.DataSet.Locate('cu_admin_id', ladmin, []);
      end;
    end;
  end else abort;
  SetAccion('B');
  ActivaBtnRSoc(false);
  CargaTipoRSoc(0);
  modifi:=false; flag_iguales:=false;
  cu_chain_id_org:=0;
end;

procedure btnCancelRSocDatosClick(Form: TFADMINB; Sender: TObject);
begin
  actadmindata;
  SetAccion('B');
  ActivaBtnRSoc(false);
  CargaTipoRSoc(0);
  modifi:=false; flag_iguales:=false;
  cu_chain_id_org:=0;
end;

// CRM functions
procedure CargaDefCRM(Form: TFADMINB);
var id : string;
begin
  id := MDADMINB.GetCodeDefault(MDADMINB.RxAccountType,
                                MDADMINB.RxAccountTypeCRM_ACCOUNT_TYPE_VISIBLE,
                                MDADMINB.RxAccountTypeCRM_ACCOUNT_TYPE_ID);
  if id <> ''
  then begin
    MDADMINB.rxCrmSegmen.FieldByName('crm_account_type_id').AsInteger := strtoint(id);
    MDADMINB.rxCrmSegmen.FieldByName('CRM_ACCOUNT_TYPE_OWNER').AsBoolean := True;
  end;

  id := MDADMINB.GetCodeDefault(MDADMINB.RxAccountActivity,
                                MDADMINB.RxAccountActivityCRM_ACCOUNT_ACTIVITY_VISIBLE,
                                MDADMINB.RxAccountActivityCRM_ACCOUNT_ACTIVITY_ID);
  if id <> ''
  then begin
    MDADMINB.rxCrmSegmen.FieldByName('crm_account_activity_id').AsInteger := strtoint(id);
    MDADMINB.rxCrmSegmen.FieldByName('CRM_ACCOUNT_ACTIVITY_OWNER').AsBoolean := True;
  end;

  id := MDADMINB.GetCodeDefault(MDADMINB.RxDistributionChannel,
                                MDADMINB.RxDistributionChannelCRM_DISTRIBUTION_CHANNEL_VISIBLE,
                                MDADMINB.RxDistributionChannelCRM_DISTRIBUTION_CHANNEL_ID);
  if id <> ''
  then begin
    MDADMINB.rxCrmSegmen.FieldByName('crm_distribution_channel_id').AsInteger := strtoint(id);
    MDADMINB.rxCrmSegmen.FieldByName('CRM_DISTRIBUTION_CHANNEL_OWNER').AsBoolean := True;
  end;

  id := MDADMINB.GetCodeDefault(MDADMINB.RxRankGades,
                                MDADMINB.RxRankGadesCRM_RANK_GADES_VISIBLE,
                                MDADMINB.RxRankGadesCRM_RANK_GADES_ID);
  if id <> ''
  then begin
    MDADMINB.rxCrmSegmen.FieldByName('crm_rank_gades_id').AsInteger := strtoint(id);
    MDADMINB.rxCrmSegmen.FieldByName('CRM_RANK_GADES_OWNER').AsBoolean := True;
  end;
end;

procedure VerDatosTipo(Form: TFADMINB);
var tipo : integer;
begin
  if CBoxGetSelCodigo(cbTipoEd)=''
  then tipo := 1
  else tipo := strtoint(CBoxGetSelCodigo(cbTipoEd));

  cbResProvEd.Visible            := (tipo in [2,3]);
  cbAccount.Visible              := (tipo in [1,3]);
  lblResProv.Visible             := cbResProvEd.Visible;
  lblAccMan.Visible              := cbAccount.Visible;

  tbsRSocAdic.TabVisible         := cbAccount.Visible;
  tbsRSocOfic.TabVisible         := cbAccount.Visible;
  tbsRSocExtra.TabVisible        := cbAccount.Visible;
  if not cbAccount.Visible   then cbAccount.ItemIndex   := -1;
  if not cbResProvEd.Visible then cbResProvEd.ItemIndex := -1;

  if cbAccount.Visible
  then begin
    ME_account.Color := clYellow;
    CB_adcity.Color  := clYellow;
    Me_adzip.Color   := clYellow;
  end else begin
    ME_account.Color := clWindow;
    CB_adcity.Color  := clWindow;
    Me_adzip.Color   := clWindow;
  end;
end;

end.