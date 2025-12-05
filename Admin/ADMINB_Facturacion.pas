unit ADMINB_Facturacion;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Buttons, ExtCtrls, ComCtrls, Mask, DBCtrls, DB, ADMINB, DbAGrids,
  Variants, Functions, ADOdb, RichEdit;

// Sistema combo loading functions
procedure CargarComboSistema(Form: TFADMINB; Seleccionar: boolean);
procedure CargarComboSistemaRazonSocial(Form: TFADMINB; Seleccionar: boolean);
procedure CargarComboSistemaAsoc(Form: TFADMINB; Seleccionar: boolean);

// FactProd management functions
procedure HabilitarFactProd(Form: TFADMINB);
procedure DeshabilitarFactProd(Form: TFADMINB);
function beforeGuardarFactProd(Form: TFADMINB): integer;
procedure btnEditProdClick(Form: TFADMINB; Sender: TObject);
procedure btnSalvarFactProdClick(Form: TFADMINB; Sender: TObject);
procedure btnCancelFactProdClick(Form: TFADMINB; Sender: TObject);
procedure btnBuscarFactProdClick(Form: TFADMINB; Sender: TObject);
procedure btnLimpiarFactProdClick(Form: TFADMINB; Sender: TObject);
procedure btnSeleccionarRazonSocialClick(Form: TFADMINB; Sender: TObject);


// Revista Savia functions
procedure HabilitarRevistaSavia(Form: TFADMINB);
procedure DeshabilitarRevistaSavia(Form: TFADMINB);
procedure btnRecibeRevistaEditClick(Form: TFADMINB; Sender: TObject);
procedure btnRecibeRevistaSaveClick(Form: TFADMINB; Sender: TObject);
procedure btnRecibeRevistaCancelClick(Form: TFADMINB; Sender: TObject);

// Facturacion selection handlers
procedure cbFacturacionRSSelect(Form: TFADMINB; Sender: TObject);
procedure cbSistemaRSSelect(Form: TFADMINB; Sender: TObject);

implementation

uses ADMINB,

// Sistema combo loading functions
procedure CargarComboSistema(Form: TFADMINB; Seleccionar: boolean);
begin
   cbSistemas.Clear;
   if mdadminb.accion <> ''
   then begin
      mdadminb.RxCu_Chains.FieldByName('CU_OFIC_PROD_ID').Value := null;
   end;
   setparamsADO('SPR_CU_FACT_OFIC_PROD', UDADMINB.MDADMINB.stpGeneral);
   with MDADMINB.stpGeneral.Parameters do
   begin
    ParamByName('@a_all').value := 1;
    ParamByName('@a_CU_FACT_TYPE_ID').Value := strtoIntDef(CBoxGetSelCodigo(self.cbFacturacion),0);
   end;
   CBoxDropDownAllSpField(self.cbSistemas,MDADMINB.stpGeneral,0,1);

   if (cbSistemas.Items.Count = 1) and Seleccionar  then
   begin
      cbSistemas.ItemIndex := 0;
      cbSistemasSelect(cbSistemas);
   end;
end;


procedure CargarComboSistemaRazonSocial(Form: TFADMINB; Seleccionar: boolean);
begin
   cbSistemaRS.Clear;
   if mdadminb.accion <> ''
   then begin
    cbSistemaRS.ItemIndex := -1;
   end;
   setparamsADO('SPR_CU_FACT_OFIC_PROD', UDADMINB.MDADMINB.stpGeneral);
   with MDADMINB.stpGeneral.Parameters do
   begin
    ParamByName('@a_all').value := 1;
    ParamByName('@a_CU_FACT_TYPE_ID').Value := strtoIntDef(CBoxGetSelCodigo(self.cbFacturacionRS),0);
   end;
   CBoxDropDownAllSpField(self.cbSistemaRS,MDADMINB.stpGeneral,0,1);

   if (cbSistemaRS.Items.Count = 1) and Seleccionar  then
   begin
      cbSistemaRS.ItemIndex := 0;
      cbSistemaRSSelect(cbSistemaRS);
   end;
end;

procedure CargarComboSistemaAsoc(Form: TFADMINB; Seleccionar: boolean);
begin
   cbSistemasAsoc.Clear;
   if mdadminb.accion <> '' then
    begin
      mdadminb.RxCu_Asoc.FieldByName('CU_OFIC_PROD_ID').Value := null;
    end;
   setparamsADO('SPR_CU_FACT_OFIC_PROD', UDADMINB.MDADMINB.stpGeneral);
   with MDADMINB.stpGeneral.Parameters do
   begin
    ParamByName('@a_all').value := 1;
    ParamByName('@a_CU_FACT_TYPE_ID').Value := strtoIntDef(CBoxGetSelCodigo(self.cbFacturacionAsoc),0);
   end;
   CBoxDropDownAllSpField(self.cbSistemasAsoc,MDADMINB.stpGeneral,0,1);

   if (cbSistemasAsoc.Items.Count = 1) and Seleccionar  then
   begin
      cbSistemasAsoc.ItemIndex := 0;
      cbSistemasAsocSelect(cbSistemasAsoc);
   end;
end;

// FactProd management functions
procedure HabilitarFactProd(Form: TFADMINB);
begin
  pnFactbus.Enabled            := True;
  pnFactProdInput.Enabled      := False;
  btnSalvarFactProd.Visible    := False;
  btnCancelFactProd.Visible    := False;
  chkFactProdConsolida.Enabled := True;
  db_FactProd.Enabled          := True;
  pnFactProdDtos.Enabled       := True;
  pnFactBus.enabled            := True;
  cbTipoUnidadFactProd.Enabled := true;
  dbProdPrecioUnidad.Enabled   := true;
  dbProdPrecioPrimeraUnidad.Enabled := true;
  chkFProdInactivos.Enabled := true;
  setparamsAdo('SPR_CU_CHAINS',mdadminb.spa1);
  CBoxDropDownAllSpField(cb_admin_cadena,mdadminb.spa1,0,2);
  setparamsAdo('SPR_CU_ASSOCIATION',mdadminb.spa1);
  mdadminb.spa1.Parameters.ParamByName('@a_all').Value := 0;
end;

procedure DeshabilitarFactProd(Form: TFADMINB);
begin
  pnFactbus.Enabled         := false;
  db_FactProd.Enabled       := false;
  pnFactProdInput.Enabled   := true;
  btnSalvarFactProd.Visible := true;
  btnCancelFactProd.Visible := true;
  chkFProdInactivos.Enabled := false;

// No se permite modificar el tipo de unidad, y precios si es uso de sistema o unbundle y NO es cuatrimestral anual y consolida
  if ((trim(mdadminb.RxFactProd.FieldByName('CP_SYSUSE_SAP_TYPE_ORDER').AsString) = 'USO SISTEMA')
  OR (trim(mdadminb.RxFactProd.FieldByName('CP_SYSUSE_SAP_TYPE_ORDER').AsString) = 'UNBUNDLE'))
  and ((cuFactTypeId = 1) or  (cuFactTypeid = 3 ) or (cuFactTypeid = 10 ))
  then begin
    cbTipoUnidadFactProd.Enabled := false;
    dbProdPrecioUnidad.Enabled   := false;
    dbProdPrecioPrimeraUnidad.Enabled := false;
  end else begin
    cbTipoUnidadFactProd.Enabled := true;
    dbProdPrecioUnidad.Enabled   := true;
    dbProdPrecioPrimeraUnidad.Enabled := true;
  end;

  pnFactProdDtos.Enabled    := (cuFactTypeId <> -1) and  (cuFactTypeid <> 3 ) and Consolida and (MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').IsNull)   ;
  // Si no es razon social y es consolidacion anual/cuatrimestral con productos mensuales
  chkFactProdConsolida.Enabled  := ((MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').IsNull)
                                    and ((self.cuFactTypeId = 5) or (cuFactTypeId = 8))
                                    and (trim(mdadminb.RxFactProd.FieldByName('CP_SYSUSE_SAP_TYPE_ORDER').AsString) = 'PRODUCTO')
                                      );
   chkFactSistemas.Enabled := MDADMINB.ModificadoPrecios;
end;

function beforeGuardarFactProd(Form: TFADMINB): integer;

begin
  result := 1;
  // Campos obligatorios
  if MDADMINB.RxFactProd.FieldByName('CU_SYSUSE_CODE').IsNull
  then
  begin
    application.MessageBox(pansichar('El Producto es obligatorio.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;

  if MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_START_DATE').IsNull
  then
  begin
    application.MessageBox(pansichar('Fecha Inicio es obligatorio.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;
  if MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').IsNull
     and
     MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').IsNull
     and
     MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').IsNull
  then
  begin
    application.MessageBox(pansichar('Es obligatorio seleccionar una razon social, una cadena o una asosciacion.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
  end;
  if not ((not MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').IsNull
     and
     MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').IsNull
     and
     MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').IsNull)
     or
    (MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').IsNull
     and
     not MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').IsNull
     and
     MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').IsNull)
         or
    (MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').IsNull
     and
     MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').IsNull
     and
     not MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').IsNull)) then
   begin
    application.MessageBox(pansichar('Debe seleccionar solo UNA razon social, una cadena o una asosciacion.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
   end;
   // Comprobar que si hay descuentos por consolidaci�n no se han 0.
   if ((not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').IsNull)
        and (MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').AsFloat = 0))
       or
      ((not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').IsNull)
        and (MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').AsFloat = 0))
      or
      ((not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').IsNull)
        and (MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').AsFloat = 0))
      or
      ((not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').IsNull)
        and (MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').AsFloat = 0))   then
   begin
    application.MessageBox(pansichar('Los descuentos por Consolidaci�n han de ser mayores que 0.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
   end;
     // No se puede poner a 0 los precios
   if (MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').AsFloat = 0)
    and
      (MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').AsFloat = 0)
    AND NOT (MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_NO_FACTURA').AsBoolean)
   then
   begin
    application.MessageBox(pansichar('Marque no factura, en vez de poner a 0 los precios.') ,'Atencion', MB_ICONWARNING or MB_OK);
    exit;
   end;

   if  not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_NO_FACTURA').AsBoolean  then
   begin
      if MDADMINB.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').IsNull then
      begin
         application.MessageBox(pansichar('Debe seleccionar un Tipo de Unidad') ,'Atencion', MB_ICONWARNING or MB_OK);
         exit;
      end;
      if MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').IsNull then
      begin
         application.MessageBox(pansichar('Debe seleccionar el precio por unidad') ,'Atencion', MB_ICONWARNING or MB_OK);
         exit;
      end;
      if MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').IsNull then
      begin
         application.MessageBox(pansichar('Debe seleccionar el precio por unidad') ,'Atencion', MB_ICONWARNING or MB_OK);
         exit;
      end;

   // Comprobamos si no esta marcado consolica y estan escribiendo un descuento
   if ( (not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').IsNull)
        or
        (not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').IsNull)
        or
        (not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').IsNull)
        or
         (not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').IsNull))
        and (not chkFactProdConsolida.Checked) and  ((cufactTypeId = 5) or (cuFactTypeId = 8))
    then
    begin
         application.MessageBox(pansichar('Si no consolida no puede selecionar Descuentos por Consolidaci�n.') ,'Atencion', MB_ICONWARNING or MB_OK);
         exit;
    end;
   //***************
   if  not ( ((not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').IsNull)
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').IsNull
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').IsNull
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').IsNull)
        or
        ( MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').IsNull
            and
          (not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').IsNull)
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').IsNull
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').IsNull)
              or
        ( MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').IsNull
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').IsNull
            and
            (not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').IsNull)
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').IsNull)

             or
        ( MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').IsNull
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').IsNull
            and
            MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').IsNull
            and
            (not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').IsNull))
        or
        ( MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').IsNull
            and
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').IsNull
            and
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').IsNull
            and
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').IsNull)
          )
        then
        begin
          application.MessageBox(pansichar('Solo se puede seleccionar un tipo de descuento') ,'Atencion', MB_ICONWARNING or MB_OK);
         exit;
        end;
      // Comprobamos si se ha producido algun cambio para poder guardar la Exception

      if (not mdadminb.ModificadaExcepcion)
         and
         (not dbChkNoFactProd.Checked)
         and
         ((not chkFactProdConsolida.Checked and chkFactProdConsolida.Enabled )
           or
          (not chkFactProdConsolida.Enabled))
         and
         MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').IsNull
         and
         MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').IsNull
         and
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').IsNull
         and
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').IsNull
         and
         (not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_START_DATE').IsNull)
         and
         (MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_END_DATE').IsNull)
      then
      begin
         application.MessageBox(pansichar('No ha marcado ninguna condicion especial, si desea volver a poner el producto a precios publicos, ponga fecha de baja en esta restricci�n.') ,'Atencion', MB_ICONWARNING or MB_OK);
         result := 2;
         exit;
      end;
   end;
  result := 0;
end;
procedure btnEditProdClick(Form: TFADMINB; Sender: TObject);
begin
  if pgFactProductos.ActivePage = ts_FactProd then
  begin
      if MDADMINB.RxFactProd.IsEmpty then exit;
      if MDADMINB.RxFactProd.FieldByName('INACTIVOS').AsBoolean then
       begin
        MessageDlg('No se pueden modificar exceptiones antiguas', mtWarning, [mbOK], 0);
        exit;
       end;
      // Si estamos en un producto general
      if MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_ID').IsNull then
      begin
          MDADMINB.accion := 'I';
          MDADMINB.RxFactProd.Active := true;
          MDADMINB.RxFactProd.Edit;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_NO_FACTURA').Value := False;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_ALL_SYSTEM').Value := False;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_START_DATE').Value := FormatDateTime('dd/mm/yyyy',now);
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').Value :=  null;
        // Cargamos el id del campo correspondiente
        if cu_admin_id_prod > 0 then
        begin
          MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').Value := cu_admin_id_prod;
          MDADMINB.RxFactProd.FieldByName('CU_cust_admin_name').Value :=  edbusRazonSocialBus.text;
        end;

        if cu_chain_id_prod > 0 then
        begin
          MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').Value := functions.CBoxGetSelCodigo(cbBusCadenaFactProd);
          MDADMINB.RxFactProd.FieldByName('CU_CHAIN_NAME').Value := cbBusCadenaFactProd.Text;
        end;
    //    if trim(cbBusAsociacionFactProd.Text) <> '' then
        if cu_association_id_prod > 0 then
        begin
          MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').Value := functions.CBoxGetSelCodigo(cbBusAsociacionFactProd);
          MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_NAME').Value := cbBusAsociacionFactProd.Text;
        end;
      end
      else
      begin
        // Si estamos viendo los productos de una razon social y estamos en una restriccion a nivel de cadena o asociacion
        // insertamos una nueva restriccion
        if (cu_admin_id_prod > 0) and ((not MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').IsNull)
          OR (not MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').IsNull))  then
        begin
          MDADMINB.accion := 'I';
          MDADMINB.RxFactProd.Active := true;
          MDADMINB.RxFactProd.Edit;
          MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').Value := null;
          MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_NAME').Value := cbBusAsociacionFactProd.Text;
          MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').Value := null;
          MDADMINB.RxFactProd.FieldByName('CU_CHAIN_NAME').Value := cbBusCadenaFactProd.Text;
          MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').Value := cu_admin_id_prod;
          MDADMINB.RxFactProd.FieldByName('CU_cust_admin_name').Value :=  edbusRazonSocialBus.text;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').Value :=  null;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1BKG').Value :=  null;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_BKGS').Value :=  null;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_PTOS_1TKT').Value :=  null;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_DTO_1PTO_TKTS').Value :=  null;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_ALL_SYSTEM').Value := False;
        end
        else
        // Si estamos en una asociacion y estamos a nivel de cadena insertamos una nueva restriccion.
        if (cu_chain_id_prod > 0) and ((not MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').IsNull))
        then
        begin
          MDADMINB.accion := 'I';
          MDADMINB.RxFactProd.Active := true;
          MDADMINB.RxFactProd.Edit;
          MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').Value := null;
          MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_NAME').Value := cbBusAsociacionFactProd.Text;
          MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').Value := cu_chain_id_prod;
          MDADMINB.RxFactProd.FieldByName('CU_CHAIN_NAME').Value := cbBusCadenaFactProd.Text;
          MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').Value := null;
          MDADMINB.RxFactProd.FieldByName('CU_cust_admin_name').Value :=  edbusRazonSocialBus.text;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').Value :=  null;
          MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_ALL_SYSTEM').Value := False;
        end
        else
        begin
          MDADMINB.RxFactProd.Active := true;
          MDADMINB.RxFactProd.Edit;
          MDADMINB.accion := 'U';
          if MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').IsNull then
            PrioridadProd := 0
          else
           PrioridadProd := MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').AsInteger
        end;
      end;
      DeshabilitarFactProd;
    end
    else
    if pgFactProductos.ActivePage = ts_FactProdNotas then
    begin
      if MDADMINB.RxFactProdNotes.IsEmpty then exit;
      DeshabilitarFactProd;
      mdadminb.RxFactProdNotes.Active := true;
      mdadminb.RxFactProdNotes.Edit;
      mdadminb.RxFactProdNotes.FieldByName('nm_user_1a_id').Value := fadminb.login_id;
      mdadminb.RxFactProdNotes.FieldByName('CU_FACT_DATE_IN').ReadOnly  := False;
      mdadminb.RxFactProdNotes.FieldByName('CU_FACT_DATE_IN').Value := now;
      mdadminb.RxFactProdNotes.FieldByName('CU_FACT_DATE_IN').ReadOnly  := True;
      if cu_admin_id_prod  > 0 then
        mdadminb.RxFactProdNotes.FieldByName('cu_admin_id').Value := cu_admin_id_prod;
      if cu_chain_id_prod  > 0 then
        mdadminb.RxFactProdNotes.FieldByName('cu_chain_id').Value := cu_chain_id_prod;
      if cu_association_id_prod  > 0 then
        mdadminb.RxFactProdNotes.FieldByName('cu_association_id').Value := cu_association_id_prod;
      mdadminb.accion := 'U';
      dgFactProdNotes.ColumnByFieldName('CU_FACT_DATE_IN').ReadOnly := true;
      dgFactProdNotes.ColumnByFieldName('NM_USER_NAME').ReadOnly := true;
      dgFactProdNotes.SetFocus;
      dgFactProdNotes.ColumnByFieldName('CU_FACT_NOTES_PTO').Field.FocusControl;
      dgFactProdNotes.ReadOnly := false;
      dgFactProdNotes.Options := [dgEditing,dgAlwaysShowEditor,dgTitles,dgIndicator,dgColumnResize,dgColLines,dgRowLines,dgTabs,dgAlwaysShowSelection,dgConfirmDelete,dgCancelOnExit];
      btnSalvarFactProd.Visible := true;
      btnCancelFactProd.Visible := true;
    end;
end;

procedure btnSalvarFactProdClick(Form: TFADMINB; Sender: TObject);
begin
  if pgFactProductos.ActivePage = ts_FactProd then
  begin
    case beforeGuardarFactProd of
     0 : begin  // OK
        MDADMINB.RxFactProd.post;
        MDADMINB.accion := '';
        HabilitarFactProd;
        btnBuscarFactProdClick(btnBuscarFactProd);
        end;
     2: begin
        btnCancelFactProdClick(btnCancelFactProd);
        btnEditProdClick(btnEditProd);
        end;
     else exit;
     end;
  end
  else
  if pgFactProductos.ActivePage = ts_FactProdNotas then
  begin
    mdadminb.GrabandoNotas := true;
    MDADMINB.RxFactProdNotes.post;
    MDADMINB.accion           := '';
    HabilitarFactProd;
    btnSalvarFactProd.Visible := false;
    btnCancelFactProd.Visible := false;
    dgFactProdNotes.ReadOnly  := true;
    MDADMINB.CargarFacturaProductosNotas (chkFactProdAntiguas.Checked,0,0,cu_admin_id_prod,cu_chain_id_prod,cu_association_id_prod);
    dgFactProdNotes.Options :=  [dgAlwaysShowEditor,dgTitles,dgIndicator,dgColumnResize,dgColLines,dgRowLines,dgTabs,dgAlwaysShowSelection,dgConfirmDelete,dgCancelOnExit];
    dgFActProdNotes.SetFocus;;
  end;
   mdadminb.GrabandoNotas := false;
end;
procedure btnCancelFactProdClick(Form: TFADMINB; Sender: TObject);
begin
  if pgFactProductos.ActivePage = ts_FactProd then
  begin
    MDADMINB.RxFactProd.Cancel;
    MDADMINB.accion := '';
    CBoxLookUp(cbTipoUnidadFactProd, MDADMINB.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').AsString);
    cbTipoUnidadFactProdChange(FADMINB.cbTipoUnidadFactProd);
    HabilitarFactProd;
    //* Ponemos la prioridad que se haya asignado en caso de cambiarse.
    if not MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_ID').IsNull then
    begin
    MDADMINB.RxFactProd.AfterPost := nil;
    MDADMINB.RxFactProd.Edit;
      if PrioridadProd > 0 then
           MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').value := PrioridadProd
      else MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').value :=  null;
      MDADMINB.RxFactProd.AfterPost := MDADMINB.RxFactProdAfterPost;
    end;
  end
  else
  if pgFactProductos.ActivePage = ts_FactProdNotas then
  begin
    if MDADMINB.RxFactProdNotes.state in [dsInsert,dsEdit] then
       MDADMINB.RxFactProdNotes.Cancel;
    MDADMINB.accion           := '';
    HabilitarFactProd;
    dgFactProdNotes.ReadOnly  := true;
    dgFactProdNotes.Options :=  [dgAlwaysShowEditor,dgTitles,dgIndicator,dgColumnResize,dgColLines,dgRowLines,dgTabs,dgAlwaysShowSelection,dgConfirmDelete,dgCancelOnExit];
    dgFActProdNotes.SetFocus;
    dgFactProdNotes.ColumnByFieldName('CU_FACT_NOTES_PTO').Field.FocusControl;
    btnSalvarFactProd.Visible := false;
    btnCancelFactProd.Visible := false;
  end;
  mdadminb.GrabandoNotas := false;
end;

procedure btnLimpiarFactProdClick(Form: TFADMINB; Sender: TObject);
begin
  cu_admin_id_prod       := 0;
  cu_chain_id_prod       := 0;
  cu_association_id_prod := 0;
  MDADMINB.RxFactProd.EmptyTable;
  MDADMINB.RxFactProdHist.EmptyTable;
  MDADMINB.RxFactProdNotes.EmptyTable;
  dgFactProdNotes.Refresh;
  LimpiarControles(pnFactBus);
  chkFactProdAntiguas.Checked := false;
  ts_factProdNotas.Highlighted := false;
  lbFactProd.Visible := false;
  lbFactName.Caption := '';
end;

procedure btnSeleccionarRazonSocialClick(Form: TFADMINB; Sender: TObject);
var
  s: string;
  admin_id : integer;
begin
  cu_admin_id_prod := 0;
  calladchain(cu_admin_id_prod, 0, edbusRazonSocialBus.text, s,cu_admin_id_prod);
  admin_id := cu_admin_id_prod;
  btnLimpiarFactProdClick(btnLimpiarFactProd);
  // Recuperamos el valor despues de limpiar
  cu_admin_id_prod := admin_id;
  edbusRazonSocialBus.Text := s;
  btnBuscarFactProdClick(btnBuscarFactProd);
end;

procedure HabilitarRevistaSavia(Form: TFADMINB);
begin
  begin
    pnDatosRevista.Enabled := true;
    btnRecibeRevistaEdit.Visible := false;
    btnRecibeRevistaSave.Visible := true;
    btnRecibeRevistaCancel.Visible := true;
  end;
end;

procedure DeshabilitarRevistaSavia(Form: TFADMINB);
begin
  pnDatosRevista.Enabled := false;
  btnRecibeRevistaEdit.Visible := true;
  btnRecibeRevistaSave.Visible := false;
  btnRecibeRevistaCancel.Visible := false;
end;

procedure btnRecibeRevistaEditClick(Form: TFADMINB; Sender: TObject);
begin
  if (MDADMINB.spa_admin_busq.Active) then
    if (MDADMINB.spa_admin_busq.RecordCount >0 ) then
      HabilitarRevistaSavia
    else
    begin
      MessageDlg('Selecciona primero una razon social', mtWarning, [mbOK], 0);
      exit;
    end;
end;

procedure btnRecibeRevistaSaveClick(Form: TFADMINB; Sender: TObject);
begin
    MDADMINB.GrabarRecibeRevista(self.cu_admin_id,login_id,chkRecibeRevista.Checked);

   DeshabilitarRevistaSavia
end;

procedure btnRecibeRevistaCancelClick(Form: TFADMINB; Sender: TObject);
begin
  DeshabilitarRevistaSavia;
end;

// Facturacion selection handlers
procedure cbFacturacionRSSelect(Form: TFADMINB; Sender: TObject);
begin

   FADMINB.sistema_obligatorio :=   MDADMINB.EsObligatorioSistema(MDADMINB.RxCu_Chains.FieldByName('CU_FACT_TYPE_ID').AsInteger);
   if FADMINB.sistema_obligatorio then FADMINB.cbSistemas.Color := clYellow
   else FADMINB.cbSistemas.Color := clWindow;
   CargarComboSistemaRazonSocial(true);
end;

procedure cbSistemaRSSelect(Form: TFADMINB; Sender: TObject);
var
   facttypeid :integer;
  oficprodid : integer;
  factoficprodid : integer;
begin
  facttypeid := strtointdef(CBoxGetSelCodigo(cbFacturacionRS),0);

  oficprodid := strtointdef(CBoxGetSelCodigo(cbSistemaRS),0);
  factoficprodid := MDADMINB.GetFactOficProdId(facttypeid,oficprodid);
  if factoficprodid > 0 then
  begin
    FacturacionRazonSocial.CU_FACT_OFIC_PROD_ID :=       factoficprodid;
  end
  else     FacturacionRazonSocial.CU_FACT_OFIC_PROD_ID :=   0;
end;
end.