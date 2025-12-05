unit ADMINB_Events2;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, StdCtrls, Menus, ExtCtrls, DBCtrls, Buttons, db, dbtables,
  ComCtrls, Mask, udadminb, ADOdb, Variants, Functions, ToolEdit, RXDBCtrl,
  DbAGrids, UADCHAIN, dagTmplt, UASOC, RxMemDS, ToolWin, Clipbrd, uCambiarPrioridad,
  uExcelFact, uCMSPanelWebPermit, RxDBComb, ImgList, InvokeRegistry, Rio, SOAPHTTPClient,
  ShellAPI, RxQuery, XSBuiltIns, StrUtils, SHDocVw, MSHTML, uwsGeneralExtranet,
  DragDrop, DropTarget, DragDropInternet, DragDropFile, ComObj, CopyPaste, MapiDefs;

// Gestionnaires d'événements pour les recherches et filtres
procedure edbusRazonSocialBusKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
procedure cbBusAsociacionFactProdChange(Form: TForm; Sender: TObject);
procedure dbProdCantGratuitaKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dbProdMaximoKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dbProdMinimoKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dbProdPrecioPrimeraUnidadKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dbProdPrecioUnidadKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dbProdCantGratuitaChange(Form: TForm; Sender: TObject);
procedure cbTipoUnidadFactProdChange(Form: TForm; Sender: TObject);
procedure dbProdMaximoChange(Form: TForm; Sender: TObject);
procedure dbProdMinimoChange(Form: TForm; Sender: TObject);
procedure dbProdPrecioPrimeraUnidadChange(Form: TForm; Sender: TObject);
procedure dbProdPrecioUnidadChange(Form: TForm; Sender: TObject);
procedure dbChkNoFactProdClick(Form: TForm; Sender: TObject);
procedure cbBusCadenaFactProdChange(Form: TForm; Sender: TObject);
procedure edbusRazonSocialBusExit(Form: TForm; Sender: TObject);
procedure edbusRazonSocialBusKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure btnFactProdPrioridadClick(Form: TForm; Sender: TObject);

// Gestionnaires d'événements pour les champs de remise
procedure dbDto1PtoTktsChange(Form: TForm; Sender: TObject);
procedure dbDtoPtos1TktChange(Form: TForm; Sender: TObject);
procedure dbDto1PtoBkgsChange(Form: TForm; Sender: TObject);
procedure dbDtoPtos1BkgChange(Form: TForm; Sender: TObject);
procedure dbDto1PtoTktsKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
procedure dbDtoPtos1TktKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
procedure dbDto1PtoBkgsKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
procedure dbDtoPtos1BkgKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);

// Gestionnaires d'événements pour les grilles de données
procedure dbCadenasKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dbAsocKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dbFactProdRazonSocialKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure db_FactProdDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
procedure db_FactProdKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure cbTipoUnidadFactProdSelect(Form: TForm; Sender: TObject);
procedure cbBusCadenaFactProdKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure dbAsocTitleClick(Form: TForm; Column: TColumn);
procedure dbCadenasTitleClick(Form: TForm; Column: TColumn);

// Gestionnaires d'événements pour les sélections et combos
procedure cbSistemasAsocSelect(Form: TForm; Sender: TObject);
procedure cbFacturacionAsocSelect(Form: TForm; Sender: TObject);
procedure cb_admin_cadenaKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure cb_admin_cadenaDropDown(Form: TForm; Sender: TObject);
procedure cbCadenaAcManagerChange(Form: TForm; Sender: TObject);
procedure cbBusAsociacionesKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure cbBusCadenaKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure btnBuscarAsocClick(Form: TForm; Sender: TObject);
procedure btnBuscarCadenaClick(Form: TForm; Sender: TObject);
rocedure btnSeleccionarRazonClick(Form: TForm; Sender: TObject);
procedure cbSistemasSelect(Form: TForm; Sender: TObject);

implementation

uses ADMINB, IMPORT, srvDocuware;

// Implémentation des gestionnaires d'événements pour les recherches et filtres
procedure edbusRazonSocialBusKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  with Form as TFADMINB do
  begin
    if not SoloUnCampoBusqueda then
    begin
      cu_admin_id_prod := 0;
      cu_association_id_prod := 0;
      cu_chain_id_prod := 0;
      cbBusCadenaFactProd.ItemIndex := -1;
      cbBusCadenaFactProd.Text := '';
      cbBusCadenaFactProd.Color := clWindow;
      cbBusAsociacionFactProd.ItemIndex := -1;
      cbBusAsociacionFactProd.Text := '';
      cbBusAsociacionFactProd.Color := clWindow;
      UDADMINB.MDADMINB.RxFactProd.EmptyTable;
      UDADMINB.MDADMINB.RxFactProdHist.EmptyTable;
      UDADMINB.MDADMINB.RxFactProdNotes.EmptyTable;
      ts_factProdNotas.Highlighted := false;
      lbFactProd.Visible := false;
    end;
  end;
end;

procedure cbBusAsociacionFactProdChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if tComboBox(Sender).Text <> '' then
      tComboBox(Sender).Color := clYellow
    else
      tComboBox(Sender).Color := clWindow;

    cu_admin_id_prod := 0;
    cu_association_id_prod := 0;
    cu_chain_id_prod := 0;
    cbBusCadenaFactProd.ItemIndex := -1;
    cbBusCadenaFactProd.Text := '';
    cbBusCadenaFactProd.Color := clWindow;
    edBusRazonSocialBus.Text := '';
    UDADMINB.MDADMINB.RxFactProd.EmptyTable;
    UDADMINB.MDADMINB.RxFactProdHist.EmptyTable;
    UDADMINB.MDADMINB.RxFactProdNotes.EmptyTable;
    ts_factProdNotas.Highlighted := false;
    lbFactProd.Visible := false;
  end;
end;

procedure dbProdCantGratuitaKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.mdadminb.RxFactProd.State <> dsBrowse then
      if Key = #27 then
      begin
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_GRATUITA').Value :=
          UDADMINB.mdadminb.RecuperaInteger('CP_SYSUSE_CODE', 'CP_SYSUSE_QTY_GRATUITA', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_GRATUITA').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_GRATUITA').value := null;
      end;
  end;
end;

procedure dbProdMaximoKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.mdadminb.RxFactProd.State <> dsBrowse then
      if Key = #27 then
      begin
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MAX').Value :=
          UDADMINB.mdadminb.RecuperaInteger('CP_SYSUSE_CODE', 'CP_SYSUSE_QTY_MAX', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MAX').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MAX').value := null;
      end;
  end;
end;

procedure dbProdMinimoKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.mdadminb.RxFactProd.State <> dsBrowse then
      if Key = #27 then
      begin
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MIN').Value :=
          UDADMINB.mdadminb.RecuperaInteger('CP_SYSUSE_CODE', 'CP_SYSUSE_QTY_MIN', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MIN').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MIN').value := null;
      end;
  end;
end;

procedure dbProdPrecioPrimeraUnidadKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.mdadminb.RxFactProd.State <> dsBrowse then
      if Key = #27 then
      begin
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').Value :=
          UDADMINB.mdadminb.RecuperaDouble('CP_SYSUSE_CODE', 'CP_SYSUSE_PRICE_FIRST_UNIT', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').value := null;
      end;
  end;
end;

procedure dbProdPrecioUnidadKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.mdadminb.RxFactProd.State <> dsBrowse then
      if Key = #27 then
      begin
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').Value :=
          UDADMINB.mdadminb.RecuperaDouble('CP_SYSUSE_CODE', 'CP_SYSUSE_PRICE_UNIT', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').value := null;
      end;
  end;
end;

procedure dbProdCantGratuitaChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    CambiarColorDbEdit(Form, Sender, 'CP_SYSUSE_QTY_GRATUITA', true);
  end;
end;

procedure cbTipoUnidadFactProdChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    CambiarColorDbEdit(Form, Sender, 'CU_FACT_TIPO_UNIT_ID', true);
  end;
end;

procedure dbProdMaximoChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    CambiarColorDbEdit(Form, Sender, 'CP_SYSUSE_QTY_MAX', true);
  end;
end;

procedure dbProdMinimoChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    CambiarColorDbEdit(Form, Sender, 'CP_SYSUSE_QTY_MIN', true);
  end;
end;

procedure dbProdPrecioPrimeraUnidadChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    CambiarColorDbEdit(Form, Sender, 'CP_SYSUSE_PRICE_FIRST_UNIT', false);
  end;
end;

procedure dbProdPrecioUnidadChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    CambiarColorDbEdit(Form, Sender, 'CP_SYSUSE_PRICE_UNIT', false);
  end;
end;

procedure dbChkNoFactProdClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if NOT (UDADMINB.mdadminb.RxFactProd.State = dsBrowse) then
      // Recupera los valores de la tabla maestra
      if not dbChkNoFactProd.Checked then
      begin
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').Value :=
          UDADMINB.mdadminb.RecuperaInteger('CP_SYSUSE_CODE', 'CU_FACT_TIPO_UNIT_ID', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').value = -1 then
        begin
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').value := null;
          cbTipoUnidadFactProd.ItemIndex := -1;
          cbTipoUnidadFactProd.Text := '';
        end
        else
        begin
          CBoxLookUp(cbTipoUnidadFactProd, UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').AsString);
        end;
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').Value :=
          UDADMINB.mdadminb.RecuperaDouble('CP_SYSUSE_CODE', 'CP_SYSUSE_PRICE_UNIT', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').value := null;

        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').Value :=
          UDADMINB.mdadminb.RecuperaDouble('CP_SYSUSE_CODE', 'CP_SYSUSE_PRICE_FIRST_UNIT', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').value := null;

        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MIN').Value :=
          UDADMINB.mdadminb.RecuperaInteger('CP_SYSUSE_CODE', 'CP_SYSUSE_QTY_MIN', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MIN').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MIN').value := null;

        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MAX').Value :=
          UDADMINB.mdadminb.RecuperaInteger('CP_SYSUSE_CODE', 'CP_SYSUSE_QTY_MAX', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MAX').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MAX').value := null;

        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_GRATUITA').Value :=
          UDADMINB.mdadminb.RecuperaInteger('CP_SYSUSE_CODE', 'CP_SYSUSE_QTY_GRATUITA', UDADMINB.mdadminb.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString);
        if UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_GRATUITA').value = -1 then
          UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_GRATUITA').value := null;
      end
      else
      begin
        // Pone todos los campos a vacio
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').value := null;
        cbTipoUnidadFactProd.ItemIndex := -1;
        cbTipoUnidadFactProd.Text := '';
        cbTipoUnidadFactProdChange(Form, cbTipoUnidadFactProd);
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_UNIT').value := null;
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_PRICE_FIRST_UNIT').value := null;
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_GRATUITA').Value := null;
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MAX').Value := null;
        UDADMINB.mdadminb.RxFactProd.FieldByName('CU_FACT_EXCEP_QTY_MIN').Value := null;
      end;
  end;
end;

procedure cbBusCadenaFactProdChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if tComboBox(Sender).Text <> '' then
      tComboBox(Sender).Color := clYellow
    else
      tComboBox(Sender).Color := clWindow;

    cu_admin_id_prod := 0;
    cu_association_id_prod := 0;
    cu_chain_id_prod := 0;
    cbBusAsociacionFactProd.ItemIndex := -1;
    cbBusAsociacionFactProd.Text := '';
    cbBusAsociacionFactProd.Color := clWindow;
    edBusRazonSocialBus.Text := '';
    UDADMINB.MDADMINB.RxFactProd.EmptyTable;
    UDADMINB.MDADMINB.RxFactProdHist.EmptyTable;
    UDADMINB.MDADMINB.RxFactProdNotes.EmptyTable;
    ts_factProdNotas.Highlighted := false;
    lbFactProd.Visible := false;
  end;
end;

procedure edbusRazonSocialBusExit(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if (sender is Tedit) then
      if Tedit(sender).text <> '' then
        Tedit(sender).color := clyellow
      else
      begin
        Tedit(sender).color := clwindow;
        cu_admin_id_prod := 0;
      end;
    if (sender is TComboBox) then
      if TComboBox(sender).items[TComboBox(sender).itemindex] <> '' then
        TComboBox(sender).color := clyellow
      else
        TComboBox(sender).color := clwindow;
  end;
end;

procedure edbusRazonSocialBusKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    IF Key = #13 then
      btnSeleccionarRazonSocialClick(btnSeleccionarRazonSocial);
    IF Key = #27 then
    begin
      tedit(sender).clear;
      cu_admin_id_prod := 0;
    end;
    if Tedit(sender).text <> '' then
      Tedit(sender).color := clyellow
    else
    begin
      Tedit(sender).color := clwindow;
      cu_admin_id_prod := 0;
    end;
  end;
end;

procedure btnFactProdPrioridadClick(Form: TForm; Sender: TObject);
var
  frm: uCambiarPrioridad.TfrmCambiarPrioridad;
  cu_cust_id, cu_admin_id, cu_chain_id, cu_association_id: integer;
begin
  with Form as TFADMINB do
  begin
    frm := TfrmCambiarPrioridad.Create(0, cu_admin_id_prod, cu_chain_id_prod, cu_association_id_prod, Form);

    if UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').IsNull then
    begin
      // Si hay algun campo relleno   y es nuevo
      if TieneDescuento then
      begin
        cu_cust_id := 0;
        cu_admin_id := 0;
        cu_chain_id := 0;
        cu_association_id := 0;
        if not UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_CUST_ID').IsNull then
          cu_cust_id := UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_CUST_ID').AsInteger;
        if not UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').IsNull then
          cu_admin_id := UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').AsInteger;
        if not UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').IsNull then
          cu_chain_id := UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_CHAIN_ID').AsInteger;
        if not UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').IsNull then
          cu_association_id := UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_ASSOCIATION_ID').AsInteger;

        UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := frm.AnadirProducto(UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_ID').AsInteger,
          UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString,
            UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_SYSUSE_CODE').AsString, cu_cust_id, cu_admin_id, cu_chain_id, cu_association_id);
        if frm.ShowModal = mrCancel then
          if PrioridadProd > 0 then
            UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := PrioridadProd
          else
            UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := null;
      end;
    end
    else
      frm.ShowModal;
    if not UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').IsNull then
      PrioridadProd := UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_PRIORITY').AsInteger
    else
      PrioridadProd := 0;
    frm.Destroy;
  end;
end;

// Implémentation des gestionnaires d'événements pour les champs de remise
procedure dbDto1PtoTktsChange(Form: TForm; Sender: TObject);
begin
  // Rien à faire
end;

procedure dbDtoPtos1TktChange(Form: TForm; Sender: TObject);
begin
  // Rien à faire
end;

procedure dbDto1PtoBkgsChange(Form: TForm; Sender: TObject);
begin
  // Rien à faire
end;

procedure dbDtoPtos1BkgChange(Form: TForm; Sender: TObject);
begin
  // Rien à faire
end;

procedure dbDto1PtoTktsKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  with Form as TFADMINB do
  begin
    if trim(dbDto1PtoTkts.Text) <> '' then
    begin
      lbDto1PtoTkts.Caption := 'Dto. de 1 ' + trim(UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString) + ' por cada ' + dbDto1PtoTkts.Text + ' Tickets';
      lbDto1PtoTkts.Font.Style := [fsBold];
    end
    else
    begin
      lbDto1PtoTkts.Caption := ' Dto. de 1 ' + trim(UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString) + ' por cada 0 Tickets';
      lbDto1PtoTkts.Font.Style := [];
    end;
    btnFactProdPrioridad.Enabled := TieneDescuento;
  end;
end;

procedure dbDtoPtos1TktKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  with Form as TFADMINB do
  begin
    if trim(dbDtoPtos1Tkt.Text) <> '' then
    begin
      lbDtoPtos1Tkt.Caption := 'Dto. de ' + dbDtoPtos1Tkt.Text + ' ' + trim(UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString) + ' por cada Ticket';
      lbDtoPtos1Tkt.font.Style := [fsBold];
    end
    else
    begin
      lbDtoPtos1Tkt.Caption := 'Dto. de 0 ' + trim(UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString) + ' por cada Ticket';
      lbDtoPtos1Tkt.font.Style := [];
    end;
    btnFactProdPrioridad.Enabled := TieneDescuento;
  end;
end;

procedure dbDto1PtoBkgsKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  with Form as TFADMINB do
  begin
    if trim(dbDto1PtoBkgs.Text) <> '' then
    begin
      lbDto1PtoBkgs.Caption := 'Dto. de 1 ' + trim(UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString) + ' por cada ' + dbDto1PtoBkgs.Text + ' Bookings';
      lbDto1PtoBkgs.font.Style := [fsbold];
    end
    else
    begin
      lbDto1PtoBkgs.Caption := ' Dto. de 1 ' + trim(UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString) + ' por cada 0 Bookings';
      lbDto1PtoBkgs.font.Style := [];
    end;
    btnFactProdPrioridad.Enabled := TieneDescuento;
  end;
end;

procedure dbDtoPtos1BkgKeyUp(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  with Form as TFADMINB do
  begin
    if trim(dbDtoPtos1Bkg.Text) <> '' then
    begin
      lbdtoPTOS1BKG.Caption := 'Dto. de ' + dbDtoPtos1Bkg.Text + ' ' + trim(UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString) + ' por cada Booking';
      lbdtoPTOS1BKG.Font.Style := [fsBold];
    end
    else
    begin
      lbdtoPTOS1BKG.Caption := 'Dto. de 0 ' + trim(UDADMINB.MDADMINB.RxFactProd.FieldByName('CP_SYSUSE_NAME').AsString) + ' por cada Booking';
      lbdtoPTOS1BKG.Font.Style := [];
    end;
    btnFactProdPrioridad.Enabled := TieneDescuento;
  end;
end;

// Implémentation des gestionnaires d'événements pour les grilles de données
procedure dbCadenasKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if key = #17 then
    begin
      tdbaltgrid(sender).ColumnByFieldName('CU_CHAIN_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_CHAIN_ID').Visible;
    end;
  end;
end;

procedure dbAsocKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if key = #17 then
    begin
      tdbaltgrid(sender).ColumnByFieldName('CU_ASSOCIATION_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_ASSOCIATION_ID').Visible;
    end;
  end;
end;

procedure dbFactProdRazonSocialKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if (UDADMINB.MDADMINB.dsFactProd.State <> dsBrowse) and (Key = #27) then
    begin
      UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_ADMIN_ID').Value := null;
      UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_CUST_ADMIN_NAME').Value := null;
    end;
  end;
end;

procedure db_FactProdDrawColumnCell(Form: TForm; Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.MDADMINB.RxFactProd.FieldByName('INACTIVOS').AsBoolean then
    begin
      TDBGrid(sender).Canvas.Brush.Style := bsSolid;
      tdbgrid(sender).Canvas.Font.Style := [fsStrikeOut];
    end
    else
    begin
      TDBGrid(sender).Canvas.Brush.Style := bsSolid;
      tdbgrid(sender).Canvas.Font.Style := [];
    end;
    if DataCol = 6 then
    begin
      // Cuatrimestral productos mensuales o Anual Productos Mensuales
      if ((cufactTypeId = 5) or (cuFactTypeId = 8)) and UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_EXCEP_CONSOLIDA').AsBoolean
        and not UDADMINB.MDADMINB.ModificadaExcepcion then
      begin
        TDBGrid(sender).Canvas.Brush.Color := colorConsolida;
        tdbgrid(sender).Canvas.Font.Color := clBlack;
      end
      else if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_CUST_ID').isnull then
        TDBGrid(sender).Canvas.Brush.Color := colorAgencia
      else if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_ADMIN_ID').isnull then
      begin
        TDBGrid(sender).Canvas.Brush.Color := colorRazonSocial;
      end
      else if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_CHAIN_ID').isnull then
        TDBGrid(sender).Canvas.Brush.Color := colorCadena
      else if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_ASSOCIATION_ID').isnull then
      begin
        TDBGrid(sender).Canvas.Brush.Color := colorAsociacion;
      end
      else if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_FACT_PTOS_ONLY').AsBoolean then
      begin
        TDBGrid(sender).Canvas.Brush.Color := colorConsolida;
        tdbgrid(sender).Canvas.Font.Color := clBlack;
      end;
    end;
    TDBAltGrid(Sender).DefaultDrawColumnCell(rect, DataCol, Column, State);
  end;
end;

procedure db_FactProdKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    // Se muestra clave primaria y claves externas de bases de datos.  con Control + Q
    if key = #17 then
    begin
      tdbaltgrid(sender).ColumnByFieldName('CU_FACT_EXCEP_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_FACT_EXCEP_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_CUST_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_CUST_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_ADMIN_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_ADMIN_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_CHAIN_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_CHAIN_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_ASSOCIATION_ID').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_ASSOCIATION_ID').Visible;
      tdbaltgrid(sender).ColumnByFieldName('CU_SYSUSE_CODE').Visible := not tdbaltgrid(sender).ColumnByFieldName('CU_SYSUSE_CODE').Visible;
    end;
  end;
end;

procedure cbTipoUnidadFactProdSelect(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if UDADMINB.MDADMINB.dsFactProd.State <> dsBrowse then
    begin
      if trim(cbTipoUnidadFactProd.Text) <> '' then
        UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').Value := functions.CBoxGetSelCodigo(cbTipoUnidadFactProd)
      else
        UDADMINB.MDADMINB.RxFactProd.FieldByName('CU_FACT_TIPO_UNIT_ID').Value := null;
    end;
    CambiarColorDbEdit(Form, Sender, 'CU_FACT_TIPO_UNIT_ID', true);
  end;
end;

procedure cbBusCadenaFactProdKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if Key = #27 then
      tComboBox(Sender).ItemIndex := -1;
    IF Key = #13 then
      btnBuscarFactProdClick(btnBuscarFactProd);

    if tComboBox(Sender).Text <> '' then
      tComboBox(Sender).Color := clYellow
    else
      tComboBox(Sender).Color := clWindow;
  end;
end;

procedure dbAsocTitleClick(Form: TForm; Column: TColumn);
begin
  with Form as TFADMINB do
  begin
    Screen.Cursor := crHourGlass;
    Ordenar(dbAsoc, TDagColumn(Column));
    Screen.Cursor := crDefault;
  end;
end;

procedure dbCadenasTitleClick(Form: TForm; Column: TColumn);
begin
  with Form as TFADMINB do
  begin
    Screen.Cursor := crHourGlass;
    Ordenar(dbCadenas, TDagColumn(Column));
    Screen.Cursor := crDefault;
  end;
end;

// Implémentation des gestionnaires d'événements pour les sélections et combos
procedure cbSistemasAsocSelect(Form: TForm; Sender: TObject);
var
  facttypeid: integer;
  oficprodid: integer;
  factoficprodid: integer;
begin
  with Form as TFADMINB do
  begin
    facttypeid := strtointdef(CBoxGetSelCodigo(cbFacturacionAsoc), 0);
    oficprodid := strtointdef(CBoxGetSelCodigo(cbSistemasAsoc), 0);
    if trim(cbSistemasAsoc.Text) <> '' then
    begin
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_OFIC_PROD_NAME').Value := trim(cbSistemasAsoc.Text);
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_OFIC_PROD_ID').Value := strToInt(CBoxGetSelCodigo(cbSistemasAsoc));
    end
    else
    begin
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_OFIC_PROD_NAME').Value := null;
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_OFIC_PROD_ID').Value := null;
    end;

    factoficprodid := UDADMINB.MDADMINB.GetFactOficProdId(facttypeid, oficprodid);
    if factoficprodid > 0 then
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_FACT_OFIC_PROD_ID').Value := factoficprodid
    else
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_FACT_OFIC_PROD_ID').Value := null;
  end;
end;

procedure cbFacturacionAsocSelect(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if trim(cbFacturacionAsoc.Text) <> '' then
    begin
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_FACT_TYPE_NAME').Value := trim(cbFacturacionAsoc.Text);
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_FACT_TYPE_ID').Value := strToInt(CBoxGetSelCodigo(cbFacturacionAsoc));
    end
    else
    begin
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_FACT_TYPE_NAME').Value := null;
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_FACT_TYPE_ID').Value := null;
    end;

    sistema_obligatorio := UDADMINB.MDADMINB.EsObligatorioSistema(UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_FACT_TYPE_ID').AsInteger);
    if sistema_obligatorio then
      cbSistemasAsoc.Color := clYellow
    else
      cbSistemasAsoc.Color := clWindow;
    CargarComboSistemaAsoc(true);
  end;
end;

procedure cb_admin_cadenaKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if key = #27 then
      modifi := true;
  end;
end;

procedure cb_admin_cadenaDropDown(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    setparamsAdo('SPR_CU_CHAINS', UDADMINB.mdadminb.spa1);
    UDADMINB.mdadminb.spa1.Parameters.ParamByName('@a_all').Value := 0;
    CBoxDropDownAllSpField(cb_admin_cadena, UDADMINB.mdadminb.spa1, 0, 2);
  end;
end;

procedure cbCadenaAcManagerChange(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if (UDADMINB.MDADMINB.RxCu_Chains.State = dsEdit) OR (UDADMINB.MDADMINB.RxCu_Chains.State = dsInsert) then
    begin
      if cbCadenaAcManager.Text <> '' then
        UDADMINB.MDADMINB.RxCu_Chains.FieldByName('NM_USERS_1A_ID_MANAGER').Value := Cboxgetselcodigo(cbCadenaAcManager)
      else
        UDADMINB.MDADMINB.RxCu_Chains.FieldByName('NM_USERS_1A_ID_MANAGER').Value := null;
    end;
   end;
end;

procedure cbBusAsociacionesKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if Key = #27 then
      tComboBox(Sender).ItemIndex := -1;
    IF Key = #13 then
      btnBuscarAsocClick(cbBusAsociaciones);

    if tComboBox(Sender).Text <> '' then
      tComboBox(Sender).Color := clYellow
    else
      tComboBox(Sender).Color := clWindow;
  end;
end;

procedure cbBusCadenaKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if Key = #27 then
      tComboBox(Sender).ItemIndex := -1;
    IF Key = #13 then
      btnBuscarCadenaClick(btnBuscarCadena);
    if tComboBox(Sender).Text <> '' then
      tComboBox(Sender).Color := clYellow
    else
      tComboBox(Sender).Color := clWindow;
  end;
end;

procedure btnBuscarAsocClick(Form: TForm; Sender: TObject);
var
  cu_association_id: integer;
  cu_ofic_prod_id, cu_fact_type_id, nm_user_1a_id: integer;
begin
  with Form as TFADMINB do
  begin
    cu_ofic_prod_id := StrToIntDef(CBoxGetSelCodigo(cbBusSistemasAsoc), 0);
    cu_fact_type_id := StrToIntDef(CBoxGetSelCodigo(cbBusFacturacionAsoc), 0);
    cu_association_id := StrToIntDef(CBoxGetSelCodigo(cbBusAsociaciones), 0);
    nm_user_1a_id := StrToIntDef(CBoxGetSelCodigo(cbBusAsocAccountManager), 0);
    if chkBusAsociacionesVivas.Checked then
      UDADMINB.MDADMINB.CargarAsociaciones(4, cu_association_id, cu_ofic_prod_id, cu_fact_type_id, nm_user_1a_id)
    else
      UDADMINB.MDADMINB.CargarAsociaciones(0, cu_association_id, cu_ofic_prod_id, cu_fact_type_id, nm_user_1a_id);
  end;
end;

procedure btnBuscarCadenaClick(Form: TForm; Sender: TObject);
var
  cu_chain_id: integer;
  cu_ofic_prod_id, cu_fact_type_id: integer;
  nm_user_1a_id: integer;
begin
  with Form as TFADMINB do
  begin
    cu_chain_id := StrToIntDef(CBoxGetSelCodigo(cbBusCadena), 0);
    cu_ofic_prod_id := StrToIntDef(CBoxGetSelCodigo(cbBusSistema), 0);
    cu_fact_type_id := StrToIntDef(CBoxGetSelCodigo(cbBusFacturacion), 0);
    nm_user_1a_id := StrToIntDef(CBoxGetSelCodigo(cbBusCadenaAccManager), 0);
    if chkBusCadenasVivas.Checked then
      UDADMINB.MDADMINB.CargarCadenas(4, cu_chain_id, 0, cu_ofic_prod_id, cu_fact_type_id, nm_user_1a_id)
    else
      UDADMINB.MDADMINB.CargarCadenas(1, cu_chain_id, 0, cu_ofic_prod_id, cu_fact_type_id, nm_user_1a_id);
  end;
end;

procedure btnSeleccionarRazonClick(Form: TForm; Sender: TObject);
var
  s: string;
begin
  with Form as TFADMINB do
  begin
    IF UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_ADMIN_ID').IsNull then
      cu_admin_id := 0
    else
      cu_admin_id := UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_ADMIN_ID').AsInteger;
    calladchain(cu_admin_id, 0, s, cu_admin_name, cu_admin_id);
    if cu_admin_id = 0 then
    begin
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_ADMIN_ID').Value := null;
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_CUST_ADMIN_NAME').Value := null;
    end
    else
    begin
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_ADMIN_ID').Value := cu_admin_id;
      UDADMINB.MDADMINB.RxCu_Asoc.FieldByName('CU_CUST_ADMIN_NAME').Value := cu_admin_name;
    end;
  end;
end;

procedure cbSistemasSelect(Form: TForm; Sender: TObject);
var
  facttypeid: integer;
  oficprodid: integer;
  factoficprodid: integer;
begin
  with Form as TFADMINB do
  begin
    facttypeid := strtointdef(CBoxGetSelCodigo(cbFacturacion), 0);
    oficprodid := strtointdef(CBoxGetSelCodigo(cbSistemas), 0);
    if trim(cbSistemas.Text) <> '' then
    begin
      UDADMINB.MDADMINB.RxCu_Chains.FieldByName('CU_OFIC_PROD_NAME').Value := trim(cbSistemas.Text);
      UDADMINB.MDADMINB.RxCu_Chains.FieldByName('CU_OFIC_PROD_ID').Value := strToInt(CBoxGetSelCodigo(cbSistemas));
    end
    else
    begin
      UDADMINB.MDADMINB.RxCu_Chains.FieldByName('CU_OFIC_PROD_NAME').Value := null;
      UDADMINB.MDADMINB.RxCu_Chains.FieldByName('CU_OFIC_PROD_ID').Value := null;
    end;

    factoficprodid := UDADMINB.MDADMINB.GetFactOficProdId(facttypeid, oficprodid);
    if factoficprodid > 0 then
      UDADMINB.MDADMINB.RxCu_Chains.FieldByName('CU_FACT_OFIC_PROD_ID').Value := factoficprodid
    else
      UDADMINB.MDADMINB.RxCu_Chains.FieldByName('CU_FACT_OFIC_PROD_ID').Value := null;
  end;
end;

end.