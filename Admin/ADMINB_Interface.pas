unit ADMINB_Interface;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, StdCtrls, Menus, ExtCtrls, DBCtrls, Buttons, db, dbtables,
  ComCtrls, Mask, udadminb, ADOdb, Variants, Functions, ToolEdit, RXDBCtrl,
  DbAGrids, UADCHAIN, dagTmplt, UASOC, RxMemDS, ToolWin, Clipbrd;

// Procédures de manipulation de l'interface utilisateur
procedure Limpiarpestanas(Form: TForm);
procedure modificado(Form: TForm; Sender: TObject);
procedure e_adminnameExit(Form: TForm; Sender: TObject);
procedure Edit_adaddrEnter(Form: TForm; Sender: TObject);
procedure Edit_adaddrExit(Form: TForm; Sender: TObject);
procedure Edit_adciudadExit(Form: TForm; Sender: TObject);
procedure CB_adcityExit(Form: TForm; Sender: TObject);
procedure Me_adzipExit(Form: TForm; Sender: TObject);
procedure Me_adzipKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure me_socialzipExit(Form: TForm; Sender: TObject);
procedure me_socialzipKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure ME_accountExit(Form: TForm; Sender: TObject);
procedure edMinimoKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure cbBus_ActividadDropDown(Form: TForm; Sender: TObject);
procedure cbBus_TipoCuentaSelect(Form: TForm; Sender: TObject);
procedure e_GeneralKeyPress(Form: TForm; Sender: TObject; var Key: Char);
procedure CB_GeneralKeyDown(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
procedure pnlBuscaRSocDblClick(Form: TForm; Sender: TObject);
procedure DbGRsocTitleClick(Form: TForm; Column: TColumn);
procedure ColorLocal(Form: TForm; Sender: TObject);
procedure OrdenTitulo(Form: TForm; Column: TColumn);
procedure CheckBox1Click(Form: TForm; Sender: TObject);

// Fonctions utilitaires
function GetFileVersion(AFileName: String): string;
function url_encode(const url: string): string;

implementation

uses ADMINB, IMPORT;

// Implémentation des procédures de manipulation de l'interface utilisateur
procedure Limpiarpestanas(Form: TForm);
var
  i: integer;
  ClassRef: TClass;
begin
  with Form as TFADMINB do
  begin
    for i := 0 to ComponentCount - 1 do
    begin
      if not (Components[i] is Tcontrol) then continue;
      if not panel1.ContainsControl(Tcontrol(Components[i])) then continue;
      ClassRef := (Components[i]).ClassType;
      if ClassRef.ClassNameIs('tedit') then (Components[i] as tedit).clear
      else if ClassRef.ClassNameIs('tmaskedit') then (Components[i] as tmaskedit).clear
      else if ClassRef.ClassNameIs('tmemo') then (Components[i] as tmemo).clear
      else if ClassRef.ClassNameIs('tcombobox') then (Components[i] as tcombobox).itemindex := -1
      else if ClassRef.ClassNameIs('TCheckBox') then (Components[i] as TCheckBox).Checked := false
    end;
  end;
end;

procedure modificado(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    modifi := true;
    if (sender is tcombobox) and (tcombobox(sender).name = 'CB_adcity') and (trim(ME_nif.text) = '')
      and (tcombobox(sender).items[tcombobox(sender).itemindex] = 'ANDORRA') then
      ME_nif.Text := inttostr(round((now - 36525) * 3600 * 24));

    if (sender is TMaskEdit) then
    begin
      TMaskEdit(sender).Modified := false;
    end;
  end;
end;

procedure e_adminnameExit(Form: TForm; Sender: TObject);
begin
  if (sender is Tedit) then
    if Tedit(sender).text <> '' then
      Tedit(sender).color := clyellow
    else
    begin
      Tedit(sender).color := clwindow;
    end;
  if (sender is TComboBox) then
    if TComboBox(sender).items[TComboBox(sender).itemindex] <> '' then
      TComboBox(sender).color := clyellow
    else
      TComboBox(sender).color := clwindow;
end;

procedure Edit_adaddrEnter(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if trim(edit_adaddr.Text) = trim(e_socialaddr.Text) then
      flag_iguales := true
    else
      flag_iguales := false;
  end;
end;

procedure Edit_adaddrExit(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if flag_iguales then
      e_socialaddr.Text := Edit_adaddr.Text;
  end;
end;

procedure Edit_adciudadExit(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if flag_iguales then
      e_socialciu.Text := Edit_adciudad.Text;
  end;
end;

procedure CB_adcityExit(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if flag_iguales then
      cb_socialcity.ItemIndex := CB_adcity.ItemIndex;
  end;
end;

procedure Me_adzipExit(Form: TForm; Sender: TObject);
var
  k: string;
begin
  with Form as TFADMINB do
  begin
    if flag_iguales then
      me_socialzip.Text := Me_adzip.Text;
    if (trim(cb_adcity.Text) <> '') and (trim(Me_adzip.text) <> '') then
    begin
      k := leerkey(pchar(dir + '\tmp\' + 'kcity.key'), pchar(CB_adcity.items[CB_adcity.itemindex]));
      Me_adzip.Text := trim(Me_adzip.Text);
      if ValidaCode(k, Me_adzip.Text, (CBoxGetSelCodigo(cbTipoEd) = '2')) then
      begin
        k := 'CODIGO POSTAL NO VALIDO. PARA CODIGOS DE ESPAÑA SOLO 5 DIGITOS.' + #13 + ' Y PARA CODIGOS FUERA DE ESPAÑA DIGITOS Y GUIONES.';
        MessageDlg(k, mtError, [mbCancel], 0);
      end;
    end;
  end;
end;

procedure Me_adzipKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  if not ((key = #8) or ((key >= '0') and (key <= '9')) or (key = '-')) then
    Key := #0;
end;

procedure me_socialzipExit(Form: TForm; Sender: TObject);
var
  k: string;
begin
  with Form as TFADMINB do
  begin
    if (cb_socialcity.Text <> '') and (trim(Me_socialzip.text) <> '') then
    begin
      k := leerkey(pchar(dir + '\tmp\' + 'kcity.key'), pchar(CB_socialcity.items[CB_socialcity.itemindex]));
      Me_socialzip.Text := trim(Me_socialzip.Text);
      if ValidaCode(k, Me_socialzip.Text, (CBoxGetSelCodigo(cbTipoEd) = '2')) then
      begin
        k := 'CODIGO POSTAL NO VALIDO. PARA CODIGOS DE ESPAÑA SOLO 5 DIGITOS.' + #13 + ' Y PARA CODIGOS FUERA DE ESPAÑA DIGITOS Y GUIONES.';
        MessageDlg(k, mtError, [mbCancel], 0);
      end;
    end;
  end;
end;

procedure me_socialzipKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  if not ((key = #8) or ((key >= '0') and (key <= '9')) or (key = '-')) then
    Key := #0;
end;

procedure ME_accountExit(Form: TForm; Sender: TObject);
var
  k: string;
begin
  with Form as TFADMINB do
  begin
    if (leerkey(pchar(dir + '\tmp\' + 'kcityregion.key'), pchar(cb_socialcity.items[cb_socialcity.itemindex])) <> 'POR')
      and (CB_adcity.items[CB_adcity.itemindex] <> 'ANDORRA') then
      if (not IsOkDCCuenta(trim(ME_account.text))) or (length(trim(Me_account.text)) <> 23) then
      begin
        if ((CBoxGetSelCodigo(cbTipoEd) <> '2')
          or ((CBoxGetSelCodigo(cbTipoEd) = '2') and (Me_account.text <> '    -    -  -           '))) then
        begin
          k := 'Cuenta corriente no válida';
          if (length(trim(Me_account.text)) <> 23) then
            k := k + ', debe contener 20 digitos';
          MessageDlg(k, mtError, [mbCancel], 0);
        end;
      end;
  end;
end;

procedure edMinimoKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  if not ((key = #8) or ((key >= '0') and (key <= '9')) or (key = '-')) then
    Key := #0;
end;

procedure cbBus_ActividadDropDown(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if trim(cbBus_TipoCuenta.Text) <> '' then
      UDADMINB.MDADMINB.CargaComboVisible(UDADMINB.MDAdminb.RxAccountActivity,
        cbBus_Actividad.Items,
        UDADMINB.MDADMINB.RxAccountActivityCRM_ACCOUNT_ACTIVITY_NAME,
        UDADMINB.MDADMINB.RxAccountActivityCRM_ACCOUNT_ACTIVITY_ID,
        UDADMINB.MDADMINB.RxAccountActivityCRM_ACCOUNT_ACTIVITY_VISIBLE,
        0,
        nil,
        UDADMINB.MDADMINB.RxAccountActivityCRM_ACCOUNT_TYPE_ID,
        CBoxGetSelCodigo(cbBus_TipoCuenta))
    else
      cbBus_Actividad.Items.Clear;
  end;
end;

procedure cbBus_TipoCuentaSelect(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    cbBus_Actividad.Text := '';
    cbBus_Actividad.ItemIndex := -1;
    e_adminnameExit(Form, cbBus_Actividad);
  end;
end;

procedure e_GeneralKeyPress(Form: TForm; Sender: TObject; var Key: Char);
begin
  with Form as TFADMINB do
  begin
    if key = #13 then
      Button_buscarClick(nil);
  end;
end;

procedure CB_GeneralKeyDown(Form: TForm; Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  with Form as TFADMINB do
  begin
    if key = 27 then
    begin
      if (sender is Tcombobox) then
      begin
        (sender as Tcombobox).itemindex := -1;
        if (sender as Tcombobox).Name = 'cbTipoDoc' then
          cbTipoDocChange(cbTipoDoc);
      end;
      if (sender is TRxDBComboBox) then
      begin
        (sender As TRxDBComboBox).Field.Clear;
        if (sender As TRxDBComboBox).Name = 'DbCbDocDW' then
          DbCbTConDW.Field.Clear;
        if (sender As TRxDBComboBox).Name = 'DbCbTConDW' then
          DbCbTipoDocDW.ClearSelection;
      end;
      if (sender is TDBComboBox) then
      begin
        (sender As TDBComboBox).Field.Clear;
      end;
    end;
  end;
end;

procedure pnlBuscaRSocDblClick(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    Button_buscarClick(panel1);
  end;
end;

procedure DbGRsocTitleClick(Form: TForm; Column: TColumn);
var
  ascdesc: shortstring;
begin
  with Form as TFADMINB do
  begin
    if ascending then
      ascdesc := ' DESC'
    else
      ascdesc := ' ASC';
    ascending := not ascending;

    if column.title.caption = 'Nombre Social' then
      UDADMINB.MDADMINB.spa_admin_busq.Sort := 'cu_cust_admin_name ' + ascdesc + ', cu_cust_nif ' + ascdesc
    else if column.title.caption = 'NIF' then
      UDADMINB.MDADMINB.spa_admin_busq.Sort := 'cu_cust_nif ' + ascdesc + ', cu_cust_admin_name' + ascdesc
    else if column.title.caption = 'Ciu/Emp/dircc' then
      UDADMINB.MDADMINB.spa_admin_busq.Sort := 'ciu/emp/dircc ' + ascdesc + ', cu_cust_admin_name ' + ascdesc
    else if column.title.caption = 'Tipo Razón Social' then
      UDADMINB.MDADMINB.spa_admin_busq.Sort := 'cu_admin_type_name ' + ascdesc + ', cu_cust_admin_name ' + ascdesc;
  end;
end;

procedure ColorLocal(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    Colorear(Sender);
  end;
end;

procedure OrdenTitulo(Form: TForm; Column: TColumn);
begin
  with Form as TFADMINB do
  begin
    OrdenarTitulo(Column);
  end;
end;

procedure CheckBox1Click(Form: TForm; Sender: TObject);
begin
  with Form as TFADMINB do
  begin
    if CheckBox1.Checked then
    begin
      gbNumOficinas.Enabled := true;
      edMinimo.Enabled := true;
      edMaximo.Enabled := true;
      lbMinimo.Enabled := true;
      lbMaximo.Enabled := true;
      edMinimo.Text := '0001';
      edMaximo.Text := '9999';
    end
    else
    begin
      gbNumOficinas.Enabled := false;
      edMinimo.Enabled := false;
      edMaximo.Enabled := false;
      lbMinimo.Enabled := false;
      lbMaximo.Enabled := false;
    end;
  end;
end;

// Implémentation des fonctions utilitaires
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

end.