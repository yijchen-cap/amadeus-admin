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
   30/06/1999   RG 	  Module Creation
   27/09/1999   RG & SM	  Module Updated & Log Debug facility added
   31/10/99     RG        Modified Module different way of working
*)
unit UADCHAIN;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, StdCtrls, Db, DBTables, Buttons, ComCtrls, ExtCtrls, ADODB,
  functions,Variants;
type
  TFADCHAIN = class(TForm)
    DBGrid1: TDBGrid;
    DS1: TDataSource;
    StatusBar1: TStatusBar;
    Panel1: TPanel;
    Button_buscar: TBitBtn;
    B_selec: TBitBtn;
    BB_newcon: TBitBtn;
    Panel2: TPanel;
    Label_codcli: TLabel;
    e_adminname: TEdit;
    Label_addr: TLabel;
    e_adminaddr: TEdit;
    Label_nif: TLabel;
    e_nif: TEdit;
    Label_ciudad: TLabel;
    e_adminciudad: TEdit;
    Label_cadena: TLabel;
    CB_Cadena: TComboBox;
    Label_provincia: TLabel;
    cb_admincity: TComboBox;
    sp_admin_busq: TADOStoredProc;
    DS: TADODataSet;
    procedure FormCreate(Sender: TObject);
    procedure B_selecClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure B_CANCELARClick(Sender: TObject);
    procedure Button_buscarClick(Sender: TObject);
    procedure CB_GeneralKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure e_adminnameExit(Sender: TObject);
    procedure Panel2DblClick(Sender: TObject);
    procedure BB_newconClick(Sender: TObject);
    procedure DBGrid1DblClick(Sender: TObject);
    procedure DBGrid1KeyPress(Sender: TObject; var Key: Char);
    procedure e_adminnameKeyPress(Sender: TObject; var Key: Char);
  private
     a_cu_admin_id, org_cu_admin_id, cu_chain_id: integer;    { Private declarations }
     a_cu_admin_name : string;
  public
    { Public declarations }
  end;

var
  FADCHAIN: TFADCHAIN;

  procedure calladchain(a_cu_admin_id, cu_chain_id: integer; cu_admin_name: string; var cu_admin_name_out : string; var cu_admin_id_out : integer);


implementation

uses
//    OFIC, UDOFIC, oficgen,
  ADMINB,UDADMINB,import;

var
   f: TFADMINB;

{$R *.DFM}


//------------------------------------------------------------------------
procedure calladchain(a_cu_admin_id, cu_chain_id: integer; cu_admin_name: string; var cu_admin_name_out : string; var cu_admin_id_out : integer);
begin
    f:= ADMINB.FADMINB;
    fadchain := Tfadchain.Create(f);

    cargarstrname(pchar(f.dir+'\tmp\kcity.key'), fadchain.cb_admincity.Items,0);      // admin

    if  cu_chain_id<>0 then fadchain.BB_newcon.Enabled:=false;

    fadchain.a_cu_admin_id:=a_cu_admin_id;
    fadchain.org_cu_admin_id:=a_cu_admin_id;
    fadchain.cu_chain_id:=cu_chain_id;

    if cu_chain_id=0 then  fadchain.e_adminname.Text:=cu_admin_name;
    if a_cu_admin_id=0 then fijarcb (fadchain.cb_cadena, pchar(f.dir+'\tmp\kchains.key') , pchar(inttostr(cu_chain_id)),0);
    fadchain.Button_buscarClick(f);

    fadchain.ShowModal;
    cu_admin_name_out :=   fadchain.a_cu_admin_name;
    cu_admin_id_out :=  fadchain.a_cu_admin_id      ;
end;
//------------------------------------------------------------------------

procedure TFADCHAIN.FormClose(Sender: TObject; var Action: TCloseAction);
begin
     action:= cafree;
     sp_admin_busq.Close;
//     f.panel1.enabled:=false; f.panel1.Font.Color:=clgray;
//     f.panel2.enabled:=true; f.panel2.Font.Color:=clBlack;

//     if org_cu_admin_id<>f.cu_admin_id then
//     begin
//          f.modificado(self);  // se varia el identificador de codigo administrativo
//          f.modifi_ofic:=true;
//          if f.cu_admin_id<>0 then
//          begin
//            actlofic(2, f, udofic.MDOFIC);
//            f.CheckBox2.Checked:=true;
//          end;
//     end;
//     f.chkstatusenvdata;
//     f.chkstatusaccountnodef;
end;
//------------------------------------------------------------------------
procedure TFADCHAIN.B_selecClick(Sender: TObject);
begin
//   f.cu_admin_id:=self.sp_admin_busq.FieldbyName('CU_ADMIN_ID').asinteger ;
//   f.cu_admin_name := self.sp_admin_busq.FieldbyName('CU_CUST_ADMIN_NAME').asstring;

   a_cu_admin_id:=self.sp_admin_busq.FieldbyName('CU_ADMIN_ID').asinteger ;
   a_cu_admin_name := self.sp_admin_busq.FieldbyName('CU_CUST_ADMIN_NAME').asstring;


   self.ModalResult:=mrOK;
end;
//------------------------------------------------------------------------

procedure TFADCHAIN.BB_newconClick(Sender: TObject);
begin
     f.cu_admin_id:=0;
end;
//------------------------------------------------------------------------
procedure TFADCHAIN.B_CANCELARClick(Sender: TObject);
begin
     self.ModalResult:=mrOK;
end;
//------------------------------------------------------------------------
procedure TFADCHAIN.Button_buscarClick(Sender: TObject);
var
    d,k:string;
//    i : integeR;
begin
   with  sp_admin_busq do
   begin
     close;
     nullstrADO(e_adminname.Text, parameters.parambyname('@a_CU_CUST_ADMIN_NAME'));
     nullstrADO(e_nif.Text, parameters.parambyname('@a_CU_CUST_NIF'));
     nullstrADO(e_adminaddr.Text, parameters.parambyname('@a_CU_CUST_ADMIN_ADDR'));
     nullstrADO(e_adminciudad.Text, parameters.parambyname('@a_CU_CUST_ADMIN_CIUDAD'));

     d:=f.dir+'\tmp\';
     k:=leerkey(pchar(d+'kcity.key'),pchar(cb_admincity.items[cb_admincity.itemindex]));
     nullstrADO(k, parameters.ParamByName('@a_CU_CITY_ID'));

     k := CBoxGetSelCodigo(CB_Cadena);
    //// k:=leerkey(pchar(d+'kchains.key'),pchar(CB_Cadena.items[CB_Cadena.itemindex]));
     nullstrADO(k, parameters.ParamByName('@a_CU_CHAIN_ID'));
     if a_cu_admin_id<>0 then
        parameters.parambyname('@a_CU_ADMIN_ID').Value:=a_cu_admin_id
     else parameters.parambyname('@a_CU_ADMIN_ID').Value:= Null;
     open;
   end;     
   a_cu_admin_id:=0;
   StatusBar1.SimpleText:='Nº Ag. Encontradas: '+inttostr(sp_admin_busq.RecordCount);

   if DBGrid1.CanFocus then activecontrol:=dbgrid1;
end;
//------------------------------------------------------------------------

procedure TFADCHAIN.CB_GeneralKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
     if key=27 then if (sender is Tcombobox) then (sender as Tcombobox).itemindex:=-1;
end;
//------------------------------------------------------------------------

procedure TFADCHAIN.e_adminnameKeyPress(Sender: TObject; var Key: Char);
begin
    if key=#13 then  Button_buscarClick(nil);
end;
//------------------------------------------------------------------------

procedure TFADCHAIN.Panel2DblClick(Sender: TObject);
begin
     Button_buscarClick(panel2);
end;
//------------------------------------------------------------------------

procedure TFADCHAIN.DBGrid1KeyPress(Sender: TObject; var Key: Char);
begin
       if key=#13 then B_selecClick(self);
end;
//------------------------------------------------------------------------

procedure TFADCHAIN.DBGrid1DblClick(Sender: TObject);
begin
     B_selecClick(self);
end;
//------------------------------------------------------------------------


procedure TFADCHAIN.e_adminnameExit(Sender: TObject);
begin
    if (sender is Tedit) then
       if Tedit(sender).text<>'' then Tedit(sender).color:=clyellow else Tedit(sender).color:=clwindow;
    if (sender is TComboBox) then
       if TComboBox(sender).items[TComboBox(sender).itemindex]<>'' then  TComboBox(sender).color:=clyellow else  TComboBox(sender).color:=clwindow  ;
end;
//------------------------------------------------------------------------

procedure TFADCHAIN.FormCreate(Sender: TObject);
begin
  SP_ADMIN_BUSQ.Connection := getADOConn;
  DS.Connection := getadoconn;
end;

end.

