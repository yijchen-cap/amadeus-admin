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
*)
unit UASOC;

interface

uses Windows, SysUtils, Classes, Graphics, Forms, Controls, StdCtrls,
  Buttons, ExtCtrls, DBCtrls, Db,Adodb, Grids, DBGrids, checklst, DBTables,functions,
  DbAGrids, RxMemDS;

type
  TFASOC = class(TForm)
    AddBtn: TButton;
    BorrBtn: TButton;
    Bevel_asc: TBevel;
    CB1: TComboBox;
    LB1: TListBox;
    SalirBtn: TButton;
    CLB1: TCheckListBox;
    RxCuAdminAsoc: TRxMemoryData;
    DbAltGrid1: TDbAltGrid;
    RxCuAdminAsocCU_ADMIN_ASOC_ID: TIntegerField;
    RxCuAdminAsocCU_ADMIN_ID: TIntegerField;
    RxCuAdminAsocCU_ASSOCIATION_ID: TSmallintField;
    RxCuAdminAsocCU_ASSOCIATION_NAME: TStringField;
    DS_cuAdminAsoc: TDataSource;
    procedure RxCuAdminAsocAfterPost(DataSet: TDataSet);
    procedure FormCreate(Sender: TObject);
    procedure AddBtnClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure BorrBtnClick(Sender: TObject);
//    procedure CLB1ClickCheck(Sender: TObject);
    procedure SalirBtnClick(Sender: TObject);
    procedure CargaComboAsocAdmin;
    procedure ActualizaCombo;
    procedure CargarAsocAdmin;

  private
//    procedure actualizar ;{ Private declarations }
//    procedure actuar (accion: shortstring; cadena: pchar; main: integer);
  public
    { Public declarations }
      accion : string;
  end;

var
  FASOC: TFASOC;

  procedure callasc;
implementation

uses
//    OFIC, UDOFIC, BUSQ,
    adminb, udadminb, IMPORT;

 var
   f: TFADMINB;


{$R *.DFM}


//------------------------------------------------------------------------
procedure callasc;
begin
    f := adminb.FADMINB;
//    f:=ofic.FOFIC;
    fasoc := Tfasoc.Create(f);
    if fasoc.ShowModal=mrOk then fasoc.close;
end;


//------------------------------------------------------------------------
procedure TFASOC.FormCreate(Sender: TObject);
begin
   CargarAsocAdmin;
   ActualizaCombo;
//   actualizar;
end;

//------------------------------------------------------------------------
procedure TFASOC.AddBtnClick(Sender: TObject);
begin
 if RxCuAdminAsoc.RecordCount > 0 then
 begin
  MessageBox(0, 'Ya hay una asociación, imposible añadir más asociaciones. ', 'Aviso', MB_ICONWARNING or MB_OK);
  exit;
 end;

 if (lb1.items.IndexOf(cb1.items[Cb1.itemindex])=-1) and (Cb1.itemindex >= 0)  then
 begin
     accion := 'I';
     RxCuAdminAsoc.Append;
     RxCuAdminAsoc.FieldByName('CU_ADMIN_ID').Value := f.cu_admin_id;
     RxCuAdminAsoc.FieldByName('CU_ASSOCIATION_ID').Value := strtoint(CBoxGetSelCodigo(cb1));
     RxCuAdminAsoc.FieldByName('CU_ASSOCIATION_NAME').Value := cb1.Text;
     RxCuAdminAsoc.Post;
     ActualizaCombo;
 end;
end;

//------------------------------------------------------------------------
procedure TFASOC.BorrBtnClick(Sender: TObject);
begin
  if RxCuAdminAsoc.RecordCount > 0  then
  begin
    accion := 'd';
    RxCuAdminAsoc.Delete;
    ActualizaCombo;
  end;
end;
//------------------------------------------------------------------------
procedure actua_cb_asoc1;
begin
end;
//------------------------------------------------------------------------
procedure TFASOC.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  action:= cafree;
end;

//------------------------------------------------------------------------
procedure TFASOC.SalirBtnClick(Sender: TObject);
begin
     self.ModalResult:=mrOK;
end;

procedure TFAsoc.CargaComboAsocAdmin;
var
  stpTemp : TadoStoredProc;

begin
   stpTemp := TadoStoredProc.Create(nil);
   stpTemp.Connection := GetAdoConn;
   stpTemp.ProcedureName := 'SPR_CU_ASSOCIATION';
   self.CB1.Clear;
   functions.CBoxDropDownAllSpField(self.CB1,stpTemp,0,2);
   stpTemp.Destroy;
end;

procedure TFasoc.CargarAsocAdmin;
begin
  LB1.clear;
  setparamsADO ('SPR_CU_ADMIN_ASOC', MDADMINB.spa1);
  MDADMINB.spa1.parameters.parambyname('@a_CU_ADMIN_ID').value:= f.cu_admin_id;
  rxCuAdminAsoc.Active := true;
  rxCuAdminAsoc.EmptyTable;
  rxCuAdminAsoc.AfterPost := nil;
  rxCuAdminAsoc.LoadFromDataSet(MDADMINB.spa1,0,lmAppend);
  if rxCuAdminAsoc.RecordCount > 0 then ActualizaCombo;
  rxCuAdminAsoc.AfterPost := self.RxCuAdminAsocAfterPost;
end;

procedure TFASOC.RxCuAdminAsocAfterPost(DataSet: TDataSet);
var
  stpTemp : TadoStoredProc;
begin
   Screen.Cursor := crSqlWait;
   stpTemp := TadoStoredProc.Create(nil);
   stpTemp.Connection := GetAdoConn;
   stpTemp.ProcedureName := 'SPW_CU_ADMIN_ASOC';
   try
   with  stpTemp.Parameters do
   begin
     Clear;
     Refresh;
     ParamByName('@a_accion').Value := accion;
     ParamByName('@a_CU_ADMIN_ID').Value := rxCuAdminAsoc.FieldByName('CU_ADMIN_ID').AsInteger;
     ParamByName('@a_CU_ASSOCIATION_ID').Value := rxCuAdminAsoc.FieldByName('CU_ASSOCIATION_ID').AsInteger;

     if accion='d' then
        ParamByName('@a_CU_ADMIN_ASOC_ID').Value := rxCuAdminAsoc.FieldByName('CU_ADMIN_ASOC_ID').AsInteger;
   end;
   stpTemp.ExecProc;

   if accion = 'I' then
   begin
      RxCuAdminAsoc.Edit;
      rxCuAdminAsoc.FieldByName('CU_ADMIN_ASOC_ID').Value := stpTemp.Parameters.ParamByName('@Return_value').Value;
      RxCuAdminAsoc.AfterPost := nil;
      RxCuAdminAsoc.Post;
      RxCuAdminAsoc.AfterPost := self.RxCuAdminAsocAfterPost;
   end;
   finally
     accion :='';
     stpTemp.Destroy;
     Screen.Cursor := crDefault;
    end;
end;

procedure TFASOC.ActualizaCombo;
var
  s : string;
  index : integer;
begin
  CargaComboAsocAdmin;
  if rxCuAdminAsoc.RecordCount > 0 then
  begin
    rxCuAdminAsoc.First;
    rxCuAdminAsoc.DisableControls;
    while not rxCuAdminAsoc.Eof do begin
        s := trim(rxCuAdminAsoc.FieldbyName('CU_ASSOCIATION_NAME').asstring);
        index := cb1.Items.IndexOf(s);
        cb1.Items.Delete(index);
      rxCuAdminAsoc.Next;
    end;
    rxCuAdminAsoc.First;
    rxCuAdminAsoc.EnableControls;
  end;
end;

end.
