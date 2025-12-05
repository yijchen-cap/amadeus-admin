unit uCambiarPrioridad;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, Grids, DBGrids, DbAGrids, DB, RxMemDS, ComCtrls, ExtCtrls, StdCtrls,
  Buttons, import, adodb;

type
  TfrmCambiarPrioridad = class(TForm)
    pnPrioridad: TPanel;
    RxFactProdPrioridad: TRxMemoryData;
    RxFactProdPrioridadCP_SYSUSE_NAME: TStringField;
    RxFactProdPrioridadCU_FACT_TIPO_UNIT_NAME: TStringField;
    RxFactProdPrioridadCU_FACT_EXCEP_ID: TIntegerField;
    RxFactProdPrioridadCU_SYSUSE_CODE: TStringField;
    RxFactProdPrioridadCU_CUST_ID: TIntegerField;
    RxFactProdPrioridadCU_ADMIN_ID: TIntegerField;
    RxFactProdPrioridadCU_CHAIN_ID: TSmallintField;
    RxFactProdPrioridadCU_ASSOCIATION_ID: TSmallintField;
    dsFactProdPrioridad: TDataSource;
    db_FactProd: TDbAltGrid;
    btnAceptar: TBitBtn;
    btnCancelar: TBitBtn;
    spdSubir: TSpeedButton;
    spdBajar: TSpeedButton;
    RxFactProdPrioridadCU_FACT_EXCEP_PRIORITY: TSmallintField;
    SpeedButton1: TSpeedButton;
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormShow(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure btnAceptarClick(Sender: TObject);
    procedure spdBajarClick(Sender: TObject);
    procedure spdSubirClick(Sender: TObject);
    procedure db_FactProdDrawColumnCell(Sender: TObject; const Rect: TRect;
      DataCol: Integer; Column: TColumn; State: TGridDrawState);
  private
    { Private declarations }
    stpTemp : TadoStoredProc;
  public
    { Public declarations }
    cust_id           : integer;
    admin_id       : integer;
    chain_id       : integer;
    association_id : integer;
    constructor Create (cu_cust_id, cu_admin_id, cu_chain_id, cu_association_id : integer; Owner : Tcomponent); overload;
    procedure CargarPrioridad;
    procedure GuardarPrioridad;
    procedure GuardarRegistroPrioridad (Prioridad, cu_fact_excep_id : integer);
    function GetNumPriority : integer;
    function AnadirProducto(cu_fact_excep_id: integer; cp_sysuse_name, cu_sysuse_code : string;cu_cust_id, cu_admin_id,cu_chain_id, cu_association_id : integer): integer;
  end;

var
  frmCambiarPrioridad: TfrmCambiarPrioridad;

implementation


uses adminb;
{$R *.dfm}



constructor TfrmCambiarPrioridad.Create (cu_cust_id, cu_admin_id, cu_chain_id, cu_association_id : integer; Owner : Tcomponent);
begin
  self.cust_id        := cu_cust_id;
  self.admin_id       := cu_admin_id;
  self.chain_id       := cu_chain_id;
  self.association_id := cu_association_id;
  self.stpTemp        := TadoStoredProc.Create(self);
  stpTemp.Connection  := GetADOConn;
  inherited Create(Owner);
  CargarPrioridad;
end;


function TfrmCambiarPrioridad.GetNumPriority : integer;
begin
   result := RxFactProdPrioridad.RecordCount;
end;


procedure TfrmCambiarPrioridad.CargarPrioridad;
begin
//    stpTemp := TadoStoredProc.Create(self);
//    stpTemp.Connection := GetADOConn;
    setparamsADO('SPR_CU_FACT_PROD',stpTemp);
    stpTemp.Close;
    with stpTemp.Parameters do
    begin

      ParamByName('@a_all').Value := 4;

       if cust_id > 0 then
        ParamByName('@a_cu_cust_id').Value :=cust_id
      else ParamByName('@a_cu_cust_id').Value := NULL;

      if admin_id > 0 then
        ParamByName('@a_cu_admin_id').Value :=admin_id
      else ParamByName('@a_cu_admin_id').Value := NULL;

       if chain_id > 0 then
        ParamByName('@a_cu_chain_id').Value :=chain_id
      else ParamByName('@a_cu_chain_id').Value := NULL;

      if association_id > 0 then
        ParamByName('@a_CU_ASSOCIATION_ID').Value :=association_id
      else ParamByName('@a_CU_ASSOCIATION_ID').Value := NULL;
    end;
    RxFactProdPrioridad.DisableControls;
    RxFactProdPrioridad.Active := true;
    RxFactProdPrioridad.EmptyTable;
    RxFactProdPrioridad.LoadFromDataSet(stpTemp,0,lmAppend);
    RxFactProdPrioridad.EnableControls;
    RxFactProdPrioridad.First;              
end;



procedure TfrmCambiarPrioridad.db_FactProdDrawColumnCell(Sender: TObject;
  const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
// if DataCol = 6 then
  begin
    if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_CUST_ID').isnull then
     TDBGrid(sender).Canvas.Brush.Color  := colorAgencia
    else
      if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_ADMIN_ID').isnull then
        begin
         TDBGrid(sender).Canvas.Brush.Color  := colorRazonSocial;
         TDBGrid(sender).Canvas.Font.Color  := clWhite;
       end
       else
    if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_CHAIN_ID').isnull then
     TDBGrid(sender).Canvas.Brush.Color  := colorCadena
       else
    if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_ASSOCIATION_ID').isnull then
    begin
     TDBGrid(sender).Canvas.Brush.Color  := colorAsociacion;
     TDBGrid(sender).Canvas.Font.Color  := clWhite;
    end;
    if TDBGrid(sender).Datasource.DataSet.FieldByName('CU_FACT_EXCEP_PRIORITY').isnull then
        TDBGrid(sender).Canvas.Font.Style := [fsStrikeout]
    else         TDBGrid(sender).Canvas.Font.Style := [];

//    else if not TDBGrid(sender).Datasource.DataSet.FieldByName('CU_FACT_PTOS_ONLY').AsBoolean then
//    begin
//        TDBGrid(sender).Canvas.Brush.Color  := colorConsolida;
//        tdbgrid(sender).Canvas.Font.Color := clBlack;
//    end;
  end;
//  if gdSelected in State then
//   begin
//    TDBAltGrid(Sender).AltColors.Highlight := $00516CAE;
//   end;


 TDBAltGrid(Sender).DefaultDrawColumnCell(rect,DataCol,Column,State);
end;

procedure TfrmCambiarPrioridad.spdSubirClick(Sender: TObject);
var
  iPrioridad : integer;
  iPrioridadAnterior : integer;
  bMark : TbookMark;
begin

  iPrioridad := RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').AsInteger;
  if RxFactProdPrioridad.RecNo  > 1 then
  begin
    RxFactProdPrioridad.DisableControls;
    RxFactProdPrioridad.Prior;
    iPrioridadAnterior := RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').AsInteger;
    RxFactProdPrioridad.Edit;
    RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := iPrioridad;
    RxFactProdPrioridad.Post;
    RxFactProdPrioridad.Next;
    RxFactProdPrioridad.Edit;
    RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := iPrioridadAnterior;
    RxFactProdPrioridad.Post;
    bMark := RxFactProdPrioridad.GetBookmark;
    RxFactProdPrioridad.SortOnFields('CU_FACT_EXCEP_PRIORITY',false,false);

    if RxFactProdPrioridad.BookmarkValid(bMark) then
    begin
       RxFactProdPrioridad.GotoBookmark(bMark);
    end;
    RxFactProdPrioridad.FreeBookmark(bMark);
    RxFactProdPrioridad.EnableControls;

  end;

end;

procedure TfrmCambiarPrioridad.spdBajarClick(Sender: TObject);
var
  iPrioridad : integer;
  iPrioridadSiguiente : integer;
  bMark : TbookMark;
begin

  iPrioridad := RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').AsInteger;

  if RxFactProdPrioridad.RecNo  < (RxFactProdPrioridad.RecordCount)  then
  begin
    RxFactProdPrioridad.DisableControls;
    RxFactProdPrioridad.Next;
    iPrioridadSiguiente :=  RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').AsInteger;
    RxFactProdPrioridad.Edit;
    RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := iPrioridad;
    RxFactProdPrioridad.Post;
    RxFactProdPrioridad.Prior;
    RxFactProdPrioridad.Edit;
    RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := iPrioridadSiguiente;
    RxFactProdPrioridad.Post;
    bMark := RxFactProdPrioridad.GetBookmark;
    RxFactProdPrioridad.SortOnFields('CU_FACT_EXCEP_PRIORITY',false,false);   
    if RxFactProdPrioridad.BookmarkValid(bMark) then
    begin
       RxFactProdPrioridad.GotoBookmark(bMark);
    end;
    RxFactProdPrioridad.FreeBookmark(bMark);
    RxFactProdPrioridad.EnableControls;

  end;
end;

procedure TfrmCambiarPrioridad.btnAceptarClick(Sender: TObject);
begin
  if (MessageDlg('Estas seguro de cambiar la prioridades de descuento', mtConfirmation, [mbYes, mbNo], 0) = mrYes) then
  begin
    GuardarPrioridad;
  end;
end;

procedure TfrmCambiarPrioridad.GuardarPrioridad;
var
  iPrioridad : integer;
begin
  iPrioridad := 1;
  RxFactProdPrioridad.DisableControls;
  RxFactProdPrioridad.First;
  while not RxFactProdPrioridad.Eof do
  begin

    if RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').IsNull then
      GuardarRegistroPrioridad(0,RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_ID').AsInteger)
    else
    begin
      GuardarRegistroPrioridad(iPrioridad,RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_ID').AsInteger);
      inc(iPrioridad);
    end;
    RxFactProdPrioridad.Next;
  end;
  RxFactProdPrioridad.EnableControls;
end;

// Graba a base de datos el registro actual con la prioridad pasada
procedure TfrmCambiarPrioridad.GuardarRegistroPrioridad (Prioridad, cu_fact_excep_id : integer);
begin
    setparamsADO('SPW_CU_FACT_EXCEPTIONS',stpTemp);
    stpTemp.Close;
    with stpTemp.Parameters do
    begin
          ParamByName('@a_accion').Value :='p';
          ParamByName('@a_CU_FACT_EXCEP_ID').Value :=cu_fact_excep_id;
          if Prioridad > 0 then
            ParamByName('@a_CU_FACT_EXCEP_PRIORITY').Value :=Prioridad
          else
            ParamByName('@a_CU_FACT_EXCEP_PRIORITY').Value := null;
    end;
    stpTemp.ExecProc;                                                  
end;



procedure TfrmCambiarPrioridad.FormDestroy(Sender: TObject);
begin
  stpTemp.Close;
  stpTemp.Free;
end;

procedure TfrmCambiarPrioridad.FormShow(Sender: TObject);
begin
  db_factprod.SetFocus;
end;

function TfrmCambiarPrioridad.AnadirProducto(cu_fact_excep_id: integer; cp_sysuse_name, cu_sysuse_code : string;cu_cust_id, cu_admin_id, cu_chain_id, cu_association_id : integer): integer;

begin
  RxFactProdPrioridad.Append;
  RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_ID').Value  := cu_fact_excep_id;
  if cu_cust_id > 0 then
    RxFactProdPrioridad.FieldByName('CU_CUST_ID').Value  := cu_cust_id;
  if cu_admin_id > 0 then
    RxFactProdPrioridad.FieldByName('CU_ADMIN_ID').Value  := cu_admin_id;
  if cu_chain_id > 0 then
    RxFactProdPrioridad.FieldByName('CU_CHAIN_ID').Value  := cu_chain_id;
  if cu_association_id > 0 then
    RxFactProdPrioridad.FieldByName('CU_ASSOCIATION_ID').Value  := cu_association_id;
  RxFactProdPrioridad.FieldByName('CP_SYSUSE_NAME').Value  := cp_sysuse_name;
  RxFactProdPrioridad.FieldByName('CU_SYSUSE_CODE').Value  := cu_sysuse_code;
  RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := self.GetNumPriority  + 1;
  RxFactProdPrioridad.Post;
  result :=    RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').AsInteger;

end;

procedure TfrmCambiarPrioridad.SpeedButton1Click(Sender: TObject);
begin
    RxFactProdPrioridad.Edit;
    RxFactProdPrioridad.FieldByName('CU_FACT_EXCEP_PRIORITY').Value := null;
    RxFactProdPrioridad.Post;
    RxFactProdPrioridad.SortOnFields('CU_FACT_EXCEP_PRIORITY',false,false);
end;

end.
