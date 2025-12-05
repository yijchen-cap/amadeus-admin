unit uExcelFact;

interface

uses DbAGrids, OleServer, Variants, ComObj, Db, ADODB, RxMemDS, windows;

procedure SendGridToExcelWithColor (AGrid : TdbAltGrid ; filename : string; sheetName : string);

implementation

uses  adminb, UDADMINB;
procedure SendGridToExcelWithColor (AGrid : TdbAltGrid ; filename : string; sheetName : string);
var
   Excel, WorkBook, WorkSheet, Celda: Variant;
   iCol,iIndex, iRow : integer;
   campo : string;

begin
  Excel := CreateOleObject('Excel.Application');
  Excel.DisplayAlerts := false;
  // agregar libro de trabajo
  Workbook := Excel.Workbooks.Add(-4167);
  // tomar una referencia a la hoja creada
  WorkSheet := WorkBook.WorkSheets[1];
  WorkSheet.Name := sheetName;

  iCol := 1;
  // Escribimos los titulos de la cabecera
  FOR iIndex := 0 to Agrid.Columns.Count -1 do
  begin
    if Agrid.Columns.Items[iIndex].Visible then
    begin
      WorkSheet.Cells[1, iCol].Font.Bold := true;
      WorkSheet.Cells[1, iCol] := Agrid.Columns.Items[iIndex].Title.Caption;
      inc(iCol);
    end;
  end;

  iRow := 2;
  Agrid.DataSource.DataSet.DisableControls;
  Agrid.DataSource.DataSet.First;
  while not Agrid.DataSource.DataSet.Eof do
  begin
    iCol := 1;
    FOR iIndex := 0 to Agrid.Columns.Count -1 do
    begin
      if Agrid.Columns.Items[iIndex].Visible then
      begin
      campo := Agrid.Columns.Items[iIndex].FieldName;

      // Seleccinamos el color de la primera columna
      if iCol = 1 then
      begin
       WorkSheet.Cells[iRow, iCol].Interior.Color := RGB(255,255,255);
       if ((fadminb.cufactTypeId = 5) or (fadminb.cuFactTypeId = 8)) and Agrid.DataSource.DataSet.FieldByName('CU_FACT_EXCEP_CONSOLIDA').AsBoolean
         and not  MDADMINB.ModificadaExcepcion  then
        begin
         WorkSheet.Cells[iRow, iCol].Interior.Color := RGB(230,230,230);
        end
        else
          if not Agrid.DataSource.DataSet.FieldByName('CU_CUST_ID').isnull then
            WorkSheet.Cells[iRow, iCol].Interior.Color := RGB(255,79,79)
          else
          if not Agrid.Datasource.DataSet.FieldByName('CU_ADMIN_ID').isnull then
          begin
             WorkSheet.Cells[iRow, iCol].Interior.Color := RGB(102,179,255);
          end
         else
          if not Agrid.Datasource.DataSet.FieldByName('CU_CHAIN_ID').isnull then
           WorkSheet.Cells[iRow, iCol].Interior.Color := RGB(245,151,47)
         else
         if not Agrid.Datasource.DataSet.FieldByName('CU_ASSOCIATION_ID').isnull then
         begin
           WorkSheet.Cells[iRow, iCol].Interior.Color := RGB(92,206,64);
         end
        else if not Agrid.Datasource.DataSet.FieldByName('CU_FACT_PTOS_ONLY').AsBoolean then
        begin
         WorkSheet.Cells[iRow, iCol].Interior.Color := RGB(230,230,230);
         end;
//        if Agrid.ColumnByFieldName(campo).color =  adminb.colorAgencia then
//            WorkSheet.Cells[iRow, iCol].Interior.Color := 3;
//        if Agrid.ColumnByFieldName(campo).color =  adminb.colorAsociacion then
//            WorkSheet.Cells[iRow, iCol].Interior.ColorIndex := 10;
//        if Agrid.ColumnByFieldName(campo).color =  adminb.colorCadena then
//            WorkSheet.Cells[iRow, iCol].Interior.ColorIndex := 45;
//        if Agrid.ColumnByFieldName(campo).color =  adminb.colorConsolida then
//            WorkSheet.Cells[iRow, iCol].Interior.ColorIndex := 15;
//        if Agrid.ColumnByFieldName(campo).color =  adminb.colorPublico then
//            WorkSheet.Cells[iRow, iCol].Interior.ColorIndex := 2;
//        if Agrid.ColumnByFieldName(campo).color =  adminb.colorRazonSocial then
//            WorkSheet.Cells[iRow, iCol].Interior.ColorIndex := 33;
//

      end;
      WorkSheet.Cells[iRow, iCol].Font.Bold := false;
      if Agrid.DataSource.DataSet.FieldByName(campo) is TBooleanField then
      begin
        if Agrid.DataSource.DataSet.FieldByName(campo).AsBoolean then
        begin
           WorkSheet.Cells[iRow, iCol] := 'SI'
        end
        else WorkSheet.Cells[iRow, iCol] := 'NO';
      end
      else  WorkSheet.Cells[iRow, iCol] := Agrid.DataSource.DataSet.FieldByName(campo).Value;
      inc(iCol);
      end;
    end;
    inc(iRow);
    Agrid.DataSource.DataSet.Next;
  end;                                          
  WorkSheet.Range['A1:Z1'].EntireColumn.AutoFit;
  Agrid.DataSource.DataSet.EnableControls;
  WorkBook.SaveAs(filename);
  Excel.Quit;
end;



end.
