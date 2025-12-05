library ADMIN;



uses
  FastShareMem,
  SysUtils,
  Classes,
  ADMINB in 'ADMINB.pas' {FADMINB},
  UDADMINB in 'UDADMINB.pas' {MDADMINB: TDataModule},
  UADCHAIN in 'UADCHAIN.pas' {FADCHAIN},
  UASOC in 'UASOC.pas' {FASOC},
  uCambiarPrioridad in 'uCambiarPrioridad.pas' {frmCambiarPrioridad},
  uExcelFact in 'uExcelFact.pas',
  ArchivarDocuware in '..\Units\ArchivarDocuware.pas',
  CopyPaste in '..\Units\CopyPaste.pas',
  Asexor in 'Asexor.pas' {fAsexor},
  uwsGeneralExtranet in 'uwsGeneralExtranet.pas',
  General in 'General.pas',
  srvDocuware in '..\Units\srvDocuware.pas';

{$R *.RES}

exports
       calladmin, CallAdminId;

begin
end.
