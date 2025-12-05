unit uwsGeneralExtranet;

interface

uses General , SOAPHTTPClient ,InvokeRegistry ,Types, UByteArray;

procedure RecuperarDocumentoMandato(url : string;mandato : string; RIO : THTTPRIO ; path : string; filename : string);

CONST
  wsusername = 'cms';
  wspassword = 'cms123abc';


implementation

uses sysutils;

procedure RecuperarDocumentoMandato(url:string;mandato : string; RIO : THTTPRIO ; path : string; filename : string);
 var
 pMandatoResponse : General.GetDocumentMandatoDatosResponse;
 pMandato : General.GetDocumentMandatoDatos;
 ByteArray : TByteDynArray;
 Autoriz :  General.AuthSoapHeader;
begin

 Autoriz := General.AuthSoapHeader.Create;

 pMandatoResponse := General.GetDocumentMandatoDatosResponse.Create;
 pMandato := General.GetDocumentMandatoDatos.Create;

 pMandato.numMandato := mandato;

 Autoriz.UserName := wsusername;
 Autoriz.PassWord := wspassword;
 (RIO as ISOAPHeaders).Send(Autoriz);

pMandatoResponse := General.GetGeneralSoap(false,url,RIO).GetDocumentMandatoDatos(pMandato);

 if (filename <> '') and (pMandatoResponse <> nil) then
 begin
    if length(pMandatoResponse.GetDocumentMandatoDatosResult) = 0 then
    begin
    end
    else
    UByteArray.ByteArrayToFile(pMandatoResponse.GetDocumentMandatoDatosResult,path + '\'  + filename);
 end;

end;

end.
