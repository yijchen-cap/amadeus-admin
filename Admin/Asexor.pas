unit Asexor;

interface

uses
   Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, OleCtrls, SHDocVw, ComCtrls, StdCtrls, MSHTML, ExtCtrls;

type
  TfAsexor = class(TForm)
    webBrowserAsexor: TWebBrowser;
    procedure webBrowserAsexorDocumentComplete(ASender: TObject;
      const pDisp: IDispatch; var URL: OleVariant);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormShow(Sender: TObject);
  private
    { Private declarations }

    buttonitm : OleVariant;
    button : IHTMLInputButtonElement;
      firstForm: IHTMLFormElement;
        procedure FillForm;

  public
    { Public declarations }
       EncodedStr: string;
    Header: OleVariant;
    Post: OleVariant;
    Url : string;
    Habilitar : boolean;
  end;

var
  fAsexor: TfAsexor;
  IsLogged : boolean;
  SendForm : boolean;
  Redirect : boolean;

   procedure callAsexor;

implementation

uses ADMINB;

{$R *.dfm}



procedure callAsexor;
begin

//    f:=ofic.FOFIC;
    fAsexor := TfAsexor.Create(adminb.FADMINB);

    if fAsexor.ShowModal=mrOk      then fAsexor.close;
end;




procedure TfAsexor.FillForm;
var
  i, j: Integer;
  index : integer;
  FormItem :  Variant;
  htmlDoc: IHTMLDocument2;
  allForms: IHTMLElementCollection;
  field: IHTMLElement;
  inputField: IHTMLInputElement;
  find :integer;


begin
  htmlDoc := webBrowserAsexor.Document as IHTMLDocument2;
  allForms := htmlDoc.Forms;
  firstForm := allForms.Item(0,'') as IHTMLFormElement;
  find := 0;
  if (firstForm.length > 0)  then
  begin

     for index := 0 to firstForm.length do
     begin
          field := firstForm.Item(index,'') as IHTMLElement;
          if Assigned(field) then
          begin
             if field.tagName = 'INPUT' then
             begin
                inputField := field as IHTMLInputElement;
                if (field.id = 'nombre_usuario') then
                begin
                  inputField.value := 'sisaavv';
                  inc(find);
                end;

                if (field.id = 'password') then
                begin
                    inputField.value := '8wzqww4';
                    inc(find);
                end;
                if find =2 then break;
            end;
//              if field.tagName = 'BUTTON' then
//              begin
//                  button    := field as  IHTMLInputButtonElement;
//              end;
          end;
     end;
  end;

//  if webBrowserAsexor.OleObject.Document.all.tags('form').Length = 0
//  then begin
//    Exit;
//  end;

//
//  buttonitm := null;
//  for I := 0 to webBrowserAsexor.OleObject.Document.forms.Length - 1
//  do begin
//    FormItem  := webBrowserAsexor.OleObject.Document.forms.Item(I);
//    buttonitm := webBrowserAsexor.OleObject.Document.forms.item(I).elements;
//    for j := 0 to FormItem.Length - 1
//    do begin
//      try
//        if FormItem.Item(j).Id = 'nombre_usuario' then FormItem.Item(j).Value := 'sisaavv';
//        if FormItem.Item(j).Id = 'password' then FormItem.Item(j).Value := '8wzqww4';
////        if FormItem.Item(j).Type = 'submit'          then buttonitm := buttonitm.item(j);
//      except
//        Exit;
//      end;
//    end;
//  end;

end;

procedure TfAsexor.FormShow(Sender: TObject);
begin
  webBrowserAsexor.Navigate(url, EmptyParam, EmptyParam, Post, Header);
  webBrowserAsexor.Enabled := Habilitar;
  IsLogged := false;
  SendForm := false;
  Redirect := false;

end;

procedure TfAsexor.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  action:= cafree;
end;

procedure TfAsexor.webBrowserAsexorDocumentComplete(ASender: TObject;
  const pDisp: IDispatch; var URL: OleVariant);
begin
    if IsLogged and not Redirect then
    begin
        Redirect := true;
        webBrowserAsexor.Navigate('http://www.axesor.es/monitoriza/plataforma');
    end;
  if not SendForm then
  begin
    FillForm;
      if assigned(firstForm) then firstForm.submit;
    //if buttonitm <> null then    buttonitm.click;
    SendForm := true;
//    IsLogged := pos('home.aspx',WebBrowser1.LocationURL) >0;
  IsLogged := true;

  end;



end;

end.
