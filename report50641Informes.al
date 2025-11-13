reportextension 50621 "ProformaInvoiceExt" extends "Standard Sales - Pro Forma Inv"
{
    dataset
    {
        add(Header)
        {
            // Campos nativos → SÍ permiten IncludeCaption
            column(PaymentMethodCode; "Payment Method Code") { IncludeCaption = true; }
            column(PaymentTermsCode; "Payment Terms Code") { IncludeCaption = true; }
            column(CompanyBankAccountCode; "Company Bank Account Code") { IncludeCaption = true; }

            // Columnas calculadas → SIN Caption/IncludeCaption
            column(PaymentMethodDescription; GetPaymentMethodDescription("Payment Method Code")) { }
            column(PaymentTermsDescription; GetPaymentTermsDescription("Payment Terms Code")) { }
            column(CompanyBankName; GetCompanyBankName("Company Bank Account Code")) { }
            column(CompanyBankAccountNo; GetCompanyBankAccountNo("Company Bank Account Code")) { }
            column(CompanyBankIBAN; GetCompanyBankIBAN("Company Bank Account Code")) { }
            column(CompanyBankSWIFT; GetCompanyBankSWIFT("Company Bank Account Code")) { }

            // Columnas de caption (labels) para usar en Word si las necesitas
            column(PaymentMethodDescription_Caption; GetCaption_PaymentMethod("Language Code")) { }
            column(PaymentTermsDescription_Caption; GetCaption_PaymentTerms("Language Code")) { }
            column(CompanyBankName_Caption; GetCaption_Bank("Language Code")) { }
            column(CompanyBankAccountNo_Caption; BankNoLbl) { }
            column(CompanyBankIBAN_Caption; IBANLbl) { }
            column(CompanyBankSWIFT_Caption; SWIFTLbl) { }
            column(DocumentDateFormatted; GetLocalizedDate("Document Date")) { }
            // Bloque 1: Condiciones de venta y garantía (bilingüe)
            column(TermsWarrantyText; GetTermsWarrantyText("Language Code")) { }

            // Bloque 2: Nota registral (bilingüe)
            column(CompanyRegistryText; GetCompanyRegistryText("Language Code")) { }


        }
    }

    var
        PaymentMethod: Record "Payment Method";
        PaymentTerms: Record "Payment Terms";
        BankAcc: Record "Bank Account";
        CompanyInfo: Record "Company Information";

        // Labels localizables (se traducen vía .xlf)
        PaymentMethodDescLbl: Label 'Forma de pago';
        PaymentTermsDescLbl: Label 'Condiciones de pago';
        BankNameLbl: Label 'Banco';
        BankNoLbl: Label 'Nº de cuenta';
        IBANLbl: Label 'IBAN';
        SWIFTLbl: Label 'SWIFT / BIC';

    local procedure GetPaymentMethodDescription(Code: Code[10]): Text[100]
    begin
        if PaymentMethod.Get(Code) then
            exit(PaymentMethod.Description);
        exit('');
    end;

    local procedure GetPaymentTermsDescription(Code: Code[10]): Text[100]
    begin
        if PaymentTerms.Get(Code) then
            exit(PaymentTerms.Description);
        exit('');
    end;

    local procedure GetCompanyBankName(BankCode: Code[20]): Text[100]
    begin
        if (BankCode <> '') and BankAcc.Get(BankCode) then
            exit(BankAcc.Name);
        if CompanyInfo.Get() then
            exit(CompanyInfo."Bank Name");
        exit('');
    end;

    local procedure GetCompanyBankAccountNo(BankCode: Code[20]): Text[50]
    begin
        if (BankCode <> '') and BankAcc.Get(BankCode) then
            exit(BankAcc."Bank Account No.");
        if CompanyInfo.Get() then
            exit(CompanyInfo."Bank Account No.");
        exit('');
    end;

    local procedure GetCompanyBankIBAN(BankCode: Code[20]): Text[50]
    begin
        if (BankCode <> '') and BankAcc.Get(BankCode) then
            exit(BankAcc.IBAN);
        if CompanyInfo.Get() then
            exit(CompanyInfo.IBAN);
        exit('');
    end;

    local procedure GetCompanyBankSWIFT(BankCode: Code[20]): Text[50]
    begin
        if (BankCode <> '') and BankAcc.Get(BankCode) then
            exit(BankAcc."SWIFT Code");
        if CompanyInfo.Get() then
            exit(CompanyInfo."SWIFT Code");
        exit('');
    end;

    local procedure GetLocalizedDate(DocDate: Date): Text[100]
    var
        WinLangId: Integer;
        Dia: Text[2];
        Mes: Text[20];
        Anio: Text[4];
    begin
        if DocDate = 0D then
            exit('');

        WinLangId := CurrReport.Language;

        case WinLangId of
            // Inglés (ENU y variantes)
            1033, 2057, 3081, 4105, 5129, 6153, 7177, 8201, 9225, 16393, 18441:
                exit(Format(DocDate, 0, '<Month Text> <Day>, <Year4>'));

            // Español (ES)
            3082, 1034:
                begin
                    Dia := Format(DocDate, 0, '<Day>');
                    Mes := LowerCase(Format(DocDate, 0, '<Month Text>'));
                    Anio := Format(DocDate, 0, '<Year4>');
                    exit(StrSubstNo('%1 de %2 de %3', Dia, Mes, Anio));
                end;
            else
                exit(Format(DocDate, 0, '<Day> <Mon Text,3> <Year4>'));
        end;
    end;

    local procedure IsEnglish(DocLang: Code[10]): Boolean
    var
        L: Text[10];
    begin
        L := UpperCase(Format(DocLang));
        exit(L in ['ENU', 'EN-US', 'EN-GB', 'EN']); // añade variantes si usas otras
    end;

    local procedure GetCaption_Bank(DocLang: Code[10]): Text[30]
    begin
        if IsEnglish(DocLang) then exit('Bank');
        exit('Banco');
    end;

    local procedure GetCaption_PaymentTerms(DocLang: Code[10]): Text[40]
    begin
        if IsEnglish(DocLang) then exit('Payment Terms');
        exit('Condiciones de pago');
    end;

    local procedure GetCaption_PaymentMethod(DocLang: Code[10]): Text[40]
    begin
        if IsEnglish(DocLang) then exit('Payment Method');
        exit('Forma de pago');
    end;

    local procedure GetTermsWarrantyText(DocLang: Code[10]): Text[2048]
    begin
        if IsEnglish(DocLang) then
            exit(
              'This order is subject to the general terms and conditions of sale and warranty available on our website: https://www.planetpower.es/condiciones' + '\n' +
              'and is expressly accepted by both parties by means of this invoice.'
            );
        // Español
        exit(
          'El presente pedido está sujeto a las condiciones generales de venta y garantía que puede ver en nuestra web: https://www.planetpower.es/condiciones' + '\n' +
          'y son expresamente aceptadas por ambas partes mediante esta factura.'
        );
    end;

    local procedure GetCompanyRegistryText(DocLang: Code[10]): Text[1024]
    begin
        if IsEnglish(DocLang) then
            exit('Bizkaia Commercial Registry, volume 4,590, page 215, sheet BI-43480, entry 1');
        // Español
        exit('Registro Mercantil de Vizcaya, al tomo 4.590, folio 215, hoja BI-43480, inscripción 1');
    end;
}
