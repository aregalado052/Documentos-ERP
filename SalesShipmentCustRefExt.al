reportextension 50202 "Sales Shipment Cust Ref Ext" extends 1308
{
    dataset
    {

        add(Header)
        {
            // Devuelven texto formateado a 2 decimales (para Word)
            column(LocalizedDocumentTitleLabel; GetLocalizedDocumentTitleLabel("Language Code")) { }

            column(TermsWarrantyText; GetTermsWarrantyText("Language Code")) { }

            // Bloque 2: Nota registral (bilingüe)
            column(CompanyRegistryText; GetCompanyRegistryText("Language Code")) { }

            column(DocumentDateFormatted; GetLocalizedDate("Shipment Date")) { }
        }
        add(Line)
        {
            column(CustomerItemReference_Display; GetCustomerItemReference("No.", "Sell-to Customer No."))
            {
                // Campo que muestra la referencia del cliente
            }
        }
    }

    local procedure GetCustomerItemReference(ItemNo: Code[20]; CustomerNo: Code[20]): Text[50]
    var
        ItemReference: Record "Item Reference";
        Ref: Text[50];
    begin


        ItemReference.Reset();
        ItemReference.SetRange("Reference Type", ItemReference."Reference Type"::Customer);
        ItemReference.SetRange("Reference Type No.", CustomerNo);
        ItemReference.SetRange("Item No.", ItemNo);

        if ItemReference.FindFirst() then begin
            Ref := ItemReference."Reference No.";

        end else begin
            Ref := ItemNo;

        end;

        exit(Ref);


    end;

    local procedure IsEnglish(DocLang: Code[10]): Boolean
    var
        L: Text[10];
    begin
        L := UpperCase(Format(DocLang));
        exit(L in ['ENU', 'EN-US', 'EN-GB', 'EN']); // añade variantes si usas otras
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

    local procedure GetLocalizedDocumentTitleLabel(DocLang: Code[10]): Text[100]
    begin
        if IsEnglish(DocLang) then
            exit('DELIVERY NOTE');
        // Español
        exit('ALBARAN');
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



}


