reportextension 50203 "Sales Invoice Report Ext" extends 1306
{
    dataset
    {


        add(Header)
        {
            // Devuelven texto formateado a 2 decimales (para Word)

            column(TotalInvoiceDiscountAmount_Fix; CalcPostedInvDiscByNo("No.")) { }

            column(InvoiceDiscountLabel; GetInvoiceDiscountLabel("Language Code")) { }
            column(DocumentDateFormatted; GetLocalizedDate("Document Date")) { }
            // Bloque 1: Condiciones de venta y garantía (bilingüe)
            column(TermsWarrantyText; GetTermsWarrantyText("Language Code")) { }

            // Bloque 2: Nota registral (bilingüe)
            column(CompanyRegistryText; GetCompanyRegistryText("Language Code")) { }
        }
        add(Line)
        {
            // Mostrar referencia del cliente (si existe) o número interno
            column(CustomerItemReference_Display; GetCustomerItemReference("No.", "Sell-to Customer No.")) { }

            // Visualización condicional de precio, descuento y total
            column(Custom_UnitPrice_Display; CalcUnitPriceDisplay(Description, FormattedUnitPrice, Type)) { }
            column(Custom_LineDiscount_Display; CalcLineDiscountDisplay("Line Discount %", Type)) { }
            column(Custom_LineAmount_Display; CalcLineAmountDisplay(FormattedLineAmount, Type)) { }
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

        if ItemReference.FindFirst() then
            Ref := ItemReference."Reference No."
        else
            Ref := ItemNo;

        exit(Ref);
    end;

    local procedure CalcUnitPriceDisplay(Description: Text[100]; FormattedUnitPrice: Text; LineType: Enum "Sales Line Type"): Text[100]
    begin
        if (Description <> '') and (LineType.AsInteger() <> 5) then
            exit(FormattedUnitPrice)
        else
            exit('');
    end;

    local procedure CalcLineDiscountDisplay(LineDiscount: Decimal; LineType: Enum "Sales Line Type"): Text[100]
    begin
        if (LineDiscount <> 0) and (LineType.AsInteger() <> 5) then
            exit(Format(LineDiscount) + '%')
        else
            exit('');
    end;

    local procedure CalcLineAmountDisplay(LineAmountFormatted: Text; LineType: Enum "Sales Line Type"): Text[100]
    begin
        if (LineAmountFormatted <> '') and (LineType.AsInteger() <> 5) then
            exit(LineAmountFormatted)
        else
            exit('');
    end;

    local procedure CalcPostedInvDiscByNo(DocumentNo: Code[20]): Decimal
    var
        SIL: Record "Sales Invoice Line";
    begin
        SIL.SetRange("Document No.", DocumentNo);
        SIL.CalcSums("Inv. Discount Amount");
        exit(SIL."Inv. Discount Amount");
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


    local procedure GetTermsWarrantyText(DocLang: Code[10]): Text[2048]
    begin
        if IsEnglish(DocLang) then
            exit(
              'This quotation is subject to the general terms and conditions of sale and warranty available on our website: https://www.planetpower.es/condiciones' + '\n' +
              'and is expressly accepted by both parties by means of this invoice.'
            );
        // Español
        exit(
          'La presente oferta está sujeta a las condiciones generales de venta y garantía que puede ver en nuestra web: https://www.planetpower.es/condiciones' + '\n' +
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

    local procedure GetInvoiceDiscountLabel(DocLang: Code[10]): Text[1024]
    begin
        if IsEnglish(DocLang) then
            exit('Invoice Discount');
        // Español
        exit('Descuento factura');
    end;


}
