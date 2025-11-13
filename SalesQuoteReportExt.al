reportextension 50201 "Sales Quote Report Ext" extends 1304
{
    dataset
    {
        // === Totales en CABECERA calculados SOLO con descuento de LÍNEA ===
        add(Header)
        {
            // Devuelven texto formateado a 2 decimales (para Word)
            column(Custom_Subtotal_ExclVAT; CalcHeaderSubtotalExclVAT("Document Type", "No.")) { }
            column(Custom_Total_VAT; CalcHeaderTotalVAT("Document Type", "No.")) { }
            column(Custom_Total_InclVAT; CalcHeaderTotalInclVAT("Document Type", "No.")) { }
            column(TotalInvoiceDiscountAmount_Fix; CalcInvoiceDiscountTotalById("Document Type", "No.")) { }
            column(DocumentDateFormatted; GetLocalizedDate("Document Date")) { }
            // Bloque 1: Condiciones de venta y garantía (bilingüe)
            column(TermsWarrantyText; GetTermsWarrantyText("Language Code")) { }

            // Bloque 2: Nota registral (bilingüe)
            column(CompanyRegistryText; GetCompanyRegistryText("Language Code")) { }
        }


        // === TUS COLUMNAS DE LÍNEA (como las tienes) ===
        add(Line)
        {
            column(Custom_UnitPrice_Display; CalcUnitPriceDisplay(Description, FormattedUnitPrice, Type)) { }

            column(Custom_LineDiscount_Display; CalcLineDiscountDisplay(
                                                    "Line Discount %",
                                                    "Line Discount Amount",
                                                    Quantity,
                                                    "Unit Price",
                                                    Type,
                                                    "Document Type",
                                                    "Document No.",
                                                    "Line No."))
            { }

            column(Custom_LineAmount_Display; CalcLineAmountDisplay(
                                        FormattedLineAmount,
                                        Quantity,
                                        "Unit Price",
                                        Type,
                                        "Line Discount %",
                                        "Line Discount Amount",
                                        "Document Type",
                                        "Document No.",
                                        "Line No."))
            { }
        }
    }

    // =======================
    // FUNCIONES (simples y sin triggers)
    // =======================

    // --- Totales en cabecera (para Word) ---
    local procedure CalcHeaderSubtotalExclVAT(DocType: Enum "Sales Document Type"; DocNo: Code[20]): Text[100]
    var
        SL: Record "Sales Line";
        sumBase: Decimal;
        netSubtotal: Decimal;
    begin
        // Suma de base sin IVA: Line Amount (incluye dto. de línea), excluyendo líneas en blanco
        SL.SetRange("Document Type", DocType);
        SL.SetRange("Document No.", DocNo);
        SL.SetFilter(Type, '<>%1', SL.Type::" "); // evita líneas de tipo vacío
        SL.CalcSums("Line Amount");
        sumBase := SL."Line Amount";

        // Restar descuento en factura (repartido en líneas)
        netSubtotal := sumBase - CalcInvoiceDiscountTotalById(DocType, DocNo);

        exit(Format(Round(netSubtotal, 0.00001), 0, '<Precision,2:2><Standard Format,0>'));
    end;


    local procedure CalcHeaderTotalVAT(DocType: Enum "Sales Document Type"; DocNo: Code[20]): Text[100]
    var
        SH: Record "Sales Header";
        SL: Record "Sales Line";
        sumVAT: Decimal;
        lineBase: Decimal;
        lineVAT: Decimal;
        amountRnd: Decimal;
    begin
        // Header para moneda y flags
        if not SH.Get(DocType, DocNo) then
            exit('0');

        amountRnd := GetAmountRoundingPrecision(SH."Currency Code");

        // IVA por línea = (Line Amount - Inv. Discount Amount) * VAT %
        SL.SetRange("Document Type", DocType);
        SL.SetRange("Document No.", DocNo);
        SL.SetFilter(Type, '<>%1', SL.Type::" "); // evita líneas en blanco

        if SL.FindSet() then
            repeat
                // Base sin IVA y sin descuento global
                lineBase := SL."Line Amount" - SL."Inv. Discount Amount";
                if SL."VAT %" <> 0 then
                    lineVAT := Round(lineBase * SL."VAT %" / 100, amountRnd)
                else
                    lineVAT := 0;

                sumVAT += lineVAT;
            until SL.Next() = 0;

        exit(Format(Round(sumVAT, 0.00001), 0, '<Precision,2:2><Standard Format,0>'));
    end;

    // --- helper para redondeo por moneda ---
    local procedure GetAmountRoundingPrecision(CurrencyCode: Code[10]): Decimal
    var
        GLSetup: Record "General Ledger Setup";
        Curr: Record Currency;
    begin
        if CurrencyCode = '' then begin
            if GLSetup.Get() then
                exit(GLSetup."Amount Rounding Precision");
            exit(0.01); // fallback
        end else begin
            if Curr.Get(CurrencyCode) then
                exit(Curr."Amount Rounding Precision");
            exit(0.01); // fallback
        end;
    end;

    local procedure CalcHeaderTotalInclVAT(DocType: Enum "Sales Document Type"; DocNo: Code[20]): Text[100]
    var
        // Reutilizamos las dos funciones de arriba como decimales para no duplicar bucles
        baseDec: Decimal;
        vatDec: Decimal;
    begin
        baseDec := GetHeaderSubtotalExclVATDecimal(DocType, DocNo);
        vatDec := GetHeaderTotalVATDecimal(DocType, DocNo);
        exit(Format(Round(baseDec + vatDec, 0.00001), 0, '<Precision,2:2><Standard Format,0>'));
    end;

    // Helpers decimales (internos) para evitar recalcular texto → número
    local procedure GetHeaderSubtotalExclVATDecimal(DocType: Enum "Sales Document Type"; DocNo: Code[20]): Decimal
    var
        SL: Record "Sales Line";
        sumBase: Decimal;
        invDisc: Decimal;
    begin
        // Base sin IVA = suma(Line Amount) - suma(Inv. Discount Amount)
        SL.SetRange("Document Type", DocType);
        SL.SetRange("Document No.", DocNo);
        SL.SetFilter(Type, '<>%1', SL.Type::" "); // ignora líneas en blanco

        SL.CalcSums("Line Amount");
        sumBase := SL."Line Amount";

        // Reutiliza tu helper existente:
        invDisc := CalcInvoiceDiscountTotalById(DocType, DocNo);

        exit(sumBase - invDisc);
    end;


    local procedure GetHeaderTotalVATDecimal(DocType: Enum "Sales Document Type"; DocNo: Code[20]): Decimal
    var
        SH: Record "Sales Header";
        SL: Record "Sales Line";
        sumVAT: Decimal;
        lineBase: Decimal;
        lineVAT: Decimal;
        amountRnd: Decimal;
    begin
        if not SH.Get(DocType, DocNo) then
            exit(0);

        amountRnd := GetAmountRoundingPrecision(SH."Currency Code");

        SL.SetRange("Document Type", DocType);
        SL.SetRange("Document No.", DocNo);
        SL.SetFilter(Type, '<>%1', SL.Type::" ");

        if SL.FindSet() then
            repeat
                // Base neta por línea = Line Amount - Inv. Discount Amount (sin IVA)
                lineBase := SL."Line Amount" - SL."Inv. Discount Amount";

                // IVA línea: aplica % con redondeo de importe de la moneda
                if SL."VAT %" <> 0 then
                    lineVAT := Round(lineBase * SL."VAT %" / 100, amountRnd)
                else
                    lineVAT := 0;

                sumVAT += lineVAT;
            until SL.Next() = 0;

        exit(sumVAT);
    end;





    // --- Tus funciones de línea (sin cambios de firma) ---
    local procedure CalcUnitPriceDisplay(Description: Text[100]; FormattedUnitPrice: Text; LineType: Enum "Sales Line Type"): Text[100]
    begin
        if (Description <> '') and (LineType <> LineType::" ") then
            exit(FormattedUnitPrice)
        else
            exit('');
    end;

    local procedure CalcLineDiscountDisplay(
        LineDiscPctFromDataset: Decimal;
        LineDiscAmt: Decimal;
        Qty: Decimal;
        UnitPrice: Decimal;
        LineType: Enum "Sales Line Type";
        DocType: Enum "Sales Document Type";
        DocNo: Code[20];
        LineNo: Integer): Text[100]
    var
        SL: Record "Sales Line";
        effPct: Decimal;
    begin
        if LineType = LineType::" " then
            exit('');

        effPct := LineDiscPctFromDataset;
        if (effPct = 0) and (LineDiscAmt <> 0) and (Qty <> 0) and (UnitPrice <> 0) then
            effPct := Round(LineDiscAmt / (Qty * UnitPrice) * 100, 0.00001);
        if effPct = 0 then
            if SL.Get(DocType, DocNo, LineNo) then
                effPct := SL."Line Discount %";

        if effPct = 0 then
            exit('')
        else
            exit(Format(Round(effPct, 0.1), 0, '<Precision,1:1><Standard Format,0>') + '%');

    end;

    local procedure CalcLineAmountDisplay(
        LineAmountFormatted: Text;
        Qty: Decimal;
        UnitPrice: Decimal;
        LineType: Enum "Sales Line Type";
        LineDiscPctFromDataset: Decimal;
        LineDiscAmt: Decimal;
        DocType: Enum "Sales Document Type";
        DocNo: Code[20];
        LineNo: Integer): Text[100]
    var
        SL: Record "Sales Line";
        effPct: Decimal;
        total: Decimal;
    begin
        if LineType = LineType::" " then
            exit('');

        effPct := LineDiscPctFromDataset;
        if (effPct = 0) and (LineDiscAmt <> 0) and (Qty <> 0) and (UnitPrice <> 0) then
            effPct := Round(LineDiscAmt / (Qty * UnitPrice) * 100, 0.00001);
        if effPct = 0 then
            if SL.Get(DocType, DocNo, LineNo) then
                effPct := SL."Line Discount %";

        total := Qty * UnitPrice;
        if effPct <> 0 then
            total := Round(total * (1 - effPct / 100), 0.00001);

        exit(Format(total, 0, '<Precision,2:2><Standard Format,0>'));
    end;

    local procedure CalcInvoiceDiscountTotalOpen(var SalesHeader: Record "Sales Header"): Decimal
    var
        SL: Record "Sales Line";
    begin
        SL.SetRange("Document Type", SalesHeader."Document Type");
        SL.SetRange("Document No.", SalesHeader."No.");
        SL.CalcSums("Inv. Discount Amount");
        exit(SL."Inv. Discount Amount");
    end;


    local procedure CalcInvoiceDiscountTotalById(DocumentType: Enum "Sales Document Type"; DocumentNo: Code[20]): Decimal
    var
        SH: Record "Sales Header";
    begin
        if SH.Get(DocumentType, DocumentNo) then
            exit(CalcInvoiceDiscountTotalOpen(SH));
        exit(0);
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




}