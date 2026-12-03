report 50102 "Export Vendor Ledger Entries"
{
    Caption = 'Export Vendor Ledger Entries';
    UsageCategory = Administration;
    ApplicationArea = All;
    ProcessingOnly = true;

    dataset
    {
        dataitem(VLE; "Vendor Ledger Entry")
        {
            DataItemTableView = sorting("Document Type", "Posting Date") where("Posting Date" = filter(<> 0D));
            trigger OnPreDataItem()
            begin
                VLE.SetAutoCalcFields("Original Amount", Amount, "Amount (LCY)", "Original Amount", "Remaining Amount", "Remaining Amt. (LCY)");
                CreateExcelHeader();
            end;

            trigger OnAfterGetRecord()
            begin
                Clear(RegisterNo);
                GLRegRec.SetFilter("From Entry No.", '<%1|=%1', VLE."Entry No.");
                GLRegRec.SetFilter("To Entry No.", '>%1|=%2', VLE."Entry No.", VLE."Entry No.");
                if GLRegRec.FindFirst() then
                    RegisterNo := GLRegRec."No.";
                CreateExcelBody();
            end;
        }
    }
    trigger OnInitReport()
    begin
        ExcelBuffer.DeleteAll();
    end;

    trigger OnPostReport()
    begin
        CreatExcelBook();
    end;

    local procedure CreateExcelHeader()
    var
    begin
        ExcelBuffer.AddColumn(VLE.FieldCaption("Posting Date"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Date);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Document Type"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Document No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn('GL Register No.', false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("External Document No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Vendor No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Vendor Name"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption(Description), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Currency Code"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Original Amount"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption(Amount), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Amount (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Remaining Amount"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Remaining Amt. (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        // ExcelBuffer.AddColumn(VLE.FieldCaption("Sales (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Due Date"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Date);
        ExcelBuffer.AddColumn(VLE.FieldCaption(Open), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.FieldCaption("Entry No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);

    end;

    local procedure CreateExcelBody()
    begin
        ExcelBuffer.NewRow();
        ExcelBuffer.AddColumn(VLE."Posting Date", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Date);
        ExcelBuffer.AddColumn(VLE."Document Type", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Document No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(RegisterNo, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."External Document No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Vendor No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Vendor Name", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.Description, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Currency Code", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Original Amount", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE.Amount, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Amount (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Remaining Amount", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Remaining Amt. (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        //ExcelBuffer.AddColumn(VLE."Sales (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Due Date", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Date);
        ExcelBuffer.AddColumn(VLE.Open, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(VLE."Entry No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
    end;

    local procedure CreatExcelBook();
    begin
        ExcelBuffer.CreateNewBook('Vendor Ledger Entries');
        ExcelBuffer.WriteSheet('Vendor Ledger Entries', CompanyName, UserId);
        ExcelBuffer.CloseBook();
        ExcelBuffer.SetFriendlyFilename(StrSubstNo(FileName, FORMAT(StartDate, 10, '<Year4><Month,2><Day,2>'), FORMAT(EndDate, 10, '<Year4><Month,2><Day,2>')));
        ExcelBuffer.OpenExcel();
    end;

    procedure SetDates(StartD: Date; EndD: Date)
    begin
        StartDate := StartD;
        EndDate := EndD;
    end;

    var
        ExcelBuffer: Record "Excel Buffer" temporary;
        FileName: Label 'Vendor Ledger Entries %1 -%2';
        StartDate: Date;
        EndDate: Date;
        RegisterNo: Integer;
        GLRegRec: Record "G/L Register";
}