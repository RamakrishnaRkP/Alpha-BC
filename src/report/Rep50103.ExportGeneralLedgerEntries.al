report 50103 "Export General Ledger Entries"
{
    Caption = 'Export General Ledger Entries';
    UsageCategory = Administration;
    ApplicationArea = All;
    ProcessingOnly = true;

    dataset
    {
        dataitem(GLE; "G/L Entry")
        {
            DataItemTableView = sorting("Posting Date") where("Posting Date" = filter(<> 0D));
            trigger OnPreDataItem()
            begin
                // GLE.SetAutoCalcFields("Original Amount", Amount, "Amount (LCY)", "Original Amount", "Remaining Amount", "Remaining Amt. (LCY)");
                CreateExcelHeader();
            end;

            trigger OnAfterGetRecord()
            begin
                Clear(RegisterNo);
                GLRegRec.SetFilter("From Entry No.", '<%1|=%1', GLE."Entry No.");
                GLRegRec.SetFilter("To Entry No.", '>%1|=%2', GLE."Entry No.", GLE."Entry No.");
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
        ExcelBuffer.AddColumn(GLE.FieldCaption("Posting Date"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Date);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Document Type"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Document No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("G/L Account No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn('GL Register No.', false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("G/L Account Name"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption(Description), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Gen. Posting Type"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Gen. Bus. Posting Group"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Gen. Prod. Posting Group"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption(Amount), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Bal. Account Type"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Bal. Account Type"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("External Document No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("External Document Remarks"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Employee Remarks"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.FieldCaption("VAT Reporting Date"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Date);
        ExcelBuffer.AddColumn(GLE.FieldCaption("Entry No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);

    end;

    local procedure CreateExcelBody()
    begin
        ExcelBuffer.NewRow();
        ExcelBuffer.AddColumn(GLE."Posting Date", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Date);
        ExcelBuffer.AddColumn(GLE."Document Type", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."Document No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."G/L Account No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(RegisterNo, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."G/L Account Name", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.Description, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."Gen. Posting Type", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."Gen. Bus. Posting Group", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."Gen. Prod. Posting Group", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE.Amount, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."Bal. Account Type", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."Bal. Account Type", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."External Document No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."External Document Remarks", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."Employee Remarks", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(GLE."VAT Reporting Date", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Date);
        ExcelBuffer.AddColumn(GLE."Entry No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
    end;

    local procedure CreatExcelBook();
    begin
        ExcelBuffer.CreateNewBook('General Ledger Entries');
        ExcelBuffer.WriteSheet('General Ledger Entries', CompanyName, UserId);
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
        FileName: Label 'General Ledger Entries %1 -%2';
        StartDate: Date;
        EndDate: Date;
        RegisterNo: Integer;
        GLRegRec: Record "G/L Register";
}