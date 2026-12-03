report 50105 "Export Vendors"
{
    Caption = 'Export Vendors';
    UsageCategory = Administration;
    ApplicationArea = All;
    ProcessingOnly = true;

    dataset
    {
        dataitem(Vendor; Vendor)
        {
            trigger OnPreDataItem()
            begin
                Vendor.SetAutoCalcFields(Balance, "Balance (LCY)", "Payments (LCY)", "Balance Due (LCY)");
                CreateExcelHeader();
            end;

            trigger OnAfterGetRecord()
            begin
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
        ExcelBuffer.AddColumn(Vendor.FieldCaption("No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor.FieldCaption(Name), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor.FieldCaption("Balance (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor.FieldCaption("Balance Due (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor.FieldCaption("Purchaser Code"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor.FieldCaption("Payments (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
    end;

    local procedure CreateExcelBody()
    begin
        ExcelBuffer.NewRow();
        ExcelBuffer.AddColumn(Vendor."No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor.Name, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor."Balance (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor."Balance Due (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor."Purchaser Code", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Vendor."Payments (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
    end;

    local procedure CreatExcelBook();
    begin
        ExcelBuffer.CreateNewBook('Vendor Balance');
        ExcelBuffer.WriteSheet('Vendor Balance', CompanyName, UserId);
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
        FileName: Label 'Vendor Balance %1 -%2';
        StartDate: Date;
        EndDate: Date;
}