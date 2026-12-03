report 50104 "Export Customers"
{
    Caption = 'Export Customers';
    UsageCategory = Administration;
    ApplicationArea = All;
    ProcessingOnly = true;

    dataset
    {
        dataitem(Customer; Customer)
        {
            trigger OnPreDataItem()
            begin
                Customer.SetAutoCalcFields(Balance, "Balance (LCY)", "Sales (LCY)", "Balance Due (LCY)");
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
        ExcelBuffer.AddColumn(Customer.FieldCaption("No."), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer.FieldCaption(Name), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer.FieldCaption("Balance (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer.FieldCaption("Balance Due (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer.FieldCaption("Salesperson Code"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer.FieldCaption("Sales (LCY)"), false, '', true, false, false, '', ExcelBuffer."Cell Type"::Text);
    end;

    local procedure CreateExcelBody()
    begin
        ExcelBuffer.NewRow();
        ExcelBuffer.AddColumn(Customer."No.", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer.Name, false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer."Balance (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer."Balance Due (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer."Salesperson Code", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
        ExcelBuffer.AddColumn(Customer."Sales (LCY)", false, '', false, false, false, '', ExcelBuffer."Cell Type"::Text);
    end;

    local procedure CreatExcelBook();
    begin
        ExcelBuffer.CreateNewBook('Customer Balance');
        ExcelBuffer.WriteSheet('Customer Balance', CompanyName, UserId);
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
        FileName: Label 'Customer Balance %1 -%2';
        StartDate: Date;
        EndDate: Date;
}