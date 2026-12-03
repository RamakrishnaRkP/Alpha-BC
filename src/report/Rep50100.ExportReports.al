report 50100 "Export Reports"
{
    Caption = 'Export Reports';
    UsageCategory = ReportsAndAnalysis;
    //ApplicationArea = All;
    ProcessingOnly = true;

    dataset
    {

    }
    requestpage
    {
        layout
        {
            area(Content)
            {
                group("Date Filters")
                {
                    field("Start Date"; StartDate)
                    {
                        ApplicationArea = All;

                    }
                    field("End Date"; EndDate)
                    {
                        ApplicationArea = All;

                    }
                }
            }
        }
    }
    trigger OnPreReport()
    begin

        Clear(OStream);
        Clear(IStream);
        GLAcct.Reset();
        GLAcct.SetRange("Date Filter", StartDate, EndDate);
        if GLAcct.FindSet() then begin
            // TempBlob.CreateOutStream(OStream);
            TrialBalanceRep.SetTableView(GLAcct);
            //TrialBalanceRep.UseRequestPage(true);
            //  TrialBalanceRep.SaveAs('', ReportFormat::Xml, OStream);
            //  TempBlob.CreateInStream(Istream);
            //  FileName := 'Trial Balance' + FORMAT(StartDate, 10, '<Year4><Month,2><Day,2>') + ' -' + FORMAT(EndDate, 10, '<Year4><Month,2><Day,2>') + '.xlsx';
            // DownloadFromStream(IStream, '', 'E:\AlphaWave\', '', FileName);
            TrialBalanceRep.RunModal();
        end;
        CLERec.Reset();
        CLERec.SetRange("Posting Date", StartDate, EndDate);
        if CLERec.FindSet() then begin
            ExportCLE.SetDates(StartDate, EndDate);
            ExportCLE.SetTableView(CLERec);
            // ExportCLE.UseRequestPage(false);
            ExportCLE.Run();
        end;
        VLERec.Reset();
        VLERec.SetRange("Posting Date", StartDate, EndDate);
        if VLERec.FindSet() then begin
            ExportVLE.SetDates(StartDate, EndDate);
            ExportVLE.SetTableView(VLERec);
            // ExportVLE.UseRequestPage(false);
            ExportVLE.Run();
        end;
        GLEntryRec.Reset();
        GLEntryRec.SetRange("Posting Date", StartDate, EndDate);
        if GLEntryRec.FindSet() then begin
            ExportGLE.SetDates(StartDate, EndDate);
            ExportGLE.SetTableView(GLEntryRec);
            //ExportGLE.UseRequestPage(false);
            ExportGLE.Run();
        end;
        CustRec.Reset();
        CustRec.SetRange("Date Filter", StartDate, EndDate);
        if CustRec.FindSet() then begin
            ExportCustomers.SetDates(StartDate, EndDate);
            ExportCustomers.SetTableView(CustRec);
            ExportCustomers.Run();
        end;
        VendRec.Reset();
        VendRec.SetRange("Date Filter", StartDate, EndDate);
        if VendRec.FindSet() then begin
            ExportVendors.SetDates(StartDate, EndDate);
            ExportVendors.SetTableView(VendRec);
            ExportVendors.Run();
        end;

    end;

    var
        TempBlob: Codeunit "Temp Blob";
        FileManagement: Codeunit "File Management";
        StartDate: Date;
        EndDate: Date;
        OStream: OutStream;
        TrialBalanceRep: Report "Trial Balance";
        GLAcct: Record "G/L Account";
        IStream: InStream;
        FileName: Text;
        ExportCLE: Report "Export Customer Ledger Entries";
        CLERec: Record "Cust. Ledger Entry";
        VLERec: Record "Vendor Ledger Entry";
        GLEntryRec: Record "G/L Entry";
        ExportVLE: Report "Export Vendor Ledger Entries";
        ExportGLE: Report "Export General Ledger Entries";
        CustRec: Record Customer;
        VendRec: Record Vendor;
        ExportCustomers: Report "Export Customers";
        ExportVendors: Report "Export Vendors";

}