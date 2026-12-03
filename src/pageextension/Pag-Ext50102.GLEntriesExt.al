pageextension 50102 "GL Entries Ext" extends "General Ledger Entries"
{
    layout
    {
        addafter("External Document No.")
        {
            field("External Document Remarks"; Rec."External Document Remarks")
            {
                ApplicationArea = All;
            }
            field("Employee Remarks"; Rec."Employee Remarks")
            {
                ApplicationArea = All;
            }
            field("G/L Register No."; RegisterNo)
            {
                ApplicationArea = All;
            }
        }
    }
    actions
    {
        addafter("F&unctions")
        {
            action(ExportReports)
            {
                Caption = 'Export Reports';
                ApplicationArea = All;
                Image = Export;
                trigger OnAction()
                var
                    ExportReport: Report "Export Reports";
                begin
                    ExportReport.Run();
                end;
            }
        }
    }
    trigger OnAfterGetRecord()
    begin
        Clear(RegisterNo);
        GLRegRec.SetFilter("From Entry No.", '<%1|=%1', Rec."Entry No.");
        GLRegRec.SetFilter("To Entry No.", '>%1|=%2', Rec."Entry No.", Rec."Entry No.");
        if GLRegRec.FindFirst() then
            RegisterNo := GLRegRec."No.";
    end;

    var
        RegisterNo: Integer;
        GLRegRec: Record "G/L Register";
}