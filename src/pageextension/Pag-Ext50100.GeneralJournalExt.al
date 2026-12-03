pageextension 50100 "General Journal Ext" extends "General Journal"
{
    layout
    {
        addafter("Account No.")
        {
            field("Employee Remarks"; Rec."Employee Remarks")
            {
                ApplicationArea = All;
            }

        }
        modify("External Document No.")
        {
            Visible = true;
        }
        addafter("External Document No.")
        {
            field("External Document Remarks"; Rec."External Document Remarks")
            {
                ApplicationArea = All;
            }
        }
    }
}