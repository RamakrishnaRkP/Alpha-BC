tableextension 50104 "Check Led Entry Ext" extends "Check Ledger Entry"
{
    fields
    {
        field(50000; "Employee Remarks"; Text[200])
        {
            DataClassification = CustomerContent;
        }
        field(50001; "External Document Remarks"; Text[200])
        {
            DataClassification = CustomerContent;
        }
    }

}