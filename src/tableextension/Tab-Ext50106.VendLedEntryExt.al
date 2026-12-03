tableextension 50106 "Vend Led Entry Ext" extends "Vendor Ledger Entry"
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