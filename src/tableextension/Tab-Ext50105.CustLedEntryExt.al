tableextension 50105 "Cust Led Entry Ext" extends "Cust. Ledger Entry"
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