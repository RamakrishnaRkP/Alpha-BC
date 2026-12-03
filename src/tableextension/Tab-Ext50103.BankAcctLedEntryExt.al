tableextension 50103 "Bank Acct Led Entry Ext" extends "Bank Account Ledger Entry"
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