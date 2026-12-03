tableextension 50100 "Gen Jnl Line Ext" extends "Gen. Journal Line"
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