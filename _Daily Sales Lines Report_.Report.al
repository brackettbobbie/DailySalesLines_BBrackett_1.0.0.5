report 50115 "Daily Sales Lines Report"
{
    UsageCategory = ReportsAndAnalysis;
    ApplicationArea = All;
    DefaultLayout = Excel;
    ExcelLayout = 'DailySalesLinesReport.xlsx';

    dataset
    {
        dataitem(Integer; Integer)
        {
            DataItemTableView = SORTING(Number);

            column(Document_No; DocumentNo)
            {
            }
            column(Line_No; LineNo)
            {
            }
            column(Type; Type)
            {
            }
            column(No; ItemNo)
            {
            }
            column(Description; Description)
            {
            }
            column(Quantity; Quantity)
            {
            }
            column(Unit_Price; Format(UnitPrice, 0, '<Precision,5:5><Standard Format,0>'))
            {
            }
            column(Line_Amount; Format(LineAmount, 0, '<Precision,5:5><Standard Format,0>'))
            {
            }
            column(Customer_No; CustomerNo)
            {
            }
            column(Category; Category)
            {
            }
            column(Is_Archived; IsArchived)
            {
            }
            column(SystemCreatedAt; Format(CreatedAt, 0, '<Day,2>/<Month,2>/<Year4>'))
            {
            }
            trigger OnPreDataItem()
            begin
                SetRange(Number, 1, TotalLines);
            end;
            trigger OnAfterGetRecord()
            begin
                if Number <= ActiveLines then GetActiveSalesLineData(Number)
                else
                    GetArchivedSalesLineData(Number - ActiveLines);
            end;
        }
    }
    requestpage
    {
        layout
        {
            area(Content)
            {
                group(Options)
                {
                    field(ReportDate; ReportDate)
                    {
                        ApplicationArea = All;
                        Caption = 'Report Date';
                        ToolTip = 'Specifies the date for which you want to see sales lines. If left blank, yesterday''s date will be used.';
                    }
                }
            }
        }
    }
    var ReportDate: Date;
    ActiveSalesLine: Record "Sales Line";
    ArchivedSalesLine: Record "Sales Line Archive";
    DocumentNo: Code[20];
    LineNo: Integer;
    Type: Text;
    ItemNo: Code[20];
    Description: Text[100];
    Quantity: Decimal;
    UnitPrice: Decimal;
    LineAmount: Decimal;
    CustomerNo: Code[20];
    IsArchived: Text;
    Category: Text;
    CreatedAt: DateTime;
    ActiveLines: Integer;
    ArchivedLines: Integer;
    TotalLines: Integer;
    trigger OnInitReport()
    begin
        ReportDate:=CalcDate('<-1D>', WorkDate());
    end;
    trigger OnPreReport()
    begin
        if ReportDate = 0D then ReportDate:=CalcDate('<-1D>', WorkDate());
        CountLines();
    end;
    local procedure CountLines()
    begin
        ActiveSalesLine.SetRange("Document Type", ActiveSalesLine."Document Type"::Order);
        ActiveSalesLine.SetRange(SystemCreatedAt, CreateDateTime(ReportDate, 000000T), CreateDateTime(ReportDate, 235959T));
        ActiveLines:=ActiveSalesLine.Count;
        ArchivedSalesLine.SetRange("Document Type", ArchivedSalesLine."Document Type"::Order);
        ArchivedSalesLine.SetRange(SystemCreatedAt, CreateDateTime(ReportDate, 000000T), CreateDateTime(ReportDate, 235959T));
        ArchivedLines:=ArchivedSalesLine.Count;
        TotalLines:=ActiveLines + ArchivedLines;
    end;
    local procedure GetActiveSalesLineData(LineNumber: Integer)
    var
        SalesHeader: Record "Sales Header";
    begin
        ActiveSalesLine.SetRange("Document Type", ActiveSalesLine."Document Type"::Order);
        ActiveSalesLine.SetRange(SystemCreatedAt, CreateDateTime(ReportDate, 000000T), CreateDateTime(ReportDate, 235959T));
        if ActiveSalesLine.FindSet()then ActiveSalesLine.Next(LineNumber - 1);
        DocumentNo:=ActiveSalesLine."Document No.";
        LineNo:=ActiveSalesLine."Line No.";
        Type:=Format(ActiveSalesLine.Type);
        ItemNo:=ActiveSalesLine."No.";
        Description:=ActiveSalesLine.Description;
        Quantity:=ActiveSalesLine.Quantity;
        UnitPrice:=ActiveSalesLine."Unit Price";
        LineAmount:=ActiveSalesLine."Line Amount";
        if SalesHeader.Get(ActiveSalesLine."Document Type", ActiveSalesLine."Document No.")then CustomerNo:=SalesHeader."Sell-to Customer No."
        else
            CustomerNo:='';
        IsArchived:='No';
        CreatedAt:=ActiveSalesLine.SystemCreatedAt;
        Category:=ActiveSalesLine."Item Category Code";
    end;
    local procedure GetArchivedSalesLineData(LineNumber: Integer)
    begin
        ArchivedSalesLine.SetRange("Document Type", ArchivedSalesLine."Document Type"::Order);
        ArchivedSalesLine.SetRange(SystemCreatedAt, CreateDateTime(ReportDate, 000000T), CreateDateTime(ReportDate, 235959T));
        if ArchivedSalesLine.FindSet()then ArchivedSalesLine.Next(LineNumber - 1);
        DocumentNo:=ArchivedSalesLine."Document No.";
        LineNo:=ArchivedSalesLine."Line No.";
        Type:=Format(ArchivedSalesLine.Type);
        ItemNo:=ArchivedSalesLine."No.";
        Description:=ArchivedSalesLine.Description;
        Quantity:=ArchivedSalesLine.Quantity;
        UnitPrice:=ArchivedSalesLine."Unit Price";
        LineAmount:=ArchivedSalesLine."Line Amount";
        CustomerNo:=ArchivedSalesLine."Sell-to Customer No.";
        IsArchived:='Yes';
        CreatedAt:=ArchivedSalesLine.SystemCreatedAt;
        Category:=ArchivedSalesLine."Item Category Code";
    end;
}
