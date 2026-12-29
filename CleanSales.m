let
    Accepted = Table.SelectRows(StageSales, each [Decision]="Accepted"),
    Month = Table.AddColumn(Accepted,"Month",each Date.StartOfMonth([Invoice Date]),type date),
    NetSales = Table.AddColumn(Month,"Net Sales",each Number.Round([Quantity]*[Unit Price]*(1-[Discount Rate]),2,RoundingMode.AwayFromZero),type number),
    ReturnValue = Table.AddColumn(NetSales,"Return Value",each Number.Round([Returned Qty]*[Unit Price]*(1-[Discount Rate]),2,RoundingMode.AwayFromZero),type number),
    Result = Table.SelectColumns(ReturnValue,{"Invoice ID","Invoice Date","Month","Region","Channel","Product Code","Product","Category","Quantity","Unit Price","Discount Rate","Returned Qty","Net Sales","Return Value"})
in
    Result
