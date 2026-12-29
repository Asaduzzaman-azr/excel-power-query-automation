let
    Source = Excel.CurrentWorkbook(){[Name="RawSales"]}[Content],
    Indexed = Table.AddIndexColumn(Source, "Source Row", 1, 1, Int64.Type),
    ToText = (v as any) as text => if v = null then "" else Text.Trim(Text.From(v, "en-US")),
    ToNum = (v as any) as nullable number => try Number.From(v, "en-US") otherwise null,
    ToDate = (v as any) as nullable date => try Date.From(v, "en-US") otherwise null,
    Normalized = Table.TransformColumns(Indexed,{
        {"Invoice ID", each Text.Upper(ToText(_)), type text},
        {"Invoice Date", ToDate, type nullable date},
        {"Region", each Text.Proper(ToText(_)), type text},
        {"Channel", each Text.Proper(ToText(_)), type text},
        {"Product Code", each Text.Upper(ToText(_)), type text},
        {"Quantity", ToNum, type nullable number},
        {"Unit Price", ToNum, type nullable number},
        {"Discount Rate", ToNum, type nullable number},
        {"Returned Qty", ToNum, type nullable number},
        {"Status", each Text.Proper(ToText(_)), type text}
    }),
    MasterOriginal = Excel.CurrentWorkbook(){[Name="ProductMaster"]}[Content],
    Master = Table.TransformColumns(MasterOriginal,{{"Product Code", each Text.Upper(ToText(_)), type text}}),
    MasterChecked = if Table.RowCount(Master) <> Table.RowCount(Table.Distinct(Master, {"Product Code"})) then error "Product Master has duplicate product codes" else Master,
    Join = Table.NestedJoin(Normalized,{"Product Code"},MasterChecked,{"Product Code"},"ProductLookup",JoinKind.LeftOuter),
    Product = Table.ExpandTableColumn(Join,"ProductLookup",{"Product","Category"},{"Product","Category"}),
    Validity = Table.AddColumn(Product,"PreDecision", each
        if [Status]="Cancelled" then "Excluded"
        else if [Invoice ID]="" or [Invoice Date]=null or not List.Contains({"North","South","East","West"},[Region]) or not List.Contains({"Retail","Wholesale","Online"},[Channel])
        or [Product]=null or [Category]=null or [Quantity]=null or [Unit Price]=null or [Discount Rate]=null or [Returned Qty]=null or [Status]<>"Delivered" then "Review"
        else if [Quantity]<=0 or [Unit Price]<=0 or [Discount Rate]<0 or [Discount Rate]>1 or [Returned Qty]<0 or [Returned Qty]>[Quantity] or Number.RoundDown([Quantity])<>[Quantity] or Number.RoundDown([Returned Qty])<>[Returned Qty] then "Review"
        else "Valid", type text),
    FirstValidInvoice = Table.Group(Table.SelectRows(Validity, each [PreDecision]="Valid"), {"Invoice ID"},{{"First Source Row",each List.Min([Source Row]),Int64.Type}}),
    Matched = Table.NestedJoin(Validity,{"Invoice ID"},FirstValidInvoice,{"Invoice ID"},"First",JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Matched,"First",{"First Source Row"},{"First Source Row"}),
    Decision = Table.AddColumn(Expanded,"Decision", each if [PreDecision]<>"Valid" then [PreDecision] else if [Source Row]=[First Source Row] then "Accepted" else "Duplicate", type text),
    Reason = Table.AddColumn(Decision,"Reason",each if [Decision]="Accepted" then "Validated" else if [Decision]="Excluded" then "Cancelled invoice" else if [Decision]="Duplicate" then "Repeated valid invoice ID" else "Invalid or missing required field",type text)
in
    Table.Sort(Reason,{{"Source Row",Order.Ascending}})
