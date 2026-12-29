let
    Source = StageSales,
    Result = Table.SelectColumns(Source,{"Source Row","Invoice ID","Decision","Reason"})
in
    Result
