// Reference Power Query (M) script - paste into Advanced Editor after loading
// tblRaw (Raw_Transactions), AliasDept, AliasCat, AliasSeg (Mappings alias tables) as queries.
// NOT executed by the project author; adjust names/culture to your environment.
let
    Source   = Excel.CurrentWorkbook(){[Name="tblRaw"]}[Content],
    NoDupes  = Table.Distinct(Source),
    Trimmed  = Table.TransformColumns(NoDupes, {{"Segment", each Text.Lower(Text.Trim(Text.From(_))), type text},
                                                {"Department", each Text.Lower(Text.Trim(Text.From(_ ?? ""))), type text},
                                                {"Category", each Text.Lower(Text.Trim(Text.From(_))), type text}}),
    Dept     = Table.NestedJoin(Trimmed, "Department", AliasDept, "Alias", "D", JoinKind.LeftOuter),
    DeptX    = Table.ExpandTableColumn(Dept, "D", {"Standard"}, {"Dept Std"}),
    Cat      = Table.NestedJoin(DeptX, "Category", AliasCat, "Alias", "C", JoinKind.LeftOuter),
    CatX     = Table.ExpandTableColumn(Cat, "C", {"Standard"}, {"Cat Std"}),
    Seg      = Table.NestedJoin(CatX, "Segment", AliasSeg, "Alias", "S", JoinKind.LeftOuter),
    SegX     = Table.ExpandTableColumn(Seg, "S", {"Standard"}, {"Seg Std"}),
    ToDate   = Table.AddColumn(SegX, "Date Clean", each
                   if Value.Is([Date], type datetime) or Value.Is([Date], type date) then Date.From([Date])
                   else try Date.FromText(Text.From([Date]), [Culture="en-GB"]) otherwise null, type date),
    ToNum    = Table.AddColumn(ToDate, "Actual", each
                   try Number.From(Text.Remove(Text.From([Amount]), {"₹", ",", " "})) otherwise null, type number),
    Valid    = Table.SelectRows(ToNum, each [Dept Std] <> null and [Cat Std] <> null and [Seg Std] <> null
                                         and [Date Clean] <> null and [Actual] <> null and [Actual] > 0),
    NoIdDup  = Table.Distinct(Valid, {"Transaction ID"}),
    Out      = Table.SelectColumns(NoIdDup, {"Transaction ID","Date Clean","Seg Std","Dept Std","Cat Std","Vendor","Actual"})
in
    Out
