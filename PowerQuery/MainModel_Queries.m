// Power Query (M) code extracted from 2026_Main_Model.xlsx so it can be read on GitHub.
// The workbook is the source of truth; this file is a read-only copy.

section Section1;

shared #"2025_Pitching_Projections" = let
    Source = Csv.Document(File.Contents("C:\Users\Zach\OneDrive\Documents\FantasySports\2026_Fantasy_Baseball_Model\ProjectionData\ATC_2026_Pitching_Projections.csv"),[Delimiter=",", Columns=69, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Name", type text}, {"Team", type text}, {"W", type number}, {"L", type number}, {"QS", type number}, {"ERA", type number}, {"G", type number}, {"GS", type number}, {"SV", type number}, {"HLD", type number}, {"IP", type number}, {"TBF", type number}, {"H", type number}, {"R", type number}, {"ER", type number}, {"HR", type number}, {"BB", type number}, {"IBB", type text}, {"HBP", type number}, {"SO", type number}, {"K/9", type number}, {"BB/9", type number}, {"K/BB", type number}, {"HR/9", type number}, {"K%", type number}, {"BB%", type number}, {"K-BB%", type number}, {"AVG", type number}, {"WHIP", type number}, {"BABIP", type number}, {"LOB%", type number}, {"GB%", type number}, {"HR/FB", type text}, {"FIP", type number}, {"WAR", type number}, {"RA9-WAR", type number}, {"ADP", type number}, {"InterSD", type text}, {"InterSK", type text}, {"IntraSD", type text}, {"PlayerId", type text}}),
    Custom1 = Table.FromRecords(
    Table.TransformRows(
        #"Changed Type",
        each Record.TransformFields(
            _,
            {"G", (val) => if _[Name] = "Jacob Misiorowski" then 13 else val}
        )
    )
)
in
    Custom1;

shared PlayerIDMapping = let
    Source = Csv.Document(Web.Contents("https://docs.google.com/spreadsheets/d/1JgczhD5VDQ1EiXqVG-blttZcVwbZd5_Ne_mefUGwJnk/pub?gid=0&single=true&output=csv"),[Delimiter=",", Columns=45, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"IDPLAYER", type text}, {"PLAYERNAME", type text}, {"BIRTHDATE", type date}, {"FIRSTNAME", type text}, {"LASTNAME", type text}, {"TEAM", type text}, {"LG", type text}, {"POS", type text}, {"IDFANGRAPHS", type text}, {"FANGRAPHSNAME", type text}, {"MLBID", Int64.Type}, {"MLBNAME", type text}, {"CBSID", Int64.Type}, {"CBSNAME", type text}, {"RETROID", type text}, {"BREFID", type text}, {"NFBCID", Int64.Type}, {"NFBCNAME", type text}, {"ESPNID", Int64.Type}, {"ESPNNAME", type text}, {"KFFLNAME", type text}, {"DAVENPORTID", type text}, {"BPID", Int64.Type}, {"YAHOOID", Int64.Type}, {"YAHOONAME", type text}, {"MSTRBLLNAME", type text}, {"BATS", type text}, {"THROWS", type text}, {"FANTPROSNAME", type text}, {"LASTCOMMAFIRST", type text}, {"ROTOWIREID", Int64.Type}, {"FANDUELNAME", type text}, {"FANDUELID", Int64.Type}, {"DRAFTKINGSNAME", type text}, {"OTTONEUID", Int64.Type}, {"HQID", Int64.Type}, {"RAZZBALLNAME", type text}, {"FANTRAXID", type text}, {"FANTRAXNAME", type text}, {"ROTOWIRENAME", type text}, {"ALLPOS", type text}, {"NFBCLASTFIRST", type text}, {"ACTIVE", type text}, {"UNDERDOG", type text}, {"RAZZBALLID", Int64.Type}}),
    #"Filtered Rows" = Table.SelectRows(#"Changed Type", each [FANGRAPHSNAME] <> "Shohei Ohtani" or [POS] <> "P"),
    #"Removed Duplicates" = Table.Distinct(#"Filtered Rows", {"IDFANGRAPHS"}),
    #"Replaced Value" = Table.ReplaceValue(#"Removed Duplicates","Nate Eovaldi","Nathan Eovaldi",Replacer.ReplaceText,{"ESPNNAME"}),
    #"Replaced Value1" = Table.ReplaceValue(#"Replaced Value","Matt Boyd","Matthew Boyd",Replacer.ReplaceText,{"ESPNNAME"}),
    #"Replaced Value2" = Table.ReplaceValue(#"Replaced Value1","Luis Garcia","Luis Garcia Jr.",Replacer.ReplaceText,{"ESPNNAME"})
in
    #"Replaced Value2";

shared PositionMappings = let
    Source = Csv.Document(File.Contents("C:\Users\Zach\OneDrive\Documents\FantasySports\2026_Fantasy_Baseball_Model\Resources\PositionMapping\PositionMappings.csv"),[Delimiter=",", Columns=13, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"ESPNID", Int64.Type}, {"FullName", type text}, {"C", Int64.Type}, {"X1B", Int64.Type}, {"X2B", Int64.Type}, {"X3B", Int64.Type}, {"SS", Int64.Type}, {"OF", Int64.Type}, {"MI", Int64.Type}, {"CI", Int64.Type}, {"UTIL", Int64.Type}, {"SP", Int64.Type}, {"RP", Int64.Type}}),
    #"Added Conditional Column" = Table.AddColumn(#"Changed Type", "HitPosition", each if [C] = 1 then "C" else if [X2B] = 1 then "2B" else if [X3B] = 1 then "3B" else if [OF] = 1 then "OF" else if [SS] = 1 then "SS" else if [X1B] = 1 then "1B" else if [UTIL] = 1 then "UTIL" else "P"),
    #"Renamed Columns" = Table.RenameColumns(#"Added Conditional Column",{{"FullName", "ESPNNAME"}}),
    #"Filtered Rows1" = Table.SelectRows(#"Renamed Columns", each [ESPNID] <> 4872686),
    #"Filtered Rows2" = Table.SelectRows(#"Filtered Rows1", each ([ESPNID] <> 40618))
in
    #"Filtered Rows2";

shared ScoringTable = let
    Source = Excel.CurrentWorkbook(){[Name="ScoringTable"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Result", type text}, {"Score", type number}})
in
    #"Changed Type";

shared PitcherPointProjections = let
    Source = #"2025_Pitching_Projections",
    #"Renamed Columns1" = Table.RenameColumns(Source,{{"HR", "HR_Against"}, {"SO", "K_P"}, {"BB", "BB_P"}, {"H", "H_P"}, {"HLD", "HD"}, {"R", "R_P"}, {"IBB", "IBB_P"}}),
    #"Added Custom" = Table.AddColumn(#"Renamed Columns1", "CG", each if [GS] > 0 then [GS] * List.Max({-0.258387494659707+([IP]/[GS])*0.0435429378604174+[ERA]*0.00538667880539456, 0}) else 0),
    #"Removed Columns" = Table.RemoveColumns(#"Added Custom",{"BS"}),
    #"Added Custom1" = Table.AddColumn(#"Removed Columns", "BS", each if [SV]+[HD]>1 then
[G] * (-0.00215943232793454 + [ERA] * 0.00684467643754826 + ([SV]/[G]) * 0.119909867810117 + ([HD]/[G]) * 0.102422838813914 + ([K_P]/[G]) * -0.00132479295069747) else 
0),
    #"Unpivoted Columns" = Table.UnpivotOtherColumns(#"Added Custom1", {"Name", "Team", "PlayerId"}, "Attribute", "Value"),
    #"Renamed Columns" = Table.RenameColumns(#"Unpivoted Columns",{{"Attribute", "Result"}, {"Value", "Projection"}}),
    #"Merged Queries" = Table.NestedJoin(#"Renamed Columns", {"Result"}, ScoringTable, {"Result"}, "ScoringTable", JoinKind.LeftOuter),
    #"Changed Type1" = Table.TransformColumnTypes(#"Merged Queries",{{"Projection", type number}}),
    #"Replaced Value" = Table.ReplaceValue(#"Changed Type1",null,0,Replacer.ReplaceValue,{"Projection"}),
    #"Expanded ScoringTable" = Table.ExpandTableColumn(#"Replaced Value", "ScoringTable", {"Score"}, {"ScoringTable.Score"}),
    #"Filtered Rows" = Table.SelectRows(#"Expanded ScoringTable", each ([ScoringTable.Score] <> null)),
    #"Inserted Multiplication" = Table.AddColumn(#"Filtered Rows", "Multiplication", each [ScoringTable.Score] * [Projection], type number),
    #"Renamed Columns2" = Table.RenameColumns(#"Inserted Multiplication",{{"Multiplication", "Points"}}),
    #"Grouped Rows" = Table.Group(#"Renamed Columns2", {"Name", "Team", "PlayerId"}, {{"Points", each List.Sum([Points]), type number}})
in
    #"Grouped Rows";

shared MasterPitcherTable = let
    Source = PlayerIDMapping,
    #"Removed Columns" = Table.RemoveColumns(Source,{"FIRSTNAME", "LASTNAME", "MLBID", "MLBNAME", "CBSID", "CBSNAME", "RETROID", "BREFID", "NFBCID", "NFBCNAME", "KFFLNAME", "DAVENPORTID", "BPID", "YAHOOID", "YAHOONAME", "MSTRBLLNAME", "BATS", "THROWS", "FANTPROSNAME", "LASTCOMMAFIRST", "ROTOWIREID", "FANDUELNAME", "FANDUELID", "DRAFTKINGSNAME", "OTTONEUID", "HQID", "RAZZBALLNAME", "FANTRAXID", "FANTRAXNAME", "ROTOWIRENAME", "ALLPOS", "NFBCLASTFIRST", "ACTIVE", "UNDERDOG", "RAZZBALLID"}),
    #"Reordered Columns" = Table.ReorderColumns(#"Removed Columns",{"IDPLAYER", "PLAYERNAME", "BIRTHDATE", "TEAM", "ESPNNAME", "LG", "POS", "IDFANGRAPHS", "FANGRAPHSNAME", "ESPNID"}),
    #"Removed Columns1" = Table.RemoveColumns(#"Reordered Columns",{"PLAYERNAME"}),
    #"Reordered Columns1" = Table.ReorderColumns(#"Removed Columns1",{"ESPNNAME", "TEAM", "POS", "BIRTHDATE", "IDPLAYER", "LG", "IDFANGRAPHS", "FANGRAPHSNAME", "ESPNID"}),
    #"Removed Columns2" = Table.RemoveColumns(#"Reordered Columns1",{"IDPLAYER", "LG"}),
    #"Merged Queries" = Table.NestedJoin(#"Removed Columns2", {"IDFANGRAPHS"}, PitcherPointProjections, {"PlayerId"}, "PitcherPointProjections", JoinKind.RightOuter),
    #"Replaced Value" = Table.ReplaceValue(#"Merged Queries","",each _[FANGRAPHSNAME],Replacer.ReplaceValue,{"ESPNNAME"}),
    #"Filtered Rows2" = Table.SelectRows(#"Replaced Value", each true),
    #"Expanded PitcherPointProjections" = Table.ExpandTableColumn(#"Filtered Rows2", "PitcherPointProjections", {"Points"}, {"Points"}),
    #"Filtered Rows" = Table.SelectRows(#"Expanded PitcherPointProjections", each ([ESPNNAME] <> null)),
    #"Filtered Rows1" = Table.SelectRows(#"Filtered Rows", each [Points] > 10),
    #"Merged Queries1" = Table.NestedJoin(#"Filtered Rows1", {"IDFANGRAPHS"}, #"2025_Pitching_Projections", {"PlayerId"}, "Steamer_2025_Pitching_Projections", JoinKind.LeftOuter),
    #"Expanded Steamer_2025_Pitching_Projections" = Table.ExpandTableColumn(#"Merged Queries1", "Steamer_2025_Pitching_Projections", {"G", "GS", "IP", "QS", "SV", "HLD", "K%", "K-BB%", "WHIP", "WAR", "Vol", "Skew"}, {"G", "GS", "IP", "QS", "SV", "HLD", "K%", "K-BB%", "WHIP", "WAR", "Vol", "Skew"}),
    #"Added Custom" = Table.AddColumn(#"Expanded Steamer_2025_Pitching_Projections", "PPG", each [Points]/[G]),
    #"Added Custom1" = Table.AddColumn(#"Added Custom", "POS.1", each if [GS] > 3 then "SP" else "RP"),
    #"Changed Type" = Table.TransformColumnTypes(#"Added Custom1",{{"PPG", type number}}),
    #"Removed Columns3" = Table.RemoveColumns(#"Changed Type",{"POS"}),
    #"Renamed Columns" = Table.RenameColumns(#"Removed Columns3",{{"POS.1", "POS"}}),
    #"Removed Columns4" = Table.RemoveColumns(#"Renamed Columns",{"GS"}),
    #"Reordered Columns2" = Table.ReorderColumns(#"Removed Columns4",{"ESPNNAME", "TEAM", "BIRTHDATE", "IDFANGRAPHS", "FANGRAPHSNAME", "ESPNID", "Points", "POS", "G", "IP", "K%", "K-BB%", "WHIP", "WAR", "PPG"}),
    #"Removed Columns5" = Table.RemoveColumns(#"Reordered Columns2",{"FANGRAPHSNAME"}),
    #"Reordered Columns3" = Table.ReorderColumns(#"Removed Columns5",{"ESPNNAME", "POS", "TEAM", "BIRTHDATE", "Points", "PPG", "IP", "G", "QS", "SV", "HLD", "K%", "K-BB%", "WHIP", "WAR", "Vol", "Skew"}),
    #"Removed Duplicates" = Table.Distinct(#"Reordered Columns3", {"ESPNNAME"}),
    #"Reordered Columns4" = Table.ReorderColumns(#"Removed Duplicates",{"ESPNNAME", "POS", "TEAM", "BIRTHDATE", "IDFANGRAPHS", "ESPNID", "Points", "PPG", "IP", "G", "QS", "SV", "HLD", "K%", "K-BB%", "WHIP", "WAR"}),
    #"Merged Queries2" = Table.NestedJoin(#"Reordered Columns4", {"POS"}, ReplacementValues, {"Position"}, "ReplacementValues", JoinKind.LeftOuter),
    #"Expanded ReplacementValues" = Table.ExpandTableColumn(#"Merged Queries2", "ReplacementValues", {"PPG"}, {"ReplacementValues.PPG"}),
    #"Renamed Columns1" = Table.RenameColumns(#"Expanded ReplacementValues",{{"ReplacementValues.PPG", "Replacement PPG"}}),
    Custom1 = Table.AddColumn(#"Renamed Columns1", "PPG Above Replacement", each [PPG] - [Replacement PPG]),
    Custom2 = Table.TransformColumnTypes(#"Custom1",{{"PPG Above Replacement", type number}}),
    Custom3 = Table.AddColumn(#"Custom2", "Points Above Replacement", each (if [POS] = "SP" and [G] < 14 then ([Points] + (14 - [G]) * [Replacement PPG] * 0.85) - (14 * [Replacement PPG]) else if [POS] = "RP" then ([Points] + (36 - [G]) * [Replacement PPG] * 0.95) - (36 * [Replacement PPG]) else [Points] - (14 * [Replacement PPG]))),
    Custom4 = Table.TransformColumnTypes(#"Custom3",{{"Points Above Replacement", type number}}),
    #"Reordered Columns5" = Table.ReorderColumns(Custom4,{"ESPNNAME", "POS", "TEAM", "BIRTHDATE", "IDFANGRAPHS", "ESPNID", "Points", "Points Above Replacement", "PPG", "PPG Above Replacement", "IP", "G", "QS", "SV", "HLD", "K%", "K-BB%", "WHIP", "WAR", "Vol", "Skew", "Replacement PPG"}),
    #"Removed Columns6" = Table.RemoveColumns(#"Reordered Columns5",{"Replacement PPG"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Removed Columns6",{{"Vol", type number}, {"Skew", type number}}),
    #"Filtered Rows3" = Table.SelectRows(#"Changed Type1", each ([ESPNNAME] <> "Shohei Ohtani"))
in
    #"Filtered Rows3";

shared #"2025_Hitting_Projections" = let
    Source = Csv.Document(File.Contents("C:\Users\Zach\OneDrive\Documents\FantasySports\2026_Fantasy_Baseball_Model\ProjectionData\ATC_2026_Hitting_Projections.csv"),[Delimiter=",", Columns=74, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Name", type text}, {"Team", type text}, {"G", type number}, {"PA", type number}, {"AB", type number}, {"H", type number}, {"1B", type number}, {"2B", type number}, {"3B", type number}, {"HR", type number}, {"R", type number}, {"RBI", type number}, {"BB", type number}, {"IBB", type number}, {"SO", type number}, {"HBP", type number}, {"SF", type number}, {"SH", type number}, {"GDP", type number}, {"SB", type number}, {"CS", type number}, {"AVG", type number}, {"BB%", type number}, {"K%", type number}, {"BB/K", type number}, {"OBP", type number}, {"SLG", type number}, {"wOBA", type number}, {"OPS", type number}, {"ISO", type number}, {"Spd", type number}, {"BABIP", type number}, {"UBR", type number}, {"wSB", type number}, {"wRC", type number}, {"wRAA", type number}, {"wRC+", type number}, {"BsR", type number}, {"Fld", type number}, {"Off", type number}, {"Def", type number}, {"WAR", type number}, {"ADP", type number}, {"InterSD", type number}, {"InterSK", type number}, {"IntraSD", type number}, {"Vol", type number}, {"Skew", type number}, {"Dim", type number}, {"FPTS", type number}, {"FPTS/G", type number}, {"SPTS", type number}, {"SPTS/G", type number}, {"NameASCII", type text}, {"PlayerId", type text}, {"MLBAMID", Int64.Type}})
in
    #"Changed Type";

shared HitterPointProjections = let
    Source = #"2025_Hitting_Projections",
    #"Renamed Columns1" = Table.RenameColumns(Source,{{"SO", "K"}}),
    #"Unpivoted Columns" = Table.UnpivotOtherColumns(#"Renamed Columns1", {"Name", "Team", "PlayerId"}, "Attribute", "Value"),
    #"Renamed Columns" = Table.RenameColumns(#"Unpivoted Columns",{{"Attribute", "Result"}, {"Value", "Projection"}}),
    #"Merged Queries" = Table.NestedJoin(#"Renamed Columns", {"Result"}, ScoringTable, {"Result"}, "ScoringTable", JoinKind.LeftOuter),
    #"Changed Type1" = Table.TransformColumnTypes(#"Merged Queries",{{"Projection", type number}}),
    #"Replaced Value" = Table.ReplaceValue(#"Changed Type1",null,0,Replacer.ReplaceValue,{"Projection"}),
    #"Expanded ScoringTable" = Table.ExpandTableColumn(#"Replaced Value", "ScoringTable", {"Score"}, {"ScoringTable.Score"}),
    #"Filtered Rows" = Table.SelectRows(#"Expanded ScoringTable", each ([ScoringTable.Score] <> null)),
    #"Inserted Multiplication" = Table.AddColumn(#"Filtered Rows", "Multiplication", each [ScoringTable.Score] * [Projection], type number),
    #"Renamed Columns2" = Table.RenameColumns(#"Inserted Multiplication",{{"Multiplication", "Points"}}),
    #"Grouped Rows" = Table.Group(#"Renamed Columns2", {"Name", "Team", "PlayerId"}, {{"Points", each List.Sum([Points]), type number}})
in
    #"Grouped Rows";

shared MasterHitterTable = let
    Source = PlayerIDMapping,
    #"Removed Columns" = Table.RemoveColumns(Source,{"FIRSTNAME", "LASTNAME", "MLBID", "MLBNAME", "CBSID", "CBSNAME", "RETROID", "BREFID", "NFBCID", "NFBCNAME", "KFFLNAME", "DAVENPORTID", "BPID", "YAHOOID", "YAHOONAME", "MSTRBLLNAME", "BATS", "THROWS", "FANTPROSNAME", "LASTCOMMAFIRST", "ROTOWIREID", "FANDUELNAME", "FANDUELID", "DRAFTKINGSNAME", "OTTONEUID", "HQID", "RAZZBALLNAME", "FANTRAXID", "FANTRAXNAME", "ROTOWIRENAME", "ALLPOS", "NFBCLASTFIRST", "ACTIVE", "UNDERDOG", "RAZZBALLID"}),
    #"Reordered Columns" = Table.ReorderColumns(#"Removed Columns",{"IDPLAYER", "PLAYERNAME", "BIRTHDATE", "TEAM", "ESPNNAME", "LG", "POS", "IDFANGRAPHS", "FANGRAPHSNAME", "ESPNID"}),
    #"Removed Columns1" = Table.RemoveColumns(#"Reordered Columns",{"PLAYERNAME"}),
    #"Reordered Columns1" = Table.ReorderColumns(#"Removed Columns1",{"ESPNNAME", "TEAM", "POS", "BIRTHDATE", "IDPLAYER", "LG", "IDFANGRAPHS", "FANGRAPHSNAME", "ESPNID"}),
    #"Removed Columns2" = Table.RemoveColumns(#"Reordered Columns1",{"IDPLAYER", "LG"}),
    #"Merged Queries" = Table.NestedJoin(#"Removed Columns2", {"IDFANGRAPHS"}, HitterPointProjections, {"PlayerId"}, "HitterPointProjections", JoinKind.RightOuter),
    Custom2 = Table.ReplaceValue(#"Merged Queries","",each _[FANGRAPHSNAME],Replacer.ReplaceValue,{"ESPNNAME"}),
    #"Filtered Rows3" = Table.SelectRows(Custom2, each ([ESPNNAME] <> "Chase Meidroth")),
    #"Expanded PitcherPointProjections" = Table.ExpandTableColumn(#"Filtered Rows3", "HitterPointProjections", {"Points"}, {"Points"}),
    #"Filtered Rows" = Table.SelectRows(#"Expanded PitcherPointProjections", each ([ESPNNAME] <> null)),
    #"Filtered Rows1" = Table.SelectRows(#"Filtered Rows", each [Points] > 10),
    #"Merged Queries1" = Table.NestedJoin(#"Filtered Rows1", {"IDFANGRAPHS"}, #"2025_Hitting_Projections", {"PlayerId"}, "2025_Hitting_Projections", JoinKind.LeftOuter),
    #"Expanded 2025_Hitting_Projections" = Table.ExpandTableColumn(#"Merged Queries1", "2025_Hitting_Projections", {"G", "AB", "H", "SO", "SB", "BB%", "K%", "wRC+", "WAR", "Vol", "Skew"}, {"G", "AB", "H", "K", "SB", "BB%", "K%", "wRC+", "WAR", "Vol", "Skew"}),
    #"Added Custom" = Table.AddColumn(#"Expanded 2025_Hitting_Projections", "PPG", each [Points]/[G]),
    #"Changed Type" = Table.TransformColumnTypes(#"Added Custom",{{"PPG", type number}}),
    #"Reordered Columns2" = Table.ReorderColumns(#"Changed Type",{"ESPNNAME", "POS", "TEAM", "BIRTHDATE", "IDFANGRAPHS", "FANGRAPHSNAME", "ESPNID", "Points", "PPG", "G", "AB", "H", "K", "SB", "BB%", "K%", "wRC+", "WAR", "Vol", "Skew"}),
    #"Removed Columns3" = Table.RemoveColumns(#"Reordered Columns2",{"FANGRAPHSNAME"}),
    #"Filtered Rows2" = Table.SelectRows(#"Removed Columns3", each [POS] <> "P" ),
    #"Merged Queries2" = Table.NestedJoin(#"Filtered Rows2", {"ESPNID"}, Table.SelectRows(PositionMappings, each ([HitPosition] <> "P")), {"ESPNID"}, "PositionMappings", JoinKind.LeftOuter),
    #"Expanded PositionMappings" = Table.ExpandTableColumn(#"Merged Queries2", "PositionMappings", {"HitPosition"}, {"PositionMappings.HitPosition"}),
    Custom1 = Table.NestedJoin(#"Expanded PositionMappings", {"ESPNNAME"}, Table.SelectRows(PositionMappings, each ([HitPosition] <> "P")), {"ESPNNAME"}, "PositionMappings2", JoinKind.LeftOuter),
    #"Expanded PositionMappings2" = Table.ExpandTableColumn(Custom1, "PositionMappings2", {"HitPosition"}, {"PositionMappings2.HitPosition"}),
    #"Added Custom3" = Table.AddColumn(#"Expanded PositionMappings2", "HitPosition", each if [PositionMappings.HitPosition] <> null then [PositionMappings.HitPosition] else [PositionMappings2.HitPosition]),
    #"Removed Columns6" = Table.RemoveColumns(#"Added Custom3",{"PositionMappings.HitPosition", "PositionMappings2.HitPosition"}),
    #"Merged Queries3" = Table.NestedJoin(#"Removed Columns6", {"HitPosition"}, ReplacementValues, {"Position"}, "ReplacementValues", JoinKind.LeftOuter),
    #"Expanded ReplacementValues" = Table.ExpandTableColumn(#"Merged Queries3", "ReplacementValues", {"PPG"}, {"ReplacementValues.PPG"}),
    #"Renamed Columns" = Table.RenameColumns(#"Expanded ReplacementValues",{{"HitPosition", "MV POS"}, {"ReplacementValues.PPG", "Replacement PPG"}}),
    #"Reordered Columns3" = Table.ReorderColumns(#"Renamed Columns",{"ESPNNAME", "POS", "MV POS", "TEAM", "BIRTHDATE", "IDFANGRAPHS", "ESPNID", "Points", "PPG", "G", "AB", "H", "K", "SB", "BB%", "K%", "wRC+", "WAR", "Vol", "Skew", "Replacement PPG"}),
    #"Removed Columns4" = Table.RemoveColumns(#"Reordered Columns3",{"POS"}),
    #"Added Custom1" = Table.AddColumn(#"Removed Columns4", "PPG Above Replacement", each [PPG] - [Replacement PPG]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Added Custom1",{{"PPG Above Replacement", type number}}),
    #"Added Custom2" = Table.AddColumn(#"Changed Type1", "Points Above Replacement", each ([Points] + (72 - [G]) * [Replacement PPG]) - (72 * [Replacement PPG])),
    #"Changed Type2" = Table.TransformColumnTypes(#"Added Custom2",{{"Points Above Replacement", type number}}),
    #"Reordered Columns4" = Table.ReorderColumns(#"Changed Type2",{"ESPNNAME", "MV POS", "TEAM", "BIRTHDATE", "IDFANGRAPHS", "ESPNID", "Points", "Points Above Replacement", "PPG", "PPG Above Replacement", "G", "AB", "H", "K", "SB", "BB%", "K%", "wRC+", "WAR", "Vol", "Skew", "Replacement PPG"}),
    #"Removed Columns5" = Table.RemoveColumns(#"Reordered Columns4",{"Replacement PPG"})
in
    #"Removed Columns5";

shared ReplacementValues = let
    Source = Excel.CurrentWorkbook(){[Name="Table2"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Position", type text}, {"Name", type text}, {"PPG", type number}})
in
    #"Changed Type";

shared StackedTable = let
    Source = MasterPitcherTable,
    #"Reordered Columns" = Table.ReorderColumns(Source,{"ESPNNAME", "POS", "TEAM", "BIRTHDATE", "IDFANGRAPHS", "ESPNID", "Points", "Points Above Replacement", "PPG", "PPG Above Replacement", "G", "IP", "QS", "SV", "HLD", "K%", "K-BB%", "WHIP", "WAR", "Vol", "Skew"}),
    #"Renamed Columns" = Table.RenameColumns(#"Reordered Columns",{{"IP", "IP/AB"}, {"QS", "QS/H"}, {"SV", "SV/K"}, {"HLD", "HLD/SB"}, {"K-BB%", "K-BB%/BB%"}, {"WHIP", "WHIP/wRC+"}}),
    #"Appended Query" = Table.Combine({#"Renamed Columns", Table.RenameColumns(MasterHitterTable, {{"MV POS", "POS"}, {"AB", "IP/AB"}, {"H", "QS/H"}, {"K", "SV/K"},{"SB", "HLD/SB"}, {"BB%", "K-BB%/BB%"}, {"wRC+", "WHIP/wRC+"}
    
})}),
    #"Multiplied Column" = Table.TransformColumns(#"Appended Query", {{"Points Above Replacement", each if ({"POS"}="SP" or {"POS"}="RP") then _ * 0 else _ * 1, type number}}),
    #"Added Conditional Column" = Table.AddColumn(#"Multiplied Column", "PAR Improved", each if [POS] = "SP" or [POS] = "RP" then [Points Above Replacement]*0.9 else [Points Above Replacement]),
    #"Changed Type" = Table.TransformColumnTypes(#"Added Conditional Column",{{"PAR Improved", type number}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type",{"Points Above Replacement"}),
    #"Reordered Columns1" = Table.ReorderColumns(#"Removed Columns",{"ESPNNAME", "POS", "TEAM", "BIRTHDATE", "IDFANGRAPHS", "ESPNID", "Points", "PAR Improved", "PPG", "PPG Above Replacement", "G", "IP/AB", "QS/H", "SV/K", "HLD/SB", "K%", "K-BB%/BB%", "WHIP/wRC+", "WAR", "Vol", "Skew"}),
    #"Renamed Columns1" = Table.RenameColumns(#"Reordered Columns1",{{"PAR Improved", "Points Above Replacement"}}),
    #"Merged Queries" = Table.FuzzyNestedJoin(#"Renamed Columns1", {"ESPNNAME"}, ESPNDefaultRankings, {"Name"}, "ESPNDefaultRankings", JoinKind.LeftOuter, [IgnoreCase=true, IgnoreSpace=true]),
    #"Expanded ESPNDefaultRankings" = Table.ExpandTableColumn(#"Merged Queries", "ESPNDefaultRankings", {"Rank", "FPTS"}, {"ESPNDefaultRankings.Rank", "ESPNDefaultRankings.FPTS"}),
    #"Renamed Columns2" = Table.RenameColumns(#"Expanded ESPNDefaultRankings",{{"ESPNDefaultRankings.Rank", "ESPNRank"}, {"ESPNDefaultRankings.FPTS", "ESPNFPTS"}})
in
    #"Renamed Columns2";

shared ESPNDefaultRankings = let
    Source = Excel.Workbook(File.Contents("C:\Users\Zach\OneDrive\Documents\FantasySports\2026_Fantasy_Baseball_Model\Resources\ESPN_Draft_Rankings_Default.xlsx"), null, true),
    TestCSVESPN_Sheet = Source{[Item="TestCSVESPN",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(TestCSVESPN_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"RANK", Int64.Type}, {"PLAYER", type text}, {"EXCLUDE", type text}, {"FPTS", type any}, {"Column5", type text}, {"Column6", type text}, {"Column7", type text}, {"Column8", type text}, {"Column9", type text}, {"Column10", type text}, {"Column11", type any}, {"Column12", type any}, {"Column13", type any}, {"Name", type text}, {"Rank", Int64.Type}, {"FPTS_1", type any}}),
    #"Renamed Columns" = Table.RenameColumns(#"Changed Type",{{"Rank", "Rank.1"}}),
    #"Removed Columns" = Table.RemoveColumns(#"Renamed Columns",{"RANK", "PLAYER", "EXCLUDE", "FPTS", "Column5", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13"}),
    #"Renamed Columns1" = Table.RenameColumns(#"Removed Columns",{{"Rank.1", "Rank"}, {"FPTS_1", "FPTS"}})
in
    #"Renamed Columns1";
