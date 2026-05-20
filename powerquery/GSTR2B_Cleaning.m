let
    Source = Excel.CurrentWorkbook(){[Name="tblRaw2B"]}[Content],
    TrimText = Table.TransformColumns(Source, List.Transform(Table.ColumnNames(Source), each {_, each if Value.Is(_, type text) then Text.Trim(_) else _, type any})),
    UpperGSTIN = Table.TransformColumns(TrimText, {{"GSTIN", Text.Upper, type text}}),
    CleanGSTIN = Table.TransformColumns(UpperGSTIN, {{"GSTIN", each Text.Select(_, {"A".."Z","0".."9"}), type text}}),
    StandardDate = Table.TransformColumns(CleanGSTIN, {{"Invoice Date", each try Date.From(_) otherwise null, type date}}),
    TaxNumeric = Table.TransformColumnTypes(StandardDate,{{"Taxable Value", type number},{"CGST", type number},{"SGST", type number},{"IGST", type number},{"CESS", type number}}),
    AddKey = Table.AddColumn(TaxNumeric, "DupKey", each [GSTIN]&"|"&Text.From([Invoice Number])&"|"&Date.ToText([Invoice Date],"yyyy-MM-dd")&"|"&Text.From([Taxable Value])),
    RemoveDup = Table.Distinct(AddKey, {"DupKey"}),
    RemoveKey = Table.RemoveColumns(RemoveDup,{"DupKey"})
in
    RemoveKey
