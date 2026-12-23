// What the answers say of a value: a text that tells its kind, its type where that is not the plain one of its kind,
// its metadata, and for structures their parts, each with the error it holds in place of a value. Excel and the engine
// both evaluate this function, so both answers are written the same way. An error is told by its reason and its
// detail; its message, which every program words for itself, only where the question itself says it.
//
// The arguments: a function that gives the value, the question, and whether to tell all messages.
(value as function, question as text, messages as logical) as text =>
    let
        Region = "en-US",
        Char = (c) =>
            let
                n = Character.ToNumber(c)
            in
                if c = """" or c = "\" then "\" & c
                else if n = 9 then "\t"
                else if n = 10 then "\n"
                else if n = 13 then "\r"
                else if n < 32 or (n >= 127 and n < 161) or n = 173 or (n >= 8192 and n < 8304) or n >= 57344 then "\u" & Text.PadStart(Number.ToText(n, "X", Region), 4, "0")
                else c,
        Quoted = (t) => try """" & Text.Combine(List.Transform(Text.ToList(t), Char)) & """" otherwise "utf-16 " & Binary.ToText(Text.ToBinary(t, TextEncoding.Unicode), BinaryEncoding.Hex),
        Name = (t) => if t <> "" and Text.Select(t, {"a".."z", "A".."Z", "0".."9", ".", "_"}) = t then t else Quoted(t),
        Number = (x) =>
            if Number.IsNaN(x) then "#nan"
            else if x = #infinity then "#infinity"
            else if x = -#infinity then "-#infinity"
            else if x = 0 and 1 / x < 0 then "-0"
            else Number.ToText(x, "G29", Region),
        // Types that have names of their own beside those of the language.
        Named = {
            [Name = "Int64.Type", Type = Int64.Type], [Name = "Int32.Type", Type = Int32.Type], [Name = "Int16.Type", Type = Int16.Type],
            [Name = "Int8.Type", Type = Int8.Type], [Name = "Byte.Type", Type = Byte.Type], [Name = "Single.Type", Type = Single.Type],
            [Name = "Double.Type", Type = Double.Type], [Name = "Decimal.Type", Type = Decimal.Type], [Name = "Currency.Type", Type = Currency.Type],
            [Name = "Percentage.Type", Type = Percentage.Type], [Name = "Guid.Type", Type = Guid.Type], [Name = "Character.Type", Type = Character.Type],
            [Name = "Uri.Type", Type = Uri.Type], [Name = "Password.Type", Type = Password.Type]
        },
        Kinds = {
            [Name = "null", Type = type null], [Name = "logical", Type = type logical], [Name = "number", Type = type number], [Name = "text", Type = type text],
            [Name = "date", Type = type date], [Name = "time", Type = type time], [Name = "datetime", Type = type datetime],
            [Name = "datetimezone", Type = type datetimezone], [Name = "duration", Type = type duration], [Name = "binary", Type = type binary], [Name = "type", Type = type type]
        },
        Type = (t) =>
            let
                plain = Type.NonNullable(t),
                named = List.First(List.Select(Named, (n) => n[Type] = plain), null),
                kind = List.First(List.Select(Kinds, (k) => Type.Is(plain, k[Type])), null),
                facets = Type.Facets(plain),
                told = List.Select(Record.FieldNames(facets), (f) => Record.Field(facets, f) <> null),
                written =
                    if Type.Is(t, type none) then "none"
                    else if Type.Is(t, type null) then "null"
                    else if named <> null then named[Name]
                    else if kind <> null then kind[Name]
                    else if Type.Is(plain, type list) then (if plain = type list then "list" else "{" & @Type(Type.ListItem(plain)) & "}")
                    else if Type.Is(plain, type record) then (if plain = type record then "record" else "[" & Fields(Type.RecordFields(plain), Type.IsOpenRecord(plain)) & "]")
                    else if Type.Is(plain, type table) then
                        (if plain = type table then "table"
                        else "table [" & Fields(Type.RecordFields(Type.TableRow(plain)), Type.IsOpenRecord(Type.TableRow(plain))) & "]"
                            & Text.Combine(List.Transform(Type.TableKeys(plain), (k) => (if k[Primary] then " key " else " unique ") & Text.Combine(List.Transform(k[Columns], Name), "+"))))
                    else if Type.Is(plain, type function) then (if plain = type function then "function" else Function(plain))
                    else "anynonnull",
                faceted = if List.IsEmpty(told) then written else written & " with " & Record(Record.SelectFields(facets, told), 0)
            in
                if Type.IsNullable(t) and not Type.Is(t, type null) then (if plain = type anynonnull then "any" else "nullable " & faceted) else faceted,
        Fields = (fields, open) =>
            Text.Combine(
                List.Transform(Record.FieldNames(fields), (n) => (if Record.Field(fields, n)[Optional] then "optional " else "") & Name(n) & " = " & Type(Record.Field(fields, n)[Type]))
                    & (if open then {"..."} else {}), ", "),
        Function = (t) =>
            let
                parameters = Type.FunctionParameters(t),
                needed = Type.FunctionRequiredParameters(t),
                names = Record.FieldNames(parameters)
            in
                "function (" & Text.Combine(List.Transform(List.Positions(names), (i) => (if i >= needed then "optional " else "") & Name(names{i}) & " as " & Type(Record.Field(parameters, names{i}))), ", ")
                    & ") as " & Type(Type.FunctionReturn(t)),
        Record = (r, depth) => "[" & Text.Combine(List.Transform(Record.FieldNames(r), (n) => Name(n) & " = " & Told(() => Record.Field(r, n), depth + 1)), ", ") & "]",
        List = (l, depth) =>
            let
                count = List.Count(List.FirstN(l, 300))
            in
                "{" & Text.Combine(List.Transform(List.FirstN({0 .. 299}, count), (i) => Told(() => l{i}, depth + 1)) & (if count = 300 then {"..."} else {}), ", ") & "}",
        Table = (t, depth) =>
            let
                columns = Table.ColumnNames(t),
                count = Table.RowCount(Table.FirstN(t, 300))
            in
                Type(Value.Type(t)) & " {" & Text.Combine(List.Transform(List.FirstN({0 .. 299}, count), (i) => "{" & Text.Combine(List.Transform(columns, (c) => Told(() => Record.Field(t{i}, c), depth + 1)), ", ") & "}"), ", ") & "}",
        ErrorNames = {"Reason", "Message", "Detail", "Message.Format", "Message.Parameters", "ErrorCode"},
        Value = (x, depth) =>
            let
                of = Value.Type(x),
                failure = x is record and Record.FieldNames(x) = ErrorNames,
                body =
                    if depth > 20 then "..."
                    else if x is null then "null"
                    else if x is logical then (if x then "true" else "false")
                    else if x is number then Number(x)
                    else if x is text then Quoted(x)
                    else if x is date then "date " & Date.ToText(x, "yyyy-MM-dd", Region)
                    else if x is time then "time " & Time.ToText(x, "HH:mm:ss.FFFFFFF", Region)
                    else if x is datetime then "datetime " & DateTime.ToText(x, "yyyy-MM-dd HH:mm:ss.FFFFFFF", Region)
                    else if x is datetimezone then "datetimezone " & DateTimeZone.ToText(x, "yyyy-MM-dd HH:mm:ss.FFFFFFFzzz", Region)
                    else if x is duration then "duration " & Duration.ToText(x)
                    else if x is binary then "binary " & Binary.ToText(x, BinaryEncoding.Hex)
                    else if x is type then "type " & Type(x)
                    else if x is function then Function(of)
                    else if failure then "(error " & Error(x, depth) & ")"
                    else if x is record then Record(x, depth)
                    else if x is list then List(x, depth)
                    else if x is table then Table(x, depth)
                    else "?",
                typed = if x is null or x is type or x is function or x is table or failure then "" else Type(of),
                plain = {"", "logical", "number", "text", "date", "time", "datetime", "datetimezone", "duration", "binary", "list", "record"},
                notes = Value.Metadata(x),
                own = if x is record and not failure then "[" & Text.Combine(List.Transform(Record.FieldNames(x), (n) => Name(n) & " = any"), ", ") & "]" else ""
            in
                (if List.Contains(plain, typed) or typed = own then "" else "<" & typed & "> ")
                    & body & (if Record.FieldCount(notes) = 0 or failure or depth > 20 then "" else " meta " & Record(notes, depth + 1)),
        Told = (f, depth) =>
            let
                r = try Value(f(), depth)
            in
                if r[HasError] then "error " & Error(r[Error], depth) else r[Value],
        // Where in the question an error of its text stands.
        Place = (d) => "at " & Text.Combine(List.Transform(d, (e) => let r = e[Location][Range] in
            Text.Combine(List.Transform({r[Start][Line], r[Start][Column], r[End][Line], r[End][Column]}, Number), ":")), ", "),
        Error = (e, depth) =>
            let
                reason = Text.From(e[Reason]),
                message = Text.From(e[Message]),
                said = message <> null and message <> "" and (messages or Text.Contains(question, message) or (e[Message.Format] <> null and Text.Contains(question, e[Message.Format]))),
                detail = if depth > 5 then "..." else try Place(e[Detail]) otherwise Told(() => e[Detail], depth + 1)
            in
                (if reason = null then "null" else reason) & " | " & (if said then message & " | " else "") & detail
    in
        Told(value, 0)
