using System.Data.Common;
using System.Globalization;
using System.Text;
using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a formula says to a function of Excel's connectors to databases, in the words of a connection.</summary>
/// <param name="Function">The function: "Sql.Database".</param>
/// <param name="Source">
/// How the database is reached: the string the formula gives for a driver or provider, a record of its settings written as
/// one, and for a server and its database "Data Source=server;Initial Catalog=sales".
/// </param>
/// <param name="Command">What is asked, in the database's own language; null where the formula gives no query.</param>
sealed record DatabaseCall(string Function, string Source, string? Command)
{
    /// <summary>Null for a function that asks no database, or none in a language of its own.</summary>
    public static DatabaseCall? Of(string function, IReadOnlyList<MValue> arguments)
    {
        var text = new StringBuilder();
        switch (function)
        {
            case "Odbc.Query" or "OleDb.Query":
                Settings(0);
                return new(function, text.ToString(), Text(1));
            case "AdoDotNet.Query":
                Add("Provider", Text(0));
                Settings(1);
                return new(function, text.ToString(), Text(2));
            case "Odbc.DataSource" or "OleDb.DataSource":
                Settings(0);
                break;
            case "AdoDotNet.DataSource":
                Add("Provider", Text(0));
                Settings(1);
                break;
            case "Sql.Database" or "MySQL.Database" or "PostgreSQL.Database" or "DB2.Database" or "Informix.Database" or "Sybase.Database" or "AnalysisServices.Database":
                Add("Data Source", Text(0));
                Add("Initial Catalog", Text(1));
                break;
            case "Oracle.Database" or "Teradata.Database" or "SapHana.Database":
                Add("Data Source", Text(0));
                break;
            default:
                return null;
        }
        return new(function, text.ToString(), (arguments[^1] as MRecord)?.Option("Query") is MText query ? query.Text : null);

        string Text(int argument) => ((MText)arguments[argument]).Text;

        void Add(string name, string value) => DbConnectionStringBuilder.AppendKeyValuePair(text, name, value, function.StartsWith("Odbc.", StringComparison.Ordinal));

        void Settings(int argument)
        {
            switch (arguments[argument])
            {
                case MText whole:
                    text.Append(text.Length > 0 && whole.Text.Length > 0 ? ";" : "").Append(whole.Text);
                    break;
                case MRecord settings:
                    foreach (var name in settings.Names)
                    {
                        Add(name, settings[name] switch
                        {
                            MText said => said.Text,
                            MNumber number => number.Double.ToString(CultureInfo.InvariantCulture),
                            MLogical logical => logical.IsTrue ? "True" : "False",
                            var other => throw MException.NotOfType(other, MType.Text),
                        });
                    }
                    break;
                case var other:
                    throw MException.NotOfType(other, MType.Text);
            }
        }
    }
}
