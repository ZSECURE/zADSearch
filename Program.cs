using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

class Program
{
[STAThread]
static int Main(string[] args)
{
try
{
bool useLdaps = false;
string? user = null;
string? pass = null;

        var queryParts = new List<string>();
        for (int i = 0; i < args.Length; i++)
        {
            var a = args[i];
            if (a == "-h" || a == "--help" || a == "/?")
            {
                PrintUsage();
                return 0;
            }
            else if (a == "-s" || a == "--ldaps")
            {
                useLdaps = true;
            }
            else if (a == "-u" || a == "--user")
            {
                if (i + 1 >= args.Length) return Fail("Missing value for -u");
                user = args[++i];
            }
            else if (a == "-p" || a == "--pass" || a == "--password")
            {
                if (i + 1 >= args.Length) return Fail("Missing value for -p");
                pass = args[++i];
            }
            else
            {
                for (; i < args.Length; i++) queryParts.Add(args[i]);
                break;
            }
        }

        if (queryParts.Count == 0)
            return Fail("Missing query. See -h for usage.");

        if (!string.IsNullOrEmpty(user) && string.IsNullOrEmpty(pass))
            return Fail("You specified -u but not -p.");

        string query = string.Join(" ", queryParts);
        if (useLdaps)
        {
            query = Regex.Replace(query, "(?i)LDAP(?!S)://", "LDAPS://");
        }

        Console.OutputEncoding = Encoding.UTF8;

        // Late-bound COM: ADODB.Connection
        Type? tConn = Type.GetTypeFromProgID("ADODB.Connection");
        if (tConn == null) return Fail("ADODB.Connection is not registered on this system.");
        dynamic conn = Activator.CreateInstance(tConn)!;
        conn.Provider = "ADsDSOObject";
        conn.Open("Active Directory Provider", "", "", 0);

        // Late-bound COM: ADODB.Command
        Type? tCmd = Type.GetTypeFromProgID("ADODB.Command");
        if (tCmd == null) return Fail("ADODB.Command is not registered on this system.");
        dynamic cmd = Activator.CreateInstance(tCmd)!;
        cmd.ActiveConnection = conn;
        cmd.CommandText = query;

        // Optional properties (ignore if not supported)
        TrySetProperty(cmd, "Page Size", 1000);
        TrySetProperty(cmd, "Timeout", 30);

        if (!string.IsNullOrEmpty(user))
        {
            TrySetProperty(cmd, "User ID", user!);
            TrySetProperty(cmd, "Password", pass!);
            TrySetProperty(cmd, "Encrypt Password", true);
        }

        dynamic rs = cmd.Execute();

        // Header
        int fCount = (int)rs.Fields.Count;
        for (int i = 0; i < fCount; i++)
        {
            dynamic f = rs.Fields[i];
            Console.Write((string)f.Name);
            if (i < fCount - 1) Console.Write('\t');
        }
        Console.WriteLine();

        // Rows
        while (!(bool)rs.EOF)
        {
            for (int i = 0; i < fCount; i++)
            {
                dynamic fld = rs.Fields[i];
                object? val = fld.Value;
                if (val is Array arr)
                {
                    Console.Write(string.Join(";", ToEnumerable(arr)));
                }
                else if (val != null && val != DBNull.Value)
                {
                    Console.Write(val);
                }
                if (i < fCount - 1) Console.Write('\t');
            }
            Console.WriteLine();
            rs.MoveNext();
        }

        rs.Close();
        conn.Close();
        return 0;
    }
    catch (Exception ex)
    {
        return Fail("Error: " + ex.Message);
    }
}

static void TrySetProperty(dynamic cmd, string name, object value)
{
    try { cmd.Properties[name].Value = value; } catch { }
}

static IEnumerable<object?> ToEnumerable(Array arr)
{
    foreach (var item in arr) yield return item;
}

static int Fail(string message)
{
    Console.Error.WriteLine(message);
    return 1;
}

static void PrintUsage()
{
    Console.WriteLine(
@"Usage:
AdQuery [-s] [-u USER] [-p PASS] <SQL-LDAP-query>

Options:
-s Use LDAPS (rewrites LDAP:// to LDAPS:// in your query)
-u USER Alternate credentials (DOMAIN\user or user@domain)
-p PASS Password for the user (required if -u is used)
-h Help

Notes:

If -u/-p are omitted, the current Windows logon is used.
Example:
SELECT name,samaccountname,useraccountcontrol FROM 'LDAP://DC=example,DC=com' WHERE objectClass='user' AND objectCategory='Person'");
}
}