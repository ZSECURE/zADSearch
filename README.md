# AdQuery
A tiny Windows console tool that runs SQL-style LDAP queries against Active Directory via the built-in “ADsDSOObject” provider and prints results to stdout.

* Zero install on target machines when published as a self-contained single EXE
* Uses late-bound COM (ADODB) — no System.Data.OleDb dependency
* Supports LDAPS, alternate credentials, paging, and tab-delimited output

### Features
* Run SQL-like LDAP queries:
  * SELECT attr1,attr2 FROM 'LDAP://DC=example,DC=com' WHERE objectClass='user'
* Optional switches:
  * -s to force LDAPS (rewrites LDAP:// to LDAPS://)
  * -u USER and -p PASS for alternate credentials; omit both to use current logon
* Outputs:
  * First line: tab-delimited headers
  * Rows: tab-delimited values; multi-valued attributes are joined with semicolons
* Sets Page Size=1000 to support result sets larger than 1000 entries (server permitting)
* Exit codes: 0 on success, 1 on failure (errors printed to stderr)

### Requirements
* OS: Windows (Client or Server)
* Active Directory (LDAP/LDAPS) reachable
* No extra installs needed on target machines when using a self-contained publish
* Architectures supported: x64, x86, ARM64 (publish per target)
Note: LDAPS requires valid certificates on your domain controllers.

### Usage
Basic help:

```csharp
AdQuery [-s] [-u USER] [-p PASS] <SQL-LDAP-query>

Options:
  -s            Use LDAPS (rewrites LDAP:// to LDAPS:// in your query)
  -u USER       Alternate credentials (DOMAIN\user or user@domain)
  -p PASS       Password for the user (required if -u is used)
  -h            Help

Notes:
  - If -u/-p are omitted, the current Windows logon is used.
  - Example:
    SELECT name,samaccountname,useraccountcontrol FROM 'LDAP://DC=example,DC=com' WHERE objectClass='user' AND objectCategory='Person'
```
Examples:

``` csharp
# Query users (current credentials)
AdQuery "SELECT name,samaccountname FROM 'LDAP://DC=example,DC=com' WHERE objectClass='user' AND objectCategory='Person'"

# Same query over LDAPS
AdQuery -s "SELECT name,samaccountname FROM 'LDAP://DC=example,DC=com' WHERE objectClass='user' AND objectCategory='Person'"

# Alternate credentials (UPN)
AdQuery -u svc.reader@example.com -p S3cret "SELECT name,mail FROM 'LDAP://DC=example,DC=com' WHERE objectClass='user'"

# Alternate credentials (DOMAIN\user)
AdQuery -u EXAMPLE\svc.reader -p S3cret "SELECT name,distinguishedName FROM 'LDAP://DC=example,DC=com' WHERE objectClass='group'"

# Query a specific OU
AdQuery "SELECT name,samaccountname FROM 'LDAP://OU=Sales,DC=example,DC=com' WHERE objectClass='user'"
```
Output format (tab-delimited):

```csharp
name    samaccountname
Alice Adams     aAdams
Bob Brown       bBrown
```
Multi-valued attributes are joined with semicolons:
```csharp
name    memberOf
Alice Adams     CN=GroupA,...;CN=GroupB,...
```
### Build from source
The project is a small .NET console app that uses late-bound COM (ADODB). It does not reference System.Data.OleDb.

1. Ensure you have the .NET SDK (6.0 or 8.0) on a Windows build machine:
   * https://dotnet.microsoft.com/download
2.  Project files
AdQuery.csproj:
```xml
xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>net8.0-windows</TargetFramework>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>

    <!-- Optional defaults for publishing a single-file, self-contained EXE -->
    <PublishSingleFile>true</PublishSingleFile>
    <SelfContained>true</SelfContained>
    <EnableCompressionInSingleFile>true</EnableCompressionInSingleFile>
    <PublishTrimmed>false</PublishTrimmed>
  </PropertyGroup>
</Project>
```
Program.cs:

```csharp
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
  -s            Use LDAPS (rewrites LDAP:// to LDAPS:// in your query)
  -u USER       Alternate credentials (DOMAIN\user or user@domain)
  -p PASS       Password for the user (required if -u is used)
  -h            Help

Notes:
  - If -u/-p are omitted, the current Windows logon is used.
  - Example:
    SELECT name,samaccountname,useraccountcontrol FROM 'LDAP://DC=example,DC=com' WHERE objectClass='user' AND objectCategory='Person'");
    }
}
```

3. Build (framework-dependent, for quick test):
```csharp
dotnet build
```
4. Publish a single-file EXE (no installs needed on target machines):
```csharp
# x64
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:StripSymbols=true

# x86
dotnet publish -c Release -r win-x86 --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:StripSymbols=true

# ARM64
dotnet publish -c Release -r win-arm64 --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:StripSymbols=true
```
Find the EXE in:
```csharp
bin/Release/net8.0-windows/<rid>/publish/AdQuery.exe
```
Copy just that EXE to the target machine and run it.

### Security notes
* Passing passwords via -p will expose them in the process list and shell history. Prefer running the tool under the appropriate account (no -u/-p) or use OS mechanisms like runas. If you must use -u/-p, clear shell history and avoid sharing logs that include command lines.
* LDAPS: use -s to require encryption and ensure your DCs have proper certificates.
### Caveats
* Server-side limits: Many domain controllers cap results at 1000 per page. The tool sets Page Size=1000; the provider and DC will handle paging automatically.
* Attribute names are case-insensitive but must be valid for the queried objects.
* For large multi-valued attributes (e.g., memberOf), output can be lengthy; consider selecting only required attributes.
### Troubleshooting
* “System.Data.OleDb is not supported on this platform”:
  * You’re probably running an older build that referenced System.Data.OleDb. Use the current build above (late-bound ADODB) or rebuild from this repository.
* “ADODB.Connection is not registered on this system.”:
  * ADODB is part of Windows Data Access Components (WDAC/MDAC) and should be present on supported Windows. If missing, the OS image is incomplete.
* LDAPS errors:
  * Verify DC certificates and trust chain. Test with: ldp.exe or openssl s_client -connect dc.example.com:636.
### License
This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details
### Acknowledgments
* Uses the built-in ADsDSOObject OLE DB provider via ADODB (COM) for Active Directory access.
* Inspired by Excel/Power Query’s ability to source data via OLE DB with SQL-style LDAP queries.
