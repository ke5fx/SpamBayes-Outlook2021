using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Win32;

[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8")]

// Shared by the installer and the optional checks against the local Office installation.
internal static class OutlookHost
{
    // https://learn.microsoft.com/troubleshoot/microsoft-365-apps/office-suite-issues/product-ids-supported-office-deployment-click-to-run
    private static readonly string[] Products = {
        "HomeBusiness2021Retail", "Personal2021Retail", "Professional2021Retail",
        "Outlook2021Retail", "Outlook2021Volume", "ProPlus2021Retail", "ProPlus2021Volume",
        "ProPlusSPLA2021Volume", "Standard2021Volume", "StandardSPLA2021Volume"
    };

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool GetBinaryType(string path, out uint binaryType);

    public static bool IsSupported(string products, string platform, int majorVersion)
    {
        // Office reports major version 16 for several releases. Check the product
        // too, so a side-by-side Visio or Project 2021 installation cannot qualify.
        return majorVersion == 16 && string.Equals(platform, "x64", StringComparison.OrdinalIgnoreCase)
            && products.Split(',', ';').Any(p => Products.Contains(p.Trim(), StringComparer.OrdinalIgnoreCase));
    }

    public static string Verify()
    {
        const string config = @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\Configuration";
        const string outlook = @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE";
        const string framework = @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full";
        if (Convert.ToInt32(Registry.GetValue(framework, "Release", 0)) < 528040)
            throw new InvalidOperationException("Install .NET Framework 4.8 or later first.");
        string path = Convert.ToString(Registry.GetValue(outlook, "", "")).Trim('"');
        string products = Convert.ToString(Registry.GetValue(config, "ProductReleaseIds", ""));
        string platform = Convert.ToString(Registry.GetValue(config, "Platform", ""));
        const uint Binary64 = 6;
        uint type;
        if (!File.Exists(path) || !GetBinaryType(path, out type) || type != Binary64 ||
            !IsSupported(products, platform, FileVersionInfo.GetVersionInfo(path).FileMajorPart))
            throw new InvalidOperationException("Setup requires 64-bit classic Outlook 2021. Check the installed Office edition and architecture.");
        return path;
    }
}
