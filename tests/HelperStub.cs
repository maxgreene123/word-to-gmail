using System;
using System.Diagnostics;
using System.IO;

/// <summary>
/// Stands in for WordToGmail.exe when testing the DLL: instead of contacting Gmail it
/// just writes down how it was started, so tests\Test-Dll.ps1 can check it.
/// </summary>
static class HelperStub
{
    static void Main(string[] args)
    {
        string file = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "started-" + Process.GetCurrentProcess().Id + ".txt");
        File.WriteAllText(file, string.Join("\t", args));
    }
}
