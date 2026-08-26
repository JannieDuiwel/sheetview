// A tiny native shim so Windows has a real application to associate with.
//
// Explorer's "Open with" list offers applications, not scripts. Pointing an
// association straight at pythonw.exe means the picker shows "Python" and any
// choice the user makes there would run Python without our launcher. This exe
// exists purely so SheetView is a first-class, selectable app: it finds
// pythonw.exe, hands it launcher.pyw plus the file path, and exits.

using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;

internal static class SheetView
{
    private static string ExeDirectory()
    {
        return Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
    }

    private static string FindPythonw()
    {
        // PATH first: whichever Python the user actually uses.
        string pathVar = Environment.GetEnvironmentVariable("PATH") ?? "";
        foreach (string dir in pathVar.Split(';'))
        {
            if (dir.Length == 0) continue;
            string candidate;
            try { candidate = Path.Combine(dir.Trim(), "pythonw.exe"); }
            catch { continue; }
            if (File.Exists(candidate)) return candidate;
        }

        // Then the standard per-user install location, newest first.
        string programs = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            @"Programs\Python");
        if (Directory.Exists(programs))
        {
            string[] versions = Directory.GetDirectories(programs);
            Array.Sort(versions, StringComparer.OrdinalIgnoreCase);
            Array.Reverse(versions);
            foreach (string version in versions)
            {
                string candidate = Path.Combine(version, "pythonw.exe");
                if (File.Exists(candidate)) return candidate;
            }
        }

        return null;
    }

    private static void Complain(string message)
    {
        MessageBox.Show(message, "SheetView", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    [STAThread]
    private static int Main(string[] args)
    {
        string root = ExeDirectory();
        string launcher = Path.Combine(root, "launcher.pyw");
        if (!File.Exists(launcher))
        {
            Complain("SheetView is missing launcher.pyw.\n\nExpected it at:\n" + launcher +
                     "\n\nIf you moved the SheetView folder, re-run register-file-types.ps1.");
            return 1;
        }

        string pythonw = FindPythonw();
        if (pythonw == null)
        {
            Complain("SheetView could not find pythonw.exe.\n\n" +
                     "Install Python 3, or add it to your PATH, then try again.");
            return 1;
        }

        StringBuilder arguments = new StringBuilder();
        arguments.Append('"').Append(launcher).Append('"');
        foreach (string arg in args)
        {
            arguments.Append(" \"").Append(arg).Append('"');
        }

        ProcessStartInfo startInfo = new ProcessStartInfo(pythonw, arguments.ToString());
        startInfo.UseShellExecute = false;
        startInfo.CreateNoWindow = true;
        startInfo.WorkingDirectory = Directory.GetParent(root).FullName;

        try
        {
            Process.Start(startInfo);
        }
        catch (Exception error)
        {
            Complain("SheetView could not start:\n\n" + error.Message);
            return 1;
        }
        return 0;
    }
}
