// Bootstrap the embedded per-user MSI using only Windows and .NET Framework APIs.
using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("ExcelMedic Setup")]
[assembly: AssemblyProduct("ExcelMedic")]
[assembly: AssemblyInformationalVersion("0.1.0-preview.1")]
[assembly: AssemblyVersion("0.1.0.1")]

internal static class Setup
{
    private const string Title = "ExcelMedic 0.1.0-preview.1";

    private static string Text(string en, string ru, string kk)
    {
        switch (CultureInfo.CurrentUICulture.TwoLetterISOLanguageName)
        {
            case "ru": return ru;
            case "kk": return kk;
            default: return en;
        }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        bool quiet = false;
        bool uninstall = false;
        foreach (string arg in args)
        {
            switch (arg.ToLowerInvariant())
            {
                case "/quiet": quiet = true; break;
                case "/uninstall": uninstall = true; break;
                default: return 87;
            }
        }
        Application.EnableVisualStyles();
        string temp = null;
        string msi = null;
        bool created = false;
        try
        {
            if (!uninstall && Convert.ToInt32(Registry.GetValue(
                @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", "Release", 0)) < 528040)
            {
                if (!quiet) MessageBox.Show(Text("Install .NET Framework 4.8 first.",
                    "Сначала установите .NET Framework 4.8.", "Алдымен .NET Framework 4.8 орнатыңыз."),
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return 1633;
            }
            if (!quiet)
            {
                string question = uninstall
                    ? Text("Remove ExcelMedic from this account?", "Удалить ExcelMedic для этой учётной записи?",
                        "Осы тіркелгіден ExcelMedic жойылсын ба?")
                    : Text("Install ExcelMedic for the current user?", "Установить ExcelMedic для текущего пользователя?",
                        "ExcelMedic осы пайдаланушы үшін орнатылсын ба?");
                if (MessageBox.Show(question, Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question)
                    != DialogResult.Yes) return 1602;
            }

            temp = Path.Combine(Path.GetTempPath(), "ExcelMedic-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(temp);
            msi = Path.Combine(temp, "ExcelMedic-Windows-x64.msi");
            int code;
            byte[] expected;
            using (Stream data = Assembly.GetExecutingAssembly().GetManifestResourceStream("package.msi"))
            using (var output = new FileStream(msi, FileMode.CreateNew, FileAccess.Write, FileShare.Read))
            {
                created = true;
                data.CopyTo(output);
                output.Flush(true);
                data.Position = 0;
                using (var hash = SHA256.Create()) expected = hash.ComputeHash(data);
            }
            // Windows Installer opens the MSI with read sharing. Keep the verified copy read-only.
            using (var input = new FileStream(msi, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var hash = SHA256.Create())
            {
                if (!expected.SequenceEqual(hash.ComputeHash(input))) return 1620;
                string arguments = (uninstall ? "/x " : "/i ") + "\"" + msi + "\"" +
                    (quiet ? " /qn" : " /passive") + " /norestart";
                var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "msiexec.exe"), arguments);
                start.UseShellExecute = false;
                using (var process = Process.Start(start))
                {
                    process.WaitForExit();
                    code = process.ExitCode;
                }
            }
            if (!quiet && code != 1602)
            {
                bool ok = code == 0 || code == 3010;
                string message = ok
                    ? uninstall ? Text("ExcelMedic was removed.", "ExcelMedic удалён.", "ExcelMedic жойылды.")
                        : Text("Open ExcelMedic from the Start menu.", "Запустите ExcelMedic через меню «Пуск».",
                            "ExcelMedic қолданбасын «Бастау» мәзірінен ашыңыз.")
                    : Text("Windows Installer returned error ", "Ошибка установщика Windows ", "Windows орнатушысының қатесі ") + code;
                if (code == 3010) message += Text(" Please restart Windows.", " Перезапустите Windows.", " Windows жүйесін қайта іске қосыңыз.");
                MessageBox.Show(message, Title, MessageBoxButtons.OK, ok ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
            return code;
        }
        catch (Exception e)
        {
            if (!quiet) MessageBox.Show(e.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1603;
        }
        finally
        {
            try
            {
                if (created) File.Delete(msi);
                if (temp != null && Directory.Exists(temp)) Directory.Delete(temp, false);
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }
}
