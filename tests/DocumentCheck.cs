using System;
using System.IO;
using System.Diagnostics;
using System.Security.Cryptography;
using System.Runtime.InteropServices;
using System.Threading;

// Standalone integration check. Run in an idle session with the MSI installed.
// Only creates its own sample in a new directory. No existing documents opened.
internal static class DocumentCheck {
    // Ribbon callbacks take a dispatch interface. A bare C# null travels as
    // VT_EMPTY through late binding and Office expects VT_DISPATCH here.
    static readonly DispatchWrapper control = new DispatchWrapper(null);
    static string Digest(string file) {
        using (var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (var hash = SHA256.Create())
            return BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", "");
    }
    static void Check(bool ok, string description) {
        if (!ok) throw new InvalidOperationException(description);
        Console.WriteLine("PASS " + description);
    }
    static void VerifyState(dynamic controls, bool enabled, int palette) {
        var clock = Stopwatch.StartNew();
        string state = "";
        while (clock.ElapsedMilliseconds < 6500) {
            state = (string)controls.State();
            if (state.Contains("enabled=" + enabled + ";") && state.Contains("visible=" + enabled + ";")
                && state.Contains("style=" + palette + ";") && state.Contains("error=False;")
                && state.Contains("running=True;")) {
                Console.WriteLine(state);
                return;
            }
            Thread.Sleep(80);
        }
        throw new Exception("Unexpected add-in state " + state);
    }
    static void Export(dynamic doc, bool excel, string pdf) {
        if (excel) doc.ExportAsFixedFormat(0, pdf);
        else doc.ExportAsFixedFormat(pdf, 17, false);
        Check(File.Exists(pdf) && new FileInfo(pdf).Length > 1000, "PDF " + Path.GetFileName(pdf));
    }
    static void Run(bool excel, string folder) {
        string name = excel ? "Excel" : "Word";
        string path = Path.Combine(folder, name + (excel ? ".xlsx" : ".docx"));
        if (Process.GetProcessesByName(excel ? "EXCEL" : "WINWORD").Length != 0)
            throw new InvalidOperationException("Close " + name + " before this test.");
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID(name + ".Application", true));
        dynamic doc = null, controls = null;
        bool own = false, restore = false, enabled = false, margins = false;
        int original = 0;
        string hash = "";
        try {
            if ((bool)app.Visible || (int)(excel ? app.Workbooks.Count : app.Documents.Count) != 0)
                throw new Exception("Expected a new blank " + name + " instance.");
            own = true;
            app.Caption = "NightSheets | " + name + " | File test";
            if (excel) {
                doc = app.Workbooks.Add(-4167);
                dynamic sheet = doc.Worksheets[1];
                sheet.Range["A1:B3"].Value2 = new object[,] {{"NightSheets", "Frames"}, {"Moon", 12}, {"Orion", 18}};
                sheet.Range["A4"].Value2 = "Total";
                sheet.Range["B4"].Formula = "=SUM(B2:B3)";
                sheet.Range["A1:B1"].Font.Bold = true;
                sheet.Range["A1:B1"].Interior.Color = 0xEAC484;
                sheet.Range["A1:B4"].ColumnWidth = 19;
                sheet.Range["A1:B4"].RowHeight = 24;
                sheet.Range["A4:B4"].Font.Bold = true;
                doc.SaveAs(Filename: path, FileFormat: 51, AddToMru: false);
            } else {
                doc = app.Documents.Add();
                doc.Content.Text = "NightSheets\rНочной маршрут\rЗа городом стало видно Млечный Путь.";
                doc.Paragraphs[1].Range.Font.Size = 24;
                doc.Paragraphs[1].Range.Font.Bold = true;
                doc.Paragraphs[2].Range.Font.Color = 0xA86427;
                doc.Paragraphs[2].Range.Font.Size = 16;
                doc.SaveAs2(FileName: path, FileFormat: 16, AddToRecentFiles: false);
            }
            app.Visible = true;
            Thread.Sleep(1200);
            dynamic plugin = app.COMAddIns.Item("NightSheets.Office");
            Check((bool)plugin.Connect, name + " add-in connected");
            controls = plugin.Object;
            if (controls == null) throw new InvalidOperationException("The COM automation object is unavailable.");
            Console.WriteLine((string)controls.State());
            enabled = (bool)controls.IsDark(control);
            original = (int)controls.SelectedStyle(control);
            if (!excel) margins = (bool)controls.HasBorders(control);
            restore = true;
            Check((bool)doc.Saved, name + " initial Saved flag");
            hash = Digest(path);
            Console.WriteLine(name + " before SHA256 " + hash);
            foreach (int i in new int[] {1, 2, 0}) {
                controls.ChooseStyle(control, "", i);
                VerifyState(controls, true, i);
                Thread.Sleep(260);
                Check((bool)doc.Saved, name + " Saved after palette " + i);
            }
            if (!excel) {
                controls.SetBorders(control, !margins);
                Thread.Sleep(260);
                Check((bool)controls.HasBorders(control) != margins && (bool)doc.Saved, "Word margin toggle");
                controls.SetBorders(control, margins);
            }
            Export(doc, excel, Path.Combine(folder, name + "-dark.pdf"));
            controls.SetDark(control, false);
            VerifyState(controls, false, 0);
            Export(doc, excel, Path.Combine(folder, name + "-light.pdf"));
            controls.SetDark(control, true);
            VerifyState(controls, true, 0);
            Check((bool)doc.Saved, name + " final Saved flag");
            if (excel) Check((double)doc.Worksheets[1].Range["B4"].Value2 == 30, "Excel formula result");
            else Check(((string)doc.Content.Text).Contains("Млечный Путь"), "Word text");
        } finally {
            try {
                if (restore) {
                    if (!excel) controls.SetBorders(control, margins);
                    controls.ChooseStyle(control, "", original);
                    controls.SetDark(control, enabled);
                    VerifyState(controls, enabled, original);
                }
            } finally {
                if (own) {
                    // If the user has edited anything during a test, leave it visible.
                    if (doc != null && (bool)doc.Saved && String.Equals((string)doc.FullName, path, StringComparison.OrdinalIgnoreCase)) {
                        if (excel) doc.Close(false);
                        else doc.Close(0);
                    }
                    if ((int)(excel ? app.Workbooks.Count : app.Documents.Count) == 0) app.Quit();
                    else app.Visible = true;
                }
            }
        }
        string after = Digest(path);
        Console.WriteLine(name + " after  SHA256 " + after);
        Check(hash == after, name + " file byte-for-byte unchanged");
    }
    [STAThread] static int Main(string[] args) {
        if (args.Length != 2 || (args[0] != "Word" && args[0] != "Excel") || Directory.Exists(args[1])) {
            Console.Error.WriteLine("Usage: DocumentCheck.exe Word|Excel new-test-directory");
            return 2;
        }
        try {
            var folder = Directory.CreateDirectory(args[1]);
            Run(args[0] == "Excel", folder.FullName);
            return 0;
        } catch (Exception ex) {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }
}
