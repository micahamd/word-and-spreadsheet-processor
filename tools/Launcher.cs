using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;

class Launcher {
    [STAThread]
    static void Main(string[] files) {
        string root = AppDomain.CurrentDomain.BaseDirectory;
        string runtime = Path.Combine(root, "runtime");
        var start = new ProcessStartInfo(Path.Combine(runtime, "pythonw.exe"));
        start.WorkingDirectory = root;
        start.UseShellExecute = false;
        start.Arguments = "-E -s -B run_word_processor.py";
        foreach (string file in files)
            if (File.Exists(file))
                start.Arguments += " \"" + Path.GetFullPath(file) + "\"";
        start.EnvironmentVariables["PATH"] = runtime + ";" + Environment.GetEnvironmentVariable("PATH");
        try {
            using (Process app = Process.Start(start)) {
                if (app.WaitForExit(15000) && app.ExitCode != 0)
                    MessageBox.Show("Startup failed. Run the Windows smoke test for diagnostics.");
            }
        } catch (Exception ex) {
            MessageBox.Show(ex.Message, "Note Processor");
        }
    }
}
