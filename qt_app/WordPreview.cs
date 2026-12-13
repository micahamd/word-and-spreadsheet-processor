using System;
using System.IO;

class WordPreview {
    [STAThread]
    static int Main() {
        dynamic word = null;
        dynamic document = null;
        try {
            Type app = Type.GetTypeFromProgID("Word.Application", true);
            word = Activator.CreateInstance(app);
            word.Visible = false;
            word.DisplayAlerts = 0;
            word.AutomationSecurity = 3;
            document = word.Documents.Open(Path.GetFullPath("preview.docx"), false, true, false);
            document.ExportAsFixedFormat(Path.GetFullPath("preview.pdf"), 17);
            Console.WriteLine("Comments {0}, revisions {1}, tables {2}", document.Comments.Count,
                              document.Revisions.Count, document.Tables.Count);
            return 0;
        } catch (Exception ex) {
            Console.Error.WriteLine(ex.Message);
            return 1;
        } finally {
            try { if (document != null) document.Close(0); }
            finally { if (word != null) word.Quit(0); }
        }
    }
}
