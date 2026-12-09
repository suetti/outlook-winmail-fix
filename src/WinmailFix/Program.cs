using System;
using System.Threading;
using System.Windows.Forms;

namespace WinmailFix
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            // One window per Windows session, so two copies cannot act on a stale view.
            using (var mutex = new Mutex(true, @"Local\WinmailFix-5f1c9a", out var created))
            {
                if (!created)
                {
                    MessageBox.Show("Das Programm ist bereits geöffnet.", "Outlook – winmail.dat abstellen",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new MainForm());
                GC.KeepAlive(mutex);
            }
        }
    }
}
