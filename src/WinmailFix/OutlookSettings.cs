using System;
using System.Diagnostics;
using System.IO;
using Microsoft.Win32;

namespace WinmailFix
{
    internal enum TnefState { OutlookMissing, Active, Disabled }

    /// <summary>
    /// Reads and writes the per-user switch that stops classic Outlook from wrapping outgoing
    /// mail in TNEF (winmail.dat). Office 2016, 2019, 2021, 2024 and Microsoft 365 all use 16.0.
    /// Only this one value under HKCU is ever written or removed.
    /// </summary>
    internal static class OutlookSettings
    {
        private const string OutlookKey = @"Software\Microsoft\Office\16.0\Outlook";
        private const string PreferencesKey = OutlookKey + @"\Preferences";
        private const string ValueName = "DisableTNEF";

        public static TnefState ReadState()
        {
            using (var prefs = Registry.CurrentUser.OpenSubKey(PreferencesKey))
            {
                var value = prefs?.GetValue(ValueName);
                if (value is int i && i == 1) return TnefState.Disabled;
            }
            using (var outlook = Registry.CurrentUser.OpenSubKey(OutlookKey))
            {
                // A profile key or an installed classic Outlook both count as present. A key left
                // behind by an uninstall is accepted on purpose: writing the value there is harmless,
                // while wrongly reporting "not found" would block a real installation.
                if (outlook == null && FindOutlookExe() == null) return TnefState.OutlookMissing;
            }
            return TnefState.Active;
        }

        public static void Disable()
        {
            using (var prefs = Registry.CurrentUser.CreateSubKey(PreferencesKey))
            {
                prefs.SetValue(ValueName, 1, RegistryValueKind.DWord);
            }
        }

        public static void Remove()
        {
            using (var prefs = Registry.CurrentUser.OpenSubKey(PreferencesKey, writable: true))
            {
                prefs?.DeleteValue(ValueName, throwOnMissingValue: false);
            }
        }

        /// <summary>Outlook processes of the current Windows session only.</summary>
        private static Process[] OwnOutlookProcesses()
        {
            var session = Process.GetCurrentProcess().SessionId;
            return Array.FindAll(Process.GetProcessesByName("OUTLOOK"), p =>
            {
                try { return p.SessionId == session; } catch { return false; }
            });
        }

        public static bool IsOutlookRunning() => OwnOutlookProcesses().Length > 0;

        /// <summary>
        /// Asks Outlook to close like a click on the window's close button. Nothing is killed:
        /// unsaved drafts make Outlook ask as usual, and the method then reports false.
        /// </summary>
        public static bool CloseOutlook(TimeSpan timeout)
        {
            foreach (var p in OwnOutlookProcesses())
            {
                try { p.CloseMainWindow(); } catch { /* window may already be gone */ }
            }
            var until = DateTime.Now + timeout;
            while (DateTime.Now < until)
            {
                if (!IsOutlookRunning()) return true;
                System.Threading.Thread.Sleep(500);
            }
            return !IsOutlookRunning();
        }

        public static string FindOutlookExe()
        {
            foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (var appPath = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"))
                    {
                        var path = appPath?.GetValue(null) as string;
                        if (!string.IsNullOrEmpty(path) && File.Exists(path)) return path;
                    }
                }
                catch { /* view not available or not readable */ }
            }
            return null;
        }

        /// <summary>Starts Outlook without any switches; false if it could not be started.</summary>
        public static bool StartOutlook()
        {
            var exe = FindOutlookExe();
            if (exe == null) return false;
            try
            {
                Process.Start(new ProcessStartInfo(exe) { UseShellExecute = true });
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}
