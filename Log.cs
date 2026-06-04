using System;
using System.IO;

namespace WordxMonaco
{
    /// <summary>
    /// Minimal file logger. COM add-ins swallow exceptions silently inside
    /// Office, so a log on disk is the only practical way to diagnose problems.
    /// Writes to %LOCALAPPDATA%\WordxMonaco\addin.log.
    /// </summary>
    internal static class Log
    {
        private static readonly object _gate = new object();

        private static string LogPath
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "WordxMonaco");
                Directory.CreateDirectory(dir);
                return Path.Combine(dir, "addin.log");
            }
        }

        public static void Info(string message) => Write("INFO", message, null);

        public static void Error(string message, Exception ex = null) => Write("ERROR", message, ex);

        private static void Write(string level, string message, Exception ex)
        {
            try
            {
                string line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} [{level}] {message}";
                if (ex != null) line += Environment.NewLine + ex;
                lock (_gate)
                {
                    File.AppendAllText(LogPath, line + Environment.NewLine);
                }
            }
            catch { /* never let logging crash the add-in */ }
        }
    }
}
