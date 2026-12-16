using System;
using System.IO;
using System.Text;

namespace Fromly.Core
{
    /// <summary>Small file log in %LOCALAPPDATA%\Fromly; never throws.</summary>
    internal static class Log
    {
        private const long MaxBytes = 1024 * 1024;
        private static readonly object Gate = new object();

        internal static string FilePath { get; set; } = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Fromly", "addin.log");

        internal static void Info(string message) => Write("INFO", message);

        internal static void Error(string message, Exception ex) => Write("ERROR", message + ": " + ex);

        private static void Write(string level, string message)
        {
            try
            {
                lock (Gate)
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
                    var file = new FileInfo(FilePath);
                    // Keep one previous file so the log cannot grow without bound.
                    if (file.Exists && file.Length > MaxBytes)
                    {
                        File.Copy(FilePath, FilePath + ".1", true);
                        File.Delete(FilePath);
                    }
                    var line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {level} {message}{Environment.NewLine}";
                    File.AppendAllText(FilePath, line, Encoding.UTF8);
                }
            }
            catch
            {
                // Logging must never break Outlook.
            }
        }
    }
}
