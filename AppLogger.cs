using System;
using System.IO;
using System.Text;

namespace ExcelSlimmer
{
    public class AppLogger
    {
        private readonly string _logDirectory;
        private readonly object _syncRoot = new object();

        public string CurrentLogFilePath
        {
            get
            {
                string fileName = string.Format("ExcelSlimmer_{0:yyyyMMdd}.log", DateTime.Now);
                return Path.Combine(_logDirectory, fileName);
            }
        }

        public bool UsingFallbackDirectory { get; private set; }

        public AppLogger(string baseDirectory)
        {
            string preferredDir = Path.Combine(baseDirectory, "Logs");
            if (TryEnsureWritableDirectory(preferredDir))
            {
                _logDirectory = preferredDir;
                UsingFallbackDirectory = false;
            }
            else
            {
                string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                string fallbackDir = Path.Combine(localAppData, "ExcelSlimmer", "Logs");
                TryEnsureWritableDirectory(fallbackDir);
                _logDirectory = fallbackDir;
                UsingFallbackDirectory = true;
            }
        }

        private static bool TryEnsureWritableDirectory(string dir)
        {
            try
            {
                if (!Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                string probeFile = Path.Combine(dir, ".write_probe_" + Guid.NewGuid().ToString("N") + ".tmp");
                using (FileStream fs = new FileStream(probeFile, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.WriteByte(0);
                }
                File.Delete(probeFile);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public void LogInfo(string message)
        {
            Write("INFO", message);
        }

        public void LogSuccess(string message)
        {
            Write("SUCCESS", message);
        }

        public void LogWarning(string message)
        {
            Write("WARN", message);
        }

        public void LogError(string message, Exception ex)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append(message);
            if (ex != null)
            {
                sb.AppendLine();
                sb.AppendFormat("  Exception: {0}: {1}", ex.GetType().FullName, ex.Message);
                if (ex.InnerException != null)
                {
                    sb.AppendLine();
                    sb.AppendFormat("  InnerException: {0}: {1}", ex.InnerException.GetType().FullName, ex.InnerException.Message);
                }
                sb.AppendLine();
                sb.Append("  StackTrace: ");
                sb.Append(ex.StackTrace);
            }
            Write("ERROR", sb.ToString());
        }

        private void Write(string level, string message)
        {
            lock (_syncRoot)
            {
                try
                {
                    if (!Directory.Exists(_logDirectory))
                    {
                        Directory.CreateDirectory(_logDirectory);
                    }

                    string line = string.Format("[{0:yyyy-MM-dd HH:mm:ss.fff}] [{1}] {2}{3}",
                        DateTime.Now, level, message, Environment.NewLine);

                    File.AppendAllText(CurrentLogFilePath, line, new UTF8Encoding(false));
                }
                catch
                {
                    // Avoid crashing the application if logging fails due to disk/permission issues.
                }
            }
        }
    }
}
