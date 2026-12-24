using System;
using System.IO;
using System.Text;

namespace PowerPanes.AddIn
{
    /// <summary>
    /// A plain text log beside the add-in's own settings. PowerPoint swallows exceptions
    /// from add-ins, so without this a failure leaves nothing to look at.
    /// </summary>
    internal static class Log
    {
        private static readonly object Gate = new object();

        internal static string Directory
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "PowerPanes");
            }
        }

        internal static string Path_ { get { return Path.Combine(Directory, "addin.log"); } }

        internal static void Write(string message)
        {
            try
            {
                lock (Gate)
                {
                    System.IO.Directory.CreateDirectory(Directory);
                    File.AppendAllText(
                        Path_,
                        DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + message + Environment.NewLine,
                        Encoding.UTF8);
                }
            }
            catch
            {
                // Logging must never be the reason a command fails.
            }
        }

        internal static void Error(string context, Exception ex)
        {
            Write("ERROR in " + context + ": " + ex.GetType().Name + ": " + ex.Message);
            Write("  " + (ex.StackTrace ?? string.Empty).Replace(Environment.NewLine, Environment.NewLine + "  "));
        }
    }
}
