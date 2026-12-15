using System;
using System.IO;
using System.Net.Sockets;

namespace QLKhamsuckhoe
{
    public static class AppConfig
    {
        public static string MySqlServer = "192.168.1.181";
        public static string MySqlPort = "3306";
        public static string MySqlDatabase = "kqxn";
        public static string MySqlUser = "admin";
        public static string MySqlPassword = "180986";

        public static string CurrentUser = "admin";
        public static string CurrentFullName = "Người dùng";
        public static string CurrentRole = "ADMIN";
        public static string GeminiApiKey = "";

        private static string ConfigDir => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "QLabPro");
        private static string ConfigPath => Path.Combine(ConfigDir, "config.ini");

        public static string MySqlConnectionString => string.Format(
            "Server={0};Port={1};Database={2};Uid={3};Pwd={4};SslMode=None;Protocol=tcp;Pooling=false;Connection Timeout=3;",
            MySqlServer, MySqlPort, MySqlDatabase, MySqlUser, MySqlPassword);

        static AppConfig()
        {
            Load();
        }

        public static void Load()
        {
            try
            {
                if (!File.Exists(ConfigPath)) return;
                foreach (string raw in File.ReadAllLines(ConfigPath))
                {
                    int eq = raw.IndexOf('=');
                    if (eq <= 0) continue;
                    string k = raw.Substring(0, eq).Trim();
                    string v = raw.Substring(eq + 1);
                    if (k == "MySqlServer") MySqlServer = v;
                    else if (k == "MySqlPort") MySqlPort = v;
                    else if (k == "MySqlDatabase") MySqlDatabase = v;
                    else if (k == "MySqlUser") MySqlUser = v;
                    else if (k == "MySqlPassword") MySqlPassword = v;
                    else if (k == "CurrentUser") CurrentUser = v;
                    else if (k == "CurrentFullName") CurrentFullName = v;
                    else if (k == "CurrentRole") CurrentRole = v;
                    else if (k == "GeminiApiKey") GeminiApiKey = v;
                }
            }
            catch { }
        }

        public static void Save()
        {
            try
            {
                Directory.CreateDirectory(ConfigDir);
                File.WriteAllLines(ConfigPath, new[]
                {
                    "MySqlServer=" + (MySqlServer ?? ""),
                    "MySqlPort=" + (MySqlPort ?? "3306"),
                    "MySqlDatabase=" + (MySqlDatabase ?? ""),
                    "MySqlUser=" + (MySqlUser ?? ""),
                    "MySqlPassword=" + (MySqlPassword ?? ""),
                    "CurrentUser=" + (CurrentUser ?? "admin"),
                    "CurrentFullName=" + (CurrentFullName ?? "Người dùng"),
                    "CurrentRole=" + (CurrentRole ?? "ADMIN"),
                    "GeminiApiKey=" + (GeminiApiKey ?? "")
                });
            }
            catch { }
        }

        public static bool CanReachMySqlQuick(int timeoutMs = 800)
        {
            try
            {
                int port = 3306;
                int.TryParse(MySqlPort, out port);
                using (var client = new TcpClient())
                {
                    var ar = client.BeginConnect(MySqlServer, port, null, null);
                    bool ok = ar.AsyncWaitHandle.WaitOne(timeoutMs);
                    if (!ok) return false;
                    client.EndConnect(ar);
                    return true;
                }
            }
            catch { return false; }
        }
    }
}
