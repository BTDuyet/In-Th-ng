using System;
using System.IO;
using System.Diagnostics;
using System.Windows.Forms;
using System.Reflection;

[assembly: AssemblyTitle("PASS Server V2.5 - Carton Prepress Automation Engine")]
[assembly: AssemblyDescription("Hệ Thống Tự Động Hóa Chế Bản & Bản Vẽ Kỹ Thuật Thùng Carton")]
[assembly: AssemblyCompany("Takeuchi Hi-Pack / Ojitex Standard")]
[assembly: AssemblyProduct("PASS Server V2")]
[assembly: AssemblyCopyright("Copyright © 2026 Takeuchi Hi-Pack / Ojitex")]
[assembly: AssemblyVersion("2.5.0.0")]
[assembly: AssemblyFileVersion("2.5.0.0")]

namespace CartonPrepressLauncher
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            string appDir = AppDomain.CurrentDomain.BaseDirectory;
            try
            {
                File.WriteAllText(Path.Combine(appDir, "launcher.log"), "Main started at " + DateTime.Now.ToString() + "\nAppDir: " + appDir);
            }
            catch { }
            string iniPath = Path.Combine(appDir, "PASS_Server.ini");
            string scriptPath = Path.Combine(appDir, "main.py");

            string customPython = "";
            string customScript = "";

            // 1. Đọc cấu hình từ PASS_Server.ini nếu có
            if (File.Exists(iniPath))
            {
                try
                {
                    string[] lines = File.ReadAllLines(iniPath);
                    foreach (string line in lines)
                    {
                        string trimmed = line.Trim();
                        if (string.IsNullOrEmpty(trimmed) || trimmed.StartsWith(";") || trimmed.StartsWith("#"))
                            continue;

                        int eqIdx = trimmed.IndexOf('=');
                        if (eqIdx > 0)
                        {
                            string key = trimmed.Substring(0, eqIdx).Trim().ToUpperInvariant();
                            string val = trimmed.Substring(eqIdx + 1).Trim();

                            if (key == "PYTHON_PATH" || key == "PYTHON")
                                customPython = val;
                            else if (key == "SCRIPT_PATH" || key == "ENTRY_SCRIPT" || key == "SCRIPT")
                                customScript = val;
                        }
                    }
                }
                catch { }
            }

            // 2. Xác định đường dẫn file script chính
            if (!string.IsNullOrEmpty(customScript))
            {
                string candidate = Path.IsPathRooted(customScript) ? customScript : Path.Combine(appDir, customScript);
                if (File.Exists(candidate))
                    scriptPath = candidate;
            }

            if (!File.Exists(scriptPath))
            {
                MessageBox.Show(
                    "Không tìm thấy file mã nguồn chính: " + scriptPath + "\n\nVui lòng đảm bảo file main.py nằm cùng thư mục với PASS_Server_V2.exe.",
                    "Lỗi Khởi Động PASS_Server_V2",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return;
            }

            // 3. Tìm kiếm trình thông dịch Python (pythonw.exe - không hiện màn hình đen)
            string pythonPath = "";

            if (!string.IsNullOrEmpty(customPython))
            {
                string resolved = Path.IsPathRooted(customPython) ? customPython : Path.Combine(appDir, customPython);
                if (File.Exists(resolved))
                    pythonPath = resolved;
            }

            if (string.IsNullOrEmpty(pythonPath))
            {
                // Danh sách các vị trí tìm kiếm ưu tiên
                string userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                string progFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
                string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

                string[] searchCandidates = new string[]
                {
                    Path.Combine(userProfile, "miniconda3", "pythonw.exe"),
                    Path.Combine(userProfile, "anaconda3", "pythonw.exe"),
                    Path.Combine(appDir, ".venv", "Scripts", "pythonw.exe"),
                    Path.Combine(appDir, "venv", "Scripts", "pythonw.exe"),
                    Path.Combine(userProfile, "miniconda3", "python.exe"),
                    Path.Combine(userProfile, "anaconda3", "python.exe"),
                    Path.Combine(localAppData, "Programs", "Python", "Python310", "pythonw.exe"),
                    Path.Combine(localAppData, "Programs", "Python", "Python311", "pythonw.exe"),
                    Path.Combine(localAppData, "Programs", "Python", "Python312", "pythonw.exe"),
                    Path.Combine(progFiles, "Python310", "pythonw.exe"),
                    Path.Combine(progFiles, "Python311", "pythonw.exe"),
                    Path.Combine(progFiles, "Python312", "pythonw.exe"),
                    "pythonw.exe",
                    "python.exe"
                };

                foreach (string candidate in searchCandidates)
                {
                    if (Path.IsPathRooted(candidate))
                    {
                        if (File.Exists(candidate))
                        {
                            pythonPath = candidate;
                            break;
                        }
                    }
                    else
                    {
                        // Kiểm tra trong PATH
                        string inPath = FindInPath(candidate);
                        if (!string.IsNullOrEmpty(inPath) && File.Exists(inPath))
                        {
                            pythonPath = inPath;
                            break;
                        }
                    }
                }
            }

            if (string.IsNullOrEmpty(pythonPath))
            {
                MessageBox.Show(
                    "Không tìm thấy Python (pythonw.exe) trên máy tính này.\n\n" +
                    "Vui lòng cấu hình đường dẫn Python trong file PASS_Server.ini (mục PYTHON_PATH) " +
                    "hoặc cài đặt Miniconda / Python 3.10+.",
                    "Lỗi Trình Thông Dịch Python",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
                return;
            }

            // 4. Ghép các đối số dòng lệnh nếu người dùng kéo thả file vào file .exe
            string arguments = "\"" + scriptPath + "\"";
            if (args != null && args.Length > 0)
            {
                foreach (string arg in args)
                {
                    arguments += " \"" + arg + "\"";
                }
            }

            // 5. Khởi chạy ứng dụng bằng ShellExecute để cửa sổ GUI hiển thị trên Desktop
            ProcessStartInfo startInfo = new ProcessStartInfo();
            startInfo.FileName = pythonPath;
            startInfo.Arguments = arguments;
            startInfo.WorkingDirectory = appDir;
            startInfo.UseShellExecute = true;
            startInfo.WindowStyle = ProcessWindowStyle.Normal;

            try
            {
                File.WriteAllText(Path.Combine(appDir, "launcher.log"), "Python: " + pythonPath + "\nScript: " + scriptPath + "\nArguments: " + arguments + "\nAppDir: " + appDir + "\nTime: " + DateTime.Now.ToString());
                Process.Start(startInfo);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không thể khởi chạy ứng dụng:\n" + ex.Message,
                    "Lỗi Khởi Chạy",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        private static string FindInPath(string filename)
        {
            string pathEnv = Environment.GetEnvironmentVariable("PATH");
            if (string.IsNullOrEmpty(pathEnv)) return null;

            string[] paths = pathEnv.Split(';');
            foreach (string p in paths)
            {
                if (string.IsNullOrEmpty(p)) continue;
                try
                {
                    string full = Path.Combine(p.Trim(), filename);
                    if (File.Exists(full))
                        return full;
                }
                catch { }
            }
            return null;
        }
    }
}
