using MarkMyWord;
using System;
using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Threading.Tasks;

namespace MarkDown转Word
{
    internal class Program
    {
        // 配置类，用于保存 Pandoc 路径
        private class AppConfig
        {
            public string PandocPath { get; set; } = "";
        }

        private static AppConfig _config;
        private static readonly string ConfigFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "config.json");

        static async Task Main(string[] args)
        {
            LoadConfig(); // 加载配置文件
            bool running = true;
            while (running)
            {
                running = await DrawMenuAsync();
            }
        }

        // 加载配置
        static void LoadConfig()
        {
            if (File.Exists(ConfigFilePath))
            {
                try
                {
                    string json = File.ReadAllText(ConfigFilePath);
                    _config = JsonSerializer.Deserialize<AppConfig>(json) ?? new AppConfig();
                }
                catch
                {
                    _config = new AppConfig();
                }
            }
            else
            {
                _config = new AppConfig();
            }
        }

        // 保存配置
        static void SaveConfig()
        {
            string json = JsonSerializer.Serialize(_config);
            File.WriteAllText(ConfigFilePath, json);
        }

        static async Task<bool> DrawMenuAsync()
        {
            Console.Clear();
            Console.WriteLine("=================请选择===============");
            Console.WriteLine("1、将 Markdown 转为 Word");
            Console.WriteLine("2、将 Word 转为 Markdown");
            Console.WriteLine("3、配置 Pandoc 路径");
            Console.WriteLine("4、退出");
            Console.WriteLine("======================================");
            Console.Write("请输入：");
            string menuId = Console.ReadLine();

            if (int.TryParse(menuId, out int id))
            {
                switch (id)
                {
                    case 1:
                        await ConvertMarkdownToWordAsync();
                        Console.WriteLine("按任意键返回菜单...");
                        Console.ReadKey();
                        return true;
                    case 2:
                        await ConvertWordToMarkdownAsync();
                        Console.WriteLine("按任意键返回菜单...");
                        Console.ReadKey();
                        return true;
                    case 3:
                        await ConfigurePandocAsync();
                        Console.WriteLine("按任意键返回菜单...");
                        Console.ReadKey();
                        return true;
                    case 4:
                        return false;   // 退出           
                }
            }
            return true;
        }

        // ========== 1. Markdown → Word ==========
        static async Task ConvertMarkdownToWordAsync()
        {
            Console.Clear();
            Console.Write("请输入 Markdown 文件路径：");
            string mdPath = Console.ReadLine();

            if (string.IsNullOrWhiteSpace(mdPath) || !File.Exists(mdPath))
            {
                Console.WriteLine("文件不存在或路径无效。");
                await Task.Delay(1500);
                return;
            }

            FileInfo fileInfo = new FileInfo(mdPath);
            string fileName = fileInfo.Name.Replace(fileInfo.Extension, "");
            string filePath = fileInfo.Directory.FullName;
            string savePath = Path.Combine(filePath, fileName + ".docx");

            try
            {
                string markdownContent = await File.ReadAllTextAsync(mdPath);
                MarkdownConverter.ConvertToDocx(markdownContent, savePath);
                Console.WriteLine($"转换成功！文件已保存至：{savePath}");
                await Task.Delay(1000);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"转换失败：{ex.Message}");
                await Task.Delay(2000);
            }
        }

        // ========== 2. Word → Markdown ==========
        static async Task ConvertWordToMarkdownAsync()
        {
            Console.Clear();
            Console.Write("请输入 Word 文件路径（.docx）：");
            string docxPath = Console.ReadLine();

            if (string.IsNullOrWhiteSpace(docxPath) || !File.Exists(docxPath))
            {
                Console.WriteLine("文件不存在或路径无效。");
                await Task.Delay(1500);
                return;
            }

            // 获取可用的 pandoc 路径
            string pandocPath = GetPandocPath();
            if (string.IsNullOrEmpty(pandocPath))
            {
                Console.WriteLine("未找到 Pandoc。请先安装 Pandoc 或在菜单 4 中配置路径。");
                Console.WriteLine("下载地址：https://pandoc.org/installing.html");
                await Task.Delay(3000);
                return;
            }

            FileInfo fileInfo = new FileInfo(docxPath);
            string fileName = fileInfo.Name.Replace(fileInfo.Extension, "");
            string filePath = fileInfo.Directory.FullName;
            string savePath = Path.Combine(filePath, fileName + ".md");

            try
            {
                var processStartInfo = new ProcessStartInfo
                {
                    FileName = pandocPath,
                    Arguments = $"\"{docxPath}\" --number-sections -o \"{savePath}\"",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardError = true
                };

                using var process = Process.Start(processStartInfo);
                if (process == null)
                {
                    Console.WriteLine("无法启动 Pandoc 进程。");
                    await Task.Delay(1500);
                    return;
                }

                await process.WaitForExitAsync();
                string errorOutput = await process.StandardError.ReadToEndAsync();

                if (process.ExitCode == 0)
                {
                    Console.WriteLine($"转换成功！文件已保存至：{savePath}");
                }
                else
                {
                    Console.WriteLine($"转换失败，Pandoc 返回错误码 {process.ExitCode}。");
                    if (!string.IsNullOrWhiteSpace(errorOutput))
                        Console.WriteLine($"错误信息：{errorOutput}");
                }
                await Task.Delay(1000);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"转换出错：{ex.Message}");
                await Task.Delay(2000);
            }
        }

        // 获取可用的 pandoc 路径：优先使用配置路径，否则查找系统 PATH 中的 pandoc
        static string GetPandocPath()
        {
            // 1. 如果配置了路径且文件存在，使用配置路径
            if (!string.IsNullOrWhiteSpace(_config.PandocPath) && File.Exists(_config.PandocPath))
            {
                return _config.PandocPath;
            }

            // 2. 否则尝试查找系统 PATH 中的 pandoc
            try
            {
                var startInfo = new ProcessStartInfo
                {
                    FileName = "pandoc",
                    Arguments = "--version",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true
                };
                using var process = Process.Start(startInfo);
                if (process != null && process.ExitCode == 0)
                {
                    return "pandoc"; // 直接使用命令名，依赖 PATH
                }
            }
            catch { }

            return null;
        }

        // ========== 4. 配置 Pandoc 路径 ==========
        static async Task ConfigurePandocAsync()
        {
            Console.Clear();
            Console.WriteLine("=== 配置 Pandoc 路径 ===");
            Console.WriteLine($"当前路径：{(_config.PandocPath ?? "(未配置)")}");
            Console.WriteLine("提示：可以直接输入 pandoc 可执行文件的完整路径（例如 C:\\Program Files\\Pandoc\\pandoc.exe）");
            Console.WriteLine("或者输入 'reset' 重置配置，或者直接按回车保持现有配置。");
            Console.Write("请输入新路径：");
            string input = Console.ReadLine()?.Trim();

            if (string.IsNullOrEmpty(input))
            {
                Console.WriteLine("未作修改。");
                await Task.Delay(1000);
                return;
            }

            if (input.Equals("reset", StringComparison.OrdinalIgnoreCase))
            {
                _config.PandocPath = "";
                SaveConfig();
                Console.WriteLine("已重置 Pandoc 路径配置。");
                await Task.Delay(1000);
                return;
            }

            // 验证输入的路径是否有效且可执行（简单检查文件存在）
            if (File.Exists(input))
            {
                // 进一步验证是否是有效的 pandoc 可执行文件（可选：执行 --version）
                try
                {
                    var startInfo = new ProcessStartInfo
                    {
                        FileName = input,
                        Arguments = "--version",
                        UseShellExecute = false,
                        CreateNoWindow = true,
                        RedirectStandardOutput = true
                    };
                    using var process = Process.Start(startInfo);
                    if (process != null)
                    {
                        await process.WaitForExitAsync();
                        if (process.ExitCode == 0)
                        {
                            _config.PandocPath = input;
                            SaveConfig();
                            Console.WriteLine("路径有效，配置已保存。");
                        }
                        else
                        {
                            Console.WriteLine($"路径指向的程序执行失败（退出代码 {process.ExitCode}），请确认该文件确实是 Pandoc。");
                        }
                    }
                    else
                    {
                        Console.WriteLine("无法启动该程序，请检查路径是否正确。");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"验证失败：{ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("文件不存在，请重新输入有效的 pandoc.exe 路径。");
            }
            await Task.Delay(2000);
        }
    }
}