using System;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Markup;
using System.Windows.Media;

[assembly: AssemblyTitle("dataMasking")]
[assembly: AssemblyDescription("截图与文档本地脱敏工具")]
[assembly: AssemblyProduct("dataMasking")]
[assembly: AssemblyVersion("1.4.0.0")]

namespace dataMasking
{
    internal static class Program
    {
        internal static void RegisterLibraries()
        {
            AppDomain.CurrentDomain.AssemblyResolve += (sender, args) =>
            {
                string dll = new AssemblyName(args.Name).Name + ".dll";
                using (var stream = typeof(Program).Assembly.GetManifestResourceStream(dll))
                {
                    if (stream == null) return null;
                    using (var buffer = new MemoryStream())
                    {
                        stream.CopyTo(buffer);
                        return Assembly.Load(buffer.ToArray());
                    }
                }
            };
        }

        [STAThread]
        private static void Main(string[] args)
        {
            RegisterLibraries();
            var application = new Application();
            try
            {
                var workbench = CreateWindow();
                if (args.Length == 1)
                    workbench.Window.Loaded += async (s, e) => await workbench.ImportFileAsync(args[0]);
                else if (args.Length > 1)
                    workbench.Window.Loaded += async (s, e) => await workbench.OpenBatchAsync(args);
                application.Run(workbench.Window);
            }
            catch (Exception e)
            {
                MessageBox.Show("启动失败。" + Environment.NewLine + e.GetBaseException().Message, "dataMasking",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        internal static Workbench CreateWindow()
        {
            return new Workbench(LoadWindow("Workbench.xaml"));
        }

        internal static Window LoadWindow(string resource)
        {
            if (!Application.Current.Resources.Contains("Accent"))
            {
                using (var theme = typeof(Program).Assembly.GetManifestResourceStream("Theme.xaml"))
                    Application.Current.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Load(theme));
            }
            using (var xaml = typeof(Program).Assembly.GetManifestResourceStream(resource))
            {
                var window = (Window)XamlReader.Load(xaml);
                var workArea = SystemParameters.WorkArea;
                window.MinWidth = Math.Min(window.MinWidth, workArea.Width);
                window.MinHeight = Math.Min(window.MinHeight, workArea.Height);
                window.Width = Math.Min(window.Width, workArea.Width);
                window.Height = Math.Min(window.Height, workArea.Height);
                return window;
            }
        }
    }
}
