namespace WordstatCollector;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.ThreadException += (_, args) =>
            MessageBox.Show(args.Exception.ToString(), "Необработанная ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);

        AppDomain.CurrentDomain.UnhandledException += (_, args) =>
            MessageBox.Show(args.ExceptionObject?.ToString() ?? "Неизвестная ошибка", "Критическая ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);

        var form = new MainForm();
        StartupSettings.Apply(form);
        Application.Run(form);
    }
}
