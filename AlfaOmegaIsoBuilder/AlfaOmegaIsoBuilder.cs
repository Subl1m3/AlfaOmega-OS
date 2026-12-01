using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading.Tasks;
using System.Windows.Forms;

public static class IsoBuilder
{
    public static void Build(string source, string destination, bool replaceExisting)
    {
        string id = Guid.NewGuid().ToString("N");
        string extracted = Path.Combine(Path.GetTempPath(), "AlfaOmega-" + id);
        string partial = Path.Combine(Path.GetDirectoryName(destination), ".AlfaOmega-" + id + ".tmp");
        Directory.CreateDirectory(extracted);
        try
        {
            Extract(source, extracted);
            WriteImage(extracted, partial);
            if (replaceExisting && File.Exists(destination))
                File.Replace(partial, destination, null);
            else
                File.Move(partial, destination);
        }
        finally
        {
            try { File.Delete(partial); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            try { Directory.Delete(extracted, true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    private static void Extract(string source, string directory)
    {
        string tar = Path.Combine(Environment.SystemDirectory, "tar.exe");
        if (!File.Exists(tar))
            throw new InvalidOperationException("Esta versión de Windows no incluye tar.exe.");

        var settings = new ProcessStartInfo(tar, "-xf \"" + source + "\"")
        {
            WorkingDirectory = directory,
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardError = true
        };
        using (Process process = Process.Start(settings))
        {
            process.StandardInput.Close();
            string error = process.StandardError.ReadToEnd().Trim();
            process.WaitForExit();
            if (process.ExitCode != 0)
                throw new InvalidDataException("No se pudo extraer el archivo." +
                    (error.Length == 0 ? "" : Environment.NewLine + error));
        }
        CheckExtractedEntries(directory);
    }

    private static void CheckExtractedEntries(string directory)
    {
        foreach (string entry in Directory.EnumerateFileSystemEntries(directory))
        {
            FileAttributes attributes = File.GetAttributes(entry);
            if ((attributes & FileAttributes.ReparsePoint) != 0)
                throw new InvalidDataException("El archivo contiene un enlace simbólico: " + Path.GetFileName(entry));
            if ((attributes & FileAttributes.Directory) != 0)
                CheckExtractedEntries(entry);
        }
    }

    private static void WriteImage(string directory, string path)
    {
        dynamic image = null;
        dynamic root = null;
        dynamic result = null;
        IStream stream = null;
        IntPtr count = Marshal.AllocHGlobal(sizeof(int));
        try
        {
            image = Activator.CreateInstance(Type.GetTypeFromProgID("IMAPI2FS.MsftFileSystemImage", true));
            image.FileSystemsToCreate = 4; // UDF
            image.FreeMediaBlocks = int.MaxValue;
            image.VolumeName = "ALFAOMEGA";
            root = image.Root;
            root.AddTree(directory, false);
            result = image.CreateResultImage();
            stream = (IStream)result.ImageStream;
            long remaining = (long)(int)result.TotalBlocks * (int)result.BlockSize;
            byte[] buffer = new byte[1024 * 1024];
            using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write))
            {
                while (remaining > 0)
                {
                    stream.Read(buffer, (int)Math.Min(buffer.Length, remaining), count);
                    int bytesRead = Marshal.ReadInt32(count);
                    if (bytesRead <= 0)
                        throw new EndOfStreamException("Windows devolvió una imagen ISO incompleta.");
                    output.Write(buffer, 0, bytesRead);
                    remaining -= bytesRead;
                }
            }
        }
        finally
        {
            Marshal.FreeHGlobal(count);
            if (stream != null) Marshal.FinalReleaseComObject(stream);
            if (result != null) Marshal.FinalReleaseComObject((object)result);
            if (root != null) Marshal.FinalReleaseComObject((object)root);
            if (image != null) Marshal.FinalReleaseComObject((object)image);
        }
    }
}

internal sealed class BuilderWindow : Form
{
    private readonly TextBox sourcePath = new TextBox { ReadOnly = true, Dock = DockStyle.Fill };
    private readonly TextBox outputPath = new TextBox { ReadOnly = true, Dock = DockStyle.Fill };
    private readonly Button source = new Button { Text = "Source", Dock = DockStyle.Fill };
    private readonly Button output = new Button { Text = "Ruta de salida", Dock = DockStyle.Fill };
    private readonly Button build = new Button { Text = "ISO Builder", Dock = DockStyle.Fill, Enabled = false };
    private readonly Label status = new Label { Text = "Selecciona un ZIP o RAR y una carpeta de salida.", Dock = DockStyle.Fill };

    public BuilderWindow()
    {
        Text = "AlfaOmega ISO Builder";
        Font = SystemFonts.MessageBoxFont;
        AutoScaleMode = AutoScaleMode.Font;
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(590, 160);
        MinimumSize = new Size(420, 195);
        MaximizeBox = false;

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 2, RowCount = 4 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (int row = 0; row < 3; row++)
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 33));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.Controls.Add(source, 0, 0);
        layout.Controls.Add(sourcePath, 1, 0);
        layout.Controls.Add(output, 0, 1);
        layout.Controls.Add(outputPath, 1, 1);
        layout.Controls.Add(build, 0, 2);
        layout.Controls.Add(status, 0, 3);
        layout.SetColumnSpan(status, 2);
        Controls.Add(layout);
        AcceptButton = build;

        source.Click += SelectSource;
        output.Click += SelectOutput;
        build.Click += CreateIso;
        FormClosing += (sender, args) => { if (!source.Enabled) args.Cancel = true; };
    }

    private void SelectSource(object sender, EventArgs args)
    {
        using (var dialog = new OpenFileDialog { Filter = "Archivos ZIP o RAR|*.zip;*.rar", CheckFileExists = true })
        {
            if (dialog.ShowDialog(this) == DialogResult.OK)
            {
                sourcePath.Text = dialog.FileName;
                UpdateSelection();
            }
        }
    }

    private void SelectOutput(object sender, EventArgs args)
    {
        using (var dialog = new FolderBrowserDialog { Description = "Selecciona la carpeta de salida", SelectedPath = outputPath.Text })
        {
            if (dialog.ShowDialog(this) == DialogResult.OK)
            {
                outputPath.Text = dialog.SelectedPath;
                UpdateSelection();
            }
        }
    }

    private void UpdateSelection()
    {
        build.Enabled = sourcePath.TextLength > 0 && outputPath.TextLength > 0;
        status.Text = build.Enabled ? "Listo para generar la imagen ISO." : "Completa la selección para continuar.";
    }

    private async void CreateIso(object sender, EventArgs args)
    {
        string input = sourcePath.Text;
        string destination = Path.Combine(outputPath.Text, Path.GetFileNameWithoutExtension(input) + ".iso");
        bool replaceExisting = File.Exists(destination);
        if (replaceExisting && MessageBox.Show(this, "¿Quieres reemplazar el ISO existente?\n" + destination,
            Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;

        source.Enabled = output.Enabled = build.Enabled = false;
        status.Text = "Generando la imagen ISO…";
        try
        {
            await Task.Run(() => IsoBuilder.Build(input, destination, replaceExisting));
            status.Text = "ISO creado: " + Path.GetFileName(destination);
            MessageBox.Show(this, destination, "ISO creado", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception error)
        {
            status.Text = "No se pudo generar la imagen ISO.";
            MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            source.Enabled = output.Enabled = build.Enabled = true;
        }
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new BuilderWindow());
    }
}
