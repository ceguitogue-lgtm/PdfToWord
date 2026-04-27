using System.Windows.Forms;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using UglyToad.PdfPig;
using Color = System.Drawing.Color;
using Font = System.Drawing.Font;
using Control = System.Windows.Forms.Control;

namespace PdfToWord;

public partial class Form1 : Form
{
    private TextBox txtPdfPath = null!;
    private Button btnSeleccionar = null!;
    private Button btnConvertir = null!;
    private Label lblEstado = null!;
    private Label progressBar = null!;
    private OpenFileDialog openFileDialog = null!;

    public Form1()
    {
        InitializeComponent();
    }

    private void InitializeComponent()
    {
        this.Text = "PDF a Word - Convertidor";
        this.Size = new Size(600, 400);
        this.StartPosition = FormStartPosition.CenterScreen;
        this.BackColor = Color.FromArgb(240, 240, 245);

        var lblTitulo = new Label
        {
            Text = "Convertir PDF a Word",
            Font = new Font("Segoe UI", 18, FontStyle.Bold),
            ForeColor = Color.FromArgb(0, 120, 212),
            Top = 30,
            Left = 180,
            AutoSize = true
        };

        var lblArchivo = new Label
        {
            Text = "Archivo PDF:",
            Top = 90,
            Left = 50,
            AutoSize = true
        };

        txtPdfPath = new TextBox
        {
            Top = 85,
            Left = 150,
            Width = 300,
            ReadOnly = true,
            BackColor = Color.White
        };

        btnSeleccionar = new Button
        {
            Text = "Seleccionar",
            Top = 82,
            Left = 470,
            Width = 100,
            BackColor = Color.FromArgb(0, 120, 212),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        btnSeleccionar.Click += BtnSeleccionar_Click;

        lblEstado = new Label
        {
            Text = "Listo para convertir",
            Top = 140,
            Left = 50,
            AutoSize = true,
            ForeColor = Color.Gray
        };

        progressBar = new Label
        {
            Text = "",
            Top = 170,
            Left = 50,
            Width = 500,
            Height = 30,
            BackColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.FromArgb(0, 120, 212)
        };

        btnConvertir = new Button
        {
            Text = "Convertir a Word",
            Top = 220,
            Left = 220,
            Width = 160,
            Height = 45,
            BackColor = Color.FromArgb(0, 185, 80),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat,
            Font = new Font("Segoe UI", 12)
        };
        btnConvertir.Click += BtnConvertir_Click;

        this.Controls.AddRange(new Control[] { lblTitulo, lblArchivo, txtPdfPath, btnSeleccionar, lblEstado, progressBar, btnConvertir });

        openFileDialog = new OpenFileDialog
        {
            Filter = "Archivos PDF|*.pdf",
            Title = "Seleccionar archivo PDF"
        };
    }

    private void BtnSeleccionar_Click(object? sender, EventArgs e)
    {
        if (openFileDialog.ShowDialog() == DialogResult.OK)
        {
            txtPdfPath.Text = openFileDialog.FileName;
            lblEstado.Text = "Archivo seleccionado";
            progressBar.Text = "";
        }
    }

    private async void BtnConvertir_Click(object? sender, EventArgs e)
    {
        if (string.IsNullOrEmpty(txtPdfPath.Text))
        {
            MessageBox.Show("Selecciona un archivo PDF", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        btnConvertir.Enabled = false;
        btnSeleccionar.Enabled = false;

        try
        {
            var pdfPath = txtPdfPath.Text;
            var saveDialog = new SaveFileDialog
            {
                Filter = "Documento Word|*.docx",
                FileName = System.IO.Path.GetFileNameWithoutExtension(pdfPath) + ".docx"
            };

            if (saveDialog.ShowDialog() != DialogResult.OK)
            {
                btnConvertir.Enabled = true;
                btnSeleccionar.Enabled = true;
                return;
            }

            var outputPath = saveDialog.FileName;
            lblEstado.Text = "Convirtiendo...";
            progressBar.Text = "0%";
            progressBar.Width = 500;

            await ConvertirPdfAWordAsync(pdfPath, outputPath);

            lblEstado.Text = "¡Conversión completada!";
            progressBar.Text = "100%";
            MessageBox.Show("Documento convertido exitosamente", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            lblEstado.Text = "Error";
            MessageBox.Show($"Error al convertir: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            btnConvertir.Enabled = true;
            btnSeleccionar.Enabled = true;
        }
    }

    private Task ConvertirPdfAWordAsync(string pdfPath, string outputPath)
    {
        return Task.Run(() =>
        {
            using var document = WordprocessingDocument.Create(outputPath, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);

            var mainPart = document.AddMainDocumentPart();
            mainPart.Document = new DocumentFormat.OpenXml.Wordprocessing.Document();
            var body = new Body();
            mainPart.Document.Append(body);

            body.Append(new Paragraph(new Run(new RunProperties(new Bold(), new FontSize { Val = "24" }), new Text($"Convertido de: {System.IO.Path.GetFileName(pdfPath)}"))));
            body.Append(new Paragraph(new Run(new Text(""))));

            using var pdf = PdfDocument.Open(pdfPath);
            int totalPages = pdf.NumberOfPages;

            for (int i = 1; i <= totalPages; i++)
            {
                var page = pdf.GetPage(i);
                var text = page.Text;

                var percent = (int)((i / (double)totalPages) * 100);
                this.Invoke(() =>
                {
                    progressBar.Text = $"{percent}% - Página {i} de {totalPages}";
                });

                body.Append(new Paragraph(
                    new Run(new RunProperties(new Bold()), new Text($"Página {i}"))));

                if (!string.IsNullOrWhiteSpace(text))
                {
                    var lines = text.Split('\n');
                    foreach (var line in lines)
                    {
                        if (!string.IsNullOrWhiteSpace(line))
                        {
                            body.Append(new Paragraph(new Run(new Text(line.Trim()))));
                        }
                    }
                }

                body.Append(new Paragraph(new Run(new Text(""))));
            }

            body.Append(new Paragraph(new Run(new RunProperties(new Italic()), new Text("--- Documento convertido desde PDF ---"))));
        });
    }
}