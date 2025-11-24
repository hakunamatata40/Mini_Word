using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Drawing.Text;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing.Text;
using System.IO;
using NAudio.Wave;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Newtonsoft.Json;


namespace MsWord
{
    public partial class Form1 : Form
    {

        private string currentFilePath = null;
        private PrintDocument printDocument = new PrintDocument();
        private string textToPrint = "";
        private int currentCharIndex = 0;
        private int lastSearchIndex = 0;
        private bool fileMenuExpanding = false;
        private int fileMenuTargetHeight = 200; // hauteur finale en pixels

        private WaveInEvent waveIn;
        private WaveFileWriter waveWriter;
        private string recordedFilePath = "recorded.wav"; // tu peux le mettre dans un dossier temporaire
        private bool isRecording = false;

        private string openAiApiKey = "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"; // TODO: remplace par ta vraie clé
        private string geminiApiKey = "AIzaSyCHvxlLCSYa33wvJk3h5JN3N-lryuB8LIo"; // remplace par ta vraie clé



        public Form1()
        {
            InitializeComponent();
            InitializeUi();
            UpdateWindowTitle();
            UpdateStatusBar();

            printDocument.PrintPage += PrintDocument_PrintPage;

            LoadFonts();
            LoadFontSizes();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            
        }

        private void nouveauToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbEditor.Clear();
            currentFilePath = null;
            isModified = false;
            UpdateWindowTitle();
            UpdateStatusBar();
        }

        private void menuStrip1_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {

        }

        private void UpdateWindowTitle()
        {
            string fileName = string.IsNullOrEmpty(currentFilePath)
                ? "Document sans titre"
                : Path.GetFileName(currentFilePath);

            string modifiedMark = isModified ? " *" : "";

            this.Text = "MiniWord - " + fileName + modifiedMark;
        }

        private void LoadDocument(string filePath)
        {
            if (Path.GetExtension(filePath).ToLower() == ".rtf")
            {
                rtbEditor.LoadFile(filePath, RichTextBoxStreamType.RichText);
            }
            else
            {
                string text = File.ReadAllText(filePath);
                rtbEditor.Text = text;
            }

            currentFilePath = filePath;
            isModified = false;      // <- ajouté
            UpdateWindowTitle();
            UpdateStatusBar();       // <- ajouté
        }

        private void ouvrirToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Ouvrir un document";
                ofd.Filter = "Document RTF (*.rtf)|*.rtf|Texte brut (*.txt)|*.txt|Tous les fichiers (*.*)|*.*";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    LoadDocument(ofd.FileName);
                }
            }
        }

        private void SaveDocument(string filePath)
        {
            if (Path.GetExtension(filePath).ToLower() == ".rtf")
            {
                rtbEditor.SaveFile(filePath, RichTextBoxStreamType.RichText);
            }
            else
            {
                File.WriteAllText(filePath, rtbEditor.Text);
            }

            currentFilePath = filePath;
            isModified = false;      // <- ajouté
            UpdateWindowTitle();
            UpdateStatusBar();       // <- ajouté (optionnel mais propre)
        }

        private void SaveDocumentAs()
        {
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Enregistrer sous";
                sfd.Filter = "Document RTF (*.rtf)|*.rtf|Texte brut (*.txt)|*.txt|Tous les fichiers (*.*)|*.*";
                sfd.DefaultExt = "rtf";
                sfd.AddExtension = true;

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    SaveDocument(sfd.FileName);
                }
            }
        }

        private void SaveDocumentNormal()
        {
            if (string.IsNullOrEmpty(currentFilePath))
            {
                // Aucun fichier associé -> on fait un "Enregistrer sous"
                SaveDocumentAs();
            }
            else
            {
                // On sauvegarde directement dans le fichier courant
                SaveDocument(currentFilePath);
            }
        }

        private void enregistrerToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SaveDocumentNormal();
        }

        private void enregistrerSousToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SaveDocumentAs();
        }

        private void annulerToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (rtbEditor.CanUndo)
            {
                rtbEditor.Undo();
            }
        }

        private void rétablirToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (rtbEditor.CanRedo)
            {
                rtbEditor.Redo();
            }
        }

        private void couperToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (rtbEditor.SelectionLength > 0)
            {
                rtbEditor.Cut();
            }
        }

        private void copierToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (rtbEditor.SelectionLength > 0)
            {
                rtbEditor.Copy();
            }
        }

        private void collerToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbEditor.Paste();
        }

        private void toutSélectionnerToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbEditor.SelectAll();
        }

        private void policeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using (FontDialog fd = new FontDialog())
            {
                // On prend la police de la sélection si possible, sinon la police par défaut
                fd.Font = rtbEditor.SelectionFont ?? rtbEditor.Font;

                // Facultatif : autoriser couleur dans la même boîte
                fd.ShowColor = false;

                if (fd.ShowDialog() == DialogResult.OK)
                {
                    // Appliquer la police choisie au texte sélectionné
                    rtbEditor.SelectionFont = fd.Font;
                }
            }
        }

        private void couleurToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using (ColorDialog cd = new ColorDialog())
            {
                cd.Color = rtbEditor.SelectionColor;

                if (cd.ShowDialog() == DialogResult.OK)
                {
                    rtbEditor.SelectionColor = cd.Color;
                }
            }
        }

        private void ToggleStyle(FontStyle style)
        {
            // Si aucune police spécifique sélectionnée, on prend la police de base
            Font currentFont = rtbEditor.SelectionFont ?? rtbEditor.Font;

            FontStyle newStyle;

            // Vérifier si le style est déjà appliqué
            if (currentFont.Style.HasFlag(style))
            {
                // On retire ce style
                newStyle = currentFont.Style & ~style;
            }
            else
            {
                // On ajoute ce style
                newStyle = currentFont.Style | style;
            }

            rtbEditor.SelectionFont = new Font(currentFont, newStyle);
        }

        private void grasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToggleStyle(FontStyle.Bold);
        }

        private void italiqueToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToggleStyle(FontStyle.Italic);
        }

        private void soulignéToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToggleStyle(FontStyle.Underline);
        }

        private void SetAlignment(HorizontalAlignment alignment)
        {
            rtbEditor.SelectionAlignment = alignment;
        }

        private void alignerÀDroiteToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SetAlignment(HorizontalAlignment.Left);
        }

        private void centrerToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SetAlignment(HorizontalAlignment.Center); SetAlignment(HorizontalAlignment.Center);
        }

        private void alignerÀDroiteToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            SetAlignment(HorizontalAlignment.Right);
        }

        private void listeÀPucesToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbEditor.SelectionBullet = !rtbEditor.SelectionBullet;
        }

        private void UpdateStatusBar()
        {
            string text = rtbEditor.Text;

            // Compter les caractères
            int charCount = text.Length;

            // Compter les mots (séparés par des espaces, retours à la ligne, tabulations)
            char[] separators = new char[] { ' ', '\t', '\r', '\n' };
            int wordCount = 0;

            string[] parts = text.Split(separators, StringSplitOptions.RemoveEmptyEntries);
            wordCount = parts.Length;

            lblStatus.Text = $"Mots : {wordCount} | Caractères : {charCount}";
        }

        private void rtbEditor_TextChanged(object sender, EventArgs e)
        {

        }
        private bool isModified = false;
        private void rtbEditor_TextChanged_1(object sender, EventArgs e)
        {
            isModified = true;
            UpdateWindowTitle();
            UpdateStatusBar();
        }

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {

            if (!isModified)
            {
                // Rien à faire, le document n'a pas été modifié
                return;
            }

            DialogResult result = MessageBox.Show(
                "Le document a été modifié. Voulez-vous l’enregistrer avant de quitter ?",
                "Fermer MiniWord",
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Warning
            );

            if (result == DialogResult.Cancel)
            {
                // On annule la fermeture
                e.Cancel = true;
            }
            else if (result == DialogResult.Yes)
            {
                // On tente d'enregistrer
                SaveDocumentNormal();
                // (On simplifie : on ne gère pas ici le cas où l'utilisateur annule dans la boîte d'enregistrement)
            }
        }

        private void PrintDocument_PrintPage(object sender, PrintPageEventArgs e)
        {
            if (string.IsNullOrEmpty(textToPrint))
            {
                textToPrint = rtbEditor.Text;
                currentCharIndex = 0;
            }

            Font printFont = rtbEditor.Font;
            RectangleF printableArea = e.MarginBounds;

            int charsFitted;
            int linesFilled;

            // Calcule combien de caractères tiennent sur cette page
            e.Graphics.MeasureString(
                textToPrint.Substring(currentCharIndex),
                printFont,
                printableArea.Size,
                StringFormat.GenericTypographic,
                out charsFitted,
                out linesFilled
            );

            // Dessine la portion qui tient sur cette page
            e.Graphics.DrawString(
                textToPrint.Substring(currentCharIndex, charsFitted),
                printFont,
                Brushes.Black,
                printableArea,
                StringFormat.GenericTypographic
            );

            // Avance le pointeur
            currentCharIndex += charsFitted;

            // Indique s'il reste des pages
            if (currentCharIndex < textToPrint.Length)
            {
                e.HasMorePages = true;
            }
            else
            {
                e.HasMorePages = false;
                // Reset pour la prochaine impression
                textToPrint = "";
                currentCharIndex = 0;
            }
        }

        private void aperçuAvantImpressionToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using (PrintPreviewDialog ppd = new PrintPreviewDialog())
            {
                ppd.Document = printDocument;
                ppd.WindowState = FormWindowState.Maximized; // optionnel
                ppd.ShowDialog();
            }
        }

        private void imprimerToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using (PrintDialog pd = new PrintDialog())
            {
                pd.Document = printDocument;

                if (pd.ShowDialog() == DialogResult.OK)
                {
                    printDocument.Print();
                }
            }
        }

        private void toolStripMain_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {

        }

        private void toolStripComboBox2_Click(object sender, EventArgs e)
        {

        }

        private void toolStripLabel1_Click(object sender, EventArgs e)
        {

        }

        private void cboFonts_Click(object sender, EventArgs e)
        {

        }

        private void LoadFonts()
        {
            InstalledFontCollection fonts = new InstalledFontCollection();
            foreach (FontFamily family in fonts.Families)
            {
                cboFonts.Items.Add(family.Name);
            }

            // Sélectionner la police actuelle par défaut
            string currentFontName = rtbEditor.Font.FontFamily.Name;
            int index = cboFonts.Items.IndexOf(currentFontName);
            if (index >= 0)
                cboFonts.SelectedIndex = index;
        }

        private void LoadFontSizes()
        {
            // Les tailles classiques
            int[] sizes = new int[] { 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36 };

            foreach (int size in sizes)
            {
                cboFontSize.Items.Add(size.ToString());
            }

            // Taille actuelle
            float currentSize = rtbEditor.Font.Size;
            string sizeText = ((int)currentSize).ToString();

            int index = cboFontSize.Items.IndexOf(sizeText);
            if (index >= 0)
                cboFontSize.SelectedIndex = index;
        }

        private void cboFonts_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboFonts.SelectedItem == null)
                return;

            string familyName = cboFonts.SelectedItem.ToString();

            // On garde taille + style actuels
            Font currentFont = rtbEditor.SelectionFont ?? rtbEditor.Font;
            float size = currentFont.Size;
            FontStyle style = currentFont.Style;

            try
            {
                Font newFont = new Font(familyName, size, style);
                rtbEditor.SelectionFont = newFont;
            }
            catch
            {
                // Si la police ne supporte pas ce style, on repasse en Regular
                Font newFont = new Font(familyName, size, FontStyle.Regular);
                rtbEditor.SelectionFont = newFont;
            }
        }

        private void cboFontSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboFontSize.SelectedItem == null)
                return;

            if (!float.TryParse(cboFontSize.SelectedItem.ToString(), out float newSize))
                return;

            Font currentFont = rtbEditor.SelectionFont ?? rtbEditor.Font;
            string familyName = currentFont.FontFamily.Name;
            FontStyle style = currentFont.Style;

            Font newFont = new Font(familyName, newSize, style);
            rtbEditor.SelectionFont = newFont;
        }

        private void btnSearch_Click(object sender, EventArgs e)
        {
            string term = txtSearch.Text;
            if (string.IsNullOrWhiteSpace(term))
                return;

            string text = rtbEditor.Text;

            // Point de départ : après la sélection actuelle
            int startIndex = rtbEditor.SelectionStart + rtbEditor.SelectionLength;

            if (startIndex >= text.Length)
                startIndex = 0;

            int foundIndex = text.IndexOf(term, startIndex, StringComparison.CurrentCultureIgnoreCase);

            if (foundIndex == -1 && startIndex > 0)
            {
                // On boucle depuis le début jusqu'au point de départ
                foundIndex = text.IndexOf(term, 0, startIndex, StringComparison.CurrentCultureIgnoreCase);
            }

            if (foundIndex != -1)
            {
                rtbEditor.Focus();
                rtbEditor.Select(foundIndex, term.Length);
                rtbEditor.ScrollToCaret();
            }
            else
            {
                MessageBox.Show("Texte non trouvé.", "Recherche", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }

            // Petit effet "flash" léger sur le texte
            var originalBackColor = rtbEditor.BackColor;
            rtbEditor.BackColor = Color.FromArgb(255, 250, 200); // jaune très léger

            Timer t = new Timer();
            t.Interval = 200;
            t.Tick += (s2, e2) =>
            {
                rtbEditor.BackColor = originalBackColor;
                t.Stop();
                t.Dispose();
            };
            t.Start();

        }

        private void panelRulerTop_Paint(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;

            // Fond
            g.Clear(Color.White);

            Pen pen = Pens.Gray;
            int width = panelRulerTop.Width;

            // Graduation tous les 10 pixels
            for (int x = 0; x < width; x += 10)
            {
                int lineHeight = (x % 50 == 0) ? 10 : 5; // plus long tous les 50 px
                g.DrawLine(pen, x, panelRulerTop.Height, x, panelRulerTop.Height - lineHeight);

                if (x % 50 == 0)
                {
                    // marquer les "centimètres" (approximatif)
                    g.DrawString((x / 10).ToString(), this.Font, Brushes.Gray, x + 2, 2);
                }
            }
        }

        private void panelRulerLeft_Paint(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;

            g.Clear(Color.White);

            Pen pen = Pens.Gray;
            int height = panelRulerLeft.Height;

            for (int y = 0; y < height; y += 10)
            {
                int lineWidth = (y % 50 == 0) ? 10 : 5; // plus long tous les 50 px
                g.DrawLine(pen, panelRulerLeft.Width, y, panelRulerLeft.Width - lineWidth, y);

                if (y % 50 == 0)
                {
                    g.DrawString((y / 10).ToString(), this.Font, Brushes.Gray, 2, y + 2);
                }
            }
        }

        private void InitializeUi()
        {
            // Couleur de fond générale style Word clair
            this.BackColor = Color.WhiteSmoke;

            // Ruban (TabControl)
            tabControlRibbon.Appearance = TabAppearance.FlatButtons;
            tabControlRibbon.ItemSize = new Size(80, 24);
            tabControlRibbon.SizeMode = TabSizeMode.Fixed;

            tabControlRibbon.BackColor = Color.WhiteSmoke;

            // ToolStrip Accueil
            toolStripHome.RenderMode = ToolStripRenderMode.Professional;
            toolStripHome.GripStyle = ToolStripGripStyle.Hidden;
            toolStripHome.BackColor = Color.FromArgb(243, 243, 243); // ruban clair

            // Effet hover sur les boutons
            foreach (ToolStripItem item in toolStripHome.Items)
            {
                if (item is ToolStripButton btn)
                {
                    btn.MouseEnter += (s, e) =>
                    {
                        btn.BackColor = Color.FromArgb(220, 230, 245);
                    };

                    btn.MouseLeave += (s, e) =>
                    {
                        btn.BackColor = Color.Transparent;
                    };
                }
            }


            // RichTextBox : léger fond pour faire "page"
            rtbEditor.BackColor = Color.White;
            rtbEditor.BorderStyle = BorderStyle.FixedSingle;
        }

        private void panelRulerTop_Paint_1(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;

            // Fond
            g.Clear(Color.White);

            Pen pen = Pens.Gray;
            int width = panelRulerTop.Width;

            // Graduation tous les 10 pixels
            for (int x = 0; x < width; x += 10)
            {
                int lineHeight = (x % 50 == 0) ? 10 : 5; // plus long tous les 50 px
                g.DrawLine(pen, x, panelRulerTop.Height, x, panelRulerTop.Height - lineHeight);

                if (x % 50 == 0)
                {
                    // marquer les "centimètres" (approximatif)
                    g.DrawString((x / 10).ToString(), this.Font, Brushes.Gray, x + 2, 2);
                }
            }
        }

        private void timerFileMenu_Tick(object sender, EventArgs e)
        {
            if (fileMenuExpanding)
            {
                if (panelFileMenu.Height < fileMenuTargetHeight)
                {
                    panelFileMenu.Height += 20; // vitesse d'ouverture
                }
                else
                {
                    panelFileMenu.Height = fileMenuTargetHeight;
                    timerFileMenu.Stop();
                }
            }
            else
            {
                if (panelFileMenu.Height > 0)
                {
                    panelFileMenu.Height -= 20; // vitesse de fermeture
                }
                else
                {
                    panelFileMenu.Height = 0;
                    timerFileMenu.Stop();
                }
            }
        }

        private void tabControlRibbon_SelectedIndexChanged(object sender, EventArgs e)
        {
            // Si l'onglet "Fichier" est sélectionné -> on affiche le panneau avec animation
            if (tabControlRibbon.SelectedTab == tabFile)
            {
                fileMenuExpanding = true;
                timerFileMenu.Start();
            }
            else
            {
                // Sur tout autre onglet, on replie le menu Fichier
                fileMenuExpanding = false;
                timerFileMenu.Start();
            }
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void StartRecording()
        {
            if (isRecording)
                return;

            waveIn = new WaveInEvent();
            waveIn.WaveFormat = new WaveFormat(16000, 1); // 16kHz, mono

            waveIn.DataAvailable += (s, a) =>
            {
                if (waveWriter != null)
                {
                    waveWriter.Write(a.Buffer, 0, a.BytesRecorded);
                    waveWriter.Flush();
                }
            };

            waveIn.RecordingStopped += async (s, a) =>
            {
                waveWriter?.Dispose();
                waveWriter = null;
                waveIn.Dispose();
                waveIn = null;

                lblStatus.Text = "Enregistrement terminé. Envoi à l'IA...";

                try
                {
                    string transcription = await SendAudioToAiAndTranscribeAsync(recordedFilePath);

                    if (!string.IsNullOrEmpty(transcription))
                    {
                        rtbEditor.AppendText(Environment.NewLine + transcription);
                        isModified = true;
                        UpdateWindowTitle();
                        UpdateStatusBar();
                    }

                    lblStatus.Text = "Transcription terminée.";
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Erreur transcription : " + ex.Message);
                    lblStatus.Text = "Erreur de transcription.";
                }
            };


            waveWriter = new WaveFileWriter(recordedFilePath, waveIn.WaveFormat);
            waveIn.StartRecording();
            isRecording = true;

            lblStatus.Text = "Enregistrement en cours... (clique à nouveau pour arrêter)";
        }

        private void StopRecording()
        {
            if (!isRecording)
                return;

            waveIn.StopRecording(); // La transcription sera déclenchée dans RecordingStopped
            isRecording = false;

            lblStatus.Text = "Finalisation de l'enregistrement...";
        }


        private async Task<string> SendAudioToAiAndTranscribeAsync(string filePath)
        {
            // Endpoint REST de Gemini (API key style "AI Studio")
            string apiUrl = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent";

            // 1) Lire le fichier audio et le convertir en Base64
            byte[] audioBytes = File.ReadAllBytes(filePath);
            string base64Audio = Convert.ToBase64String(audioBytes);

            // 2) Construire le body JSON attendu par Gemini
            //    On lui demande explicitement une transcription
            var requestBody = new
            {
                contents = new[]
                {
            new
            {
                parts = new object[]
                {
                    new { text = "Transcris mot à mot le contenu de ce fichier audio en texte." },
                    new
                    {
                        inlineData = new
                        {
                            mimeType = "audio/wav",  // adapte si tu utilises mp3 : "audio/mp3"
                            data = base64Audio
                        }
                    }
                }
            }
        }
            };

            string jsonBody = JsonConvert.SerializeObject(requestBody);

            using (var client = new HttpClient())
            {
                // Authentification Gemini : header x-goog-api-key
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-goog-api-key", geminiApiKey);

                using (var content = new StringContent(jsonBody, Encoding.UTF8, "application/json"))
                {
                    HttpResponseMessage response = await client.PostAsync(apiUrl, content);
                    string responseJson = await response.Content.ReadAsStringAsync();

                    if (!response.IsSuccessStatusCode)
                    {
                        // Message d’erreur lisible
                        throw new Exception(
                            $"Erreur Gemini {(int)response.StatusCode} : {response.ReasonPhrase}\n{responseJson}"
                        );
                    }

                    // 3) Extraire le texte de la réponse
                    // Structure typique : candidates[0].content.parts[].text
                    dynamic obj = JsonConvert.DeserializeObject(responseJson);

                    if (obj?.candidates == null || obj.candidates.Count == 0)
                        return string.Empty;

                    var parts = obj.candidates[0].content.parts;

                    var sb = new StringBuilder();
                    foreach (var p in parts)
                    {
                        if (p.text != null)
                        {
                            sb.Append((string)p.text);
                        }
                    }

                    return sb.ToString();
                }
            }
        }

        private void btnMic_Click(object sender, EventArgs e)
        {
            if (!isRecording)
            {
                StartRecording();
                btnMic.Text = "◼"; // stop
            }
            else
            {
                StopRecording();
                btnMic.Text = "🎙"; // micro
            }
        }

        

    }
}
