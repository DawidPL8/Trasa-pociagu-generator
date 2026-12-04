using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Trasa_pociągu_generator
{
    public partial class Form1 : Form
    {
        private TextBox txtRozkladJazdy;

        private TextBox txtNrLinii;
        private TextBox txtPunkt;
        private TextBox txtKm;
        private TextBox txtVmax;
        private TextBox txtPochylenie;
        private ComboBox cmbPostoj;
        private ComboBox cmbKod;
        private Button btnDodajPunkt;

        private TextBox txtOgrLinia;
        private TextBox txtOgrOdKm;
        private TextBox txtOgrDoKm;
        private TextBox txtOgrVmax;
        private TextBox txtOgrAktualneV;
        private Button btnDodajOgr;

        private DataGridView dgvTrasa;
        private Button btnPrzesunGora;
        private Button btnPrzesunDol;
        private Button btnUsunWiersz;
        private Button btnTrasaPowrot;
        private Button btnWczytajTxt;
        private Button btnEksportujTxt;
        private Button btnWyczysc;

        private class WierszTrasy
        {
            public string Linia { get; set; }
            public string Punkt { get; set; }
            public string Km { get; set; }
            public string Vmax { get; set; }
            public string Pochylenie { get; set; }
            public string Postoj { get; set; }
            public string Kod { get; set; }
        }

        [DllImport("user32.dll")]
        private static extern int SendMessage(IntPtr hWnd, int Msg, int wParam, int lParam);
        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        public Form1()
        {
            InitializeComponent();
            ZbudujInterfejs();
            DodajPrzykladowyStart();
        }

        private void ZbudujInterfejs()
        {
            Font duzaCzcionka = new Font("Segoe UI", 13.5f);
            Font duzaCzcionkaPogrubiona = new Font("Segoe UI", 13.5f, FontStyle.Bold);
            Color szaryWin2000 = Color.FromArgb(212, 208, 200);

            this.Text = "Generator Tras dla Programu OTSKPZ (.txt)";
            this.FormBorderStyle = FormBorderStyle.None;
            this.MaximizedBounds = Screen.FromHandle(this.Handle).WorkingArea;
            this.WindowState = FormWindowState.Maximized;
            this.MinimumSize = new Size(1280, 650);
            this.BackColor = szaryWin2000;
            this.Padding = new Padding(3);
            this.Font = duzaCzcionka;
            try { this.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            this.Paint += (s, e) => ControlPaint.DrawBorder3D(e.Graphics, this.ClientRectangle, Border3DStyle.Raised);

            Panel pnlTytulWin2000 = new Panel
            {
                Dock = DockStyle.Top,
                Height = 36,
                Padding = new Padding(4, 3, 4, 3)
            };
            pnlTytulWin2000.Paint += (s, e) =>
            {
                if (pnlTytulWin2000.Width <= 0 || pnlTytulWin2000.Height <= 0) return;
                using (LinearGradientBrush pedzel = new LinearGradientBrush(
                    pnlTytulWin2000.ClientRectangle,
                    Color.FromArgb(10, 36, 106),
                    Color.FromArgb(166, 202, 240),
                    LinearGradientMode.Horizontal))
                {
                    e.Graphics.FillRectangle(pedzel, pnlTytulWin2000.ClientRectangle);
                }

                int przesuniecieTekstu = 10;
                if (this.Icon != null)
                {
                    e.Graphics.DrawIcon(this.Icon, new Rectangle(8, 6, 24, 24));
                    przesuniecieTekstu = 38;
                }

                TextRenderer.DrawText(
                    e.Graphics,
                    this.Text,
                    new Font("Segoe UI", 12.5f, FontStyle.Bold),
                    new Rectangle(przesuniecieTekstu, 0, pnlTytulWin2000.Width - 160, pnlTytulWin2000.Height),
                    Color.White,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter
                );
            };

            pnlTytulWin2000.MouseDown += (s, e) =>
            {
                if (e.Button == MouseButtons.Left)
                {
                    if (e.Clicks == 2)
                    {
                        this.MaximizedBounds = Screen.FromHandle(this.Handle).WorkingArea;
                        this.WindowState = (this.WindowState == FormWindowState.Maximized) ? FormWindowState.Normal : FormWindowState.Maximized;
                    }
                    else
                    {
                        ReleaseCapture();
                        SendMessage(this.Handle, 0xA1, 0x2, 0);
                    }
                }
            };

            Button btnZamknij = UtworzPrzyciskOknaWin2000("✕", szaryWin2000);
            btnZamknij.Click += (s, e) => this.Close();

            Button btnMaksymalizuj = UtworzPrzyciskOknaWin2000("❐", szaryWin2000);
            btnMaksymalizuj.Click += (s, e) =>
            {
                this.MaximizedBounds = Screen.FromHandle(this.Handle).WorkingArea;
                this.WindowState = (this.WindowState == FormWindowState.Maximized) ? FormWindowState.Normal : FormWindowState.Maximized;
            };

            Button btnMinimalizuj = UtworzPrzyciskOknaWin2000("—", szaryWin2000);
            btnMinimalizuj.Click += (s, e) => this.WindowState = FormWindowState.Minimized;

            Panel pnlOdstepPrzyciskow = new Panel { Dock = DockStyle.Right, Width = 4, BackColor = Color.Transparent };

            pnlTytulWin2000.Controls.Add(btnMinimalizuj);
            pnlTytulWin2000.Controls.Add(btnMaksymalizuj);
            pnlTytulWin2000.Controls.Add(pnlOdstepPrzyciskow);
            pnlTytulWin2000.Controls.Add(btnZamknij);

            Panel pnlGoraRj = new Panel
            {
                Dock = DockStyle.Top,
                Height = 52,
                BackColor = szaryWin2000,
                Padding = new Padding(10, 6, 10, 6)
            };

            Label lblRj = new Label
            {
                Text = "Wpisz rozkład jazdy [xxxx/xxxx]:",
                Location = new Point(15, 11),
                AutoSize = true,
                Font = duzaCzcionkaPogrubiona,
                ForeColor = Color.FromArgb(10, 36, 106)
            };

            txtRozkladJazdy = new TextBox
            {
                Location = new Point(345, 8),
                Width = 190,
                Font = duzaCzcionkaPogrubiona
            };

            Label lblRjInfo = new Label
            {
                Location = new Point(550, 13),
                AutoSize = true,
                Font = new Font("Segoe UI", 11.5f, FontStyle.Italic),
                ForeColor = Color.FromArgb(35, 35, 35)
            };

            pnlGoraRj.Controls.AddRange(new Control[] { lblRj, txtRozkladJazdy, lblRjInfo });

            GroupBox grpPunkt = new GroupBox
            {
                Text = "1. Dodaj punkt eksploatacyjny (stację, przystanek, zmianę linii)",
                Dock = DockStyle.Top,
                Height = 122,
                Font = duzaCzcionkaPogrubiona,
                BackColor = szaryWin2000,
                Padding = new Padding(10)
            };

            Label lblLinia = new Label { Text = "Nr linii:", Location = new Point(15, 34), AutoSize = true, Font = duzaCzcionka };
            txtNrLinii = new TextBox { Location = new Point(15, 64), Width = 80, Text = "201", Font = duzaCzcionka };

            Label lblNazwa = new Label { Text = "Nazwa punktu:", Location = new Point(105, 34), AutoSize = true, Font = duzaCzcionka };
            txtPunkt = new TextBox { Location = new Point(105, 64), Width = 290, Font = duzaCzcionka };

            Label lblKm = new Label { Text = "Km osi:", Location = new Point(405, 34), AutoSize = true, Font = duzaCzcionka };
            txtKm = new TextBox { Location = new Point(405, 64), Width = 175, Font = duzaCzcionka };

            Label lblV = new Label { Text = "V drog. [km/h]:", Location = new Point(590, 34), AutoSize = true, Font = duzaCzcionka };
            txtVmax = new TextBox { Location = new Point(590, 64), Width = 140, Text = "80", Font = duzaCzcionka };

            Label lblPoch = new Label { Text = "Pochylenie [‰]:", Location = new Point(740, 34), AutoSize = true, Font = duzaCzcionka };
            txtPochylenie = new TextBox { Location = new Point(740, 64), Width = 140, Font = duzaCzcionka };

            Label lblPostoj = new Label { Text = "Postój:", Location = new Point(890, 34), AutoSize = true, Font = duzaCzcionka };
            cmbPostoj = new ComboBox { Location = new Point(890, 64), Width = 90, DropDownStyle = ComboBoxStyle.DropDownList, Font = duzaCzcionka };
            cmbPostoj.Items.AddRange(new string[] { "NIE", "TAK" });
            cmbPostoj.SelectedIndex = 0;

            Label lblKod = new Label { Text = "Kod specjalny:", Location = new Point(990, 34), AutoSize = true, Font = duzaCzcionka };
            cmbKod = new ComboBox { Location = new Point(990, 64), Width = 265, DropDownStyle = ComboBoxStyle.DropDownList, Font = duzaCzcionka };
            cmbKod.Items.AddRange(new string[] { "BRAK", "PRZ_CZOLO", "TKM", "ZMIANA_LINII/TORU", "ZMIANA_LINII/TORU_UKRYJ", "TKM_ZMIANA_LINII/TORU", "OGR" });

            cmbKod.SelectedIndex = 0;

            btnDodajPunkt = new Button
            {
                Text = "+ Dodaj punkt",
                Location = new Point(1268, 60),
                Size = new Size(205, 40),
                BackColor = Color.FromArgb(0, 120, 215),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = duzaCzcionkaPogrubiona,
                Cursor = Cursors.Hand
            };
            btnDodajPunkt.Click += BtnDodajPunkt_Click;
            grpPunkt.Controls.AddRange(new Control[] {
lblLinia, txtNrLinii, lblNazwa, txtPunkt, lblKm, txtKm, lblV, txtVmax,
lblPoch, txtPochylenie, lblPostoj, cmbPostoj, lblKod, cmbKod, btnDodajPunkt
});
            GroupBox grpOgr = new GroupBox
            {
                Text = "2. Wpisz ograniczenie prędkości",
                Dock = DockStyle.Top,
                Height = 115,
                Font = duzaCzcionkaPogrubiona,
                BackColor = szaryWin2000
            };
            Label lblOgrLinia = new Label { Text = "Nr linii:", Location = new Point(15, 32), AutoSize = true, Font = duzaCzcionka };
            txtOgrLinia = new TextBox { Location = new Point(15, 62), Width = 80, Text = "201", Font = duzaCzcionka };
            Label lblOgrOd = new Label { Text = "od km:", Location = new Point(110, 32), AutoSize = true, Font = duzaCzcionka };
            txtOgrOdKm = new TextBox { Location = new Point(110, 62), Width = 185, Font = duzaCzcionka };
            Label lblOgrDo = new Label { Text = "do km:", Location = new Point(310, 32), AutoSize = true, Font = duzaCzcionka };
            txtOgrDoKm = new TextBox { Location = new Point(310, 62), Width = 185, Font = duzaCzcionka };
            Label lblOgrAktV = new Label { Text = "V przed ogr. [km/h]:", Location = new Point(510, 32), AutoSize = true, Font = duzaCzcionka };
            txtOgrAktualneV = new TextBox { Location = new Point(510, 62), Width = 195, Text = "80", Font = duzaCzcionka };
            Label lblOgrV = new Label { Text = "V ograniczenia [km/h]:", Location = new Point(720, 32), AutoSize = true, Font = duzaCzcionka };
            txtOgrVmax = new TextBox { Location = new Point(720, 62), Width = 235, Text = "60", Font = duzaCzcionka };
            btnDodajOgr = new Button
            {
                Text = "+ Wstaw ograniczenie (OGR)",
                Location = new Point(975, 58),
                Size = new Size(320, 40),
                BackColor = Color.FromArgb(220, 110, 20),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = duzaCzcionkaPogrubiona,
                Cursor = Cursors.Hand
            };
            btnDodajOgr.Click += BtnDodajOgr_Click;
            grpOgr.Controls.AddRange(new Control[] {
lblOgrLinia, txtOgrLinia, lblOgrOd, txtOgrOdKm, lblOgrDo, txtOgrDoKm,
lblOgrAktV, txtOgrAktualneV, lblOgrV, txtOgrVmax, btnDodajOgr
});
            Panel pnlDol = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 62,
                Padding = new Padding(8),
                BackColor = szaryWin2000
            };
            btnPrzesunGora = new Button { Text = "▲ Góra", Location = new Point(10, 10), Size = new Size(105, 42), Font = duzaCzcionka, Cursor = Cursors.Hand };
            btnPrzesunGora.Click += (s, e) => PrzesunWiersz(-1);
            btnPrzesunDol = new Button { Text = "▼ Dół", Location = new Point(121, 10), Size = new Size(105, 42), Font = duzaCzcionka, Cursor = Cursors.Hand };
            btnPrzesunDol.Click += (s, e) => PrzesunWiersz(1);
            btnUsunWiersz = new Button { Text = "Usuń wiersz", Location = new Point(234, 10), Size = new Size(135, 42), Font = duzaCzcionka, Cursor = Cursors.Hand };
            btnUsunWiersz.Click += BtnUsunWiersz_Click;
            btnWyczysc = new Button { Text = "Wyczyść wszystko", Location = new Point(377, 10), Size = new Size(180, 42), Font = duzaCzcionka, Cursor = Cursors.Hand };
            btnWyczysc.Click += (s, e) => dgvTrasa.Rows.Clear();
            btnTrasaPowrot = new Button
            {
                Text = "⇄ Trasa powrót",
                Location = new Point(567, 10),
                Size = new Size(185, 42),
                BackColor = Color.FromArgb(110, 60, 170),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = duzaCzcionkaPogrubiona,
                Cursor = Cursors.Hand
            };
            btnTrasaPowrot.Click += BtnTrasaPowrot_Click;
            btnEksportujTxt = new Button
            {
                Text = "Eksportuj trasę (.txt)",
                Dock = DockStyle.Right,
                Width = 245,
                BackColor = Color.FromArgb(30, 140, 60),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = duzaCzcionkaPogrubiona,
                Cursor = Cursors.Hand
            };
            btnEksportujTxt.Click += BtnEksportujTxt_Click;
            Panel pnlOdstepDol = new Panel { Dock = DockStyle.Right, Width = 10 };
            btnWczytajTxt = new Button
            {
                Text = "Importuj trasę (.txt)",
                Dock = DockStyle.Right,
                Width = 215,
                Font = duzaCzcionka,
                Cursor = Cursors.Hand
            };
            btnWczytajTxt.Click += BtnWczytajTxt_Click;
            pnlDol.Controls.Add(btnPrzesunGora);
            pnlDol.Controls.Add(btnPrzesunDol);
            pnlDol.Controls.Add(btnUsunWiersz);
            pnlDol.Controls.Add(btnWyczysc);
            pnlDol.Controls.Add(btnTrasaPowrot);
            pnlDol.Controls.Add(btnWczytajTxt);
            pnlDol.Controls.Add(pnlOdstepDol);
            pnlDol.Controls.Add(btnEksportujTxt);
            dgvTrasa = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersWidth = 38,
                ColumnHeadersHeight = 40
            };
            dgvTrasa.RowTemplate.Height = 34;
            dgvTrasa.DefaultCellStyle.Font = duzaCzcionka;
            dgvTrasa.ColumnHeadersDefaultCellStyle.Font = duzaCzcionkaPogrubiona;
            DataGridViewTextBoxColumn colLinia = new DataGridViewTextBoxColumn
            {
                Name = "Linia",
                HeaderText = "Nr linii",
                FillWeight = 45
            };
            dgvTrasa.Columns.Add(colLinia);
            DataGridViewTextBoxColumn colPunkt = new DataGridViewTextBoxColumn
            {
                Name = "Punkt",
                HeaderText = "Punkt eksploatacyjny",
                FillWeight = 155
            };
            dgvTrasa.Columns.Add(colPunkt);
            dgvTrasa.Columns.Add("Km", "Kilometraż [km]");
            dgvTrasa.Columns.Add("Vmax", "V drog. [km/h]");
            dgvTrasa.Columns.Add("Pochylenie", "Pochylenie [‰]");
            DataGridViewComboBoxColumn colPostoj = new DataGridViewComboBoxColumn
            {
                Name = "Postoj",
                HeaderText = "Postój",
                DataSource = new string[] { "TAK", "NIE" },
                FillWeight = 65
            };
            dgvTrasa.Columns.Add(colPostoj);
            DataGridViewComboBoxColumn colKod = new DataGridViewComboBoxColumn
            {
                Name = "Kod",
                HeaderText = "KOD",
                DataSource = new string[] { "BRAK", "PRZ_CZOLO", "TKM", "ZMIANA_LINII/TORU", "ZMIANA_LINII/TORU_UKRYJ", "TKM_ZMIANA_LINII/TORU", "OGR" },
                FillWeight = 125
            };
            dgvTrasa.Columns.Add(colKod);
            this.Controls.Add(dgvTrasa);
            this.Controls.Add(grpOgr);
            this.Controls.Add(grpPunkt);
            this.Controls.Add(pnlGoraRj);
            this.Controls.Add(pnlTytulWin2000);
            this.Controls.Add(pnlDol);
        }
        private Button UtworzPrzyciskOknaWin2000(string znak, Color kolorTla)
        {
            Button btn = new Button
            {
                Text = znak,
                Dock = DockStyle.Right,
                Width = 34,
                BackColor = kolorTla,
                ForeColor = Color.Black,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleCenter,
                Cursor = Cursors.Hand,
                TabStop = false
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.Paint += (s, e) => ControlPaint.DrawBorder3D(e.Graphics, btn.ClientRectangle, Border3DStyle.Raised);
            return btn;
        }
        private void BtnTrasaPowrot_Click(object sender, EventArgs e)
        {
            int ileWierszy = 0;
            foreach (DataGridViewRow r in dgvTrasa.Rows)
            {
                if (!r.IsNewRow) ileWierszy++;
            }
            if (ileWierszy < 2)
            {
                PokazDuzyKomunikat("Wczytaj lub dodaj najpierw trasę (minimum 2 punkty), aby wygenerować trasę powrotną.", "Brak trasy", true);
                return;
            }
            WierszTrasy[] wiersze = new WierszTrasy[ileWierszy];
            int idx = 0;
            foreach (DataGridViewRow r in dgvTrasa.Rows)
            {
                if (r.IsNewRow) continue;
                WierszTrasy wt = new WierszTrasy
                {
                    Linia = Komorka(r, 0),
                    Punkt = Komorka(r, 1),
                    Km = Komorka(r, 2),
                    Vmax = Komorka(r, 3),
                    Pochylenie = "",
                    Postoj = Komorka(r, 5),
                    Kod = Komorka(r, 6)
                };
                wiersze.SetValue(wt, idx);
                idx++;
            }
            int n = wiersze.Length;
            string[] vOdcinkow = new string[n];
            WierszTrasy ostatni = (WierszTrasy)wiersze.GetValue(n - 1);
            vOdcinkow.SetValue(ostatni.Vmax, n - 1);
            for (int i = 0; i < n - 1; i++)
            {
                WierszTrasy nastepny = (WierszTrasy)wiersze.GetValue(i + 1);
                vOdcinkow.SetValue(nastepny.Vmax, i);
            }
            for (int i = 0; i < n; i++)
            {
                WierszTrasy akt = (WierszTrasy)wiersze.GetValue(i);
                akt.Vmax = PobierzTekst(vOdcinkow, i);
            }
            Array.Reverse(wiersze);
            for (int i = 0; i < n; i++)
            {
                WierszTrasy w = (WierszTrasy)wiersze.GetValue(i);
                if (w.Km.Contains("/"))
                {
                    string[] czKm = w.Km.Split('/');
                    if (czKm.Length == 2)
                    {
                        w.Km = PobierzTekst(czKm, 1) + "/" + PobierzTekst(czKm, 0);
                    }
                }
                if (w.Linia.Contains("/"))
                {
                    string[] czLinia = w.Linia.Split('/');
                    if (czLinia.Length == 2)
                    {
                        w.Linia = PobierzTekst(czLinia, 1) + "/" + PobierzTekst(czLinia, 0);
                    }
                }
                else if (w.Kod.Contains("ZMIANA_LINII") && i + 1 < n)
                {
                    WierszTrasy nastW = (WierszTrasy)wiersze.GetValue(i + 1);
                    string[] czNast = nastW.Linia.Split('/');
                    string liniaNastepna = PobierzTekst(czNast, 0);
                    if (!string.IsNullOrEmpty(liniaNastepna) && !string.Equals(w.Linia, liniaNastepna, StringComparison.OrdinalIgnoreCase))
                    {
                        w.Linia = liniaNastepna;
                    }
                }
                if (w.Kod == "OGR")
                {
                    if (w.Punkt.StartsWith("Początek ograniczenia", StringComparison.OrdinalIgnoreCase))
                    {
                        w.Punkt = "Koniec ograniczenia" + w.Punkt.Substring("Początek ograniczenia".Length);
                    }
                    else if (w.Punkt.StartsWith("Koniec ograniczenia", StringComparison.OrdinalIgnoreCase))
                    {
                        w.Punkt = "Początek ograniczenia" + w.Punkt.Substring("Koniec ograniczenia".Length);
                    }
                }
            }
            WierszTrasy pierwszy = (WierszTrasy)wiersze.GetValue(0);
            WierszTrasy koncowy = (WierszTrasy)wiersze.GetValue(n - 1);
            string postojStart = pierwszy.Postoj;
            pierwszy.Postoj = koncowy.Postoj;
            koncowy.Postoj = postojStart;
            dgvTrasa.Rows.Clear();
            for (int i = 0; i < n; i++)
            {
                WierszTrasy w = (WierszTrasy)wiersze.GetValue(i);
                dgvTrasa.Rows.Add(w.Linia, w.Punkt, w.Km, w.Vmax, "", w.Postoj, w.Kod);
            }
            string[] czPierwszejLinii = pierwszy.Linia.Split('/');
            string pierwszaLinia = PobierzTekst(czPierwszejLinii, 0);
            if (!string.IsNullOrEmpty(pierwszaLinia))
            {
                txtNrLinii.Text = pierwszaLinia;
                txtOgrLinia.Text = pierwszaLinia;
            }
            if (!string.IsNullOrWhiteSpace(txtRozkladJazdy.Text) && txtRozkladJazdy.Text.Contains("/"))
            {
                string[] rj = txtRozkladJazdy.Text.Split('/');
                if (rj.Length == 2)
                {
                    txtRozkladJazdy.Text = PobierzTekst(rj, 1) + "/" + PobierzTekst(rj, 0);
                }
            }
            PokazDuzyKomunikat("Wpisz pochylenie na szlakach", "Trasa powrotna", false);
        }
        private void PokazDuzyKomunikat(string tresc, string tytul, bool czyOstrzezenie = false)
        {
            using (Form okno = new Form())
            {
                okno.Text = tytul;
                okno.StartPosition = FormStartPosition.CenterParent;
                okno.FormBorderStyle = FormBorderStyle.FixedDialog;
                okno.MaximizeBox = false;
                okno.MinimizeBox = false;
                okno.BackColor = Color.FromArgb(212, 208, 200);
                okno.ClientSize = new Size(760, 260);
                Label lblTekst = new Label
                {
                    Text = tresc,
                    Font = new Font("Segoe UI", 20f, FontStyle.Bold),
                    ForeColor = czyOstrzezenie ? Color.FromArgb(160, 20, 20) : Color.FromArgb(10, 36, 106),
                    TextAlign = ContentAlignment.MiddleCenter,
                    Location = new Point(25, 20),
                    Size = new Size(710, 145)
                };
                Button btnOk = new Button
                {
                    Text = "OK",
                    DialogResult = DialogResult.OK,
                    Font = new Font("Segoe UI", 18f, FontStyle.Bold),
                    BackColor = Color.FromArgb(0, 102, 204),
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Size = new Size(190, 56),
                    Location = new Point(285, 180),
                    Cursor = Cursors.Hand
                };
                okno.Controls.Add(lblTekst);
                okno.Controls.Add(btnOk);
                okno.AcceptButton = btnOk;
                okno.ShowDialog(this);
            }
        }
        private void DodajPrzykladowyStart()
        {
            dgvTrasa.Rows.Add("201", "Bydgoszcz Wschód Tow.", "21.250", "80", "", "TAK", "BRAK");
        }
        private string PobierzTekst(string[] tab, int indeks)
        {
            if (tab == null || indeks < 0 || indeks >= tab.Length) return "";
            object v = tab.GetValue(indeks);
            return v != null ? v.ToString().Trim() : "";
        }
        private string Komorka(DataGridViewRow row, int indeks)
        {
            if (row == null || indeks < 0 || indeks >= row.Cells.Count) return "";
            int licznik = 0;
            foreach (DataGridViewCell cell in row.Cells)
            {
                if (licznik == indeks)
                {
                    return cell.Value != null ? cell.Value.ToString().Trim() : "";
                }
                licznik++;
            }
            return "";
        }
        private double ParsujKm(string kmTekst, bool czyDrugi)
        {
            if (string.IsNullOrWhiteSpace(kmTekst)) return 0.0;
            string[] czesci = kmTekst.Split('/');
            string wycinek = (czyDrugi && czesci.Length > 1) ? PobierzTekst(czesci, 1) : PobierzTekst(czesci, 0);
            double.TryParse(wycinek.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, out double wynik);
            return wynik;
        }
        private string NormalizujKodTrasy(string surowyKod)
        {
            string kod = surowyKod.ToUpper();
            if (kod == "ZMIANA_LINII") kod = "ZMIANA_LINII/TORU";
            if (kod == "TKM_ZMIANA") kod = "TKM_ZMIANA_LINII/TORU";
            if (kod != "PRZ_CZOLO" && kod != "TKM" && kod != "ZMIANA_LINII/TORU" && kod != "ZMIANA_LINII/TORU_UKRYJ" && kod != "TKM_ZMIANA_LINII/TORU" && kod != "OGR")
                kod = "BRAK";
            return kod;
        }
        private void BtnDodajPunkt_Click(object sender, EventArgs e)
        {
            string linia = txtNrLinii.Text.Trim();
            string nazwa = txtPunkt.Text.Trim();
            string kmTekst = txtKm.Text.Trim().Replace(",", ".");
            string vmaxTekst = txtVmax.Text.Trim().Replace(",", ".");
            string pochTekst = txtPochylenie.Text.Trim().Replace(",", ".");
            if (string.IsNullOrEmpty(nazwa) || string.IsNullOrEmpty(kmTekst))
            {
                PokazDuzyKomunikat("Podaj przynajmniej nazwę punktu oraz kilometraż!", "Brak danych", true);
                return;
            }
            if (string.IsNullOrEmpty(linia)) linia = "1";
            WstawPunktInteligentnie(linia, nazwa, kmTekst, vmaxTekst, pochTekst, cmbPostoj.SelectedItem.ToString(), cmbKod.SelectedItem.ToString());
            txtOgrLinia.Text = linia;
            txtPunkt.Clear();
            txtKm.Clear();
            cmbPostoj.SelectedIndex = 0;
            cmbKod.SelectedIndex = 0;
            txtPunkt.Focus();
        }
        private void BtnDodajOgr_Click(object sender, EventArgs e)
        {
            string linia = txtOgrLinia.Text.Trim();
            string kmOdStr = txtOgrOdKm.Text.Trim().Replace(",", ".");
            string kmDoStr = txtOgrDoKm.Text.Trim().Replace(",", ".");
            string vAktStr = txtOgrAktualneV.Text.Trim().Replace(",", ".");
            string vOgrStr = txtOgrVmax.Text.Trim().Replace(",", ".");
            if (string.IsNullOrEmpty(linia)) linia = txtNrLinii.Text.Trim();
            if (!double.TryParse(kmOdStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double kmOd) ||
            !double.TryParse(kmDoStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double kmDo))
            {
                PokazDuzyKomunikat("Wpisz poprawne wartości liczbowe dla kilometra początku i końca ograniczenia.", "Błąd kilometrażu", true);
                return;
            }
            string nazwaPoczatek = $"Początek ograniczenia {vOgrStr} km/h";
            string nazwaKoniec = $"Koniec ograniczenia {vOgrStr} km/h";
            WstawPunktInteligentnie(linia, nazwaPoczatek, kmOd.ToString("0.000", CultureInfo.InvariantCulture), vAktStr, "", "NIE", "OGR");
            WstawPunktInteligentnie(linia, nazwaKoniec, kmDo.ToString("0.000", CultureInfo.InvariantCulture), vOgrStr, "", "NIE", "OGR");
            txtOgrOdKm.Clear();
            txtOgrDoKm.Clear();
        }
        private void WstawPunktInteligentnie(string nrLinii, string nazwa, string kmTekst, string vmax, string poch, string postoj, string kod)
        {
            double nowyKm = ParsujKm(kmTekst, false);
            int pierwszyIdxLinii = -1;
            int ostatniIdxLinii = -1;
            for (int i = 0; i < dgvTrasa.Rows.Count; i++)
            {
                if (string.Equals(Komorka(dgvTrasa.Rows[i], 0), nrLinii, StringComparison.OrdinalIgnoreCase))
                {
                    if (pierwszyIdxLinii == -1) pierwszyIdxLinii = i;
                    ostatniIdxLinii = i;
                }
            }
            if (pierwszyIdxLinii == -1)
            {
                dgvTrasa.Rows.Add(nrLinii, nazwa, kmTekst, vmax, poch, postoj, kod);
                return;
            }
            bool czyMalejacy = false;
            if (pierwszyIdxLinii < ostatniIdxLinii)
            {
                double kmStart = ParsujKm(Komorka(dgvTrasa.Rows[pierwszyIdxLinii], 2), false);
                double kmKoniec = ParsujKm(Komorka(dgvTrasa.Rows[ostatniIdxLinii], 2), false);
                if (kmKoniec < kmStart) czyMalejacy = true;
            }
            else if (pierwszyIdxLinii > 0)
            {
                string poprzedniKmStr = Komorka(dgvTrasa.Rows[pierwszyIdxLinii - 1], 2);
                if (poprzedniKmStr.Contains("/"))
                {
                    double kmWyjazdPoprz = ParsujKm(poprzedniKmStr, true);
                    double kmJedyny = ParsujKm(Komorka(dgvTrasa.Rows[pierwszyIdxLinii], 2), false);
                    if (kmJedyny < kmWyjazdPoprz) czyMalejacy = true;
                }
            }
            int docelowyIndeks = ostatniIdxLinii + 1;
            for (int i = pierwszyIdxLinii; i <= ostatniIdxLinii; i++)
            {
                double kmWiersza = ParsujKm(Komorka(dgvTrasa.Rows[i], 2), false);
                if (!czyMalejacy && nowyKm < kmWiersza)
                {
                    docelowyIndeks = i;
                    break;
                }
                if (czyMalejacy && nowyKm > kmWiersza)
                {
                    docelowyIndeks = i;
                    break;
                }
            }
            dgvTrasa.Rows.Insert(docelowyIndeks, nrLinii, nazwa, kmTekst, vmax, poch, postoj, kod);
        }
        private void PrzesunWiersz(int kierunek)
        {
            if (dgvTrasa.CurrentRow == null) return;
            int idx = dgvTrasa.CurrentRow.Index;
            int nowyIdx = idx + kierunek;
            if (nowyIdx < 0 || nowyIdx >= dgvTrasa.Rows.Count) return;
            DataGridViewRow wiersz = dgvTrasa.Rows[idx];
            string c0 = Komorka(wiersz, 0);
            string c1 = Komorka(wiersz, 1);
            string c2 = Komorka(wiersz, 2);
            string c3 = Komorka(wiersz, 3);
            string c4 = Komorka(wiersz, 4);
            string c5 = Komorka(wiersz, 5);
            string c6 = Komorka(wiersz, 6);
            dgvTrasa.Rows.RemoveAt(idx);
            dgvTrasa.Rows.Insert(nowyIdx, c0, c1, c2, c3, c4, c5, c6);
            dgvTrasa.ClearSelection();
            dgvTrasa.Rows[nowyIdx].Selected = true;
            foreach (DataGridViewCell cell in dgvTrasa.Rows[nowyIdx].Cells)
            {
                dgvTrasa.CurrentCell = cell;
                break;
            }
        }
        private void BtnUsunWiersz_Click(object sender, EventArgs e)
        {
            if (dgvTrasa.SelectedRows.Count > 0)
            {
                foreach (DataGridViewRow r in dgvTrasa.SelectedRows)
                {
                    if (!r.IsNewRow) dgvTrasa.Rows.Remove(r);
                }
            }
            else if (dgvTrasa.CurrentRow != null && !dgvTrasa.CurrentRow.IsNewRow)
            {
                dgvTrasa.Rows.Remove(dgvTrasa.CurrentRow);
            }
        }
        private void BtnWczytajTxt_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog
            {
                Filter = "Pliki tekstowe (*.txt)|*.txt",
                InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
            })
            {
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    string nazwaPlikuBezRoz = Path.GetFileNameWithoutExtension(ofd.FileName);
                    Match dopasowanieRj = Regex.Match(nazwaPlikuBezRoz, @"\s+(\d{2,4}-\d{2,4})$");
                    if (dopasowanieRj.Success)
                    {
                        txtRozkladJazdy.Text = dopasowanieRj.Value.Trim().Replace("-", "/");
                    }
                    dgvTrasa.Rows.Clear();
                    string[] linie = File.ReadAllLines(ofd.FileName, Encoding.UTF8);
                    int nrOdcinkaLinii = 1;
                    for (int i = 0; i < linie.Length; i++)
                    {
                        string t = PobierzTekst(linie, i);
                        if (string.IsNullOrEmpty(t) || t.StartsWith("#")) continue;
                        string[] cz = t.Split(';');
                        if (cz.Length >= 7)
                        {
                            string nrLinii = PobierzTekst(cz, 0);
                            string postoj = PobierzTekst(cz, 5).ToUpper() == "TAK" ? "TAK" : "NIE";
                            string kod = NormalizujKodTrasy(PobierzTekst(cz, 6));
                            dgvTrasa.Rows.Add(
                            nrLinii,
                            PobierzTekst(cz, 1),
                            PobierzTekst(cz, 2),
                            PobierzTekst(cz, 3),
                            PobierzTekst(cz, 4),
                            postoj,
                            kod
                            );
                        }
                        else if (cz.Length >= 6)
                        {
                            string postoj = PobierzTekst(cz, 4).ToUpper() == "TAK" ? "TAK" : "NIE";
                            string kod = NormalizujKodTrasy(PobierzTekst(cz, 5));
                            dgvTrasa.Rows.Add(
                            "L" + nrOdcinkaLinii.ToString(),
                            PobierzTekst(cz, 0),
                            PobierzTekst(cz, 1),
                            PobierzTekst(cz, 2),
                            PobierzTekst(cz, 3),
                            postoj,
                            kod
                            );
                            if (kod == "ZMIANA_LINII/TORU" || kod == "TKM_ZMIANA_LINII/TORU")
                            {
                                nrOdcinkaLinii++;
                            }
                        }
                    }
                }
            }
        }
        private string OczyscNazwePliku(string tekst)
        {
            if (string.IsNullOrWhiteSpace(tekst)) return "";
            string wynik = tekst.Replace("\r", " ").Replace("\n", " ").Replace("\t", " ");
            char[] zakazane = Path.GetInvalidFileNameChars();
            foreach (char z in zakazane)
            {
                wynik = wynik.Replace(z, '-');
            }
            while (wynik.Contains("  "))
            {
                wynik = wynik.Replace("  ", " ");
            }
            return wynik.Trim();
        }
        private void BtnEksportujTxt_Click(object sender, EventArgs e)
        {
            if (dgvTrasa.Rows.Count < 2)
            {
                PokazDuzyKomunikat("Trasa musi zawierać co najmniej 2 punkty przed eksportem!", "Za mało punktów", true);
                return;
            }
            string pierwszyPunkt = "";
            string ostatniPunkt = "";
            foreach (DataGridViewRow row in dgvTrasa.Rows)
            {
                if (row.IsNewRow) continue;
                string nazwa = Komorka(row, 1);
                if (string.IsNullOrEmpty(pierwszyPunkt)) pierwszyPunkt = nazwa;
                ostatniPunkt = nazwa;
            }
            string czystaPocz = OczyscNazwePliku(pierwszyPunkt);
            if (string.IsNullOrEmpty(czystaPocz)) czystaPocz = "Punkt";
            string czystaKon = OczyscNazwePliku(ostatniPunkt);
            if (string.IsNullOrEmpty(czystaKon)) czystaKon = "Punkt";
            string czystyRj = OczyscNazwePliku(txtRozkladJazdy.Text);
            string czescRj = string.IsNullOrEmpty(czystyRj) ? "" : $" {czystyRj}";
            string domyslnaNazwaPliku = $"trasa {czystaPocz} - {czystaKon}{czescRj}.txt";
            string sciezkaPulpit = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            using (SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Pliki tekstowe (*.txt)|*.txt",
                DefaultExt = "txt",
                AddExtension = true,
                InitialDirectory = sciezkaPulpit,
                FileName = domyslnaNazwaPliku
            })
            {
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    string[] linie = new string[dgvTrasa.Rows.Count + 1];
                    linie.SetValue("# Nr_Linii;Punkt;Km;Vmax_kmh;Pochylenie_promile;Postoj;Kod", 0);
                    int idx = 1;
                    foreach (DataGridViewRow row in dgvTrasa.Rows)
                    {
                        if (row.IsNewRow) continue;
                        string cLinia = Komorka(row, 0).Replace("\r", "").Replace("\n", "");
                        string c0 = Komorka(row, 1).Replace("\r", "").Replace("\n", "");
                        string c1 = Komorka(row, 2).Replace(",", ".");
                        string c2 = Komorka(row, 3).Replace(",", ".");
                        string c3 = Komorka(row, 4).Replace(",", ".");
                        string c4 = string.IsNullOrEmpty(Komorka(row, 5)) ? "NIE" : Komorka(row, 5).ToUpper();
                        string c5 = string.IsNullOrEmpty(Komorka(row, 6)) ? "BRAK" : Komorka(row, 6).ToUpper();
                        linie.SetValue($"{cLinia};{c0};{c1};{c2};{c3};{c4};{c5}", idx);
                        idx++;
                    }
                    File.WriteAllLines(sfd.FileName, linie, Encoding.UTF8);
                    PokazDuzyKomunikat($"Zapisano plik w lokalizacji:\n{sfd.FileName}", "Eksport zakończony", false);
                }
            }
        }
    }
}