using Guna.UI2.WinForms;
using Newtonsoft.Json;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using TuDienAnhViet;

namespace TuDienTiangAnhViet
{
    public partial class Form1 : Form
    {
        Dictionary<string, WordData> dictionary;
        [DllImport("user32.DLL")]
        private static extern void ReleaseCapture();

        [DllImport("user32.DLL")]
        private static extern void SendMessage(
            IntPtr hWnd,
            int wMsg,
            int wParam,
            int lParam);
        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            LoadData();

            flowlayoutmeaning.FlowDirection = FlowDirection.TopDown;
            flowlayoutmeaning.WrapContents = false;
            flowlayoutmeaning.AutoScroll = true;
            flowlayoutmeaning.AutoSize = false;

            flowlayoutmeaning.SizeChanged += (s, ev) =>
            {
                foreach (Control c in flowlayoutmeaning.Controls)
                {
                    c.Width = flowlayoutmeaning.ClientSize.Width - 25;
                }
            };

            // ẩn list gợi ý
            lstsuggest.Visible = false;
            lstsuggest.IntegralHeight = false;
        }
        void LoadData()
        {
            string path = @"dictjson.txt";

            string json = File.ReadAllText(path);

            dictionary = JsonConvert.DeserializeObject<Dictionary<string, WordData>>(json);
            if (dictionary == null)
            {
                MessageBox.Show("Không đọc được file JSON");
                return;
            }
            // gán key JSON vào word
            foreach (var item in dictionary)
            {
                item.Value.word = item.Key;
            }
        }
        void SearchWord()
        {
            string keyword = txtinput.Text.Trim();

            // Không nhập gì
            if (string.IsNullOrWhiteSpace(keyword))
            {
                MessageBox.Show(
                    "Vui lòng nhập từ cần tra!",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                txtinput.Focus();
                return;
            }

            // Không có trong từ điển
            bool found = dictionary.ContainsKey(keyword.ToLower());

            if (!found)
            {
                MessageBox.Show(
                    $"Không tìm thấy từ \"{keyword}\" trong từ điển!",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );

                txtinput.Focus();
                return;
            }

            // Có thì hiển thị
            ShowWord(keyword.ToLower());
        }

        void ShowWord(string keyword)
        {
            if (!dictionary.TryGetValue(keyword.ToLower(), out WordData data))
                return;

            lword.Text = data.word;
            lbphonic.Text = data.phonetic;

            flowlayoutmeaning.Controls.Clear();

            foreach (var entry in data.entries)
            {
                AddEntryUI(entry);
            }

            ShowWordFamily(data.wordFamily);
        }
        FlowLayoutPanel CreateMeaningPanel()
        {
            FlowLayoutPanel panel = new FlowLayoutPanel();

            panel.FlowDirection = FlowDirection.TopDown;
            panel.WrapContents = false;

            panel.AutoSize = false;

            panel.Width = flowlayoutmeaning.ClientSize.Width - 30;

            panel.Height = 200;

            panel.Padding = new Padding(18);
            panel.Margin = new Padding(5, 5, 5, 15);

            panel.BackColor = Color.FromArgb(235, 230, 255);

            return panel;
        }
        void AddEntryUI(Entry entry)
        {
            // ===== LABEL TỪ LOẠI =====
            Label lbType = new Label();
            lbType.Text = entry.type;
            lbType.Font = new Font("Segoe UI", 18, FontStyle.Bold);
            lbType.ForeColor = Color.Navy;
            lbType.AutoSize = true;
            lbType.Margin = new Padding(10, 8, 3, 10);

            flowlayoutmeaning.Controls.Add(lbType);

            int count = 1;

            foreach (var m in entry.meanings)
            {
                FlowLayoutPanel panel = CreateMeaningPanel();

                // ===== NGHĨA =====
                Label lbMeaning = new Label();
                lbMeaning.Text = $"{count}. {m.meaning}";
                lbMeaning.Font = new Font("Segoe UI", 17, FontStyle.Bold);
                lbMeaning.AutoSize = true;
                lbMeaning.MaximumSize = new Size(panel.Width - 40, 0);
                panel.Controls.Add(lbMeaning);

                // ===== COLLOCATION =====
                if (m.collocations != null)
                {
                    foreach (var c in m.collocations)
                    {
                        Label lbCol = new Label();
                        lbCol.Text = c.phrase;
                        lbCol.Font = new Font("Segoe UI", 15, FontStyle.Bold);
                        lbCol.AutoSize = true;
                        lbCol.MaximumSize = new Size(panel.Width - 40, 0);

                        panel.Controls.Add(lbCol);

                        Label lbColMeaning = new Label();
                        lbColMeaning.Text = c.meaning;
                        lbColMeaning.Font = new Font("Segoe UI", 15);
                        lbColMeaning.AutoSize = true;
                        lbColMeaning.MaximumSize = new Size(panel.Width - 40, 0);

                        panel.Controls.Add(lbColMeaning);
                    }
                }

                // ===== EXAMPLE =====
                if (!string.IsNullOrWhiteSpace(m.example))
                {
                    Label lbEx = new Label();
                    lbEx.Text = m.example;
                    lbEx.Font = new Font("Segoe UI", 15, FontStyle.Bold);
                    lbEx.AutoSize = true;
                    lbEx.MaximumSize = new Size(panel.Width - 40, 0);

                    panel.Controls.Add(lbEx);

                    Label lbExMeaning = new Label();
                    lbExMeaning.Text = m.exampleMeaning;
                    lbExMeaning.Font = new Font("Segoe UI", 15);
                    lbExMeaning.AutoSize = true;
                    lbExMeaning.MaximumSize = new Size(panel.Width - 40, 0);

                    panel.Controls.Add(lbExMeaning);
                }
                panel.Height = panel.PreferredSize.Height + 30;
                flowlayoutmeaning.Controls.Add(panel);
                count++;
            }
        }
        void ShowWordFamily(List<WordFamily> list)
        {
            rtbwordfamily.Clear();
            if (list == null || list.Count == 0)
                return;
            foreach (var w in list)
            {
                rtbwordfamily.AppendText(
                    $"{w.word} ({w.type}): {w.meaning}\n"
                );
            }
        }


        private void label1_Click(object sender, EventArgs e)
        {

        }
        private void txtinput_TextChanged(object sender, EventArgs e)
        {
            string keyword = txtinput.Text.Trim();

            bool hasText = !string.IsNullOrWhiteSpace(keyword);

            //Điều khiển 2 icon
            picclear.Visible = hasText;
            guna2CirclePictureBox1.Visible = !hasText; // kính lúp

            if (!hasText)
            {
                lstsuggest.Visible = false;
                return;
            }

            var suggest = dictionary.Keys
                .Where(x => x.StartsWith(keyword, StringComparison.OrdinalIgnoreCase))
                .ToList();

            lstsuggest.BeginUpdate();
            lstsuggest.Items.Clear();

            foreach (var item in suggest)
                lstsuggest.Items.Add(item);

            lstsuggest.EndUpdate();

            lstsuggest.Height = Math.Min(8, suggest.Count) * 24;
            lstsuggest.BringToFront();
            lstsuggest.Visible = suggest.Count > 0;
        }
        private void txtinput_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                SearchWord();
                e.SuppressKeyPress = true;
            }
        }
        private void pictureBox1_Click(object sender, EventArgs e)
        {

        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {

        }

        private void pictureBox3_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel1_Click(object sender, EventArgs e)
        {

        }

        private void guna2CustomGradientPanel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void guna2CustomGradientPanel4_Paint(object sender, PaintEventArgs e)
        {

        }

        private void guna2HtmlLabel1_Click_1(object sender, EventArgs e)
        {

        }

        private void guna2PictureBox2_Click(object sender, EventArgs e)
        {
            if (this.WindowState == FormWindowState.Maximized)
            {
                this.WindowState = FormWindowState.Normal;
            }
            else
            {
                this.WindowState = FormWindowState.Maximized;
            }
        }

        private void guna2PictureBox1_Click(object sender, EventArgs e)
        {
            Close();
        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void guna2CirclePictureBox2_Click(object sender, EventArgs e)
        {

        }

        private void lbphonic_Click(object sender, EventArgs e)
        {

        }

        private void pictureBox3_Click_1(object sender, EventArgs e)
        {
            this.WindowState = FormWindowState.Minimized;
        }
        private void panelsearch_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();

            SendMessage(
                this.Handle,
                0x112,
                0xf012,
                0);
        }

        private void gunabtnsearch_Click(object sender, EventArgs e)
        {
            SearchWord();
        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void gunalbword_Click(object sender, EventArgs e)
        {

        }

        private void lstsuggest_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
        private void lstsuggest_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (lstsuggest.SelectedItem != null)
            {
                txtinput.Text = lstsuggest.SelectedItem.ToString();

                SearchWord();

                lstsuggest.Visible = false;
            }
        }

        private void lstsuggest_DoubleClick(object sender, EventArgs e)
        {
            if (lstsuggest.SelectedItem != null)
            {
                string selectedWord =
                    lstsuggest.SelectedItem.ToString();

                txtinput.Text = selectedWord;

                ShowWord(selectedWord);

                lstsuggest.Visible = false;
            }
        }
        private void txtinput_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void pictureBox1_Click_1(object sender, EventArgs e)
        {
            txtinput.Clear();
            txtinput.Focus();
        }

        private void panel2_Paint(object sender, PaintEventArgs e)
        {

        }
    }
}
