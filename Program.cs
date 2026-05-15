using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Windows.Forms;
using System.Globalization;

namespace GestaoFrangos
{
    public class Produto { 
        public string Nome { get; set; } = ""; 
        public double Preco { get; set; } 
        public double UnidadeMedida { get; set; } 
    }

    public class VendaIndividual {
        public string Data { get; set; } = ""; 
        public string Cliente { get; set; } = "";
        public string DetalhesItens { get; set; } = "";
        public double ValorTotal { get; set; }
        public string FormaPagamento { get; set; } = "";
    }

    public class Config {
        public List<Produto> Produtos { get; set; } = new List<Produto>();
    }

    static class Program {
        [STAThread]
        static void Main() {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new FormPrincipal());
        }
    }

    public class FormPrincipal : Form {
        Config config = new Config();
        List<VendaIndividual> historicoVendas = new List<VendaIndividual>();
        int? indexSendoEditado = null;

        TabControl tabControl = new TabControl { Dock = DockStyle.Fill };
        TabPage tabCaixa = new TabPage("Frente de Caixa");
        TabPage tabRelatorio = new TabPage("Histórico e Relatórios");
        TabPage tabProdutos = new TabPage("Produtos/Temperos");

        // UI Caixa
        TextBox txtCliente = new TextBox();
        DateTimePicker dtpDataVenda = new DateTimePicker { Format = DateTimePickerFormat.Short, Width = 150 };
        FlowLayoutPanel panelItensCaixa = new FlowLayoutPanel { AutoScroll = true, Width = 650, Height = 400, BorderStyle = BorderStyle.FixedSingle };
        ComboBox cbPagamento = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        Label lblTotalVenda = new Label { Text = "TOTAL: R$ 0,00", Font = new Font("Segoe UI", 14, FontStyle.Bold), AutoSize = true, ForeColor = Color.DarkGreen };
        List<(Label lblQtd, Produto dados)> itensCarrinho = new List<(Label, Produto)>();

        // UI Produtos
        TextBox txtPNome = new TextBox(), txtPPreco = new TextBox(), txtPVol = new TextBox();
        Button btnSalvarProduto = new Button();
        FlowLayoutPanel panelListaProdutosCad = new FlowLayoutPanel { AutoScroll = true, Width = 800, Height = 350, BorderStyle = BorderStyle.FixedSingle };

        // UI Relatório
        CheckedListBox checkListMeses = new CheckedListBox { Dock = DockStyle.Left, Width = 150, CheckOnClick = true };
        DataGridView gridVendas = new DataGridView { Dock = DockStyle.Fill, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true, AllowUserToAddRows = false };
        Label lblResumoRel = new Label { Dock = DockStyle.Top, Height = 80, Font = new Font("Segoe UI", 10, FontStyle.Bold), BackColor = Color.WhiteSmoke, Padding = new Padding(10) };

        public FormPrincipal() {
            this.Text = "PDV Assadeira - ADS UNIP";
            this.Size = new Size(1150, 900);
            this.StartPosition = FormStartPosition.CenterScreen;
            CarregarDados();
            ConfigurarGrid();
            SetupInterface();
        }

        private void CarregarDados() {
            if (File.Exists("config_sistema.json")) try { config = JsonSerializer.Deserialize<Config>(File.ReadAllText("config_sistema.json")) ?? new Config(); } catch { }
            if (File.Exists("historico_vendas_indiv.json")) try { historicoVendas = JsonSerializer.Deserialize<List<VendaIndividual>>(File.ReadAllText("historico_vendas_indiv.json")) ?? new List<VendaIndividual>(); } catch { }
        }

        private void ConfigurarGrid() {
            gridVendas.Columns.Clear();
            gridVendas.Columns.Add("Data", "Data/Hora");
            gridVendas.Columns.Add("Cliente", "Cliente");
            gridVendas.Columns.Add("Itens", "Produtos");
            gridVendas.Columns.Add("Total", "Total (R$)");
            gridVendas.Columns.Add("Pagto", "Pagamento");
        }

        private void SetupInterface() {
            // --- CAIXA ---
            Label lblC = new Label { Text = "Cliente:", Location = new Point(20, 10), AutoSize = true };
            txtCliente.Location = new Point(20, 30); txtCliente.Width = 200;
            Label lblD = new Label { Text = "Data da Venda:", Location = new Point(240, 10), AutoSize = true };
            dtpDataVenda.Location = new Point(240, 30);
            tabCaixa.Controls.Add(lblC); tabCaixa.Controls.Add(txtCliente);
            tabCaixa.Controls.Add(lblD); tabCaixa.Controls.Add(dtpDataVenda);

            panelItensCaixa.Location = new Point(20, 70);
            tabCaixa.Controls.Add(panelItensCaixa);
            lblTotalVenda.Location = new Point(20, 480);
            tabCaixa.Controls.Add(lblTotalVenda);

            cbPagamento.Items.AddRange(new[] { "Pix", "Dinheiro", "Cartão Débito", "Cartão Crédito" });
            cbPagamento.Location = new Point(20, 520); cbPagamento.Width = 200; cbPagamento.SelectedIndex = 0;
            tabCaixa.Controls.Add(cbPagamento);

            Button btnVender = new Button { Text = "FINALIZAR VENDA", Location = new Point(20, 560), Size = new Size(250, 50), BackColor = Color.LightSkyBlue, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            btnVender.Click += RegistrarVenda;
            tabCaixa.Controls.Add(btnVender);

            // --- PRODUTOS ---
            CriarInput(tabProdutos, "Nome:", "", 20, out txtPNome);
            CriarInput(tabProdutos, "Preço:", "", 70, out txtPPreco);
            CriarInput(tabProdutos, "Base:", "1", 120, out txtPVol);
            btnSalvarProduto = new Button { Text = "SALVAR PRODUTO", Location = new Point(20, 180), Size = new Size(200, 40), BackColor = Color.PaleGreen };
            btnSalvarProduto.Click += (s, e) => {
                if (indexSendoEditado == null) config.Produtos.Add(new Produto { Nome = txtPNome.Text, Preco = Converter(txtPPreco.Text), UnidadeMedida = Converter(txtPVol.Text) });
                else { var p = config.Produtos[indexSendoEditado.Value]; p.Nome = txtPNome.Text; p.Preco = Converter(txtPPreco.Text); p.UnidadeMedida = Converter(txtPVol.Text); indexSendoEditado = null; btnSalvarProduto.Text = "SALVAR PRODUTO"; }
                txtPNome.Clear(); txtPPreco.Clear(); SalvarTudo();
            };
            tabProdutos.Controls.Add(btnSalvarProduto);
            panelListaProdutosCad.Location = new Point(20, 240);
            tabProdutos.Controls.Add(panelListaProdutosCad);

            // --- RELATÓRIO ---
            tabRelatorio.Controls.Add(gridVendas);
            tabRelatorio.Controls.Add(lblResumoRel);
            tabRelatorio.Controls.Add(checkListMeses);
            checkListMeses.ItemCheck += (s, e) => BeginInvoke(new Action(AtualizarRelatorio));

            tabControl.TabPages.AddRange(new[] { tabCaixa, tabRelatorio, tabProdutos });
            this.Controls.Add(tabControl);
            AtualizarTudo();
        }

        private void AtualizarTudo() {
            panelItensCaixa.Controls.Clear();
            itensCarrinho.Clear();
            foreach (var p in config.Produtos) {
                Panel pan = new Panel { Width = 600, Height = 75, BorderStyle = BorderStyle.FixedSingle, Margin = new Padding(0,0,0,10) };
                Label lblNome = new Label { Text = $"{p.Nome}\n(R$ {p.Preco:N2})", Location = new Point(10, 10), Width = 250, Height = 50, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
                Button btnMenos = new Button { Text = "-", Location = new Point(350, 15), Width = 45, Height = 40, BackColor = Color.LightCoral, Font = new Font("Arial", 14, FontStyle.Bold) };
                Label lblQtd = new Label { Text = "0", Location = new Point(400, 18), Width = 50, TextAlign = ContentAlignment.MiddleCenter, Font = new Font("Segoe UI", 14, FontStyle.Bold) };
                Button btnMais = new Button { Text = "+", Location = new Point(455, 15), Width = 45, Height = 40, BackColor = Color.LightGreen, Font = new Font("Arial", 14, FontStyle.Bold) };
                btnMenos.Click += (s, e) => { if (int.Parse(lblQtd.Text) > 0) lblQtd.Text = (int.Parse(lblQtd.Text) - 1).ToString(); CalcularTotalCaixa(); };
                btnMais.Click += (s, e) => { lblQtd.Text = (int.Parse(lblQtd.Text) + 1).ToString(); CalcularTotalCaixa(); };
                pan.Controls.Add(lblNome); pan.Controls.Add(btnMenos); pan.Controls.Add(lblQtd); pan.Controls.Add(btnMais);
                panelItensCaixa.Controls.Add(pan);
                itensCarrinho.Add((lblQtd, p));
            }

            // Lista de Cadastro
            panelListaProdutosCad.Controls.Clear();
            for (int i = 0; i < config.Produtos.Count; i++) {
                int idx = i; var pr = config.Produtos[i];
                Panel row = new Panel { Width = 750, Height = 40 };
                row.Controls.Add(new Label { Text = $"{pr.Nome} - R${pr.Preco:N2}", Location = new Point(5, 10), Width = 300 });
                Button bE = new Button { Text = "✎", Location = new Point(320, 5), Width = 40 };
                bE.Click += (s, e) => { indexSendoEditado = idx; txtPNome.Text = pr.Nome; txtPPreco.Text = pr.Preco.ToString(); txtPVol.Text = pr.UnidadeMedida.ToString(); btnSalvarProduto.Text = "ATUALIZAR"; };
                Button bD = new Button { Text = "🗑", Location = new Point(370, 5), Width = 40, ForeColor = Color.Red };
                bD.Click += (s, e) => { config.Produtos.RemoveAt(idx); SalvarTudo(); };
                row.Controls.Add(bE); row.Controls.Add(bD); panelListaProdutosCad.Controls.Add(row);
            }

            // Atualiza Meses no checklist
            checkListMeses.Items.Clear();
            var meses = historicoVendas.Where(x => x.Data.Length >= 10).Select(x => x.Data.Substring(3, 7)).Distinct().OrderByDescending(x => x);
            foreach (var m in meses) checkListMeses.Items.Add(m);

            CalcularTotalCaixa();
            AtualizarRelatorio();
        }

        private void CalcularTotalCaixa() {
            double total = itensCarrinho.Sum(i => (i.dados.Preco / i.dados.UnidadeMedida) * int.Parse(i.lblQtd.Text));
            lblTotalVenda.Text = $"TOTAL: R$ {total:N2}";
        }

        private void RegistrarVenda(object? sender, EventArgs e) {
            double total = 0; string det = "";
            foreach (var it in itensCarrinho) {
                int q = int.Parse(it.lblQtd.Text);
                if (q > 0) { total += (it.dados.Preco / it.dados.UnidadeMedida) * q; det += $"{it.dados.Nome}({q}x), "; }
            }
            if (total == 0) return;

            DateTime dataEscrita = dtpDataVenda.Value;
            DateTime agora = DateTime.Now;
            DateTime final = new DateTime(dataEscrita.Year, dataEscrita.Month, dataEscrita.Day, agora.Hour, agora.Minute, agora.Second);

            historicoVendas.Add(new VendaIndividual {
                Data = final.ToString("dd/MM/yyyy HH:mm"),
                Cliente = string.IsNullOrWhiteSpace(txtCliente.Text) ? "Consumidor" : txtCliente.Text,
                DetalhesItens = det.TrimEnd(' ', ','),
                ValorTotal = total,
                FormaPagamento = cbPagamento.Text
            });

            SalvarEBackup();
            txtCliente.Clear();
            dtpDataVenda.Value = DateTime.Now;
            AtualizarTudo();
            MessageBox.Show($"Venda Finalizada!");
        }

        private void SalvarEBackup() {
            string json = JsonSerializer.Serialize(historicoVendas, new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText("historico_vendas_indiv.json", json);
            try {
                string pB = Path.Combine(Application.StartupPath, "Backups");
                if (!Directory.Exists(pB)) Directory.CreateDirectory(pB);
                File.WriteAllText(Path.Combine(pB, $"bkp_{DateTime.Now:yyyyMMdd_HHmmss}.json"), json);
            } catch { }
        }

        private void AtualizarRelatorio() {
            gridVendas.Rows.Clear();
            var sel = checkListMeses.CheckedItems.Cast<string>().ToList();
            var filtradas = historicoVendas.Where(v => sel.Count == 0 || (v.Data.Length >= 10 && sel.Contains(v.Data.Substring(3, 7)))).ToList();
            foreach (var v in filtradas.OrderByDescending(x => x.Data)) gridVendas.Rows.Add(v.Data, v.Cliente, v.DetalhesItens, v.ValorTotal.ToString("N2"), v.FormaPagamento);
            lblResumoRel.Text = $"FATURAMENTO: R$ {filtradas.Sum(x => x.ValorTotal):N2} | VENDAS: {filtradas.Count}";
        }

        private void SalvarTudo() {
            File.WriteAllText("config_sistema.json", JsonSerializer.Serialize(config));
            AtualizarTudo();
        }

        private void CriarInput(TabPage aba, string t, string d, int y, out TextBox tb) {
            aba.Controls.Add(new Label { Text = t, Location = new Point(20, y), AutoSize = true });
            tb = new TextBox { Text = d, Location = new Point(20, y + 20), Width = 250 };
            aba.Controls.Add(tb);
        }

        private double Converter(string v) {
            return double.TryParse(v?.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, out double r) ? r : 0;
        }
    }
}