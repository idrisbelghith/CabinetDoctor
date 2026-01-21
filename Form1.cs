using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace CabinetMedecin
{
    public partial class Form1 : Form
    {
        TextBox txtId, txtTel, txtNom, txtPrenom, txtAdresse;
        RadioButton rbHomme, rbFemme;
        DateTimePicker dtNaissance;
        Button btnAjouter, btnModifier, btnSupprimer, btnAfficher, btnExporter, btnHistoGlobal;
        DataGridView dgv;
        Label lblHeure;
        Timer timer1;

        string cs = @"Data Source=(LocalDB)\MSSQLLocalDB;Initial Catalog=CabinetMedecinDB;Integrated Security=True";

        public Form1()
        {
            this.Text = "Gestion Cabinet Médical - Idris";
            this.Size = new Size(900, 650);
            InitializeCustomComponents();
        }

        void InitializeCustomComponents()
        {
            Label l1 = new Label() { Text = "ID Client (Numéro):", Location = new Point(20, 20) };
            txtId = new TextBox() { Location = new Point(150, 20), Width = 100 };

            Label l2 = new Label() { Text = "Téléphone (max 8):", Location = new Point(20, 50) };
            txtTel = new TextBox() { Location = new Point(150, 50), MaxLength = 8 };

            Label l3 = new Label() { Text = "Nom (max 15):", Location = new Point(20, 80) };
            txtNom = new TextBox() { Location = new Point(150, 80), MaxLength = 15 };

            Label l4 = new Label() { Text = "Prénom (max 15):", Location = new Point(20, 110) };
            txtPrenom = new TextBox() { Location = new Point(150, 110), MaxLength = 15 };

            
            rbHomme = new RadioButton() { Text = "Homme", Location = new Point(150, 140), Width = 80, Checked = true };
            rbFemme = new RadioButton() { Text = "Femme", Location = new Point(240, 140), Width = 80 };

            Label l5 = new Label() { Text = "Date Naissance:", Location = new Point(20, 170) };
            dtNaissance = new DateTimePicker() { Location = new Point(150, 170) };

            Label l6 = new Label() { Text = "Adresse (max 255):", Location = new Point(20, 200) };
            txtAdresse = new TextBox() { Location = new Point(150, 200), Width = 250, MaxLength = 255, Multiline = true, Height = 60 };

            btnAjouter = new Button() { Text = "Ajouter", Location = new Point(20, 280), BackColor = Color.LightGreen };
            btnModifier = new Button() { Text = "Modifier", Location = new Point(110, 280) };
            btnSupprimer = new Button() { Text = "Supprimer", Location = new Point(200, 280), BackColor = Color.LightCoral };
            btnAfficher = new Button() { Text = "Afficher Tout", Location = new Point(290, 280) };
            btnExporter = new Button() { Text = "Exporter Liste", Location = new Point(390, 280) };
            btnHistoGlobal = new Button() { Text = "Historique Global", Location = new Point(500, 280), Width = 150, BackColor = Color.LightSkyBlue };

            dgv = new DataGridView() { Location = new Point(20, 330), Size = new Size(840, 220), ReadOnly = true };
            lblHeure = new Label() { Location = new Point(700, 20), Font = new Font("Arial", 10, FontStyle.Bold), AutoSize = true };

            btnAjouter.Click += BtnAjouter_Click;
            btnModifier.Click += BtnModifier_Click;
            btnSupprimer.Click += BtnSupprimer_Click;
            btnAfficher.Click += (s, e) => ChargerDonnees();
            btnExporter.Click += BtnExporter_Click;
            btnHistoGlobal.Click += BtnHistoGlobal_Click;

            this.FormClosing += (s, e) => {
                if (MessageBox.Show("Quitter l'application ?", "Confirmation", MessageBoxButtons.YesNo) == DialogResult.No) e.Cancel = true;
            };

            timer1 = new Timer() { Interval = 1000 };
            timer1.Tick += (s, e) => lblHeure.Text = "Heure : " + DateTime.Now.ToString("HH:mm:ss");
            timer1.Start();

            this.Controls.AddRange(new Control[] { l1, txtId, l2, txtTel, l3, txtNom, l4, txtPrenom, rbHomme, rbFemme, l5, dtNaissance, l6, txtAdresse, btnAjouter, btnModifier, btnSupprimer, btnAfficher, btnExporter, btnHistoGlobal, dgv, lblHeure });
        }
        private void BtnAjouter_Click(object sender, EventArgs e)
        {
            int id;
            if (!int.TryParse(txtId.Text, out id))
            {
                MessageBox.Show("L'ID Client lazem ykoun raqam!");
                return;
            }

            try
            {
                using (SqlConnection cn = new SqlConnection(cs))
                {
                    string query = "INSERT INTO Patient VALUES (@id, @tel, @nom, @prenom, @genre, @date, @adr)";
                    SqlCommand cmd = new SqlCommand(query, cn);
                    cmd.Parameters.AddWithValue("@id", id);
                    cmd.Parameters.AddWithValue("@tel", txtTel.Text);
                    cmd.Parameters.AddWithValue("@nom", txtNom.Text);
                    cmd.Parameters.AddWithValue("@prenom", txtPrenom.Text);
                    cmd.Parameters.AddWithValue("@genre", rbHomme.Checked ? "Homme" : "Femme");
                    cmd.Parameters.AddWithValue("@date", dtNaissance.Value);
                    cmd.Parameters.AddWithValue("@adr", txtAdresse.Text);

                    cn.Open();
                    cmd.ExecuteNonQuery();
                    UpdateHistorique(txtId.Text, "Consultation");
                    MessageBox.Show("Patient ajouté avec succès !");
                    ChargerDonnees();
                }
            }
            catch (Exception ex) { MessageBox.Show("Erreur : " + ex.Message); }
        }

        private void BtnHistoGlobal_Click(object sender, EventArgs e)
        {
            string globalFile = "HistoriqueGlobal.txt";
            if (!File.Exists(globalFile))
            {
                MessageBox.Show("Ma fammach historique global.");
                return;
            }

            string resultat = "--- Liste des Consultations (Global) ---\n\n";
            string[] lines = File.ReadAllLines(globalFile);

            using (SqlConnection cn = new SqlConnection(cs))
            {
                cn.Open();
                foreach (string line in lines)
                {
                    if (string.IsNullOrWhiteSpace(line)) continue;
                    string[] parts = line.Split(';');
                    string id = parts[0];
                    string dateStr = parts[1];

                    string nomClient = "Client Not Found";
                    SqlCommand cmd = new SqlCommand("SELECT Nom, Prenom FROM Patient WHERE IdClient = @id", cn);
                    cmd.Parameters.AddWithValue("@id", id);

                    using (SqlDataReader dr = cmd.ExecuteReader())
                    {
                        if (dr.Read())
                        {
                            nomClient = dr["Nom"].ToString() + " " + dr["Prenom"].ToString();
                        }
                    }
                    resultat += $"Nom : {nomClient} | Date : {dateStr}\n";
                }
            }
            MessageBox.Show(resultat, "Historique");
        }

        void UpdateHistorique(string id, string action)
        {
            File.AppendAllText(id + ".txt", $"[{DateTime.Now}] {action}\n");
            File.AppendAllText("HistoriqueGlobal.txt", id + ";" + DateTime.Now.ToString("dd/MM/yyyy HH:mm") + Environment.NewLine);
        }

        private void BtnModifier_Click(object sender, EventArgs e)
        {
            try
            {
                using (SqlConnection cn = new SqlConnection(cs))
                {
                    string query = "UPDATE Patient SET Tel=@tel, Nom=@nom, Prenom=@prenom, Genre=@genre, DateNaissance=@date, Adresse=@adr WHERE IdClient=@id";
                    SqlCommand cmd = new SqlCommand(query, cn);
                    cmd.Parameters.AddWithValue("@id", txtId.Text);
                    cmd.Parameters.AddWithValue("@tel", txtTel.Text);
                    cmd.Parameters.AddWithValue("@nom", txtNom.Text);
                    cmd.Parameters.AddWithValue("@prenom", txtPrenom.Text);
                    cmd.Parameters.AddWithValue("@genre", rbHomme.Checked ? "Homme" : "Femme");
                    cmd.Parameters.AddWithValue("@date", dtNaissance.Value);
                    cmd.Parameters.AddWithValue("@adr", txtAdresse.Text);
                    cn.Open();
                    cmd.ExecuteNonQuery();
                    UpdateHistorique(txtId.Text, "Modification");
                    MessageBox.Show("Modification réussie");
                    ChargerDonnees();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        private void BtnSupprimer_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Supprimer ce patient ?", "Confirmation", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                try
                {
                    using (SqlConnection cn = new SqlConnection(cs))
                    {
                        SqlCommand cmd = new SqlCommand("DELETE FROM Patient WHERE IdClient=@id", cn);
                        cmd.Parameters.AddWithValue("@id", txtId.Text);
                        cn.Open();
                        cmd.ExecuteNonQuery();
                        ChargerDonnees();
                    }
                }
                catch (Exception ex) { MessageBox.Show(ex.Message); }
            }
        }

        private void BtnExporter_Click(object sender, EventArgs e)
        {
            try
            {
                using (StreamWriter sw = new StreamWriter("ListePatients.txt"))
                {
                    foreach (DataGridViewRow row in dgv.Rows)
                    {
                        if (!row.IsNewRow)
                            sw.WriteLine($"{row.Cells[0].Value} - {row.Cells[2].Value} {row.Cells[3].Value}");
                    }
                }
                MessageBox.Show("Export terminé");
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        void ChargerDonnees()
        {
            try
            {
                using (SqlConnection cn = new SqlConnection(cs))
                {
                    SqlDataAdapter da = new SqlDataAdapter("SELECT * FROM Patient", cn);
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    dgv.DataSource = dt;
                }
            }
            catch { }
        }
    }
}