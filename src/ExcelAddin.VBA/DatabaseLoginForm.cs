using System;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelAddin.VBA
{
    /// <summary>
    /// Database Login Form - C# WinForms
    /// </summary>
    public partial class DatabaseLoginForm : Form
    {
        private ComboBox cmbDatabaseType;
        private TextBox txtServer;
        private TextBox txtPort;
        private TextBox txtDatabase;
        private TextBox txtUsername;
        private TextBox txtPassword;
        private CheckBox chkRememberCredentials;
        private Button btnOK;
        private Button btnCancel;
        private Label lblStatus;

        // Properties to get form data
        public string DatabaseType => cmbDatabaseType.Text;
        public string ServerName => txtServer.Text;
        public string Port => txtPort.Text;
        public string DatabaseName => txtDatabase.Text;
        public string UserName => txtUsername.Text;
        public string Password => txtPassword.Text;
        public bool RememberCredentials => chkRememberCredentials.Checked;

        public DatabaseLoginForm()
        {
            InitializeComponent();
            LoadDefaultValues();
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();

            // Form properties
            this.Text = "Database Connection - C# WinForms";
            this.Size = new Size(450, 420);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowIcon = false;
            this.TopMost = true;

            // Title Label
            var lblTitle = new Label
            {
                Text = "Ket noi Database",
                Font = new Font("Segoe UI", 12, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 103, 184),
                TextAlign = ContentAlignment.MiddleCenter,
                Location = new Point(20, 20),
                Size = new Size(390, 30)
            };
            this.Controls.Add(lblTitle);

            var lblSubtitle = new Label
            {
                Text = "Nhap thong tin ket noi co so du lieu",
                Font = new Font("Segoe UI", 9, FontStyle.Italic),
                ForeColor = Color.Gray,
                TextAlign = ContentAlignment.MiddleCenter,
                Location = new Point(20, 50),
                Size = new Size(390, 20)
            };
            this.Controls.Add(lblSubtitle);

            // Database Type
            var lblDbType = new Label
            {
                Text = "Database Type:",
                Location = new Point(20, 85),
                Size = new Size(120, 23),
                TextAlign = ContentAlignment.MiddleRight
            };
            this.Controls.Add(lblDbType);

            cmbDatabaseType = new ComboBox
            {
                Location = new Point(150, 85),
                Size = new Size(260, 23),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            cmbDatabaseType.Items.AddRange(new[] { "MySQL", "PostgreSQL", "SQL Server", "SQLite" });
            cmbDatabaseType.SelectedIndex = 0;
            cmbDatabaseType.SelectedIndexChanged += CmbDatabaseType_SelectedIndexChanged;
            this.Controls.Add(cmbDatabaseType);

            // Server/Host
            var lblServer = new Label
            {
                Text = "URL/Host:",
                Location = new Point(20, 120),
                Size = new Size(120, 23),
                TextAlign = ContentAlignment.MiddleRight
            };
            this.Controls.Add(lblServer);

            txtServer = new TextBox
            {
                Location = new Point(150, 120),
                Size = new Size(260, 23)
            };
            this.Controls.Add(txtServer);

            // Port
            var lblPort = new Label
            {
                Text = "Port:",
                Location = new Point(20, 155),
                Size = new Size(120, 23),
                TextAlign = ContentAlignment.MiddleRight
            };
            this.Controls.Add(lblPort);

            txtPort = new TextBox
            {
                Location = new Point(150, 155),
                Size = new Size(260, 23)
            };
            this.Controls.Add(txtPort);

            // Database Name
            var lblDatabase = new Label
            {
                Text = "Ten Database:",
                Location = new Point(20, 190),
                Size = new Size(120, 23),
                TextAlign = ContentAlignment.MiddleRight
            };
            this.Controls.Add(lblDatabase);

            txtDatabase = new TextBox
            {
                Location = new Point(150, 190),
                Size = new Size(260, 23)
            };
            this.Controls.Add(txtDatabase);

            // Username
            var lblUsername = new Label
            {
                Text = "Ten dang nhap:",
                Location = new Point(20, 225),
                Size = new Size(120, 23),
                TextAlign = ContentAlignment.MiddleRight
            };
            this.Controls.Add(lblUsername);

            txtUsername = new TextBox
            {
                Location = new Point(150, 225),
                Size = new Size(260, 23)
            };
            this.Controls.Add(txtUsername);

            // Password
            var lblPassword = new Label
            {
                Text = "Mat khau:",
                Location = new Point(20, 260),
                Size = new Size(120, 23),
                TextAlign = ContentAlignment.MiddleRight
            };
            this.Controls.Add(lblPassword);

            txtPassword = new TextBox
            {
                Location = new Point(150, 260),
                Size = new Size(260, 23),
                UseSystemPasswordChar = true
            };
            this.Controls.Add(txtPassword);

            // Remember Credentials Checkbox
            chkRememberCredentials = new CheckBox
            {
                Text = "Ghi nho thong tin dang nhap",
                Location = new Point(150, 295),
                Size = new Size(260, 23),
                Checked = true // Default to checked like Python project
            };
            this.Controls.Add(chkRememberCredentials);

            // Status Label
            lblStatus = new Label
            {
                Location = new Point(20, 300),
                Size = new Size(390, 40),
                Text = "Nhap thong tin database de ket noi",
                ForeColor = Color.Blue,
                BorderStyle = BorderStyle.FixedSingle,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Segoe UI", 9)
            };
            this.Controls.Add(lblStatus);

            // OK Button
            btnOK = new Button
            {
                Text = "Ket noi",
                Location = new Point(250, 350),
                Size = new Size(80, 30),
                BackColor = Color.FromArgb(0, 103, 184),
                ForeColor = Color.White,
                UseVisualStyleBackColor = false,
                DialogResult = DialogResult.OK
            };
            this.Controls.Add(btnOK);

            // Cancel Button
            btnCancel = new Button
            {
                Text = "Huy",
                Location = new Point(340, 350),
                Size = new Size(70, 30),
                BackColor = Color.Gray,
                ForeColor = Color.White,
                UseVisualStyleBackColor = false,
                DialogResult = DialogResult.Cancel
            };
            this.Controls.Add(btnCancel);

            this.AcceptButton = btnOK;
            this.CancelButton = btnCancel;

            this.ResumeLayout(false);
        }

        private void LoadDefaultValues()
        {
            try
            {
                // Load saved credentials - tương đương Python config.load_config()
                var savedCredentials = DatabaseCredentialsManager.LoadCredentials();

                if (savedCredentials != null && DatabaseCredentialsManager.HasSavedCredentials())
                {
                    // Load saved values
                    cmbDatabaseType.Text = savedCredentials.DatabaseType;
                    txtServer.Text = savedCredentials.Host;
                    txtPort.Text = savedCredentials.Port;
                    txtDatabase.Text = savedCredentials.DatabaseName;
                    txtUsername.Text = savedCredentials.Username;
                    chkRememberCredentials.Checked = savedCredentials.RememberCredentials;

                    // Password is not saved for security - user must enter each time
                    txtPassword.Text = "";

                    // Update status to show loaded credentials
                    lblStatus.Text = $"Da tai thong tin da luu tu {savedCredentials.LastSaved:dd/MM/yyyy}";
                    lblStatus.ForeColor = Color.Green;
                }
                else
                {
                    // Default values if no saved credentials
                    cmbDatabaseType.Text = "PostgreSQL";
                    txtServer.Text = "localhost";
                    txtPort.Text = "5432";
                    txtDatabase.Text = "excel_addin";
                    txtUsername.Text = "postgres";
                    txtPassword.Text = "";
                    chkRememberCredentials.Checked = true;

                    lblStatus.Text = "Nhap thong tin ket noi database";
                    lblStatus.ForeColor = Color.Blue;
                }
            }
            catch (Exception ex)
            {
                // Fallback to defaults on error
                cmbDatabaseType.Text = "PostgreSQL";
                txtServer.Text = "localhost";
                txtPort.Text = "5432";
                txtDatabase.Text = "excel_addin";
                txtUsername.Text = "postgres";
                txtPassword.Text = "";
                chkRememberCredentials.Checked = true;

                lblStatus.Text = $"Loi tai thong tin da luu: {ex.Message}";
                lblStatus.ForeColor = Color.Orange;
            }
        }

        private void CmbDatabaseType_SelectedIndexChanged(object sender, EventArgs e)
        {
            // Auto-update port based on database type
            switch (cmbDatabaseType.Text)
            {
                case "MySQL":
                    txtPort.Text = "3306";
                    break;
                case "PostgreSQL":
                    txtPort.Text = "5432";
                    break;
                case "SQL Server":
                    txtPort.Text = "1433";
                    break;
                case "SQLite":
                    txtPort.Text = ""; // SQLite doesn't use port
                    break;
                default:
                    txtPort.Text = "3306";
                    break;
            }
        }


    }
}