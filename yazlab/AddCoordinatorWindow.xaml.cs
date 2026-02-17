using System.Net;
using System.Net.Mail;
using System.Data;
using System.Data.SqlClient;
using System.Windows;
using System;

namespace yazlab
{
    public partial class AddCoordinatorWindow : Window
    {
        private string _connectionString;

        public AddCoordinatorWindow(string connectionString) // AdminWindow’dan gelir
        {
            InitializeComponent();
            _connectionString = connectionString;
            LoadDepartments(); // Bölüm listesini combobox’a yükle
        }

        private void LoadDepartments()
        {
            DataTable dt = new DataTable();
            using (SqlConnection conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                string q = "SELECT DepartmentID, Name FROM Departments ORDER BY Name";
                using (SqlDataAdapter da = new SqlDataAdapter(q, conn))
                {
                    da.Fill(dt);
                    // XAML’de DisplayMemberPath=Name, SelectedValuePath=DepartmentID
                    cmbDepartments.ItemsSource = dt.DefaultView;
                }
            }
        }

        // KOORDİNATÖR EKLE
        private void BtnAdd_Click(object sender, RoutedEventArgs e)
        {
            string name = txtName.Text.Trim();
            string email = txtEmail.Text.Trim();
            string password = txtPassword.Password;
            string newDeptName = txtNewDepartment.Text.Trim();

            if (string.IsNullOrWhiteSpace(name) ||
                string.IsNullOrWhiteSpace(email) ||
                string.IsNullOrWhiteSpace(password))
            {
                MessageBox.Show("Lütfen tüm alanları doldurun.", "Eksik Bilgi",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Şifreyi hash’leyip DB’ye öyle yazacağız (düz şifreyi sadece e-posta ile iletiyoruz)
            string hashed = PasswordHasher.ComputeSha256Hash(password);

            using (SqlConnection conn = new SqlConnection(_connectionString))
            {
                conn.Open();

                // Email benzersiz mi?
                string check = "SELECT COUNT(*) FROM Users WHERE Email=@Email";
                using (SqlCommand kontrol = new SqlCommand(check, conn))
                {
                    kontrol.Parameters.AddWithValue("@Email", email);
                    int c = (int)kontrol.ExecuteScalar();
                    if (c > 0)
                    {
                        MessageBox.Show("Bu e-posta zaten kayıtlı.");
                        return;
                    }
                }

                // Bölüm: yeni ad girilmişse önce Departments’a ekle; yoksa seçileni kullan
                int deptIdToUse = 0;
                if (!string.IsNullOrEmpty(newDeptName))
                {
                    string insertDept = "INSERT INTO Departments (Name) OUTPUT INSERTED.DepartmentID VALUES (@Name)";
                    using (SqlCommand cmd = new SqlCommand(insertDept, conn))
                    {
                        cmd.Parameters.AddWithValue("@Name", newDeptName);
                        deptIdToUse = (int)cmd.ExecuteScalar();
                    }
                }
                else
                {
                    // SelectedValuePath=DepartmentID olduğundan doğrudan int’e çevirebiliriz
                    deptIdToUse = (cmbDepartments.SelectedValue != null)
                        ? Convert.ToInt32(cmbDepartments.SelectedValue)
                        : 0;
                }

                if (deptIdToUse == 0)
                {
                    MessageBox.Show("Lütfen bölüm seçin veya yeni bir bölüm adı girin.",
                        "Bölüm Seçilmedi", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Kullanıcıyı ekle
                string insert = @"INSERT INTO Users (Name, Email, PasswordHash, Role, DepartmentID)
                                  VALUES (@Name, @Email, @PasswordHash, @Role, @DeptID)";
                using (SqlCommand cmd = new SqlCommand(insert, conn))
                {
                    cmd.Parameters.AddWithValue("@Name", name);
                    cmd.Parameters.AddWithValue("@Email", email);
                    cmd.Parameters.AddWithValue("@PasswordHash", hashed);
                    cmd.Parameters.AddWithValue("@Role", "Koordinator");
                    cmd.Parameters.AddWithValue("@DeptID", deptIdToUse);

                    int rows = cmd.ExecuteNonQuery();
                    if (rows > 0)
                    {
                        // Kayıt başarılı — düz şifreyi e-posta ile gönder
                        try
                        {
                            SendEmailWithCredentials(email, name, password);
                            MessageBox.Show("Koordinatör eklendi ve bilgilendirme e-postası gönderildi.");
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(
                                "Koordinatör eklendi fakat e-posta gönderilirken hata oluştu: " + ex.Message +
                                "\nKullanıcı veritabanına kaydedildi.");
                        }

                        this.DialogResult = true;
                        this.Close();
                    }
                    else
                    {
                        MessageBox.Show("Kayıt eklenemedi.");
                    }
                }
            }
        }

        private void SendEmailWithCredentials(string toEmail, string userName, string plainPassword)
        {
            // Bu değerler sende nasıl ise öyle bırakıldı
            string smtpHost = "smtp.gmail.com"; // veya kurumsal SMTP
            int smtpPort = 587; // TLS
            string fromEmail = "zeycanaslan7@gmail.com";
            string fromPassword = "znzg jxqo eami gmxv\r\n"; // mevcut metin korunmuştur

            string body =
                $"Merhaba {userName},\n\n" +
                "Sisteme yönetici tarafından bir hesap oluşturuldu. Giriş bilgileriniz aşağıdadır:\n\n" +
                $"E-posta: {toEmail}\n" +
                $"Şifre: {plainPassword}\n\n" +
                "Güvenlik sebebiyle lütfen ilk girişte şifrenizi değiştiriniz.\n\n" +
                "İyi çalışmalar.";

            using (var mail = new MailMessage())
            {
                mail.From = new MailAddress(fromEmail, "Sınav Takvimi Sistemi");
                mail.To.Add(toEmail);
                mail.Subject = "Sistem Giriş Bilgileriniz";
                mail.Body = body;
                mail.IsBodyHtml = false;

                using (var smtp = new SmtpClient(smtpHost, smtpPort))
                {
                    smtp.Credentials = new NetworkCredential(fromEmail, fromPassword);
                    smtp.EnableSsl = true; // TLS
                    smtp.Send(mail);
                }
            }
        }
    }
}
