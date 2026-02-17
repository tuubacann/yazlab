using System;
using System.Data.SqlClient;
using System.Windows;

namespace yazlab
{
    // Bağlantı bilgisini tek yerden yönetelim
    public static class Db
    {
        // Yerel SQLEXPRESS için önerilen sade bağlantı dizesi
        public const string Conn =
            @"Server=.\SQLEXPRESS; Database=SinavTakvimi; Integrated Security=True; TrustServerCertificate=True";

        // İstersen alternatifler:
        // public const string Conn = @"Server=localhost\SQLEXPRESS; Database=SinavTakvimi; Integrated Security=True; TrustServerCertificate=True";
        // public const string Conn = @"Server=lpc:.\SQLEXPRESS; Database=SinavTakvimi; Integrated Security=True; TrustServerCertificate=True";
        // public const string Conn = @"Server=(localdb)\MSSQLLocalDB; Database=SinavTakvimi; Integrated Security=True"; // LocalDB kullananlar için
    }

    public partial class MainWindow : Window
    {
        // Eski connectionString alanını korumaya gerek yok; Db.Conn kullanılacak
        public MainWindow()
        {
            InitializeComponent();
        }

        private void LoginButton_Click(object sender, RoutedEventArgs e)
        {
            string email = txtEmail.Text?.Trim();
            string password = txtPassword.Password;

            if (string.IsNullOrWhiteSpace(email) || string.IsNullOrWhiteSpace(password))
            {
                MessageBox.Show("Lütfen e-posta ve şifreyi doldurun.", "Uyarı",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            string hashedPassword = PasswordHasher.ComputeSha256Hash(password);

            try
            {
                using (SqlConnection conn = new SqlConnection(Db.Conn))
                {
                    conn.Open();

                    string query = @"
SELECT u.UserID, u.Name, u.Role, u.DepartmentID, d.Name AS DepartmentName
FROM Users u
LEFT JOIN Departments d ON u.DepartmentID = d.DepartmentID
WHERE u.Email=@Email AND u.PasswordHash=@PasswordHash";

                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@Email", email);
                        cmd.Parameters.AddWithValue("@PasswordHash", hashedPassword);

                        using (SqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                int userId = reader.GetInt32(reader.GetOrdinal("UserID"));
                                string name = reader.GetString(reader.GetOrdinal("Name"));
                                string role = reader.GetString(reader.GetOrdinal("Role"));
                                int? departmentId = reader.IsDBNull(reader.GetOrdinal("DepartmentID"))
                                    ? (int?)null
                                    : reader.GetInt32(reader.GetOrdinal("DepartmentID"));
                                string departmentName = reader.IsDBNull(reader.GetOrdinal("DepartmentName"))
                                    ? "Bölüm"
                                    : reader.GetString(reader.GetOrdinal("DepartmentName"));

                                if (role.Equals("Admin", StringComparison.OrdinalIgnoreCase))
                                {
                                    var adminWindow = new AdminWindow(Db.Conn);
                                    adminWindow.Show();
                                    this.Close();
                                }
                                else if (role.Equals("Koordinator", StringComparison.OrdinalIgnoreCase) ||
                                         role.Equals("Koordinatör", StringComparison.OrdinalIgnoreCase))
                                {
                                    if (departmentId == null)
                                    {
                                        MessageBox.Show("Koordinatörün bağlı olduğu bölüm veritabanında tanımlı değil.",
                                            "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                                        return;
                                    }

                                    var coordWindow = new CoordinatorWindow(Db.Conn, departmentId.Value, departmentName);
                                    coordWindow.Show();
                                    this.Close();
                                }
                                else
                                {
                                    MessageBox.Show("Tanımlanmamış rol: " + role,
                                        "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                                }
                            }
                            else
                            {
                                MessageBox.Show("E-posta veya şifre hatalı.",
                                    "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                            }
                        }
                    }
                }
            }
            catch (SqlException ex)
            {
                // Error 26 gibi durumlarda daha anlaşılır çıktı verelim
                var csb = new SqlConnectionStringBuilder(Db.Conn);
                MessageBox.Show(
                    "SQL bağlantı hatası: " + ex.Message +
                    "\n\nKullanılan sunucu: " + csb.DataSource +
                    "\nVeritabanı: " + csb.InitialCatalog +
                    "\n\nÇözüm ipuçları:\n" +
                    "• Server= .\\SQLEXPRESS veya (localdb)\\MSSQLLocalDB deneyin\n" +
                    "• SQL Server (SQLEXPRESS) ve SQL Server Browser servisleri çalışıyor mu?\n" +
                    "• SQL Server Configuration Manager → Protocols for SQLEXPRESS → Shared Memory/TCP/IP etkin mi?",
                    "Bağlantı Hatası", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Beklenmeyen hata: " + ex.Message,
                    "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
