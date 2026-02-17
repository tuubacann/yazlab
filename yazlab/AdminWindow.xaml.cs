using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows;

namespace yazlab
{
    public partial class AdminWindow : Window
    {
        // Senin makinedeki bağlantı dizesi olduğu gibi bırakıldı
        private string _connectionString = "Data Source=DESKTOP-B807MS1\\SQLEXPRESS;Initial Catalog=SinavTakvimi;Integrated Security=True;";

        public AdminWindow(string connectionString)
        {
            InitializeComponent();
            // Dışarıdan gelen CS ile override ediliyor
            _connectionString = connectionString;
            LoadUsers(); // ilk açılışta listeyi doldur
        }

        private void AddCoordinator_Click(object sender, RoutedEventArgs e)
        {
            var addWin = new AddCoordinatorWindow(_connectionString);
            addWin.Owner = this;
            addWin.ShowDialog();
            LoadUsers(); // ekleme sonrası yenile
        }

        private void RefreshUsers_Click(object sender, RoutedEventArgs e)
        {
            LoadUsers();
        }

        private void OpenCoordinatorView_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Admin tüm bölümlere bakabilsin: 0 ve "Tüm Bölümler" ile açıyoruz
                var coordWindow = new CoordinatorWindow(_connectionString, 0, "Tüm Bölümler");
                coordWindow.Show();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Koordinatör görünümü açılamadı:\n" + ex.Message,
                                "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void LoadUsers()
        {
            var dt = new DataTable();

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();

                // Hem DepartmentID hem de bölüm adını (Department) getiriyoruz
                string q = @"
SELECT  u.UserID,
        u.Name,
        u.Email,
        u.Role,
        u.DepartmentID,
        d.Name AS Department
FROM    Users u
LEFT JOIN Departments d ON d.DepartmentID = u.DepartmentID
ORDER BY u.UserID;";

                using (var da = new SqlDataAdapter(q, conn))
                {
                    da.Fill(dt);
                    dgUsers.ItemsSource = dt.DefaultView;
                }
            }
        }
    }
}
