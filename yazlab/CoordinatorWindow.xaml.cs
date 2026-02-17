using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using System.IO;
using ExcelDataReader;
using System.Linq;
using System.Collections.Generic;
using yazlab.Scheduling;
using iTextSharp.text;
using iTextSharp.text.pdf;
using ClosedXML.Excel;
using System.Windows.Documents;
using System.Xml.Linq;

// --- ÇAKIŞMA ÇÖZÜMÜ: iTextSharp Paragraph için alias ---
using PdfParagraph = iTextSharp.text.Paragraph;

namespace yazlab
{
    public partial class CoordinatorWindow : Window
    {
        private readonly string _connectionString;
        // 0 = admin, !=0 = belirli bölüm koordinatörü
        private readonly int _departmentId;
        private readonly string _departmentName;

        private DataTable _studentsRaw;
        private int? _selectedCourseId;

        // Sınav programı sekmesinde listelenen dersler için seçilebilir model
        public class CourseSelectable
        {
            public string Code { get; set; }
            public string Name { get; set; }
            public bool IsIncluded { get; set; } = true;
        }

        // Belirli dersler için özel sınav süresi (dk)
        // StringComparer.OrdinalIgnoreCase -> büyük/küçük harf fark etmesin
        private readonly Dictionary<string, int> _durationOverrides =
            new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        // Oturma planı için geçici modeller
        private class ExamListItem
        {
            public string DersKodu { get; set; }
            public string DersAdi { get; set; }
            public string Tarih { get; set; }
            public string Baslangic { get; set; }
            public string Bitis { get; set; }
            public string DerslikHam { get; set; }
            public List<(int ClassroomID, string Code, int Rows, int Cols, int Capacity)> Rooms
            { get; set; } = new List<(int ClassroomID, string Code, int Rows, int Cols, int Capacity)>();
            public int StudentCount { get; set; }
        }

        private class SeatSlot
        {
            public string SeatLabel { get; set; }    // "B102 1.Sıra - 2.Sütun"
            public string StudentName { get; set; }  // "123456 - Ahmet Yılmaz"
        }

        private List<SeatSlot> _currentSeating = new List<SeatSlot>();
        private string _currentExamTitleForPdf = "";

        // =====================================================
        // CTOR
        // =====================================================
        public CoordinatorWindow(string connectionString, int departmentId, string departmentName)
        {
            InitializeComponent();
            _connectionString = connectionString;
            _departmentId = departmentId;
            _departmentName = departmentName;

            if (txtDeptName != null)
                txtDeptName.Text = (_departmentName ?? "Bölüm");

            this.Loaded += CoordinatorWindow_Loaded;

            // XAML tarafında bazı tablar henüz yoksa null olabilir: korumalı çalışacağız.
            SafeSetVisibility(tabDersler, Visibility.Collapsed);
            SafeSetVisibility(tabOgrenciler, Visibility.Collapsed);
            SafeSetVisibility(tabExamScheduler, Visibility.Collapsed);
            SafeSetVisibility(tabSeating, Visibility.Collapsed);

            // Admin ise tüm tabları aç
            if (_departmentId == 0)
            {
                SafeSetVisibility(tabDersler, Visibility.Visible);
                SafeSetVisibility(tabOgrenciler, Visibility.Visible);
                SafeSetVisibility(tabExamScheduler, Visibility.Visible);
                SafeSetVisibility(tabSeating, Visibility.Visible);

                LoadCourses();
                LoadAllStudentsFromDatabase();
            }

            LoadClassrooms();
        }

        private void CoordinatorWindow_Loaded(object sender, RoutedEventArgs e)
        {
            if (dpStartDate != null && dpStartDate.SelectedDate == null)
                dpStartDate.SelectedDate = DateTime.Today;

            if (dpEndDate != null && dpEndDate.SelectedDate == null)
                dpEndDate.SelectedDate = DateTime.Today.AddDays(7);

            EnsureSchedulerAvailability();
            LoadCoursesForSelection();
        }

        // =====================================================
        // DERSLİKLER SEKME BLOKU
        // =====================================================

        // Bölüme göre derslikleri getir ve DataGrid'e bas.
        // Admin (departmentId==0) ise tüm bölümleri göster.
        private void LoadClassrooms()
        {
            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();

                string q = @"
SELECT ClassroomID, DepartmentID, Code, [Name], Capacity,
       [RowCount], [ColumnCount], SeatStructure
FROM Classrooms";

                if (_departmentId != 0)
                    q += " WHERE DepartmentID=@dep";

                q += " ORDER BY Code";

                using (var da = new SqlDataAdapter(q, conn))
                {
                    if (_departmentId != 0)
                        da.SelectCommand.Parameters.AddWithValue("@dep", _departmentId);

                    var dt = new DataTable();
                    da.Fill(dt);

                    if (dgClassrooms != null)
                        dgClassrooms.ItemsSource = dt.DefaultView;

                    // Derslik varsa dersler/öğrenciler tablarını da aç
                    if (dt.Rows.Count > 0)
                    {
                        SafeSetVisibility(tabDersler, Visibility.Visible);
                        SafeSetVisibility(tabOgrenciler, Visibility.Visible);
                    }
                }
            }
        }

        private void BtnSearchClassroom_Click(object sender, RoutedEventArgs e)
        {
            string code = txtSearchCode == null ? null :
                          (txtSearchCode.Text ?? "").Trim();

            // Boşsa tümünü getir
            if (string.IsNullOrWhiteSpace(code))
            {
                LoadClassrooms();
                return;
            }

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                string q = @"
SELECT ClassroomID, Code, [Name], Capacity,
       [RowCount], [ColumnCount], SeatStructure
FROM Classrooms
WHERE DepartmentID=@dep AND Code=@code";

                using (var da = new SqlDataAdapter(q, conn))
                {
                    da.SelectCommand.Parameters.AddWithValue("@dep", _departmentId);
                    da.SelectCommand.Parameters.AddWithValue("@code", code);

                    var dt = new DataTable();
                    da.Fill(dt);

                    if (dgClassrooms != null)
                        dgClassrooms.ItemsSource = dt.DefaultView;
                }
            }
        }

        private void DgClassrooms_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (dgClassrooms == null) return;
            var row = dgClassrooms.SelectedItem as DataRowView;
            if (row == null) return;

            if (txtClsCode != null) txtClsCode.Text = row["Code"]?.ToString();
            if (txtClsName != null) txtClsName.Text = row["Name"]?.ToString();
            if (txtClsCapacity != null) txtClsCapacity.Text = row["Capacity"]?.ToString();

            // row/col önizlemesi XAML'de olmayabilir, o yüzden guard
            int rCount = ToInt(row["RowCount"]);
            int cCount = ToInt(row["ColumnCount"]);
            DrawSeatPreview(rCount, cCount);
        }

        private static int ToInt(object o)
        {
            if (o == null) return 0;
            if (o is int i) return i;

            string s = o.ToString();
            string digits = new string(s.Where(char.IsDigit).ToArray());
            if (int.TryParse(digits, out int v)) return v;

            return 0;
        }

        private void DrawSeatPreview(int rows, int cols)
        {
            // XAML'de icSeatPreview yoksa atlansın
            if (icSeatPreview == null) return;

            var items = new DataTable();
            items.Columns.Add("Idx", typeof(int));
            for (int i = 1; i <= rows * cols; i++)
                items.Rows.Add(i);

            icSeatPreview.ItemsSource = items.DefaultView;
        }

        private bool ValidateClassroomInputs(
            out string code, out string name,
            out int cap, out int rows, out int cols,
            out int seatStructure)
        {
            code = txtClsCode == null ? null : (txtClsCode.Text ?? "").Trim();
            name = txtClsName == null ? null : (txtClsName.Text ?? "").Trim();
            cap = ToInt(txtClsCapacity == null ? null : txtClsCapacity.Text);
            rows = ToInt(txtRowCount == null ? null : txtRowCount.Text);
            cols = ToInt(txtColCount == null ? null : txtColCount.Text);

            // default seatStructure = 2
            seatStructure = 2;
            if (cmbSeatStructure != null && cmbSeatStructure.SelectedItem is ComboBoxItem sel)
            {
                if (int.TryParse(sel.Tag?.ToString(), out int ss))
                    seatStructure = ss;
            }

            if (string.IsNullOrWhiteSpace(code) || string.IsNullOrWhiteSpace(name))
            {
                MessageBox.Show("Kod ve ad zorunludur.");
                return false;
            }
            if (cap <= 0)
            {
                MessageBox.Show("Kapasite pozitif olmalıdır.");
                return false;
            }
            if (txtRowCount != null || txtColCount != null)
            {
                // Eğer bu alanlar XAML’de yoksa (yani null) rows/cols 0 geliyor olabilir
                if (rows <= 0 || cols <= 0)
                {
                    MessageBox.Show("Sıra düzeni için satır/sütun pozitif olmalıdır.");
                    return false;
                }
            }

            return true;
        }

        private void BtnAddClassroom_Click(object sender, RoutedEventArgs e)
        {
            string code, name;
            int cap, rows, cols, seatStructure;
            if (!ValidateClassroomInputs(out code, out name, out cap, out rows, out cols, out seatStructure))
                return;

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();

                // Aynı kodlu derslik var mı
                using (var chk = new SqlCommand(
                    "SELECT COUNT(*) FROM Classrooms WHERE DepartmentID=@dep AND Code=@c", conn))
                {
                    chk.Parameters.AddWithValue("@dep", _departmentId);
                    chk.Parameters.AddWithValue("@c", code);
                    if ((int)chk.ExecuteScalar() > 0)
                    {
                        MessageBox.Show("Bu derslik kodu zaten kayıtlı.");
                        return;
                    }
                }

                // Ekle
                using (var cmd = new SqlCommand(
                    @"INSERT INTO Classrooms
                      (DepartmentID, Code, [Name], Capacity, [RowCount], [ColumnCount], SeatStructure)
                      VALUES(@dep,@code,@name,@cap,@r,@c,@seat)", conn))
                {
                    cmd.Parameters.AddWithValue("@dep", _departmentId);
                    cmd.Parameters.AddWithValue("@code", code);
                    cmd.Parameters.AddWithValue("@name", name);
                    cmd.Parameters.AddWithValue("@cap", cap);
                    cmd.Parameters.AddWithValue("@r", rows);
                    cmd.Parameters.AddWithValue("@c", cols);
                    cmd.Parameters.AddWithValue("@seat", seatStructure);
                    cmd.ExecuteNonQuery();
                }
            }

            SafeClear(txtClsCode, txtClsName, txtClsCapacity, txtRowCount, txtColCount);

            LoadClassrooms();
            MessageBox.Show("Derslik eklendi.");
        }

        private void BtnEditClassroom_Click(object sender, RoutedEventArgs e)
        {
            if (dgClassrooms == null)
            {
                MessageBox.Show("Listeden satır seçin.");
                return;
            }

            var row = dgClassrooms.SelectedItem as DataRowView;
            if (row == null)
            {
                MessageBox.Show("Listeden satır seçin.");
                return;
            }

            string code, name;
            int cap, rows, cols, seatStructure;
            if (!ValidateClassroomInputs(out code, out name, out cap, out rows, out cols, out seatStructure))
                return;

            int id = Convert.ToInt32(row["ClassroomID"]);

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SqlCommand(
                    @"UPDATE Classrooms
                      SET Code=@code, [Name]=@name, Capacity=@cap,
                          [RowCount]=@r, [ColumnCount]=@c, SeatStructure=@seat
                      WHERE ClassroomID=@id AND DepartmentID=@dep", conn))
                {
                    cmd.Parameters.AddWithValue("@code", code);
                    cmd.Parameters.AddWithValue("@name", name);
                    cmd.Parameters.AddWithValue("@cap", cap);
                    cmd.Parameters.AddWithValue("@r", rows);
                    cmd.Parameters.AddWithValue("@c", cols);
                    cmd.Parameters.AddWithValue("@seat", seatStructure);
                    cmd.Parameters.AddWithValue("@id", id);
                    cmd.Parameters.AddWithValue("@dep", _departmentId);
                    cmd.ExecuteNonQuery();
                }
            }

            LoadClassrooms();
            MessageBox.Show("Derslik güncellendi.");
        }

        private void BtnDeleteClassroom_Click(object sender, RoutedEventArgs e)
        {
            if (dgClassrooms == null)
            {
                MessageBox.Show("Listeden satır seçin.");
                return;
            }

            var row = dgClassrooms.SelectedItem as DataRowView;
            if (row == null)
            {
                MessageBox.Show("Listeden satır seçin.");
                return;
            }

            int id = Convert.ToInt32(row["ClassroomID"]);

            if (MessageBox.Show("Silmek istediğinize emin misiniz?", "Onay",
                                MessageBoxButton.YesNo) != MessageBoxResult.Yes)
                return;

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SqlCommand(
                    "DELETE FROM Classrooms WHERE ClassroomID=@id AND DepartmentID=@dep", conn))
                {
                    cmd.Parameters.AddWithValue("@id", id);
                    cmd.Parameters.AddWithValue("@dep", _departmentId);
                    cmd.ExecuteNonQuery();
                }
            }

            LoadClassrooms();
        }

        // =====================================================
        // DERSLER (COURSES) SEKME BLOKU
        // =====================================================

        private void LoadCourses()
        {
            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                string q = @"
SELECT CourseID, DepartmentID, Code, [Name], Instructor, CourseType, ClassLevel
FROM Courses";

                if (_departmentId != 0)
                    q += " WHERE DepartmentID=@dep";

                q += " ORDER BY Code";

                using (var da = new SqlDataAdapter(q, conn))
                {
                    if (_departmentId != 0)
                        da.SelectCommand.Parameters.AddWithValue("@dep", _departmentId);

                    var dt = new DataTable();
                    da.Fill(dt);

                    if (dgCourses != null)
                        dgCourses.ItemsSource = dt.DefaultView;
                }
            }
        }

        // Excel'den ders listesi al, parse et, Courses tablosuna işle / güncelle
        private void BtnLoadCourses_Click(object sender, RoutedEventArgs e)
        {
            var ofd = new OpenFileDialog { Filter = "Excel Dosyası|*.xlsx;*.xls" };
            if (ofd.ShowDialog() != true) return;

            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

            try
            {
                using (var stream = File.Open(ofd.FileName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var reader = ExcelReaderFactory.CreateReader(stream))
                {
                    var ds = reader.AsDataSet();
                    var sheet = ds.Tables[0];

                    // Oluşturacağımız tablo: Code, Name, Instructor, ClassLevel, CourseType
                    DataTable table = new DataTable();
                    table.Columns.Add("Code");
                    table.Columns.Add("Name");
                    table.Columns.Add("Instructor");
                    table.Columns.Add("ClassLevel");
                    table.Columns.Add("CourseType");

                    string currentClass = "";
                    string currentType = "Zorunlu";

                    for (int i = 0; i < sheet.Rows.Count; i++)
                    {
                        string c0 = sheet.Rows[i][0]?.ToString()?.Trim();
                        string c1 = sheet.Rows[i].ItemArray.Length > 1 ? sheet.Rows[i][1]?.ToString()?.Trim() : "";
                        string c2 = sheet.Rows[i].ItemArray.Length > 2 ? sheet.Rows[i][2]?.ToString()?.Trim() : "";

                        if (string.IsNullOrWhiteSpace(c0)) continue;

                        // "1. Sınıf" vb satırlar → ClassLevel ayarla
                        if (c0.IndexOf("Sınıf", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            currentClass = new string(c0.Where(char.IsDigit).ToArray());
                            if (string.IsNullOrEmpty(currentClass))
                                currentClass = "Genel";

                            currentType = "Zorunlu";
                            continue;
                        }

                        // "Seçmeli / Seçimlik" başlıklarına denk geldik
                        if (c0.ToUpper().Contains("SEÇ"))
                        {
                            currentType = "Seçmeli";
                            continue;
                        }

                        // "DERS KODU" başlığı ise atla
                        if (c0.ToUpper().Contains("DERS KOD"))
                            continue;

                        // gerçek ders satırı
                        if (!string.IsNullOrEmpty(c0) && !string.IsNullOrEmpty(c1))
                        {
                            table.Rows.Add(c0, c1, c2, currentClass, currentType);
                        }
                    }

                    if (dgCourses != null)
                        dgCourses.ItemsSource = table.DefaultView;

                    using (var conn = new SqlConnection(_connectionString))
                    {
                        conn.Open();
                        using (var tx = conn.BeginTransaction())
                        {
                            try
                            {
                                foreach (DataRow r in table.Rows)
                                {
                                    string code = r["Code"]?.ToString();
                                    string name = r["Name"]?.ToString();
                                    string ins = r["Instructor"]?.ToString();
                                    string cls = r["ClassLevel"]?.ToString();
                                    string type = r["CourseType"]?.ToString();

                                    if (string.IsNullOrWhiteSpace(code)) continue;

                                    // varsa CourseID çek
                                    int? id = null;
                                    using (var chk = new SqlCommand(
                                        "SELECT CourseID FROM Courses WHERE DepartmentID=@dep AND Code=@code",
                                        conn, tx))
                                    {
                                        chk.Parameters.AddWithValue("@dep", _departmentId);
                                        chk.Parameters.AddWithValue("@code", code);
                                        object o = chk.ExecuteScalar();
                                        if (o != null) id = Convert.ToInt32(o);
                                    }

                                    int clsInt = 0;
                                    int.TryParse(cls, out clsInt);

                                    if (id == null)
                                    {
                                        using (var insCmd = new SqlCommand(
                                            @"INSERT INTO Courses
                                              (DepartmentID, Code, [Name], Instructor, CourseType, ClassLevel)
                                              VALUES(@dep,@code,@name,@ins,@type,@cls)",
                                            conn, tx))
                                        {
                                            insCmd.Parameters.AddWithValue("@dep", _departmentId);
                                            insCmd.Parameters.AddWithValue("@code", code);
                                            insCmd.Parameters.AddWithValue("@name",
                                                (object)name ?? DBNull.Value);
                                            insCmd.Parameters.AddWithValue("@ins",
                                                (object)ins ?? DBNull.Value);
                                            insCmd.Parameters.AddWithValue("@type",
                                                (object)type ?? DBNull.Value);
                                            insCmd.Parameters.AddWithValue("@cls", clsInt);
                                            insCmd.ExecuteNonQuery();
                                        }
                                    }
                                    else
                                    {
                                        using (var upd = new SqlCommand(
                                            @"UPDATE Courses
                                              SET [Name]=@name,
                                                  Instructor=@ins,
                                                  CourseType=@type,
                                                  ClassLevel=@cls
                                              WHERE CourseID=@id",
                                            conn, tx))
                                        {
                                            upd.Parameters.AddWithValue("@name",
                                                (object)name ?? DBNull.Value);
                                            upd.Parameters.AddWithValue("@ins",
                                                (object)ins ?? DBNull.Value);
                                            upd.Parameters.AddWithValue("@type",
                                                (object)type ?? DBNull.Value);
                                            upd.Parameters.AddWithValue("@cls", clsInt);
                                            upd.Parameters.AddWithValue("@id", id.Value);
                                            upd.ExecuteNonQuery();
                                        }
                                    }
                                }

                                tx.Commit();

                                LoadCourses();
                                MessageBox.Show("Ders listesi oluşturuldu / güncellendi.");

                                EnsureSchedulerAvailability();
                                LoadCoursesForSelection();
                            }
                            catch (Exception exTx)
                            {
                                tx.Rollback();
                                MessageBox.Show("Ders yükleme hatası: " + exTx.Message);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Excel okunurken hata: " + ex.Message);
            }
        }

        private void DgCourses_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            _selectedCourseId = null;
            if (dgCourses == null)
            {
                if (dgStudentsInCourse != null)
                    dgStudentsInCourse.ItemsSource = null;
                return;
            }

            var row = dgCourses.SelectedItem as DataRowView;
            if (row == null)
            {
                if (dgStudentsInCourse != null)
                    dgStudentsInCourse.ItemsSource = null;
                return;
            }

            if (!row.DataView.Table.Columns.Contains("CourseID"))
                return;

            _selectedCourseId = Convert.ToInt32(row["CourseID"]);
            LoadCourseStudents(_selectedCourseId.Value);
        }

        // seçilen derse kayıtlı öğrencileri getir
        private void LoadCourseStudents(int courseId)
        {
            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                string q = @"
SELECT s.StudentNo, s.[Name]
FROM StudentCourses sc
JOIN Students s ON s.StudentID = sc.StudentID
WHERE sc.CourseID=@cid
ORDER BY s.StudentNo";

                using (var da = new SqlDataAdapter(q, conn))
                {
                    da.SelectCommand.Parameters.AddWithValue("@cid", courseId);

                    var dt = new DataTable();
                    da.Fill(dt);

                    if (dgStudentsInCourse != null)
                        dgStudentsInCourse.ItemsSource = dt.DefaultView;
                }
            }
        }

        // =====================================================
        // ÖĞRENCİLER (STUDENTS) SEKME BLOKU
        // =====================================================

        private void BtnLoadStudents_Click(object sender, RoutedEventArgs e)
        {
            var ofd = new OpenFileDialog
            {
                Filter = "Excel Dosyası|*.xlsx;*.xls",
                Title = "Öğrenci Excel'i Seç"
            };
            if (ofd.ShowDialog() != true) return;

            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

            try
            {
                using (var stream = File.Open(ofd.FileName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var reader = ExcelReaderFactory.CreateReader(stream))
                {
                    var ds = reader.AsDataSet();
                    var sheet = ds.Tables[0];

                    // 0=Öğrenci No, 1=Ad Soyad, 2=Sınıf, 3=Ders Kodu
                    var preview = new DataTable();
                    preview.Columns.Add("StudentNo", typeof(string));
                    preview.Columns.Add("Name", typeof(string));
                    preview.Columns.Add("ClassLevel", typeof(int));
                    preview.Columns.Add("CourseCode", typeof(string));

                    // satır 0 başlık kabul edilip 1'den başlanıyor
                    for (int i = 1; i < sheet.Rows.Count; i++)
                    {
                        var cells = sheet.Rows[i].ItemArray;
                        if (cells.Length < 4) continue;

                        string no = cells[0]?.ToString()?.Trim();
                        string name = cells[1]?.ToString()?.Trim();
                        int cls = ToInt(cells[2]);
                        string code = cells[3]?.ToString()?.Trim();

                        if (string.IsNullOrWhiteSpace(no) || string.IsNullOrWhiteSpace(code))
                            continue;

                        preview.Rows.Add(no, name, cls, code);
                    }

                    _studentsRaw = preview;

                    if (dgStudentsPreview != null)
                        dgStudentsPreview.ItemsSource = preview.DefaultView;

                    if (txtStudentLoadInfo != null)
                        txtStudentLoadInfo.Text = $"{preview.Rows.Count} öğrenci satırı yüklendi.";

                    MessageBox.Show($"{preview.Rows.Count} öğrenci verisi başarıyla okundu. Kaydetmek için 'Veritabanına Kaydet' butonuna basın.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Excel okunurken hata: " + ex.Message);
            }
        }

        private void BtnSaveStudents_Click(object sender, RoutedEventArgs e)
        {
            if (_studentsRaw == null || _studentsRaw.Rows.Count == 0)
            {
                MessageBox.Show("Önce Excel'den öğrencileri yükleyin.");
                return;
            }

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                {
                    try
                    {
                        foreach (DataRow r in _studentsRaw.Rows)
                        {
                            string studentNo = r["StudentNo"].ToString();
                            string name = r["Name"].ToString();
                            int cls;
                            int.TryParse(r["ClassLevel"].ToString(), out cls);
                            string code = r["CourseCode"].ToString();

                            if (string.IsNullOrWhiteSpace(studentNo) || string.IsNullOrWhiteSpace(code))
                                continue;

                            // Öğrenciyi upsert et
                            int studentId;
                            using (var chk = new SqlCommand(
                                "SELECT StudentID FROM Students WHERE StudentNo=@no",
                                conn, tx))
                            {
                                chk.Parameters.AddWithValue("@no", studentNo);
                                object o = chk.ExecuteScalar();

                                if (o != null)
                                {
                                    studentId = Convert.ToInt32(o);
                                    using (var upd = new SqlCommand(
                                        "UPDATE Students SET [Name]=@n, ClassLevel=@c, DepartmentID=@dep WHERE StudentID=@id",
                                        conn, tx))
                                    {
                                        upd.Parameters.AddWithValue("@n", (object)name ?? DBNull.Value);
                                        upd.Parameters.AddWithValue("@c", cls);
                                        upd.Parameters.AddWithValue("@dep", _departmentId);
                                        upd.Parameters.AddWithValue("@id", studentId);
                                        upd.ExecuteNonQuery();
                                    }
                                }
                                else
                                {
                                    using (var ins = new SqlCommand(
                                        @"INSERT INTO Students(StudentNo, [Name], ClassLevel, DepartmentID)
                                          VALUES(@no,@n,@c,@dep);
                                          SELECT CAST(SCOPE_IDENTITY() AS INT);",
                                        conn, tx))
                                    {
                                        ins.Parameters.AddWithValue("@no", studentNo);
                                        ins.Parameters.AddWithValue("@n", (object)name ?? DBNull.Value);
                                        ins.Parameters.AddWithValue("@c", cls);
                                        ins.Parameters.AddWithValue("@dep", _departmentId);
                                        studentId = (int)ins.ExecuteScalar();
                                    }
                                }
                            }

                            // CourseID bul
                            int courseId;
                            using (var getCourse = new SqlCommand(
                                "SELECT CourseID FROM Courses WHERE Code=@code AND DepartmentID=@dep",
                                conn, tx))
                            {
                                getCourse.Parameters.AddWithValue("@code", code);
                                getCourse.Parameters.AddWithValue("@dep", _departmentId);
                                object oc = getCourse.ExecuteScalar();
                                if (oc == null)
                                    throw new Exception("Ders bulunamadı: " + code +
                                        ". Önce ders listesini yükleyin.");

                                courseId = Convert.ToInt32(oc);
                            }

                            // StudentCourses upsert
                            using (var chkMap = new SqlCommand(
                                "SELECT COUNT(*) FROM StudentCourses WHERE StudentID=@sid AND CourseID=@cid",
                                conn, tx))
                            {
                                chkMap.Parameters.AddWithValue("@sid", studentId);
                                chkMap.Parameters.AddWithValue("@cid", courseId);
                                int exists = (int)chkMap.ExecuteScalar();
                                if (exists == 0)
                                {
                                    using (var insMap = new SqlCommand(
                                        "INSERT INTO StudentCourses(StudentID, CourseID) VALUES(@sid,@cid)",
                                        conn, tx))
                                    {
                                        insMap.Parameters.AddWithValue("@sid", studentId);
                                        insMap.Parameters.AddWithValue("@cid", courseId);
                                        insMap.ExecuteNonQuery();
                                    }
                                }
                            }
                        }

                        tx.Commit();
                        MessageBox.Show("Öğrenci listesi başarıyla kaydedildi.");

                        SafeSetVisibility(tabExamScheduler, Visibility.Visible);
                        EnsureSchedulerAvailability();
                    }
                    catch (Exception exTx)
                    {
                        tx.Rollback();
                        MessageBox.Show("Kayıt hatası: " + exTx.Message);
                    }
                }
            }
        }

        // Admin görünümü için: tüm öğrencileri doğrudan DB'den yükle
        private void LoadAllStudentsFromDatabase()
        {
            try
            {
                using (var conn = new SqlConnection(_connectionString))
                {
                    conn.Open();

                    string q = @"
SELECT 
    s.StudentID,
    s.StudentNo,
    s.[Name],
    s.ClassLevel,
    d.DepartmentID
FROM Students s
LEFT JOIN Departments d ON s.DepartmentID = d.DepartmentID
ORDER BY d.DepartmentID, s.StudentNo";

                    var da = new SqlDataAdapter(q, conn);
                    var dt = new DataTable();
                    da.Fill(dt);

                    if (dgStudentsPreview != null)
                        dgStudentsPreview.ItemsSource = dt.DefaultView;

                    if (txtStudentLoadInfo != null)
                        txtStudentLoadInfo.Text = $"Toplam {dt.Rows.Count} öğrenci yüklendi (tüm bölümler).";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Öğrenci listesi yüklenemedi: " + ex.Message);
            }
        }

        private void BtnFindStudent_Click(object sender, RoutedEventArgs e)
        {
            string no = txtFindStudentNo == null ? null :
                        (txtFindStudentNo.Text ?? "").Trim();

            if (string.IsNullOrWhiteSpace(no)) return;

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();

                int? sid = null;
                string name = null;
                int cls = 0;

                using (var cmd = new SqlCommand(
                    "SELECT TOP 1 StudentID, [Name], ClassLevel FROM Students WHERE StudentNo=@no",
                    conn))
                {
                    cmd.Parameters.AddWithValue("@no", no);
                    using (var rd = cmd.ExecuteReader())
                    {
                        if (rd.Read())
                        {
                            sid = rd.GetInt32(0);
                            name = rd.IsDBNull(1) ? "" : rd.GetString(1);
                            cls = rd.IsDBNull(2) ? 0 : rd.GetInt32(2);
                        }
                    }
                }

                if (!sid.HasValue)
                {
                    if (txtFoundStudent != null)
                        txtFoundStudent.Text = "Öğrenci bulunamadı.";
                    if (dgFoundStudentCourses != null)
                        dgFoundStudentCourses.ItemsSource = null;
                    return;
                }

                if (txtFoundStudent != null)
                    txtFoundStudent.Text = no + " — " + name + " (Sınıf: " + cls + ")";

                var dt = new DataTable();
                using (var da = new SqlDataAdapter(
                    @"SELECT c.Code AS CourseCode, c.[Name] AS CourseName
                      FROM StudentCourses sc
                      JOIN Courses c ON c.CourseID = sc.CourseID
                      WHERE sc.StudentID=@sid
                      ORDER BY c.Code",
                    conn))
                {
                    da.SelectCommand.Parameters.AddWithValue("@sid", sid.Value);
                    da.Fill(dt);
                }

                if (dgFoundStudentCourses != null)
                    dgFoundStudentCourses.ItemsSource = dt.DefaultView;
            }
        }

        // =====================================================
        // SINAV PROGRAMI SEKME BLOKU (SchedulerEngine ile)
        // =====================================================

        private void EnsureSchedulerAvailability()
        {
            try
            {
                int courseCount = 0, studentCount = 0, enrollmentCount = 0;

                using (var con = new SqlConnection(_connectionString))
                {
                    con.Open();

                    using (var cmd = new SqlCommand(
                        "SELECT COUNT(*) FROM Courses WHERE DepartmentID=@dep", con))
                    {
                        cmd.Parameters.AddWithValue("@dep", _departmentId);
                        courseCount = Convert.ToInt32(cmd.ExecuteScalar());
                    }

                    using (var cmd = new SqlCommand(
                        "SELECT COUNT(*) FROM Students WHERE DepartmentID=@dep", con))
                    {
                        cmd.Parameters.AddWithValue("@dep", _departmentId);
                        studentCount = Convert.ToInt32(cmd.ExecuteScalar());
                    }

                    using (var cmd = new SqlCommand(@"
                        SELECT COUNT(*) 
                        FROM StudentCourses sc
                        INNER JOIN Courses c ON c.CourseID = sc.CourseID
                        WHERE c.DepartmentID=@dep", con))
                    {
                        cmd.Parameters.AddWithValue("@dep", _departmentId);
                        enrollmentCount = Convert.ToInt32(cmd.ExecuteScalar());
                    }
                }

                bool ready = (courseCount > 0) && (studentCount > 0) && (enrollmentCount > 0);

                SafeSetVisibility(tabExamScheduler, ready ? Visibility.Visible : Visibility.Collapsed);

                if (lblSchedulerStatus != null)
                {
                    lblSchedulerStatus.Text = ready
                        ? "Hazır: Sınav programını oluşturabilirsiniz."
                        : "Önce ders ve öğrenci listelerini (ve kayıtlarını) yükleyip kaydedin.";
                }
            }
            catch (Exception ex)
            {
                SafeSetVisibility(tabExamScheduler, Visibility.Collapsed);
                if (lblSchedulerStatus != null)
                    lblSchedulerStatus.Text = "Durum kontrolünde hata: " + ex.Message;
            }
        }

        private void LoadCoursesForSelection()
        {
            try
            {
                var list = new List<CourseSelectable>();

                using (SqlConnection conn = new SqlConnection(_connectionString))
                {
                    conn.Open();
                    string q = "SELECT Code, Name FROM Courses WHERE DepartmentID=@DeptID ORDER BY Name";
                    using (SqlCommand cmd = new SqlCommand(q, conn))
                    {
                        cmd.Parameters.AddWithValue("@DeptID", _departmentId);
                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            while (dr.Read())
                            {
                                list.Add(new CourseSelectable
                                {
                                    Code = dr["Code"]?.ToString(),
                                    Name = dr["Name"]?.ToString(),
                                    IsIncluded = true
                                });
                            }
                        }
                    }
                }

                if (lbCourses != null)
                    lbCourses.ItemsSource = list;

                if (ders_ozel_sure != null)
                    ders_ozel_sure.ItemsSource = list;

                // Artık olmayan derslere ait özel süre kayıtlarını temizle
                var aktifKodlar = list
                    .Select(c => c.Code)
                    .ToHashSet(StringComparer.OrdinalIgnoreCase);

                foreach (var key in _durationOverrides.Keys.ToList())
                {
                    if (!aktifKodlar.Contains(key))
                        _durationOverrides.Remove(key);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ders seçim listesi yüklenemedi: " + ex.Message);
            }
        }

        private void BtnAddExceptionDuration_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (ders_ozel_sure == null || ders_ozel_sure.SelectedItem == null)
                {
                    MessageBox.Show("Lütfen bir ders seçin.");
                    return;
                }

                // SelectedValuePath XAML'de ayarlı değilse SelectedValue null olabilir,
                // o yüzden güvenli çekelim
                string selectedCode =
                    (ders_ozel_sure.SelectedValue ??
                     ((CourseSelectable)ders_ozel_sure.SelectedItem).Code)?.ToString();

                string selectedName = ((CourseSelectable)ders_ozel_sure.SelectedItem).Name;

                if (!int.TryParse(tbSpecialDuration?.Text, out int minutes) || minutes <= 0)
                {
                    MessageBox.Show("Geçerli bir dakika değeri girin.");
                    return;
                }

                if (!string.IsNullOrWhiteSpace(selectedCode))
                {
                    _durationOverrides[selectedCode] = minutes;
                    MessageBox.Show($"{selectedName} için özel süre {minutes} dk olarak ayarlandı.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("İstisna süresi eklenemedi: " + ex.Message);
            }
        }

        private void BtnProgramOlustur_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (dpStartDate?.SelectedDate == null || dpEndDate?.SelectedDate == null)
                {
                    MessageBox.Show("Lütfen başlangıç ve bitiş tarihini seçin.");
                    return;
                }
                if (dpStartDate.SelectedDate > dpEndDate.SelectedDate)
                {
                    MessageBox.Show("Başlangıç tarihi, bitiş tarihinden büyük olamaz.");
                    return;
                }

                if (!int.TryParse(tbDefaultDuration?.Text, out int defaultMin) || defaultMin <= 0)
                {
                    MessageBox.Show("Varsayılan sınav süresi (dk) geçerli değil.");
                    return;
                }

                if (!int.TryParse(tbBreakTime?.Text, out int breakMin) || breakMin < 15)
                {
                    MessageBox.Show("Bekleme süresi (dk) en az 15 olmalıdır.");
                    return;
                }

                if (cbExamType == null || cbExamType.SelectedItem == null)
                {
                    MessageBox.Show("Lütfen sınav türünü seçin.");
                    return;
                }

                // Hangi dersler hariç?
                var exclude = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int includeCount = 0, totalCount = 0;

                if (lbCourses?.ItemsSource is IEnumerable<CourseSelectable> src)
                {
                    foreach (var c in src)
                    {
                        if (string.IsNullOrWhiteSpace(c?.Code)) continue;
                        totalCount++;

                        if (c.IsIncluded)
                        {
                            includeCount++;
                        }
                        else
                        {
                            exclude.Add(c.Code.Trim().ToUpperInvariant());
                        }
                    }
                }

                // Eğer listedeki hiçbir ders seçili değilse (hepsi unchecked),
                // bu durumda hepsini dahil et.
                if (totalCount > 0 && includeCount == 0)
                    exclude.Clear();

                var kisit = new KisitAyarlari
                {
                    BaslangicTarihi = dpStartDate.SelectedDate.Value,
                    BitisTarihi = dpEndDate.SelectedDate.Value,
                    CumartesiDahilDegil = (chkSaturday?.IsChecked == true),
                    PazarDahilDegil = (chkSunday?.IsChecked == true),
                    SinavTuru = ((ComboBoxItem)cbExamType.SelectedItem).Content.ToString(),
                    VarsayilanSure = defaultMin,
                    BeklemeSuresi = breakMin,
                    CakismaOlmasin = (dersCakismasi?.IsChecked == true),
                    HaricDersKodlari = exclude,
                    DersSureIstisnalari = new Dictionary<string, int>(_durationOverrides,
                                              StringComparer.OrdinalIgnoreCase),
                    DengeliGunDagitimi = true
                };

                // Artık SchedulerEngine.GenerateSchedule hem DB'ye kaydediyor,
                // hem çakışma PDF'i üretiyor (CakismaOlmasin=false ise).
                var program = SchedulerEngine.GenerateSchedule(_connectionString, _departmentId, kisit);

                if (dgExamSchedule != null)
                    dgExamSchedule.ItemsSource = program;

                // Oturma planı sekmesine sınavları yükle
                if (program != null && program.Any())
                {
                    LoadExamsForSeatingFromSchedule();
                    SafeSetVisibility(tabSeating, Visibility.Visible);
                }

                // Raporlama: planlanamayan dersler
                int planlanan = program?.Count ?? 0;

                var plannedCodes = new HashSet<string>(
                    program?.Select(p => p.DersKodu) ?? Enumerable.Empty<string>(),
                    StringComparer.OrdinalIgnoreCase);

                var notPlanned = new List<string>();

                if (lbCourses?.ItemsSource is IEnumerable<CourseSelectable> allCourses)
                {
                    foreach (var c in allCourses)
                    {
                        if (c.IsIncluded &&
                            !string.IsNullOrWhiteSpace(c.Code) &&
                            !plannedCodes.Contains(c.Code))
                        {
                            notPlanned.Add(c.Code);
                        }
                    }
                }

                if (planlanan == 0)
                {
                    MessageBox.Show(
                        "Belirtilen aralık/kısıtlarla uygun sınav bulunamadı veya ders yok.\n\n" +
                        "Kontrol önerileri:\n" +
                        "• Tarih aralığı ve gün kısıtları (Cumartesi/Pazar)\n" +
                        "• Saat penceresi (09:00–21:00) ve sınavlar arası ≥15 dk boşluk\n" +
                        "• Uygun derslik kapasitesi kombinasyonu",
                        "Bilgilendirme", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else
                {
                    if (notPlanned.Count > 0)
                    {
                        MessageBox.Show(
                            $"Planlanamayan ders sayısı: {notPlanned.Count}\n" +
                            $"Örnek: {string.Join(", ", notPlanned.Take(15))}" +
                            $"{(notPlanned.Count > 15 ? ", ..." : "")}",
                            "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                    else
                    {
                        MessageBox.Show("Sınav programı oluşturuldu.");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Program oluşturulamadı: " + ex.Message);
                if (dgExamSchedule != null)
                    dgExamSchedule.ItemsSource = null;
            }
        }

        // Tarih/saat biçimleyiciler (Excel export için)
        private static string TryFormatDate(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return "";
            if (DateTime.TryParse(input, out var dt))
                return dt.ToString("dd.MM.yyyy");
            return input;
        }

        private static string TryFormatTime(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return "";
            if (DateTime.TryParse(input, out var dt))
                return dt.ToString("HH:mm");

            var cleaned = input.Replace('.', ':').Trim();
            if (TimeSpan.TryParse(cleaned, out var ts))
                return new DateTime(1, 1, 1, ts.Hours, ts.Minutes, 0).ToString("HH:mm");

            return input;
        }

        private void BtnExcelAktar_Click(object sender, RoutedEventArgs e)
        {
            var enumerable = dgExamSchedule?.ItemsSource as System.Collections.IEnumerable;
            if (enumerable == null)
            {
                MessageBox.Show("Önce bir sınav programı oluşturmalısınız.");
                return;
            }

            var list = new List<SinavKaydi>();
            foreach (var it in enumerable)
                if (it is SinavKaydi sk)
                    list.Add(sk);

            if (list.Count == 0)
            {
                MessageBox.Show("Dışa aktarılacak kayıt bulunamadı.");
                return;
            }

            var sfd = new SaveFileDialog
            {
                Filter = "Excel Dosyası (*.xlsx)|*.xlsx",
                FileName = "SinavProgrami.xlsx"
            };
            if (sfd.ShowDialog() != true) return;

            try
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add("Sınav Programı");

                    string[] headers = {
                        "Ders Kodu","Ders Adı","Sınav Türü",
                        "Tarih","Başlangıç","Bitiş",
                        "Derslik 1","Derslik 2","Derslik 3","Derslik 4"
                    };

                    for (int i = 0; i < headers.Length; i++)
                        ws.Cell(1, i + 1).Value = headers[i];

                    int row = 2;
                    foreach (var k in list)
                    {
                        var derslikler = (k.Derslik ?? "")
                            .Split(new[] { '+', ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                            .Select(x => x.Replace("⚠", "").Trim())
                            .ToList();

                        while (derslikler.Count < 4)
                            derslikler.Add("");

                        ws.Cell(row, 1).Value = k.DersKodu;
                        ws.Cell(row, 2).Value = k.DersAdi;
                        ws.Cell(row, 3).Value = k.SinavTuru;
                        ws.Cell(row, 4).Value = TryFormatDate(k.Tarih);
                        ws.Cell(row, 5).Value = TryFormatTime(k.Baslangic);
                        ws.Cell(row, 6).Value = TryFormatTime(k.Bitis);
                        ws.Cell(row, 7).Value = derslikler[0];
                        ws.Cell(row, 8).Value = derslikler[1];
                        ws.Cell(row, 9).Value = derslikler[2];
                        ws.Cell(row, 10).Value = derslikler[3];
                        row++;
                    }

                    ws.Columns().AdjustToContents();
                    wb.SaveAs(sfd.FileName);
                }

                MessageBox.Show("Excel dosyası başarıyla kaydedildi.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Excel hatası: " + ex.Message);
            }
        }

        // =====================================================
        // OTURMA PLANI SEKME BLOKU
        // =====================================================

        private static List<string> SplitRoomCodes(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
                return new List<string>();

            var clean = raw.Replace("⚠", "");
            return clean
                .Split(new[] { '+', ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(x => x.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();
        }

        private List<(int ClassroomID, string Code, int Rows, int Cols, int Capacity)>
        FetchRoomsByCodes(IEnumerable<string> codes)
        {
            var res = new List<(int, string, int, int, int)>();
            if (codes == null) return res;

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                foreach (var code in codes)
                {
                    using (var cmd = new SqlCommand(@"
SELECT ClassroomID, Code, [RowCount], [ColumnCount], Capacity
FROM Classrooms
WHERE DepartmentID=@dep AND Code=@code", conn))
                    {
                        cmd.Parameters.AddWithValue("@dep", _departmentId);
                        cmd.Parameters.AddWithValue("@code", code);

                        using (var rd = cmd.ExecuteReader())
                        {
                            if (rd.Read())
                            {
                                res.Add((
                                    rd.GetInt32(0),
                                    rd.GetString(1),
                                    rd.IsDBNull(2) ? 1 : rd.GetInt32(2),
                                    rd.IsDBNull(3) ? 1 : rd.GetInt32(3),
                                    rd.IsDBNull(4) ? 0 : rd.GetInt32(4)
                                ));
                            }
                        }
                    }
                }
            }

            return res;
        }

        private List<(string No, string Name)> FetchStudentsOfCourse(string courseCode)
        {
            var list = new List<(string, string)>();

            using (var conn = new SqlConnection(_connectionString))
            {
                conn.Open();
                using (var cmd = new SqlCommand(@"
SELECT s.StudentNo, s.[Name]
FROM StudentCourses sc
JOIN Courses c ON c.CourseID = sc.CourseID
JOIN Students s ON s.StudentID = sc.StudentID
WHERE c.DepartmentID=@dep AND c.Code=@code
ORDER BY s.StudentNo", conn))
                {
                    cmd.Parameters.AddWithValue("@dep", _departmentId);
                    cmd.Parameters.AddWithValue("@code", courseCode);

                    using (var rd = cmd.ExecuteReader())
                    {
                        while (rd.Read())
                        {
                            string no = rd.IsDBNull(0) ? "" : rd.GetString(0);
                            string nm = rd.IsDBNull(1) ? "" : rd.GetString(1);
                            list.Add((no, nm));
                        }
                    }
                }
            }

            return list;
        }

        private void LoadExamsForSeatingFromSchedule()
        {
            if (dgExams == null) return;

            var list = new List<ExamListItem>();

            if (dgExamSchedule?.ItemsSource is System.Collections.IEnumerable src)
            {
                foreach (var it in src)
                {
                    if (it is SinavKaydi e)
                    {
                        var roomCodes = SplitRoomCodes(e.Derslik);
                        var rooms = FetchRoomsByCodes(roomCodes);

                        var students = FetchStudentsOfCourse(e.DersKodu);

                        list.Add(new ExamListItem
                        {
                            DersKodu = e.DersKodu,
                            DersAdi = e.DersAdi,
                            Tarih = e.Tarih,
                            Baslangic = e.Baslangic,
                            Bitis = e.Bitis,
                            DerslikHam = e.Derslik,
                            Rooms = rooms,
                            StudentCount = students.Count
                        });
                    }
                }
            }

            dgExams.ItemsSource = list;
        }

        private void DgExams_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (dgExams == null || oturmaPlani == null) return;

            var item = dgExams.SelectedItem as ExamListItem;
            if (item == null)
            {
                oturmaPlani.ItemsSource = null;
                _currentSeating.Clear();
                return;
            }

            OturmaPlaniniCiz(item);
        }

        private void OturmaPlaniniCiz(ExamListItem exam)
        {
            _currentSeating = new List<SeatSlot>();
            _currentExamTitleForPdf =
                $"{exam.Tarih} {exam.Baslangic}-{exam.Bitis} • {exam.DersKodu} {exam.DersAdi}";

            var students = FetchStudentsOfCourse(exam.DersKodu);
            var studentQueue = new Queue<(string No, string Name)>(students);

            foreach (var room in exam.Rooms)
            {
                int rows = Math.Max(1, room.Rows);
                int cols = Math.Max(1, room.Cols);
                int limit = rows * cols;

                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        if (_currentSeating.Count >= students.Count)
                            break;

                        string seatLabel = $"{room.Code} {r}.Sıra - {c}.Sütun";
                        string display = "";

                        if (studentQueue.Count > 0 && _currentSeating.Count < limit)
                        {
                            var st = studentQueue.Dequeue();
                            display = string.IsNullOrWhiteSpace(st.No)
                                ? st.Name
                                : $"{st.No} - {st.Name}";
                        }

                        _currentSeating.Add(new SeatSlot
                        {
                            SeatLabel = seatLabel,
                            StudentName = display
                        });
                    }
                }
            }

            oturmaPlani.ItemsSource = _currentSeating;

            if (_currentSeating.Count < students.Count)
            {
                int kalan = students.Count - _currentSeating.Count;
                MessageBox.Show(
                    $"Koltuk sayısı yetersiz. {kalan} öğrenci yerleşemedi.\n" +
                    "Lütfen daha fazla derslik ekleyin ya da salon kapasitesini artırın.",
                    "Kapasite Yetersiz",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
        }

        private void BtnLoadExamsFromExcel_Click(object sender, RoutedEventArgs e)
        {
            // Biz zaten programdan okuyup dgExams'e basıyoruz
            LoadExamsForSeatingFromSchedule();
            MessageBox.Show("Mevcut programdan sınavlar yüklendi.");
        }

        private void BtnExportSeatingPDF_Click(object sender, RoutedEventArgs e)
        {
            if (_currentSeating == null || _currentSeating.Count == 0)
            {
                MessageBox.Show("Önce soldan bir sınav seçin.");
                return;
            }

            try
            {
                var sfd = new SaveFileDialog
                {
                    Filter = "PDF Dosyası|*.pdf",
                    FileName = "OturmaPlani.pdf"
                };
                if (sfd.ShowDialog() != true) return;

                var doc = new Document(PageSize.A4, 36, 36, 36, 36);
                using (var fs = new FileStream(sfd.FileName, FileMode.Create))
                {
                    PdfWriter.GetInstance(doc, fs);
                    doc.Open();

                    var titleFont = FontFactory.GetFont(FontFactory.HELVETICA_BOLD, 14);
                    var cellFont = FontFactory.GetFont(FontFactory.HELVETICA, 10);

                    // --- ÇAKIŞMA ÇÖZÜMÜ: PdfParagraph alias'ı kullanılıyor ---
                    var p = new PdfParagraph(_currentExamTitleForPdf + "\n\n", titleFont)
                    {
                        Alignment = Element.ALIGN_CENTER
                    };
                    doc.Add(p);

                    var table = new PdfPTable(2) { WidthPercentage = 100 };
                    table.SetWidths(new float[] { 1.2f, 3f });

                    foreach (var s in _currentSeating)
                    {
                        var seat = new PdfPCell(new Phrase(s.SeatLabel, cellFont))
                        {
                            Padding = 5,
                            BorderWidth = 0.5f
                        };
                        var stu = new PdfPCell(new Phrase(
                            string.IsNullOrWhiteSpace(s.StudentName) ? "-" : s.StudentName,
                            cellFont))
                        {
                            Padding = 5,
                            BorderWidth = 0.5f
                        };

                        table.AddCell(seat);
                        table.AddCell(stu);
                    }

                    doc.Add(table);
                    doc.Close();
                }

                MessageBox.Show("PDF kaydedildi.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("PDF oluşturulamadı: " + ex.Message);
            }
        }

        // =====================================================
        // YARDIMCI
        // =====================================================

        private static void SafeSetVisibility(object maybeTab, Visibility v)
        {
            if (maybeTab is FrameworkElement fe)
                fe.Visibility = v;
        }

        private static void SafeClear(params TextBox[] tbs)
        {
            foreach (var tb in tbs)
                tb?.Clear();
        }

        private void TabControl_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            // şimdilik boş
        }
    }
}
