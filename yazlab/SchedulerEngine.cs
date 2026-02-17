using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Windows;
using System.IO;
// iTextSharp alias'ları — WPF Paragraph ile çakışmayı önlemek için
using IText = iTextSharp.text;
using ITextPdf = iTextSharp.text.pdf;
// İstersen WPF Paragraph'ı kullanmaya devam edebilirsin; alias çakışmayı önler
using System.Windows.Documents;
using System.Xml.Linq;

namespace yazlab.Scheduling
{
    // ===================== MODELLER =====================
    public sealed class KisitAyarlari
    {
        public DateTime BaslangicTarihi { get; set; }
        public DateTime BitisTarihi { get; set; }

        public bool CumartesiDahilDegil { get; set; }
        public bool PazarDahilDegil { get; set; }

        public string SinavTuru { get; set; } = "Vize"; // DEFAULT
        public int VarsayilanSure { get; set; } = 75;    // dk
        public int BeklemeSuresi { get; set; } = 15;     // dk (min 15 dk ara kuralı)

        public bool CakismaOlmasin { get; set; } = true; // öğrencide çakışma engellensin mi
        public bool DengeliGunDagitimi { get; set; } = true; // round-robin
        public bool ForceScheduleAll { get; set; } = true;   // yer bulamazsa bile bir yere zorla koy
        public HashSet<string> HaricDersKodlari { get; set; } =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public Dictionary<string, int> DersSureIstisnalari { get; set; } =
            new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        // sınav yapılabilecek saat aralığı (günlük pencere)
        public TimeSpan GunBaslangic { get; set; } = new TimeSpan(9, 0, 0);
        public TimeSpan GunBitis { get; set; } = new TimeSpan(21, 0, 0);
    }

    public sealed class SinavKaydi
    {
        public string DersKodu { get; set; }
        public string DersAdi { get; set; }
        public string SinavTuru { get; set; }
        public string Tarih { get; set; }      // "dd.MM.yyyy"
        public string Baslangic { get; set; }  // "HH:mm"
        public string Bitis { get; set; }      // "HH:mm"
        public string Derslik { get; set; }    // "B102 + B103"
    }

    internal sealed class CourseInfo
    {
        public int CourseID;
        public string Code;
        public string Name;
        public int EnrollmentCount;
        public HashSet<int> StudentIDs = new HashSet<int>();
        public int DurationMin;
        public int ClassLevel; // 🆕 aynı sınıf (1. sınıf / 2. sınıf vs) dağıtım kuralı için
    }

    internal sealed class ClassroomInfo
    {
        public int ClassroomID;
        public string Code;
        public int Capacity;
    }

    internal sealed class Placement
    {
        public int CourseID;
        public DateTime Day;
        public TimeSpan Start;
        public TimeSpan End;

        public List<int> RoomIds = new List<int>();   // hangi derslik(ler)
        public string RoomCodes;                      // "B102 + B103"
        public HashSet<int> StudentIDs;
    }

    // ===================== MOTOR =====================
    public static class SchedulerEngine
    {
        public static List<SinavKaydi> GenerateSchedule(
            string connectionString,
            int departmentId,
            KisitAyarlari k)
        {
            var result = new List<SinavKaydi>();

            // 1) sınıfları çek
            var classes = LoadClassrooms(connectionString, departmentId);

            // 2) dersleri + öğrencilerini çek
            var courses = LoadCoursesWithStudents(connectionString, departmentId, k);

            // 3) tarih aralığını çıkar
            var days = BuildWorkDays(k.BaslangicTarihi, k.BitisTarihi,
                                     k.CumartesiDahilDegil, k.PazarDahilDegil);
            if (days.Count == 0)
                return new List<SinavKaydi>();

            // 4) planlama listesi: en kalabalık dersten başla
            var placements = new List<Placement>();
            var planList = courses.OrderByDescending(x => x.EnrollmentCount).ToList();

            // hızlı lookup için
            var byId = planList.ToDictionary(x => x.CourseID, x => x);

            int dayIndex = 0; // round-robin için başlangıç

            foreach (var c in planList)
            {
                // === Aynı sınıfın sınavlarını farklı günlere yay ===
                if (placements.Any(pl => byId[pl.CourseID].ClassLevel == c.ClassLevel))
                {
                    var usedDays = placements
                        .Where(pl => byId[pl.CourseID].ClassLevel == c.ClassLevel)
                        .Select(pl => pl.Day)
                        .Distinct()
                        .ToList();

                    days = days
                        .OrderBy(d => usedDays.Contains(d)) // false önce gelir
                        .ToList();
                }

                // DengeliGunDagitimi açıksa dersleri sırayla farklı günlere dağıt
                int startDayIdx = k.DengeliGunDagitimi ? (dayIndex % days.Count) : 0;

                // önce sıkı kurallarla dene
                bool ok = TryPlaceCourseGreedy(
                    c, classes, days, startDayIdx, placements, k,
                    allowRelax: false,
                    out Placement p);

                // olmadıysa gevşet
                if (!ok && k.ForceScheduleAll)
                {
                    ok = TryPlaceCourseGreedy(
                            c, classes, days, startDayIdx, placements, k,
                            allowRelax: true,
                            out p)
                         || ForceDropAtLastSlot(
                            c, classes, days, placements, k,
                            out p);
                }

                // son çare: yine de bir kayıt ekle
                placements.Add(p ?? new Placement
                {
                    CourseID = c.CourseID,
                    Day = days.Last(),
                    Start = k.GunBitis - TimeSpan.FromMinutes(c.DurationMin + k.BeklemeSuresi),
                    End = k.GunBitis - TimeSpan.FromMinutes(k.BeklemeSuresi),
                    RoomCodes = "⚠ Uygun slot bulunamadı",
                    StudentIDs = c.StudentIDs
                });

                dayIndex++;
            }

            // 5) placement → gösterilecek tablo formatına çevir
            var program = placements
                .Select(p =>
                {
                    var ci = byId[p.CourseID];
                    return new SinavKaydi
                    {
                        DersKodu = ci.Code,
                        DersAdi = ci.Name,
                        SinavTuru = k.SinavTuru,
                        Tarih = p.Day.ToString("dd.MM.yyyy"),
                        Baslangic = new DateTime(1, 1, 1).Add(p.Start).ToString("HH:mm"),
                        Bitis = new DateTime(1, 1, 1).Add(p.End).ToString("HH:mm"),
                        Derslik = p.RoomCodes
                    };
                })
                .OrderBy(x => DateTime.ParseExact(x.Tarih, "dd.MM.yyyy", null))
                .ThenBy(x => x.Baslangic)
                .ToList();

            // 6) Çakışma raporu (opsiyonel)
            if (!k.CakismaOlmasin)
            {
                var conflicts = FindConflictsDetailed(placements, byId);
                if (conflicts.Any())
                {
                    GenerateConflictPdf(conflicts);
                }
            }

            // 7) programı ExamSessions tablosuna kaydet
            SaveToExamSessions(connectionString, departmentId, k.SinavTuru, program);

            return program;
        }

        // -------------------------------------------------
        // ÇAKIŞMA TESPİTİ VE RAPORLAMA
        // -------------------------------------------------
        private static List<string> FindConflictsDetailed(
            List<Placement> placements,
            Dictionary<int, CourseInfo> courseMap)
        {
            var conflictMessages = new List<string>();
            var groupedByDay = placements.GroupBy(p => p.Day);

            foreach (var group in groupedByDay)
            {
                foreach (var p1 in group)
                {
                    foreach (var p2 in group)
                    {
                        if (p1 == p2) continue;
                        if (!p1.StudentIDs.Overlaps(p2.StudentIDs)) continue;

                        bool overlap = !(p1.End <= p2.Start || p2.End <= p1.Start);
                        if (!overlap) continue;

                        var commonStudents = p1.StudentIDs.Intersect(p2.StudentIDs).ToList();
                        if (commonStudents.Count == 0) continue;

                        var c1 = courseMap.TryGetValue(p1.CourseID, out var ci1)
                            ? ci1.Code
                            : p1.CourseID.ToString();

                        var c2 = courseMap.TryGetValue(p2.CourseID, out var ci2)
                            ? ci2.Code
                            : p2.CourseID.ToString();

                        string msg =
                            $"📅 {group.Key:dd.MM.yyyy}: {c1} ↔ {c2} dersleri aynı anda " +
                            $"({commonStudents.Count} öğrenci çakışıyor)";
                        conflictMessages.Add(msg);
                    }
                }
            }

            return conflictMessages.Distinct().ToList();
        }

        private static void GenerateConflictPdf(List<string> conflicts)
        {
            try
            {
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                string path = Path.Combine(desktop, "CakismaRaporu.pdf");

                // iTextSharp alias'ları ile
                IText.Document doc = new IText.Document(IText.PageSize.A4, 40f, 40f, 40f, 40f);
                using (var fs = new FileStream(path, FileMode.Create))
                {
                    ITextPdf.PdfWriter.GetInstance(doc, fs);
                    doc.Open();

                    IText.Font titleFont = IText.FontFactory.GetFont(IText.FontFactory.HELVETICA_BOLD, 16f);
                    IText.Font normalFont = IText.FontFactory.GetFont(IText.FontFactory.HELVETICA, 11f);

                    var title = new IText.Paragraph("🎓 ÇAKIŞAN SINAVLAR RAPORU\n\n", titleFont);
                    title.Alignment = IText.Element.ALIGN_CENTER;
                    doc.Add(title);

                    if (conflicts == null || conflicts.Count == 0)
                    {
                        doc.Add(new IText.Paragraph("Herhangi bir çakışma tespit edilmedi.", normalFont));
                    }
                    else
                    {
                        foreach (var c in conflicts)
                            doc.Add(new IText.Paragraph("• " + c, normalFont));
                    }

                    doc.Close();
                }

                MessageBox.Show(
                    $"📄 Çakışma raporu oluşturuldu:\n{path}",
                    "Rapor Kaydedildi",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("PDF oluşturulamadı: " + ex.Message);
            }
        }

        // -------------------------------------------------
        // VERİTABANINA KAYDETME
        // -------------------------------------------------
        private static void SaveToExamSessions(string cs, int depId, string examType, List<SinavKaydi> exams)
        {
            using (SqlConnection conn = new SqlConnection(cs))
            {
                conn.Open();
                foreach (var x in exams)
                {
                    // CourseID bul
                    int cid;
                    using (var cmd = new SqlCommand(
                        "SELECT CourseID FROM Courses WHERE Code=@c AND DepartmentID=@d",
                        conn))
                    {
                        cmd.Parameters.AddWithValue("@c", x.DersKodu);
                        cmd.Parameters.AddWithValue("@d", depId);
                        object o = cmd.ExecuteScalar();
                        if (o == null) continue;
                        cid = (int)o;
                    }

                    // kaydet
                    using (SqlCommand ins = new SqlCommand(@"
INSERT INTO ExamSessions
    (CourseID, ExamType, ExamDate, StartTime, EndTime, Duration, WaitingTime)
VALUES
    (@cid,@type,@date,@start,@end,@dur,@wait)", conn))
                    {
                        ins.Parameters.AddWithValue("@cid", cid);
                        ins.Parameters.AddWithValue("@type", examType);
                        ins.Parameters.AddWithValue("@date",
                            DateTime.ParseExact(x.Tarih, "dd.MM.yyyy", null));
                        ins.Parameters.AddWithValue("@start", TimeSpan.Parse(x.Baslangic));
                        ins.Parameters.AddWithValue("@end", TimeSpan.Parse(x.Bitis));
                        ins.Parameters.AddWithValue("@dur",
                            (TimeSpan.Parse(x.Bitis) - TimeSpan.Parse(x.Baslangic)).TotalMinutes);
                        ins.Parameters.AddWithValue("@wait", 15);
                        ins.ExecuteNonQuery();
                    }
                }
            }
        }

        // -------------------------------------------------
        // YERLEŞTİRME ALGORİTMASI
        // -------------------------------------------------
        private static bool TryPlaceCourseGreedy(
            CourseInfo c,
            List<ClassroomInfo> rooms,
            List<DateTime> days,
            int startDayIdx,
            List<Placement> placements,
            KisitAyarlari k,
            bool allowRelax,
            out Placement placed)
        {
            placed = null;

            for (int offset = 0; offset < days.Count; offset++)
            {
                var day = days[(startDayIdx + offset) % days.Count];

                // 10 dakikalık adımlarla tara
                var step = TimeSpan.FromMinutes(10);
                for (var t = k.GunBaslangic;
                     t + TimeSpan.FromMinutes(c.DurationMin) <= k.GunBitis;
                     t += step)
                {
                    var start = t;
                    var end = t + TimeSpan.FromMinutes(c.DurationMin);

                    if (k.CakismaOlmasin && !allowRelax &&
                        !IsStudentSetFree(placements, c.StudentIDs, day, start, end, k.BeklemeSuresi))
                        continue;

                    // Kapasite toplamaya çalış (gerekirse birden fazla oda)
                    if (!TryPickRoomSet(
                            rooms,
                            c.EnrollmentCount,
                            day,
                            start,
                            end,
                            k.BeklemeSuresi,
                            placements,
                            out var chosenIds,
                            out var chosenCodes,
                            allowRelax))
                        continue;

                    placed = new Placement
                    {
                        CourseID = c.CourseID,
                        Day = day,
                        Start = start,
                        End = end,
                        RoomIds = chosenIds,
                        RoomCodes = chosenCodes,
                        StudentIDs = c.StudentIDs
                    };
                    return true;
                }
            }

            return false;
        }

        private static bool ForceDropAtLastSlot(
            CourseInfo c,
            List<ClassroomInfo> rooms,
            List<DateTime> days,
            List<Placement> placements,
            KisitAyarlari k,
            out Placement placed)
        {
            placed = null;
            var day = days.Last();

            var step = TimeSpan.FromMinutes(5);
            for (var end = k.GunBitis;
                 end - TimeSpan.FromMinutes(c.DurationMin) >= k.GunBaslangic;
                 end -= step)
            {
                var start = end - TimeSpan.FromMinutes(c.DurationMin);

                if (!TryPickRoomSet(
                        rooms,
                        c.EnrollmentCount,
                        day,
                        start,
                        end,
                        k.BeklemeSuresi,
                        placements,
                        out var chosenIds,
                        out var chosenCodes,
                        allowRelax: true))
                    continue;

                placed = new Placement
                {
                    CourseID = c.CourseID,
                    Day = day,
                    Start = start,
                    End = end,
                    RoomIds = chosenIds,
                    RoomCodes = chosenCodes + "  ⚠",
                    StudentIDs = c.StudentIDs
                };
                return true;
            }

            return false;
        }

        private static bool TryPickRoomSet(
            List<ClassroomInfo> rooms,
            int needCapacity,
            DateTime day,
            TimeSpan start,
            TimeSpan end,
            int breakMin,
            List<Placement> placements,
            out List<int> chosenRoomIds,
            out string chosenCodes,
            bool allowRelax)
        {
            chosenRoomIds = new List<int>();
            chosenCodes = "";

            int total = 0;

            foreach (var r in rooms.OrderBy(x => x.Capacity))
            {
                if (!IsRoomFreeAt(placements, r.ClassroomID, day, start, end, breakMin))
                    continue;

                chosenRoomIds.Add(r.ClassroomID);
                total += r.Capacity;

                if (total >= needCapacity)
                    break;
            }

            if (total < needCapacity && !allowRelax)
                return false;

            chosenCodes = string.Join(
                " + ",
                chosenRoomIds.Select(id => rooms.First(x => x.ClassroomID == id).Code));

            if (total < needCapacity && allowRelax)
                chosenCodes += "  ⚠";

            return chosenRoomIds.Count > 0;
        }

        private static bool IsRoomFreeAt(
            List<Placement> placements,
            int roomId,
            DateTime day,
            TimeSpan start,
            TimeSpan end,
            int breakMin)
        {
            var pad = TimeSpan.FromMinutes(Math.Max(0, breakMin / 2));

            foreach (var p in placements)
            {
                if (p.Day.Date != day.Date) continue;
                if (p.RoomIds == null || !p.RoomIds.Contains(roomId)) continue;

                var pStart = p.Start - pad;
                var pEnd = p.End + pad;

                bool overlap = !(end <= pStart || start >= pEnd);
                if (overlap)
                    return false;
            }

            return true;
        }

        private static bool IsStudentSetFree(
            List<Placement> placements,
            HashSet<int> studentIds,
            DateTime day,
            TimeSpan start,
            TimeSpan end,
            int breakMin)
        {
            var pad = TimeSpan.FromMinutes(Math.Max(0, breakMin));

            foreach (var p in placements)
            {
                if (p.Day.Date != day.Date) continue;
                if (!p.StudentIDs.Overlaps(studentIds)) continue;

                var pStart = p.Start - pad;
                var pEnd = p.End + pad;

                bool overlap = !(end <= pStart || start >= pEnd);
                if (overlap)
                    return false;
            }

            return true;
        }

        // -------------------------------------------------
        // DB HELPERS
        // -------------------------------------------------
        private static List<ClassroomInfo> LoadClassrooms(string cs, int depId)
        {
            var list = new List<ClassroomInfo>();
            using (var con = new SqlConnection(cs))
            {
                con.Open();
                using (var da = new SqlDataAdapter(
                    @"SELECT ClassroomID, Code, Capacity
                      FROM Classrooms
                      WHERE DepartmentID=@d
                      ORDER BY Capacity ASC", con))
                {
                    da.SelectCommand.Parameters.AddWithValue("@d", depId);
                    var dt = new DataTable();
                    da.Fill(dt);
                    foreach (DataRow r in dt.Rows)
                    {
                        list.Add(new ClassroomInfo
                        {
                            ClassroomID = Convert.ToInt32(r["ClassroomID"]),
                            Code = Convert.ToString(r["Code"]),
                            Capacity = Convert.ToInt32(r["Capacity"])
                        });
                    }
                }
            }
            return list;
        }

        private static List<CourseInfo> LoadCoursesWithStudents(string cs, int depId, KisitAyarlari k)
        {
            var courseRaw = new DataTable();
            using (var con = new SqlConnection(cs))
            {
                con.Open();
                using (var da = new SqlDataAdapter(
                    @"SELECT CourseID, Code, [Name], ClassLevel
                      FROM Courses
                      WHERE DepartmentID=@d", con))
                {
                    da.SelectCommand.Parameters.AddWithValue("@d", depId);
                    da.Fill(courseRaw);
                }
            }

            var exclude = new HashSet<string>(
                k.HaricDersKodlari
                 .Select(x => (x ?? "").Trim().ToUpperInvariant()),
                StringComparer.OrdinalIgnoreCase);

            var list = courseRaw.AsEnumerable()
                .Select(r => new CourseInfo
                {
                    CourseID = r.Field<int>("CourseID"),
                    Code = (r.Field<string>("Code") ?? "").Trim().ToUpperInvariant(),
                    Name = r.Field<string>("Name") ?? "",
                    ClassLevel = r.Field<int>("ClassLevel")
                })
                .Where(c => !exclude.Contains(c.Code))
                .ToList();

            if (list.Count == 0)
                return list;

            // her dersin hangi öğrencileri aldığını çek
            var ids = string.Join(",", list.Select(x => x.CourseID));
            var map = new Dictionary<int, HashSet<int>>();

            using (var con = new SqlConnection(cs))
            {
                con.Open();
                string q = $@"
SELECT sc.CourseID, s.StudentID
FROM StudentCourses sc
JOIN Courses c ON c.CourseID=sc.CourseID
JOIN Students s ON s.StudentID=sc.StudentID
WHERE c.DepartmentID=@d AND sc.CourseID IN ({ids})";

                using (var cmd = new SqlCommand(q, con))
                {
                    cmd.Parameters.AddWithValue("@d", depId);
                    using (var rd = cmd.ExecuteReader())
                    {
                        while (rd.Read())
                        {
                            int cid = rd.GetInt32(0);
                            int sid = rd.GetInt32(1);

                            if (!map.TryGetValue(cid, out var hs))
                            {
                                hs = new HashSet<int>();
                                map[cid] = hs;
                            }
                            hs.Add(sid);
                        }
                    }
                }
            }

            // her derse öğrenci listesini bas + süre hesapla
            foreach (var c in list)
            {
                if (map.TryGetValue(c.CourseID, out var set))
                    c.StudentIDs = set;

                c.EnrollmentCount = c.StudentIDs.Count;

                c.DurationMin = k.DersSureIstisnalari.TryGetValue(c.Code, out int sp)
                    ? Math.Max(1, sp)
                    : Math.Max(1, k.VarsayilanSure);

                if (c.StudentIDs == null || c.StudentIDs.Count == 0)
                {
                    MessageBox.Show(
                        $"⚠ {c.Code} dersi için öğrenci bulunamadı, çakışma kontrolü devre dışı kalacak.");
                }
            }

            return list;
        }

        private static List<DateTime> BuildWorkDays(
            DateTime start,
            DateTime end,
            bool skipSat,
            bool skipSun)
        {
            if (end < start)
                return new List<DateTime>();

            var days = new List<DateTime>();

            for (var d = start.Date; d <= end.Date; d = d.AddDays(1))
            {
                if (skipSat && d.DayOfWeek == DayOfWeek.Saturday) continue;
                if (skipSun && d.DayOfWeek == DayOfWeek.Sunday) continue;
                days.Add(d);
            }

            return days;
        }
    }
}
