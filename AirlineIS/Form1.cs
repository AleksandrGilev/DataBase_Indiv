using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SQLite;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace AirlineIS
{
    public partial class Form1 : Form
    {
        private string dbPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "airline.db");
        private string connStr => $"Data Source={dbPath};Version=3;Foreign Keys=True;";

        // Элементы интерфейса
        private TabControl tabMain;
        private DataGridView dgvFlights;
        private DataGridView dgvFlightPassengers;
        private DataGridView dgvPassengers;
        private DataGridView dgvAirports;
        private TextBox txtPassengerName;
        private ComboBox cmbDep;
        private ComboBox cmbDest;
        private Label lblStats;

        public Form1()
        {
            InitializeComponent();
            this.Text = "Авиамаршруты и пассажиры — Вариант 35 (.NET 4.7.2)";
            this.Size = new Size(1150, 750);
            this.StartPosition = FormStartPosition.CenterScreen;

            this.Controls.Clear();
            InitializeDatabase();
            BuildUI();
            LoadAllData();
        }

        // ==================== ИНИЦИАЛИЗАЦИЯ БД ====================
        private void InitializeDatabase()
        {
            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                string sql = @"
                    PRAGMA foreign_keys = ON;

                    CREATE TABLE IF NOT EXISTS Airports (
                        AirportID INTEGER PRIMARY KEY AUTOINCREMENT,
                        CityName TEXT NOT NULL UNIQUE,
                        Code TEXT NOT NULL UNIQUE
                    );

                    CREATE TABLE IF NOT EXISTS Routes (
                        RouteID INTEGER PRIMARY KEY AUTOINCREMENT,
                        RouteName TEXT NOT NULL UNIQUE
                    );

                    CREATE TABLE IF NOT EXISTS Flights (
                        FlightID INTEGER PRIMARY KEY AUTOINCREMENT,
                        RouteID INTEGER NOT NULL,
                        FlightNumber TEXT NOT NULL UNIQUE,
                        DepAirportID INTEGER NOT NULL,
                        ArrAirportID INTEGER NOT NULL,
                        Capacity INTEGER NOT NULL CHECK(Capacity > 0),
                        StepOrder INTEGER NOT NULL CHECK(StepOrder > 0),
                        Status TEXT NOT NULL DEFAULT 'Ожидание' CHECK(Status IN ('Ожидание', 'Посадка', 'Полет', 'Прилет')),
                        FOREIGN KEY (RouteID) REFERENCES Routes(RouteID) ON DELETE CASCADE,
                        FOREIGN KEY (DepAirportID) REFERENCES Airports(AirportID),
                        FOREIGN KEY (ArrAirportID) REFERENCES Airports(AirportID),
                        CHECK(DepAirportID <> ArrAirportID)
                    );

                    CREATE TABLE IF NOT EXISTS Passengers (
                        PassengerID INTEGER PRIMARY KEY AUTOINCREMENT,
                        FullName TEXT NOT NULL,
                        CurrentAirportID INTEGER NOT NULL,
                        DestAirportID INTEGER NOT NULL,
                        RouteID INTEGER,
                        Status TEXT NOT NULL DEFAULT 'Покупка билетов' CHECK(Status IN ('Покупка билетов', 'Полет', 'Высадка', 'Прибыл')),
                        FOREIGN KEY (CurrentAirportID) REFERENCES Airports(AirportID),
                        FOREIGN KEY (DestAirportID) REFERENCES Airports(AirportID),
                        FOREIGN KEY (RouteID) REFERENCES Routes(RouteID)
                    );

                    CREATE TABLE IF NOT EXISTS Tickets (
                        TicketID INTEGER PRIMARY KEY AUTOINCREMENT,
                        PassengerID INTEGER NOT NULL,
                        FlightID INTEGER NOT NULL,
                        SegmentOrder INTEGER NOT NULL,
                        Status TEXT NOT NULL DEFAULT 'Куплен' CHECK(Status IN ('Куплен', 'Посадка пройдена', 'Завершен')),
                        FOREIGN KEY (PassengerID) REFERENCES Passengers(PassengerID) ON DELETE CASCADE,
                        FOREIGN KEY (FlightID) REFERENCES Flights(FlightID) ON DELETE CASCADE,
                        UNIQUE(PassengerID, FlightID)
                    );
                ";
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    cmd.ExecuteNonQuery();
                }
            }
        }

        // ==================== ПОСТРОЕНИЕ ИНТЕРФЕЙСА ====================
        private void BuildUI()
        {
            tabMain = new TabControl { Dock = DockStyle.Fill };
            var tabFlights = new TabPage("Авиарейсы и маршруты");
            var tabPassengers = new TabPage("Пассажиры и покупка билетов");
            var tabRefs = new TabPage("Аэропорты и тестирование");
            tabMain.TabPages.AddRange(new[] { tabFlights, tabPassengers, tabRefs });
            this.Controls.Add(tabMain);

            // ---------- Вкладка 1: Рейсы ----------
            var splitFlights = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                SplitterDistance = 380
            };
            tabFlights.Controls.Add(splitFlights);

            dgvFlights = CreateGrid(new[]
            {
                ("ID", "FlightID", 50),
                ("Номер рейса", "FlightNumber", 100),
                ("Маршрут", "RouteName", 180),
                ("Пункт вылета", "DepCity", 130),
                ("Пункт посадки", "ArrCity", 130),
                ("Вместимость", "Capacity", 90),
                ("Занято мест", "Booked", 90),
                ("Шаг", "StepOrder", 60),
                ("Состояние", "Status", 100)
            });
            dgvFlights.Dock = DockStyle.Fill;
            dgvFlights.SelectionChanged += (s, e) => LoadFlightPassengers();
            splitFlights.Panel1.Controls.Add(dgvFlights);

            var panelFlightBtns = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 45, Padding = new Padding(5) };
            var btnBoarding = new Button { Text = "1. Посадка (набрать пассажиров)", AutoSize = true, Height = 32 };
            var btnInFlight = new Button { Text = "2. Полет (список фиксируется)", AutoSize = true, Height = 32 };
            var btnArrived = new Button { Text = "3. Прилет (высадка пассажиров)", AutoSize = true, Height = 32 };
            var btnAddFlight = new Button { Text = "Добавить рейс", AutoSize = true, Height = 32 };
            var btnDelFlight = new Button { Text = "Удалить рейс", AutoSize = true, Height = 32 };
            var btnRefresh = new Button { Text = "Обновить", AutoSize = true, Height = 32 };

            btnBoarding.Click += BtnBoarding_Click;
            btnInFlight.Click += BtnInFlight_Click;
            btnArrived.Click += BtnArrived_Click;
            btnAddFlight.Click += BtnAddFlight_Click;
            btnDelFlight.Click += BtnDelFlight_Click;
            btnRefresh.Click += (s, e) => LoadAllData();

            panelFlightBtns.Controls.AddRange(new Control[] { btnBoarding, btnInFlight, btnArrived, btnAddFlight, btnDelFlight, btnRefresh });

            var panelFlightBottom = new Panel { Dock = DockStyle.Fill };
            var lblFlightPass = new Label { Text = "Список пассажиров выбранного рейса:", Dock = DockStyle.Top, Height = 22, Font = new Font("Segoe UI", 9, FontStyle.Bold) };
            dgvFlightPassengers = CreateGrid(new[]
            {
                ("ID пассажира", "PassengerID", 90),
                ("ФИО", "FullName", 250),
                ("Статус билета", "TicketStatus", 150),
                ("Этап маршрута", "SegmentOrder", 110)
            });
            dgvFlightPassengers.Dock = DockStyle.Fill;
            panelFlightBottom.Controls.Add(dgvFlightPassengers);
            panelFlightBottom.Controls.Add(lblFlightPass);

            splitFlights.Panel2.Controls.Add(panelFlightBottom);
            splitFlights.Panel2.Controls.Add(panelFlightBtns);

            // ---------- Вкладка 2: Пассажиры ----------
            var panelPaxTop = new Panel { Dock = DockStyle.Top, Height = 85, Padding = new Padding(8) };
            var lblName = new Label { Text = "ФИО полностью (Фамилия Имя Отчество):", Location = new Point(10, 15), AutoSize = true };
            txtPassengerName = new TextBox { Location = new Point(295, 12), Width = 230 };
            var lblDep = new Label { Text = "Пункт вылета:", Location = new Point(545, 15), AutoSize = true };
            cmbDep = new ComboBox { Location = new Point(650, 12), Width = 170, DropDownStyle = ComboBoxStyle.DropDownList };
            var lblDest = new Label { Text = "Пункт назначения:", Location = new Point(835, 15), AutoSize = true };
            cmbDest = new ComboBox { Location = new Point(965, 12), Width = 150, DropDownStyle = ComboBoxStyle.DropDownList };
            var btnBuy = new Button { Text = "Купить билет (мин. пересадок)", Location = new Point(295, 45), Width = 230, Height = 28 };
            btnBuy.Click += BtnBuy_Click;

            panelPaxTop.Controls.AddRange(new Control[] { lblName, txtPassengerName, lblDep, cmbDep, lblDest, cmbDest, btnBuy });

            dgvPassengers = CreateGrid(new[]
            {
                ("ID", "PassengerID", 50),
                ("ФИО", "FullName", 240),
                ("Текущий пункт", "CurrentCity", 140),
                ("Назначение", "DestCity", 140),
                ("Маршрут", "RouteName", 220),
                ("Состояние", "Status", 130)
            });
            dgvPassengers.Dock = DockStyle.Fill;

            var panelPaxBottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 45, Padding = new Padding(5) };
            var btnDisembark = new Button { Text = "Выполнить высадку / пересадку", AutoSize = true, Height = 32 };
            var btnDelPax = new Button { Text = "Удалить пассажира", AutoSize = true, Height = 32 };
            btnDisembark.Click += BtnDisembark_Click;
            btnDelPax.Click += BtnDelPassenger_Click;
            panelPaxBottom.Controls.AddRange(new Control[] { btnDisembark, btnDelPax });

            tabPassengers.Controls.Add(dgvPassengers);
            tabPassengers.Controls.Add(panelPaxTop);
            tabPassengers.Controls.Add(panelPaxBottom);

            // ---------- Вкладка 3: Справочники и тесты ----------
            var panelRefsTop = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 45, Padding = new Padding(5) };
            var btnGen = new Button { Text = "Сгенерировать тестовый набор (30+ записей)", AutoSize = true, Height = 32 };
            var btnClear = new Button { Text = "Очистить БД", AutoSize = true, Height = 32 };
            var btnAddAp = new Button { Text = "Добавить аэропорт", AutoSize = true, Height = 32 };
            var btnDelAp = new Button { Text = "Удалить аэропорт", AutoSize = true, Height = 32 };
            btnGen.Click += BtnGenerateTestData_Click;
            btnClear.Click += BtnClearDb_Click;
            btnAddAp.Click += BtnAddAirport_Click;
            btnDelAp.Click += BtnDelAirport_Click;
            panelRefsTop.Controls.AddRange(new Control[] { btnGen, btnClear, btnAddAp, btnDelAp });

            dgvAirports = CreateGrid(new[]
            {
                ("ID", "AirportID", 60),
                ("Город / Пункт", "CityName", 250),
                ("Код", "Code", 100)
            });
            dgvAirports.Dock = DockStyle.Fill;

            lblStats = new Label { Dock = DockStyle.Bottom, Height = 30, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(10) };

            tabRefs.Controls.Add(dgvAirports);
            tabRefs.Controls.Add(panelRefsTop);
            tabRefs.Controls.Add(lblStats);
        }

        private DataGridView CreateGrid((string header, string prop, int width)[] cols)
        {
            var dgv = new DataGridView
            {
                AutoGenerateColumns = false,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = SystemColors.Window,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None
            };
            foreach (var c in cols)
            {
                dgv.Columns.Add(new DataGridViewTextBoxColumn
                {
                    Name = c.header,
                    HeaderText = c.header,
                    DataPropertyName = c.prop,
                    Width = c.width
                });
            }
            return dgv;
        }

        // ==================== ВСПОМОГАТЕЛЬНЫЕ МЕТОДЫ БД ====================
        private DataTable GetDataTable(string sql, params SQLiteParameter[] parameters)
        {
            var dt = new DataTable();
            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    if (parameters != null && parameters.Length > 0)
                        cmd.Parameters.AddRange(parameters);
                    using (var adapter = new SQLiteDataAdapter(cmd))
                    {
                        adapter.Fill(dt);
                    }
                }
            }
            return dt;
        }

        private int ExecuteNonQuery(string sql, params SQLiteParameter[] parameters)
        {
            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    if (parameters != null && parameters.Length > 0)
                        cmd.Parameters.AddRange(parameters);
                    return cmd.ExecuteNonQuery();
                }
            }
        }

        private object ExecuteScalar(string sql, params SQLiteParameter[] parameters)
        {
            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                using (var cmd = new SQLiteCommand(sql, conn))
                {
                    if (parameters != null && parameters.Length > 0)
                        cmd.Parameters.AddRange(parameters);
                    return cmd.ExecuteScalar();
                }
            }
        }

        // ==================== ЗАГРУЗКА ДАННЫХ ====================
        private void LoadAllData()
        {
            try
            {
                dgvFlights.DataSource = GetDataTable(@"
                    SELECT f.FlightID, f.FlightNumber, r.RouteName,
                           a1.CityName AS DepCity, a2.CityName AS ArrCity,
                           f.Capacity,
                           (SELECT COUNT(*) FROM Tickets t WHERE t.FlightID = f.FlightID AND t.Status != 'Завершен') AS Booked,
                           f.StepOrder, f.Status
                    FROM Flights f
                    JOIN Routes r ON f.RouteID = r.RouteID
                    JOIN Airports a1 ON f.DepAirportID = a1.AirportID
                    JOIN Airports a2 ON f.ArrAirportID = a2.AirportID
                    ORDER BY f.FlightID");

                dgvPassengers.DataSource = GetDataTable(@"
                    SELECT p.PassengerID, p.FullName,
                           a1.CityName AS CurrentCity, a2.CityName AS DestCity,
                           COALESCE(r.RouteName, 'Не назначен') AS RouteName,
                           p.Status
                    FROM Passengers p
                    JOIN Airports a1 ON p.CurrentAirportID = a1.AirportID
                    JOIN Airports a2 ON p.DestAirportID = a2.AirportID
                    LEFT JOIN Routes r ON p.RouteID = r.RouteID
                    ORDER BY p.PassengerID");

                dgvAirports.DataSource = GetDataTable(
                    "SELECT AirportID, CityName, Code FROM Airports ORDER BY CityName");

                var airports = GetDataTable("SELECT AirportID, CityName || ' (' || Code || ')' AS Display FROM Airports ORDER BY CityName");
                cmbDep.DataSource = airports;
                cmbDep.DisplayMember = "Display";
                cmbDep.ValueMember = "AirportID";

                cmbDest.DataSource = airports.Copy();
                cmbDest.DisplayMember = "Display";
                cmbDest.ValueMember = "AirportID";
                if (cmbDest.Items.Count > 1) cmbDest.SelectedIndex = 1;

                int fCount = Convert.ToInt32(ExecuteScalar("SELECT COUNT(*) FROM Flights"));
                int pCount = Convert.ToInt32(ExecuteScalar("SELECT COUNT(*) FROM Passengers"));
                int tCount = Convert.ToInt32(ExecuteScalar("SELECT COUNT(*) FROM Tickets"));
                int aCount = Convert.ToInt32(ExecuteScalar("SELECT COUNT(*) FROM Airports"));
                lblStats.Text = $"Записей в БД: Аэропорты: {aCount} | Рейсы: {fCount} | Пассажиры: {pCount} | Билеты: {tCount}";

                LoadFlightPassengers();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка загрузки данных: " + ex.Message, "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadFlightPassengers()
        {
            if (dgvFlights.CurrentRow == null) return;
            try
            {
                int fid = Convert.ToInt32(dgvFlights.CurrentRow.Cells["ID"].Value);
                dgvFlightPassengers.DataSource = GetDataTable(@"
                    SELECT p.PassengerID, p.FullName, t.Status AS TicketStatus, t.SegmentOrder
                    FROM Tickets t
                    JOIN Passengers p ON t.PassengerID = p.PassengerID
                    WHERE t.FlightID = @fid
                    ORDER BY p.PassengerID",
                    new SQLiteParameter("@fid", fid));
            }
            catch { }
        }

        // ==================== ЛОГИКА РЕЙСОВ ====================
        private void BtnBoarding_Click(object sender, EventArgs e)
        {
            if (dgvFlights.CurrentRow == null) { MessageBox.Show("Выберите рейс."); return; }
            int fid = Convert.ToInt32(dgvFlights.CurrentRow.Cells["ID"].Value);

            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                int depId = Convert.ToInt32(new SQLiteCommand("SELECT DepAirportID FROM Flights WHERE FlightID=" + fid, conn).ExecuteScalar());
                int cap = Convert.ToInt32(new SQLiteCommand("SELECT Capacity FROM Flights WHERE FlightID=" + fid, conn).ExecuteScalar());
                int booked = Convert.ToInt32(new SQLiteCommand("SELECT COUNT(*) FROM Tickets WHERE FlightID=" + fid + " AND Status != 'Завершен'", conn).ExecuteScalar());

                var cmdCand = new SQLiteCommand(@"
                    SELECT t.TicketID, t.PassengerID
                    FROM Tickets t
                    JOIN Passengers p ON t.PassengerID = p.PassengerID
                    WHERE t.FlightID = @fid AND t.Status = 'Куплен' AND p.CurrentAirportID = @dep", conn);
                cmdCand.Parameters.AddWithValue("@fid", fid);
                cmdCand.Parameters.AddWithValue("@dep", depId);

                var toBoard = new List<(long tid, long pid)>();
                using (var rdr = cmdCand.ExecuteReader())
                {
                    while (rdr.Read()) toBoard.Add((rdr.GetInt64(0), rdr.GetInt64(1)));
                }

                int boarded = 0;
                foreach (var (tid, pid) in toBoard)
                {
                    if (booked + boarded >= cap) break;
                    var c1 = new SQLiteCommand("UPDATE Tickets SET Status = 'Посадка пройдена' WHERE TicketID=@tid", conn);
                    c1.Parameters.AddWithValue("@tid", tid);
                    c1.ExecuteNonQuery();

                    var c2 = new SQLiteCommand("UPDATE Passengers SET Status = 'Полет' WHERE PassengerID=@pid", conn);
                    c2.Parameters.AddWithValue("@pid", pid);
                    c2.ExecuteNonQuery();
                    boarded++;
                }

                var c3 = new SQLiteCommand("UPDATE Flights SET Status = 'Посадка' WHERE FlightID=@fid", conn);
                c3.Parameters.AddWithValue("@fid", fid);
                c3.ExecuteNonQuery();
            }
            LoadAllData();
            MessageBox.Show("Рейс переведен в состояние «Посадка».");
        }

        private void BtnInFlight_Click(object sender, EventArgs e)
        {
            if (dgvFlights.CurrentRow == null) return;
            int fid = Convert.ToInt32(dgvFlights.CurrentRow.Cells["ID"].Value);
            ExecuteNonQuery("UPDATE Flights SET Status = 'Полет' WHERE FlightID=@fid", new SQLiteParameter("@fid", fid));
            LoadAllData();
            MessageBox.Show("Рейс в состоянии «Полет». Список пассажиров зафиксирован.");
        }

        private void BtnArrived_Click(object sender, EventArgs e)
        {
            if (dgvFlights.CurrentRow == null) return;
            int fid = Convert.ToInt32(dgvFlights.CurrentRow.Cells["ID"].Value);

            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                int arrId = Convert.ToInt32(new SQLiteCommand("SELECT ArrAirportID FROM Flights WHERE FlightID=" + fid, conn).ExecuteScalar());
                var cmdPax = new SQLiteCommand(@"
                    SELECT t.TicketID, t.PassengerID
                    FROM Tickets t
                    WHERE t.FlightID = @fid AND t.Status = 'Посадка пройдена'", conn);
                cmdPax.Parameters.AddWithValue("@fid", fid);

                var list = new List<(long tid, long pid)>();
                using (var rdr = cmdPax.ExecuteReader())
                    while (rdr.Read()) list.Add((rdr.GetInt64(0), rdr.GetInt64(1)));

                foreach (var (tid, pid) in list)
                {
                    var cT = new SQLiteCommand("UPDATE Tickets SET Status = 'Завершен' WHERE TicketID=@tid", conn);
                    cT.Parameters.AddWithValue("@tid", tid);
                    cT.ExecuteNonQuery();

                    long destId = Convert.ToInt64(new SQLiteCommand("SELECT DestAirportID FROM Passengers WHERE PassengerID=" + pid, conn).ExecuteScalar());
                    string newStatus = (arrId == destId) ? "Прибыл" : "Высадка";

                    var cP = new SQLiteCommand("UPDATE Passengers SET CurrentAirportID=@arr, Status=@st WHERE PassengerID=@pid", conn);
                    cP.Parameters.AddWithValue("@arr", arrId);
                    cP.Parameters.AddWithValue("@st", newStatus);
                    cP.Parameters.AddWithValue("@pid", pid);
                    cP.ExecuteNonQuery();
                }

                var cF = new SQLiteCommand("UPDATE Flights SET Status = 'Прилет' WHERE FlightID=@fid", conn);
                cF.Parameters.AddWithValue("@fid", fid);
                cF.ExecuteNonQuery();
            }
            LoadAllData();
            MessageBox.Show("Прилет выполнен. Пассажиры высажены, пункт вылета изменен.");
        }

        private void BtnAddFlight_Click(object sender, EventArgs e)
        {
            if (Convert.ToInt32(ExecuteScalar("SELECT COUNT(*) FROM Airports")) < 2)
            {
                MessageBox.Show("Сначала добавьте хотя бы два аэропорта (или сгенерируйте тестовые данные).");
                return;
            }

            string fnum;
            long depId, destId;
            if (!PromptNewFlight(out fnum, out depId, out destId))
                return;

            try
            {
                string depCity = Convert.ToString(ExecuteScalar("SELECT CityName FROM Airports WHERE AirportID=@id", new SQLiteParameter("@id", depId)));
                string destCity = Convert.ToString(ExecuteScalar("SELECT CityName FROM Airports WHERE AirportID=@id", new SQLiteParameter("@id", destId)));

                string rname = $"Маршрут {depCity} - {destCity} ({fnum})";
                ExecuteNonQuery("INSERT OR IGNORE INTO Routes (RouteName) VALUES (@rn)", new SQLiteParameter("@rn", rname));
                long rid = Convert.ToInt64(ExecuteScalar("SELECT RouteID FROM Routes WHERE RouteName=@rn", new SQLiteParameter("@rn", rname)));

                ExecuteNonQuery(@"
                    INSERT INTO Flights (RouteID, FlightNumber, DepAirportID, ArrAirportID, Capacity, StepOrder, Status)
                    VALUES (@rid, @fn, @dep, @dest, 50, 1, 'Ожидание')",
                    new SQLiteParameter("@rid", rid),
                    new SQLiteParameter("@fn", fnum),
                    new SQLiteParameter("@dep", depId),
                    new SQLiteParameter("@dest", destId));

                LoadAllData();
                MessageBox.Show("Рейс успешно добавлен.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка добавления рейса: " + ex.Message);
            }
        }

        private bool PromptNewFlight(out string fnum, out long depId, out long destId)
        {
            fnum = null; depId = 0; destId = 0;
            var airports = GetDataTable("SELECT AirportID, CityName || ' (' || Code || ')' AS Display FROM Airports ORDER BY CityName");

            using (var f = new Form())
            {
                f.Text = "Новый рейс";
                f.Size = new Size(420, 230);
                f.StartPosition = FormStartPosition.CenterParent;
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.MaximizeBox = false;
                f.MinimizeBox = false;

                var lblFn = new Label { Text = "Номер рейса:", Location = new Point(15, 20), AutoSize = true };
                var txtFn = new TextBox { Text = "SU-" + new Random().Next(100, 999), Location = new Point(150, 17), Width = 230 };

                var lblDep = new Label { Text = "Пункт вылета:", Location = new Point(15, 60), AutoSize = true };
                var cbDep = new ComboBox { Location = new Point(150, 57), Width = 230, DropDownStyle = ComboBoxStyle.DropDownList };
                cbDep.DataSource = airports;
                cbDep.DisplayMember = "Display";
                cbDep.ValueMember = "AirportID";

                var lblDest = new Label { Text = "Пункт посадки:", Location = new Point(15, 100), AutoSize = true };
                var cbDest = new ComboBox { Location = new Point(150, 97), Width = 230, DropDownStyle = ComboBoxStyle.DropDownList };
                cbDest.DataSource = airports.Copy();
                cbDest.DisplayMember = "Display";
                cbDest.ValueMember = "AirportID";
                if (cbDest.Items.Count > 1) cbDest.SelectedIndex = 1;

                var btnOk = new Button { Text = "OK", DialogResult = DialogResult.None, Location = new Point(215, 145), Width = 75 };
                var btnCancel = new Button { Text = "Отмена", DialogResult = DialogResult.Cancel, Location = new Point(300, 145), Width = 75 };

                btnOk.Click += (s, ev) =>
                {
                    if (string.IsNullOrWhiteSpace(txtFn.Text))
                    {
                        MessageBox.Show("Введите номер рейса.");
                        return;
                    }
                    if (Convert.ToInt64(cbDep.SelectedValue) == Convert.ToInt64(cbDest.SelectedValue))
                    {
                        MessageBox.Show("Пункты вылета и посадки не должны совпадать.");
                        return;
                    }
                    f.DialogResult = DialogResult.OK;
                    f.Close();
                };

                f.Controls.AddRange(new Control[] { lblFn, txtFn, lblDep, cbDep, lblDest, cbDest, btnOk, btnCancel });
                f.AcceptButton = btnOk;
                f.CancelButton = btnCancel;

                if (f.ShowDialog() == DialogResult.OK)
                {
                    fnum = txtFn.Text.Trim();
                    depId = Convert.ToInt64(cbDep.SelectedValue);
                    destId = Convert.ToInt64(cbDest.SelectedValue);
                    return true;
                }
                return false;
            }
        }

        private void BtnDelFlight_Click(object sender, EventArgs e)
        {
            if (dgvFlights.CurrentRow == null) return;
            int fid = Convert.ToInt32(dgvFlights.CurrentRow.Cells["ID"].Value);
            if (MessageBox.Show("Удалить выбранный рейс (и связанные билеты)?", "Подтверждение", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                ExecuteNonQuery("DELETE FROM Flights WHERE FlightID=@fid", new SQLiteParameter("@fid", fid));
                LoadAllData();
            }
        }

        // ==================== ПОКУПКА БИЛЕТА И BFS ====================
        private void BtnBuy_Click(object sender, EventArgs e)
        {
            string name = txtPassengerName.Text.Trim();

            // Проверка на полное ФИО: Фамилия Имя Отчество
            var parts = name.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 3)
            {
                MessageBox.Show("Введите ФИО полностью: Фамилия, Имя и Отчество.\nПример: Иванов Иван Иванович",
                    "Неполное ФИО", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtPassengerName.Focus();
                return;
            }

            if (parts.Any(p => p.Length < 2 || !Regex.IsMatch(p, @"^[А-Яа-яЁёA-Za-z\-]+$")))
            {
                MessageBox.Show("Каждая часть ФИО должна содержать минимум 2 буквы (только буквы и дефис).",
                    "Некорректное ФИО", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtPassengerName.Focus();
                return;
            }

            if (cmbDep.SelectedValue == null || cmbDest.SelectedValue == null) { MessageBox.Show("Выберите пункты."); return; }

            int depId = Convert.ToInt32(cmbDep.SelectedValue);
            int destId = Convert.ToInt32(cmbDest.SelectedValue);
            if (depId == destId) { MessageBox.Show("Пункт вылета и назначения совпадают."); return; }

            var path = FindRouteBFS(depId, destId);
            if (path == null || path.Count == 0)
            {
                MessageBox.Show("Маршрут не найден или на всех рейсах нет свободных мест.", "Нет маршрута", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Приводим ФИО к нормальному виду (каждое слово с большой буквы)
            string formattedName = string.Join(" ", parts.Select(p =>
                char.ToUpper(p[0]) + p.Substring(1).ToLower()));

            BookRoute(depId, destId, formattedName, path);
            LoadAllData();
            txtPassengerName.Clear();
            MessageBox.Show($"Билет оформлен для {formattedName}!\nПересадок: {path.Count - 1}. Маршрут: {string.Join(" -> ", path.Select(x => x.flightNum))}");
        }

        private bool BookRoute(int depId, int destId, string passengerName, List<(long flightId, string flightNum)> path)
        {
            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                var cmdP = new SQLiteCommand("INSERT INTO Passengers (FullName, CurrentAirportID, DestAirportID, Status) VALUES (@n, @dep, @dest, 'Покупка билетов'); SELECT last_insert_rowid();", conn);
                cmdP.Parameters.AddWithValue("@n", passengerName);
                cmdP.Parameters.AddWithValue("@dep", depId);
                cmdP.Parameters.AddWithValue("@dest", destId);
                long pid = Convert.ToInt64(cmdP.ExecuteScalar());

                string rname = "Маршрут: " + string.Join(" -> ", path.Select(x => x.flightNum));
                var cmdR = new SQLiteCommand("INSERT OR IGNORE INTO Routes (RouteName) VALUES (@rn); SELECT RouteID FROM Routes WHERE RouteName=@rn;", conn);
                cmdR.Parameters.AddWithValue("@rn", rname);
                long rid = Convert.ToInt64(cmdR.ExecuteScalar());

                var cmdU = new SQLiteCommand("UPDATE Passengers SET RouteID=@rid WHERE PassengerID=@pid", conn);
                cmdU.Parameters.AddWithValue("@rid", rid);
                cmdU.Parameters.AddWithValue("@pid", pid);
                cmdU.ExecuteNonQuery();

                for (int i = 0; i < path.Count; i++)
                {
                    var cmdT = new SQLiteCommand("INSERT OR IGNORE INTO Tickets (PassengerID, FlightID, SegmentOrder, Status) VALUES (@pid, @fid, @seg, 'Куплен')", conn);
                    cmdT.Parameters.AddWithValue("@pid", pid);
                    cmdT.Parameters.AddWithValue("@fid", path[i].flightId);
                    cmdT.Parameters.AddWithValue("@seg", i + 1);
                    cmdT.ExecuteNonQuery();
                }
            }
            return true;
        }

        private List<(long flightId, string flightNum)> FindRouteBFS(int start, int end)
        {
            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                var cmd = new SQLiteCommand(@"
                    SELECT f.FlightID, f.FlightNumber, f.DepAirportID, f.ArrAirportID, f.Capacity,
                           (SELECT COUNT(*) FROM Tickets t WHERE t.FlightID = f.FlightID AND t.Status != 'Завершен') AS Booked
                    FROM Flights f
                    WHERE f.Status IN ('Ожидание', 'Посадка')", conn);

                var adj = new Dictionary<int, List<(int next, long fid, string fnum)>>();
                using (var rdr = cmd.ExecuteReader())
                {
                    while (rdr.Read())
                    {
                        long fid = rdr.GetInt64(0);
                        string fnum = rdr.GetString(1);
                        int dep = rdr.GetInt32(2);
                        int arr = rdr.GetInt32(3);
                        int cap = rdr.GetInt32(4);
                        int booked = rdr.GetInt32(5);
                        if (booked < cap)
                        {
                            if (!adj.ContainsKey(dep)) adj[dep] = new List<(int, long, string)>();
                            adj[dep].Add((arr, fid, fnum));
                        }
                    }
                }

                var q = new Queue<(int curr, List<(long, string)> path)>();
                q.Enqueue((start, new List<(long, string)>()));
                var visited = new HashSet<int> { start };

                while (q.Count > 0)
                {
                    var (curr, path) = q.Dequeue();
                    if (curr == end) return path;
                    if (!adj.ContainsKey(curr)) continue;
                    foreach (var edge in adj[curr])
                    {
                        if (!visited.Contains(edge.next))
                        {
                            visited.Add(edge.next);
                            var newPath = new List<(long, string)>(path) { (edge.fid, edge.fnum) };
                            q.Enqueue((edge.next, newPath));
                        }
                    }
                }
            }
            return null;
        }

        // ==================== ПАССАЖИРЫ ====================
        private void BtnDisembark_Click(object sender, EventArgs e)
        {
            if (dgvPassengers.CurrentRow == null) { MessageBox.Show("Выберите пассажира."); return; }
            long pid = Convert.ToInt64(dgvPassengers.CurrentRow.Cells["ID"].Value);

            using (var conn = new SQLiteConnection(connStr))
            {
                conn.Open();
                string st = Convert.ToString(new SQLiteCommand("SELECT Status FROM Passengers WHERE PassengerID=" + pid, conn).ExecuteScalar());
                if (st != "Высадка" && st != "Покупка билетов")
                {
                    MessageBox.Show($"Текущий статус пассажира: «{st}». Высадка доступна после прилета рейса или в состоянии пересадки.");
                    return;
                }

                var cmdNext = new SQLiteCommand(@"
                    SELECT t.TicketID, f.DepAirportID, f.ArrAirportID
                    FROM Tickets t
                    JOIN Flights f ON t.FlightID = f.FlightID
                    WHERE t.PassengerID = @pid AND t.Status = 'Куплен'
                      AND f.DepAirportID = (SELECT CurrentAirportID FROM Passengers WHERE PassengerID = @pid)
                    ORDER BY t.SegmentOrder LIMIT 1", conn);
                cmdNext.Parameters.AddWithValue("@pid", pid);

                using (var rdr = cmdNext.ExecuteReader())
                {
                    if (rdr.Read())
                    {
                        MessageBox.Show("Пассажир ожидает посадки на следующий рейс маршрута (пересадка). Статус: «Покупка билетов».");
                        rdr.Close();
                        var c = new SQLiteCommand("UPDATE Passengers SET Status='Покупка билетов' WHERE PassengerID=@pid", conn);
                        c.Parameters.AddWithValue("@pid", pid);
                        c.ExecuteNonQuery();
                    }
                    else
                    {
                        rdr.Close();
                        MessageBox.Show("Маршрут завершен. Пассажир прибыл в пункт назначения.");
                        var c = new SQLiteCommand("UPDATE Passengers SET Status='Прибыл' WHERE PassengerID=@pid", conn);
                        c.Parameters.AddWithValue("@pid", pid);
                        c.ExecuteNonQuery();
                    }
                }
            }
            LoadAllData();
        }

        private void BtnDelPassenger_Click(object sender, EventArgs e)
        {
            if (dgvPassengers.CurrentRow == null) return;
            long pid = Convert.ToInt64(dgvPassengers.CurrentRow.Cells["ID"].Value);
            if (MessageBox.Show("Удалить пассажира и его билеты?", "Подтверждение", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                ExecuteNonQuery("DELETE FROM Passengers WHERE PassengerID=@pid", new SQLiteParameter("@pid", pid));
                LoadAllData();
            }
        }

        // ==================== АЭРОПОРТЫ И ТЕСТОВЫЕ ДАННЫЕ ====================
        private void BtnAddAirport_Click(object sender, EventArgs e)
        {
            string city = Prompt("Введите название города/пункта:", "Новый аэропорт", "");
            if (string.IsNullOrWhiteSpace(city)) return;
            string code = Prompt("Введите код аэропорта (3 буквы):", "Код аэропорта", "");
            if (string.IsNullOrWhiteSpace(code)) return;

            try
            {
                ExecuteNonQuery("INSERT INTO Airports (CityName, Code) VALUES (@c, @code)",
                    new SQLiteParameter("@c", city.Trim()),
                    new SQLiteParameter("@code", code.Trim().ToUpper()));
                LoadAllData();
            }
            catch (Exception ex) { MessageBox.Show("Ошибка добавления аэропорта: " + ex.Message); }
        }

        private void BtnDelAirport_Click(object sender, EventArgs e)
        {
            if (dgvAirports.CurrentRow == null) return;
            long id = Convert.ToInt64(dgvAirports.CurrentRow.Cells["ID"].Value);
            if (MessageBox.Show("Удалить аэропорт?", "Подтверждение", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                try
                {
                    ExecuteNonQuery("DELETE FROM Airports WHERE AirportID=@id", new SQLiteParameter("@id", id));
                    LoadAllData();
                }
                catch (Exception ex) { MessageBox.Show("Невозможно удалить (используется в рейсах/пассажирах): " + ex.Message); }
            }
        }

        private void BtnClearDb_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Очистить все таблицы БД?", "Подтверждение", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                ExecuteNonQuery("DELETE FROM Tickets; DELETE FROM Passengers; DELETE FROM Flights; DELETE FROM Routes; DELETE FROM Airports;");
                LoadAllData();
            }
        }

        private void BtnGenerateTestData_Click(object sender, EventArgs e)
        {
            var cities = new[] {
                ("Москва", "SVO"), ("Санкт-Петербург", "LED"), ("Казань", "KZN"),
                ("Новосибирск", "OVB"), ("Екатеринбург", "SVX"), ("Сочи", "AER"),
                ("Калининград", "KGD"), ("Владивосток", "VVO"), ("Самара", "KUF"), ("Уфа", "UFA")
            };

            try
            {
                foreach (var (c, code) in cities)
                {
                    ExecuteNonQuery("INSERT OR IGNORE INTO Airports (CityName, Code) VALUES (@c, @code)",
                        new SQLiteParameter("@c", c), new SQLiteParameter("@code", code));
                }

                // 35 случайных рейсов
                var rnd = new Random(35);
                for (int i = 1; i <= 35; i++)
                {
                    int d = rnd.Next(cities.Length);
                    int a = (d + 1 + rnd.Next(cities.Length - 1)) % cities.Length;
                    string rname = $"Рейс {cities[d].Item1} -> {cities[a].Item1} #{i}";
                    ExecuteNonQuery("INSERT OR IGNORE INTO Routes (RouteName) VALUES (@rn)", new SQLiteParameter("@rn", rname));
                    long rid = Convert.ToInt64(ExecuteScalar("SELECT RouteID FROM Routes WHERE RouteName=@rn", new SQLiteParameter("@rn", rname)));
                    long depId = Convert.ToInt64(ExecuteScalar("SELECT AirportID FROM Airports WHERE CityName=@c", new SQLiteParameter("@c", cities[d].Item1)));
                    long arrId = Convert.ToInt64(ExecuteScalar("SELECT AirportID FROM Airports WHERE CityName=@c", new SQLiteParameter("@c", cities[a].Item1)));

                    ExecuteNonQuery(@"
                        INSERT OR IGNORE INTO Flights (RouteID, FlightNumber, DepAirportID, ArrAirportID, Capacity, StepOrder, Status)
                        VALUES (@rid, @fn, @dep, @arr, 50, 1, 'Ожидание')",
                        new SQLiteParameter("@rid", rid),
                        new SQLiteParameter("@fn", $"SU-{1000 + i}"),
                        new SQLiteParameter("@dep", depId),
                        new SQLiteParameter("@arr", arrId));
                }

                // Гарантированные стыковочные рейсы
                AddFlightIfNotExists("SU-3001", "Москва", "Казань");
                AddFlightIfNotExists("SU-3002", "Казань", "Новосибирск");
                AddFlightIfNotExists("SU-3003", "Новосибирск", "Владивосток");
                AddFlightIfNotExists("SU-3004", "Москва", "Сочи");
                AddFlightIfNotExists("SU-3005", "Сочи", "Екатеринбург");

                // 32 пассажира + автоматическое оформление билетов
                string[] names = {
                    "Иванов Иван Иванович", "Петров Петр Петрович", "Сидорова Анна Сергеевна",
                    "Кузнецов Алексей Владимирович", "Смирнова Елена Дмитриевна", "Попов Андрей Николаевич",
                    "Васильева Ольга Игоревна", "Соколов Дмитрий Александрович", "Михайлова Мария Андреевна",
                    "Новиков Сергей Павлович", "Федорова Татьяна Валерьевна", "Морозов Владимир Ильич",
                    "Волкова Наталья Михайловна", "Алексеев Игорь Анатольевич", "Лебедева Светлана Юрьевна",
                    "Семенов Павел Викторович", "Егорова Ирина Васильевна", "Павлов Максим Олегович",
                    "Козлова Виктория Романовна", "Степанов Артем Евгеньевич", "Николаева Дарья Константиновна",
                    "Орлов Роман Денисович", "Андреева Екатерина Ильинична", "Макаров Никита Сергеевич",
                    "Никитина Полина Александровна", "Захаров Кирилл Андреевич", "Зайцева Юлия Максимовна",
                    "Соловьев Егор Дмитриевич", "Борисова Алина Владиславовна", "Яковлев Глеб Игоревич",
                    "Григорьева Ксения Павловна", "Романов Лев Алексеевич"
                };

                for (int i = 0; i < names.Length; i++)
                {
                    long depId = Convert.ToInt64(ExecuteScalar("SELECT AirportID FROM Airports WHERE CityName=@c",
                        new SQLiteParameter("@c", cities[i % cities.Length].Item1)));
                    long destId = Convert.ToInt64(ExecuteScalar("SELECT AirportID FROM Airports WHERE CityName=@c",
                        new SQLiteParameter("@c", cities[(i + 3) % cities.Length].Item1)));

                    var path = FindRouteBFS((int)depId, (int)destId);
                    if (path != null && path.Count > 0)
                    {
                        BookRoute((int)depId, (int)destId, names[i], path);
                    }
                    else
                    {
                        ExecuteNonQuery(@"
                            INSERT INTO Passengers (FullName, CurrentAirportID, DestAirportID, Status)
                            VALUES (@n, @dep, @dest, 'Покупка билетов')",
                            new SQLiteParameter("@n", names[i]),
                            new SQLiteParameter("@dep", depId),
                            new SQLiteParameter("@dest", destId));
                    }
                }

                LoadAllData();
                MessageBox.Show("Тестовые данные успешно сгенерированы! Таблицы содержат 30+ записей (включая билеты).");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка генерации: " + ex.Message);
            }
        }

        private void AddFlightIfNotExists(string fnum, string depCity, string arrCity)
        {
            long depId = Convert.ToInt64(ExecuteScalar("SELECT AirportID FROM Airports WHERE CityName=@c", new SQLiteParameter("@c", depCity)));
            long arrId = Convert.ToInt64(ExecuteScalar("SELECT AirportID FROM Airports WHERE CityName=@c", new SQLiteParameter("@c", arrCity)));
            string rname = $"Стыковочный {depCity} -> {arrCity} ({fnum})";
            ExecuteNonQuery("INSERT OR IGNORE INTO Routes (RouteName) VALUES (@rn)", new SQLiteParameter("@rn", rname));
            long rid = Convert.ToInt64(ExecuteScalar("SELECT RouteID FROM Routes WHERE RouteName=@rn", new SQLiteParameter("@rn", rname)));
            ExecuteNonQuery(@"
                INSERT OR IGNORE INTO Flights (RouteID, FlightNumber, DepAirportID, ArrAirportID, Capacity, StepOrder, Status)
                VALUES (@rid, @fn, @dep, @arr, 50, 1, 'Ожидание')",
                new SQLiteParameter("@rid", rid),
                new SQLiteParameter("@fn", fnum),
                new SQLiteParameter("@dep", depId),
                new SQLiteParameter("@arr", arrId));
        }

        // ==================== ДИАЛОГ ВВОДА ====================
        private string Prompt(string text, string caption, string defaultValue)
        {
            using (var f = new Form())
            {
                f.Text = caption;
                f.Size = new Size(400, 160);
                f.StartPosition = FormStartPosition.CenterParent;
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.MaximizeBox = false;
                f.MinimizeBox = false;
                var lbl = new Label { Text = text, Location = new Point(15, 15), AutoSize = true };
                var txt = new TextBox { Text = defaultValue, Location = new Point(15, 45), Width = 355 };
                var btnOk = new Button { Text = "OK", DialogResult = DialogResult.OK, Location = new Point(210, 80), Width = 75 };
                var btnCancel = new Button { Text = "Отмена", DialogResult = DialogResult.Cancel, Location = new Point(295, 80), Width = 75 };
                f.Controls.AddRange(new Control[] { lbl, txt, btnOk, btnCancel });
                f.AcceptButton = btnOk;
                f.CancelButton = btnCancel;
                return f.ShowDialog() == DialogResult.OK ? txt.Text : null;
            }
        }
    }
}