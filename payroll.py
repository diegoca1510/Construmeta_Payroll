import sqlite3
import pandas as pd
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path


DB_PATH = Path("/opt/payroll/construmeta.db")
EXCEL_PATH = Path("Construmeta All Employee.xlsx")


def round_money(val: Decimal) -> Decimal:
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def init_db(conn: sqlite3.Connection):
    cursor = conn.cursor()
    cursor.execute("PRAGMA foreign_keys = ON;")

    cursor.executescript("""
    CREATE TABLE IF NOT EXISTS employees (
        id INTEGER PRIMARY KEY,
        nombre TEXT NOT NULL,
        apellido1 TEXT NOT NULL,
        apellido2 TEXT,
        departamento TEXT,
        puesto TEXT,
        ubicacion TEXT,
        app_name TEXT UNIQUE,
        estado TEXT,
        fecha_de_ingreso TEXT,
        tiene_conyuge INTEGER DEFAULT 0,
        cantidad_hijos INTEGER DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS role_rates (
        puesto TEXT PRIMARY KEY,
        pay_type TEXT NOT NULL CHECK(pay_type IN ('hourly', 'salaried')),
        base_rate TEXT NOT NULL,
        site_bonus_eligible INTEGER DEFAULT 1
    );

    CREATE TABLE IF NOT EXISTS payroll_settings (
        clave TEXT PRIMARY KEY,
        valor TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS tax_brackets (
        tramo_id INTEGER PRIMARY KEY AUTOINCREMENT,
        desde TEXT NOT NULL,
        hasta TEXT,
        tasa TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS employee_deductions (
        deduccion_id INTEGER PRIMARY KEY AUTOINCREMENT,
        employee_id INTEGER NOT NULL,
        concepto TEXT NOT NULL,
        monto_quincenal TEXT NOT NULL,
        saldo_pendiente TEXT,
        activo INTEGER DEFAULT 1,
        FOREIGN KEY (employee_id) REFERENCES employees(id)
    );

    CREATE TABLE IF NOT EXISTS time_logs (
        log_id INTEGER PRIMARY KEY AUTOINCREMENT,
        employee_id INTEGER NOT NULL,
        work_date TEXT NOT NULL,
        regular_hours REAL DEFAULT 0,
        overtime_hours REAL DEFAULT 0,
        double_hours REAL DEFAULT 0,
        FOREIGN KEY (employee_id) REFERENCES employees(id)
    );

    CREATE TABLE IF NOT EXISTS payroll_ledger (
        ledger_id INTEGER PRIMARY KEY AUTOINCREMENT,
        employee_id INTEGER NOT NULL,
        year_month TEXT NOT NULL,
        quincena INTEGER NOT NULL CHECK(quincena IN (1, 2)),
        pay_period TEXT NOT NULL,
        base_pay TEXT NOT NULL,
        overtime_pay TEXT NOT NULL,
        bonus_pay TEXT NOT NULL,
        gross_pay TEXT NOT NULL,
        ccss_obrera TEXT NOT NULL,
        renta_quincenal TEXT NOT NULL,
        otras_deducciones TEXT NOT NULL,
        net_pay TEXT NOT NULL,
        cargas_patronales TEXT NOT NULL,
        provisiones TEXT NOT NULL,
        costo_empresa TEXT NOT NULL,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(employee_id, pay_period),
        FOREIGN KEY (employee_id) REFERENCES employees(id)
    );
    """)

    roles = [
        ("Jefe", "salaried", "1800000.00", 0),
        ("Administrador De Proyectos", "salaried", "1350000.00", 1),
        ("Contaduria", "salaried", "950000.00", 0),
        ("Asistente De Oficina", "salaried", "550000.00", 0),
        ("Capataz", "hourly", "4200.00", 1),
        ("Encargado", "hourly", "4000.00", 1),
        ("Soldador C", "hourly", "3800.00", 1),
        ("Armador / Soldador", "hourly", "3500.00", 1),
        ("Soldador", "hourly", "3300.00", 1),
        ("Armador", "hourly", "3100.00", 1),
        ("Tecnico", "hourly", "3200.00", 1),
        ("Pintor", "hourly", "2900.00", 1),
        ("Chofer", "hourly", "2800.00", 1),
        ("Ayudante avanzado", "hourly", "2500.00", 1),
        ("Ayudante", "hourly", "2100.00", 1),
    ]
    cursor.executemany("""
        INSERT OR IGNORE INTO role_rates (puesto, pay_type, base_rate, site_bonus_eligible)
        VALUES (?, ?, ?, ?);
    """, roles)

    settings = [
        ("ccss_obrera", "0.1083"),
        ("cargas_patronales", "0.2683"),
        ("provisiones", "0.1783"),
        ("credito_hijo", "1720.00"),
        ("credito_conyuge", "2600.00"),
        ("horas_base_periodo", "80"),
    ]
    cursor.executemany("""
        INSERT OR IGNORE INTO payroll_settings (clave, valor) VALUES (?, ?);
    """, settings)

    if cursor.execute("SELECT COUNT(*) FROM tax_brackets").fetchone()[0] == 0:
        brackets = [
            ("0.00", "922000.00", "0.00"),
            ("922000.00", "1353000.00", "0.10"),
            ("1353000.00", "2374000.00", "0.15"),
            ("2374000.00", "4748000.00", "0.20"),
            ("4748000.00", None, "0.25"),
        ]
        cursor.executemany("""
            INSERT INTO tax_brackets (desde, hasta, tasa) VALUES (?, ?, ?);
        """, brackets)

    conn.commit()


def sync_employees(conn: sqlite3.Connection, excel_file: Path):
    df = pd.read_excel(excel_file, sheet_name="Raw Data")
    df.columns = [
        "nombre", "apellido1", "apellido2", "departamento",
        "puesto", "ubicacion", "app_name", "id", "estado", "fecha_de_ingreso"
    ]
    df["apellido2"] = df["apellido2"].replace("-", None)
    df["fecha_de_ingreso"] = pd.to_datetime(df["fecha_de_ingreso"]).dt.strftime("%Y-%m-%d")

    records = df.to_dict(orient="records")
    conn.executemany("""
        INSERT INTO employees (
            id, nombre, apellido1, apellido2, departamento, puesto,
            ubicacion, app_name, estado, fecha_de_ingreso
        )
        VALUES (
            :id, :nombre, :apellido1, :apellido2, :departamento, :puesto,
            :ubicacion, :app_name, :estado, :fecha_de_ingreso
        )
        ON CONFLICT(id) DO UPDATE SET
            departamento=excluded.departamento,
            puesto=excluded.puesto,
            ubicacion=excluded.ubicacion,
            estado=excluded.estado;
    """, records)
    conn.commit()


def calcular_impuesto_mensual(
    salario_mensual: Decimal,
    tramos: list,
    hijos: int,
    conyuge: int,
    cred_hijo: Decimal,
    cred_conyuge: Decimal,
) -> Decimal:
    impuesto = Decimal("0.00")
    for t in tramos:
        desde = Decimal(t["desde"])
        hasta = Decimal(t["hasta"]) if t["hasta"] is not None else None
        tasa = Decimal(t["tasa"])
        if salario_mensual > desde:
            tope = min(salario_mensual, hasta) if hasta is not None else salario_mensual
            impuesto += (tope - desde) * tasa
    creditos = (Decimal(hijos) * cred_hijo) + (Decimal(conyuge) * cred_conyuge)
    return round_money(max(Decimal("0.00"), impuesto - creditos))


def run_payroll(
    conn: sqlite3.Connection,
    start_date: str,
    end_date: str,
    year_month: str,
    quincena: int,
    apply_deductions: bool = True,
):
    conn.row_factory = sqlite3.Row
    cfg = dict(conn.execute("SELECT clave, valor FROM payroll_settings").fetchall())
    tramos = conn.execute(
        "SELECT desde, hasta, tasa FROM tax_brackets ORDER BY CAST(desde AS REAL)"
    ).fetchall()

    tasa_ccss = Decimal(cfg["ccss_obrera"])
    tasa_patronal = Decimal(cfg["cargas_patronales"])
    tasa_provisiones = Decimal(cfg["provisiones"])
    cred_hijo = Decimal(cfg["credito_hijo"])
    cred_conyuge = Decimal(cfg["credito_conyuge"])
    horas_base = Decimal(cfg["horas_base_periodo"])

    rows = conn.execute("""
        SELECT
            e.id, e.nombre || ' ' || e.apellido1 AS full_name,
            e.departamento, e.puesto, e.ubicacion,
            e.tiene_conyuge, e.cantidad_hijos,
            r.pay_type, r.base_rate, r.site_bonus_eligible,
            COALESCE(SUM(t.regular_hours), 0) AS reg_hrs,
            COALESCE(SUM(t.overtime_hours), 0) AS ot_hrs,
            COALESCE(SUM(t.double_hours), 0) AS dbl_hrs
        FROM employees e
        JOIN role_rates r ON e.puesto = r.puesto
        LEFT JOIN time_logs t
            ON e.id = t.employee_id
            AND t.work_date BETWEEN ? AND ?
        WHERE e.estado = 'Activos'
        GROUP BY e.id;
    """, (start_date, end_date)).fetchall()

    remote_sites = {"Papagayo", "Zapotal", "Herradura"}
    lead_roles = {"Capataz", "Encargado", "Administrador De Proyectos"}
    period_label = f"{year_month}-Q{quincena}"
    payroll_rows = []

    for row in rows:
        rate = Decimal(row["base_rate"])
        reg_hrs = Decimal(str(row["reg_hrs"]))
        ot_hrs = Decimal(str(row["ot_hrs"]))
        dbl_hrs = Decimal(str(row["dbl_hrs"]))

        if row["pay_type"] == "salaried":
            base_pay = round_money(rate / Decimal("2"))
            ot_pay = Decimal("0.00")
        else:
            base_pay = round_money(rate * reg_hrs)
            ot_pay = round_money(
                (rate * Decimal("1.5") * ot_hrs)
                + (rate * Decimal("2.0") * dbl_hrs)
            )

        site_bonus = (
            Decimal("25000.00")
            if (row["site_bonus_eligible"] and row["ubicacion"] in remote_sites)
            else Decimal("0.00")
        )
        attendance_bonus = (
            round_money(base_pay * Decimal("0.05"))
            if (row["pay_type"] == "hourly" and reg_hrs >= horas_base)
            else Decimal("0.00")
        )
        lead_bonus = (
            round_money(base_pay * Decimal("0.10"))
            if row["puesto"] in lead_roles
            else Decimal("0.00")
        )

        total_bonus = site_bonus + attendance_bonus + lead_bonus
        gross_pay = base_pay + ot_pay + total_bonus
        ccss_obrera = round_money(gross_pay * tasa_ccss)

        if quincena == 1:
            impuesto_mes = calcular_impuesto_mensual(
                gross_pay * Decimal("2"),
                tramos,
                row["cantidad_hijos"],
                row["tiene_conyuge"],
                cred_hijo,
                cred_conyuge,
            )
            renta_quincenal = round_money(impuesto_mes / Decimal("2"))
        else:
            q1_row = conn.execute("""
                SELECT gross_pay, renta_quincenal FROM payroll_ledger
                WHERE employee_id = ? AND year_month = ? AND quincena = 1
            """, (row["id"], year_month)).fetchone()
            bruto_q1 = Decimal(q1_row["gross_pay"]) if q1_row else Decimal("0.00")
            renta_q1 = Decimal(q1_row["renta_quincenal"]) if q1_row else Decimal("0.00")

            impuesto_mes = calcular_impuesto_mensual(
                bruto_q1 + gross_pay,
                tramos,
                row["cantidad_hijos"],
                row["tiene_conyuge"],
                cred_hijo,
                cred_conyuge,
            )
            renta_quincenal = max(
                Decimal("0.00"),
                round_money(impuesto_mes - renta_q1),
            )

        otras_deducciones = Decimal("0.00")
        if apply_deductions:
            deds = conn.execute("""
                SELECT deduccion_id, monto_quincenal, saldo_pendiente
                FROM employee_deductions
                WHERE employee_id = ? AND activo = 1
            """, (row["id"],)).fetchall()
            for d in deds:
                cuota = Decimal(d["monto_quincenal"])
                if d["saldo_pendiente"] is not None:
                    saldo = Decimal(d["saldo_pendiente"])
                    aplicado = min(cuota, saldo)
                    nuevo_saldo = saldo - aplicado
                    conn.execute("""
                        UPDATE employee_deductions
                        SET saldo_pendiente = ?, activo = ?
                        WHERE deduccion_id = ?
                    """, (
                        str(nuevo_saldo),
                        1 if nuevo_saldo > 0 else 0,
                        d["deduccion_id"],
                    ))
                else:
                    aplicado = cuota
                otras_deducciones += aplicado
        otras_deducciones = round_money(otras_deducciones)

        net_pay = gross_pay - ccss_obrera - renta_quincenal - otras_deducciones
        cargas_patronales = round_money(gross_pay * tasa_patronal)
        provisiones = round_money(gross_pay * tasa_provisiones)
        costo_empresa = gross_pay + cargas_patronales + provisiones

        payroll_rows.append((
            row["id"], year_month, quincena, period_label,
            str(base_pay), str(ot_pay), str(total_bonus), str(gross_pay),
            str(ccss_obrera), str(renta_quincenal), str(otras_deducciones), str(net_pay),
            str(cargas_patronales), str(provisiones), str(costo_empresa),
        ))

    conn.executemany("""
        INSERT INTO payroll_ledger (
            employee_id, year_month, quincena, pay_period,
            base_pay, overtime_pay, bonus_pay, gross_pay,
            ccss_obrera, renta_quincenal, otras_deducciones, net_pay,
            cargas_patronales, provisiones, costo_empresa
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
    """, payroll_rows)
    conn.commit()
    print(f"Planilla {period_label} procesada para {len(payroll_rows)} empleados.")


if __name__ == "__main__":
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(DB_PATH) as conn:
        init_db(conn)
        sync_employees(conn, EXCEL_PATH)
        # run_payroll(conn, "2026-12-01", "2026-12-15", "2026-12", 1)
