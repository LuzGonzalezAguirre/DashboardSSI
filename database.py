"""
Database module for Dashboard SSI
Replaces JSON file storage with SQLite database
"""

import sqlite3
import os
from datetime import datetime, timedelta
from contextlib import contextmanager

# Database file path
DB_PATH = os.path.join(os.path.dirname(__file__), "data", "dashboard.db")


def ensure_data_directory():
    """Ensure data directory exists"""
    data_dir = os.path.join(os.path.dirname(__file__), "data")
    if not os.path.exists(data_dir):
        os.makedirs(data_dir)


@contextmanager
def get_db_connection():
    """Context manager for database connections"""
    ensure_data_directory()
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
    finally:
        conn.close()


def init_database():
    """Initialize database tables"""
    ensure_data_directory()
    with get_db_connection() as conn:
        cursor = conn.cursor()

        # Employees table
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS employees (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                department TEXT DEFAULT 'Assembly',
                turno TEXT DEFAULT 'A',
                created_date TEXT NOT NULL
            )
        ''')

        # Attendance history table
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS attendance_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                date TEXT NOT NULL,
                employee_id INTEGER NOT NULL,
                employee_name TEXT NOT NULL,
                status TEXT NOT NULL,
                shift TEXT NOT NULL,
                hours REAL DEFAULT 12.0,
                recorded_at TEXT NOT NULL,
                UNIQUE(date, employee_id)
            )
        ''')

        # Safety settings table
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS safety_settings (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                days_without_incident INTEGER DEFAULT 0,
                last_incident_date TEXT,
                updated_at TEXT
            )
        ''')

        # Weekly targets table
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS weekly_targets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                week_key TEXT NOT NULL,
                business_unit TEXT NOT NULL,
                general_target INTEGER DEFAULT 0,
                monday INTEGER,
                tuesday INTEGER,
                wednesday INTEGER,
                thursday INTEGER,
                friday INTEGER,
                saturday INTEGER,
                sunday INTEGER,
                updated_at TEXT,
                UNIQUE(week_key, business_unit)
            )
        ''')

        # Weekly WIP table
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS weekly_wip (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                week_key TEXT NOT NULL,
                business_unit TEXT NOT NULL,
                general_actual INTEGER DEFAULT 0,
                general_goal INTEGER DEFAULT 0,
                monday_actual INTEGER,
                monday_goal INTEGER,
                tuesday_actual INTEGER,
                tuesday_goal INTEGER,
                wednesday_actual INTEGER,
                wednesday_goal INTEGER,
                thursday_actual INTEGER,
                thursday_goal INTEGER,
                friday_actual INTEGER,
                friday_goal INTEGER,
                saturday_actual INTEGER,
                saturday_goal INTEGER,
                sunday_actual INTEGER,
                sunday_goal INTEGER,
                updated_at TEXT,
                UNIQUE(week_key, business_unit)
            )
        ''')

        # Safety incidents table
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS safety_incidents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                incident_date TEXT,
                description TEXT,
                severity TEXT,
                area TEXT,
                status TEXT DEFAULT 'Open',
                created_at TEXT NOT NULL,
                updated_at TEXT
            )
        ''')

        # Initialize safety settings with default row if not exists
        cursor.execute('''
            INSERT OR IGNORE INTO safety_settings (id, days_without_incident, last_incident_date, updated_at)
            VALUES (1, 0, NULL, NULL)
        ''')

        conn.commit()


# ============================================================================
# EMPLOYEES FUNCTIONS
# ============================================================================

def load_employees():
    """Load all employees from database"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('SELECT id, name, department, turno, created_date FROM employees ORDER BY name')
        rows = cursor.fetchall()
        return [dict(row) for row in rows]


def save_employees(employees):
    """Save employees list to database (replaces all)"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('DELETE FROM employees')
        for emp in employees:
            cursor.execute('''
                INSERT INTO employees (id, name, department, turno, created_date)
                VALUES (?, ?, ?, ?, ?)
            ''', (emp.get('id'), emp['name'], emp.get('department', 'Assembly'),
                  emp.get('turno', 'A'), emp.get('created_date', datetime.now().strftime('%Y-%m-%d'))))
        conn.commit()
    return True


def add_employee(name, department="Assembly", turno="A"):
    """Add a new employee"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            INSERT INTO employees (name, department, turno, created_date)
            VALUES (?, ?, ?, ?)
        ''', (name.strip(), department, turno, datetime.now().strftime('%Y-%m-%d')))
        conn.commit()
    return True


def delete_employee(employee_id):
    """Delete an employee by ID"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('DELETE FROM employees WHERE id = ?', (employee_id,))
        conn.commit()
    return True


# ============================================================================
# ATTENDANCE FUNCTIONS
# ============================================================================

def load_attendance_history():
    """Load all attendance history from database"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            SELECT date, employee_id, employee_name, status, shift, hours, recorded_at
            FROM attendance_history
            ORDER BY date DESC, employee_name
        ''')
        rows = cursor.fetchall()
        return [dict(row) for row in rows]


def save_attendance_record(date, employee_id, employee_name, status, shift, hours=12.0):
    """Save or update a single attendance record"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        recorded_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        cursor.execute('''
            INSERT INTO attendance_history (date, employee_id, employee_name, status, shift, hours, recorded_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(date, employee_id) DO UPDATE SET
                employee_name = excluded.employee_name,
                status = excluded.status,
                shift = excluded.shift,
                hours = excluded.hours,
                recorded_at = excluded.recorded_at
        ''', (date, employee_id, employee_name, status, shift, hours, recorded_at))
        conn.commit()
    return True


def get_attendance_for_date(date):
    """Get attendance records for a specific date"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            SELECT date, employee_id, employee_name, status, shift, hours, recorded_at
            FROM attendance_history
            WHERE date = ?
        ''', (date,))
        rows = cursor.fetchall()
        return [dict(row) for row in rows]


# ============================================================================
# SAFETY SETTINGS FUNCTIONS
# ============================================================================

def load_safety_settings():
    """Load safety settings from database"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('SELECT days_without_incident, last_incident_date, updated_at FROM safety_settings WHERE id = 1')
        row = cursor.fetchone()
        if row:
            return dict(row)
        return {'days_without_incident': 0, 'last_incident_date': None, 'updated_at': None}


def save_safety_settings(settings):
    """Save safety settings to database"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        updated_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        cursor.execute('''
            UPDATE safety_settings
            SET days_without_incident = ?, last_incident_date = ?, updated_at = ?
            WHERE id = 1
        ''', (settings.get('days_without_incident', 0), settings.get('last_incident_date'), updated_at))
        conn.commit()
    return True


def update_days_without_incident(days, last_incident_date=None):
    """Update days without incident"""
    settings = load_safety_settings()
    settings['days_without_incident'] = days
    if last_incident_date:
        settings['last_incident_date'] = last_incident_date
    return save_safety_settings(settings)


# ============================================================================
# WEEKLY TARGETS FUNCTIONS
# ============================================================================

def get_week_key(date):
    """Generate week key from date (Monday of that week)"""
    days_since_monday = date.weekday()
    monday = date - timedelta(days=days_since_monday)
    return monday.strftime('%Y-%m-%d')


def load_weekly_targets():
    """Load all weekly targets from database as dict"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM weekly_targets')
        rows = cursor.fetchall()

        result = {}
        for row in rows:
            row_dict = dict(row)
            week_key = row_dict['week_key']
            bu = row_dict['business_unit']

            if week_key not in result:
                result[week_key] = {}

            result[week_key][bu] = {
                'general_target': row_dict['general_target'],
                'monday': row_dict['monday'],
                'tuesday': row_dict['tuesday'],
                'wednesday': row_dict['wednesday'],
                'thursday': row_dict['thursday'],
                'friday': row_dict['friday'],
                'saturday': row_dict['saturday'],
                'sunday': row_dict['sunday']
            }
            if row_dict['updated_at']:
                result[week_key]['updated_at'] = row_dict['updated_at']

        return result


def get_week_targets(date, business_unit):
    """Get targets for a specific week and business unit"""
    week_key = get_week_key(date)

    default_structure = {
        'general_target': 400 if business_unit == "Volvo" else 100,
        'monday': None,
        'tuesday': None,
        'wednesday': None,
        'thursday': None,
        'friday': None,
        'saturday': None,
        'sunday': None
    }

    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            SELECT general_target, monday, tuesday, wednesday, thursday, friday, saturday, sunday
            FROM weekly_targets
            WHERE week_key = ? AND business_unit = ?
        ''', (week_key, business_unit.lower()))
        row = cursor.fetchone()

        if row:
            saved_data = dict(row)
            default_structure.update({k: v for k, v in saved_data.items() if v is not None})

    return default_structure


def save_week_targets(date, business_unit, targets_data):
    """Save targets for a specific week and business unit"""
    week_key = get_week_key(date)
    days = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday']
    general_target = targets_data.get('general_target', 0)
    updated_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    # Prepare values for each day
    day_values = {}
    for day in days:
        day_value = targets_data.get(day)
        day_values[day] = day_value if day_value is not None else general_target

    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            INSERT INTO weekly_targets (week_key, business_unit, general_target,
                monday, tuesday, wednesday, thursday, friday, saturday, sunday, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(week_key, business_unit) DO UPDATE SET
                general_target = excluded.general_target,
                monday = excluded.monday,
                tuesday = excluded.tuesday,
                wednesday = excluded.wednesday,
                thursday = excluded.thursday,
                friday = excluded.friday,
                saturday = excluded.saturday,
                sunday = excluded.sunday,
                updated_at = excluded.updated_at
        ''', (week_key, business_unit.lower(), general_target,
              day_values['monday'], day_values['tuesday'], day_values['wednesday'],
              day_values['thursday'], day_values['friday'], day_values['saturday'],
              day_values['sunday'], updated_at))
        conn.commit()
    return True


def get_target_for_date(date, business_unit):
    """Get the target for a specific date"""
    week_targets = get_week_targets(date, business_unit)
    day_name = date.strftime('%A').lower()

    day_target = week_targets.get(day_name)
    if day_target is not None:
        return day_target
    else:
        return week_targets.get('general_target', 0)


def get_weekly_total_target(date, business_unit):
    """Calculate total weekly target based on daily targets"""
    week_key = get_week_key(date)
    week_start = datetime.strptime(week_key, '%Y-%m-%d').date()

    total = 0
    for i in range(7):
        current_date = week_start + timedelta(days=i)
        day_target = get_target_for_date(current_date, business_unit)
        total += day_target

    return total


# ============================================================================
# WEEKLY WIP FUNCTIONS
# ============================================================================

def load_weekly_wip():
    """Load all weekly WIP data from database as dict"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM weekly_wip')
        rows = cursor.fetchall()

        result = {}
        for row in rows:
            row_dict = dict(row)
            week_key = row_dict['week_key']
            bu = row_dict['business_unit']

            if week_key not in result:
                result[week_key] = {}

            result[week_key][bu] = {
                'general_actual': row_dict['general_actual'],
                'general_goal': row_dict['general_goal'],
                'monday_actual': row_dict['monday_actual'],
                'monday_goal': row_dict['monday_goal'],
                'tuesday_actual': row_dict['tuesday_actual'],
                'tuesday_goal': row_dict['tuesday_goal'],
                'wednesday_actual': row_dict['wednesday_actual'],
                'wednesday_goal': row_dict['wednesday_goal'],
                'thursday_actual': row_dict['thursday_actual'],
                'thursday_goal': row_dict['thursday_goal'],
                'friday_actual': row_dict['friday_actual'],
                'friday_goal': row_dict['friday_goal'],
                'saturday_actual': row_dict['saturday_actual'],
                'saturday_goal': row_dict['saturday_goal'],
                'sunday_actual': row_dict['sunday_actual'],
                'sunday_goal': row_dict['sunday_goal']
            }
            if row_dict['updated_at']:
                result[week_key]['updated_at'] = row_dict['updated_at']

        return result


def get_week_wip(date, business_unit):
    """Get WIP data for a specific week and business unit"""
    week_key = get_week_key(date)

    default_structure = {
        'general_actual': 0,
        'general_goal': 500 if business_unit == "Volvo" else 200,
        'monday_actual': None, 'monday_goal': None,
        'tuesday_actual': None, 'tuesday_goal': None,
        'wednesday_actual': None, 'wednesday_goal': None,
        'thursday_actual': None, 'thursday_goal': None,
        'friday_actual': None, 'friday_goal': None,
        'saturday_actual': None, 'saturday_goal': None,
        'sunday_actual': None, 'sunday_goal': None
    }

    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            SELECT general_actual, general_goal,
                   monday_actual, monday_goal, tuesday_actual, tuesday_goal,
                   wednesday_actual, wednesday_goal, thursday_actual, thursday_goal,
                   friday_actual, friday_goal, saturday_actual, saturday_goal,
                   sunday_actual, sunday_goal
            FROM weekly_wip
            WHERE week_key = ? AND business_unit = ?
        ''', (week_key, business_unit.lower()))
        row = cursor.fetchone()

        if row:
            saved_data = dict(row)
            default_structure.update({k: v for k, v in saved_data.items() if v is not None})

    return default_structure


def save_week_wip(date, business_unit, wip_data):
    """Save WIP data for a specific week and business unit"""
    week_key = get_week_key(date)
    days = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday']
    general_actual = wip_data.get('general_actual', 0)
    general_goal = wip_data.get('general_goal', 0)
    updated_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    # Prepare values for each day
    day_values = {}
    for day in days:
        actual_value = wip_data.get(f'{day}_actual')
        goal_value = wip_data.get(f'{day}_goal')
        day_values[f'{day}_actual'] = actual_value if actual_value is not None else general_actual
        day_values[f'{day}_goal'] = goal_value if goal_value is not None else general_goal

    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            INSERT INTO weekly_wip (week_key, business_unit, general_actual, general_goal,
                monday_actual, monday_goal, tuesday_actual, tuesday_goal,
                wednesday_actual, wednesday_goal, thursday_actual, thursday_goal,
                friday_actual, friday_goal, saturday_actual, saturday_goal,
                sunday_actual, sunday_goal, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(week_key, business_unit) DO UPDATE SET
                general_actual = excluded.general_actual,
                general_goal = excluded.general_goal,
                monday_actual = excluded.monday_actual,
                monday_goal = excluded.monday_goal,
                tuesday_actual = excluded.tuesday_actual,
                tuesday_goal = excluded.tuesday_goal,
                wednesday_actual = excluded.wednesday_actual,
                wednesday_goal = excluded.wednesday_goal,
                thursday_actual = excluded.thursday_actual,
                thursday_goal = excluded.thursday_goal,
                friday_actual = excluded.friday_actual,
                friday_goal = excluded.friday_goal,
                saturday_actual = excluded.saturday_actual,
                saturday_goal = excluded.saturday_goal,
                sunday_actual = excluded.sunday_actual,
                sunday_goal = excluded.sunday_goal,
                updated_at = excluded.updated_at
        ''', (week_key, business_unit.lower(), general_actual, general_goal,
              day_values['monday_actual'], day_values['monday_goal'],
              day_values['tuesday_actual'], day_values['tuesday_goal'],
              day_values['wednesday_actual'], day_values['wednesday_goal'],
              day_values['thursday_actual'], day_values['thursday_goal'],
              day_values['friday_actual'], day_values['friday_goal'],
              day_values['saturday_actual'], day_values['saturday_goal'],
              day_values['sunday_actual'], day_values['sunday_goal'],
              updated_at))
        conn.commit()
    return True


def get_wip_for_date(date, business_unit, metric='actual'):
    """Get WIP actual or goal for a specific date"""
    week_wip = get_week_wip(date, business_unit)
    day_name = date.strftime('%A').lower()

    day_key = f"{day_name}_{metric}"
    day_value = week_wip.get(day_key)

    if day_value is not None:
        return day_value
    else:
        return week_wip.get(f'general_{metric}', 0)


# ============================================================================
# SAFETY INCIDENTS FUNCTIONS
# ============================================================================

def load_incidents():
    """Load all safety incidents from database"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            SELECT id, incident_date, description, severity, area, status, created_at, updated_at
            FROM safety_incidents
            ORDER BY created_at DESC
        ''')
        rows = cursor.fetchall()
        # Map database fields to expected field names for compatibility
        result = []
        for row in rows:
            row_dict = dict(row)
            # Add compatibility aliases (ensure non-None values for string operations)
            row_dict['date'] = row_dict.get('incident_date') or ''
            row_dict['type'] = row_dict.get('severity') or ''
            result.append(row_dict)
        return result


def save_incidents(incidents):
    """Save incidents list to database (replaces all)"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute('DELETE FROM safety_incidents')
        for inc in incidents:
            cursor.execute('''
                INSERT INTO safety_incidents (id, incident_date, description, severity, area, status, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ''', (inc.get('id'), inc.get('incident_date'), inc.get('description'),
                  inc.get('severity'), inc.get('area'), inc.get('status', 'Open'),
                  inc.get('created_at', datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
                  inc.get('updated_at')))
        conn.commit()
    return True


def add_incident(incident_data):
    """Add a new safety incident"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        created_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        cursor.execute('''
            INSERT INTO safety_incidents (incident_date, description, severity, area, status, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
        ''', (incident_data.get('incident_date'), incident_data.get('description'),
              incident_data.get('severity'), incident_data.get('area'), 'Open', created_at))
        conn.commit()
        return cursor.lastrowid
    return None


def update_incident_status(incident_id, new_status):
    """Update incident status"""
    with get_db_connection() as conn:
        cursor = conn.cursor()
        updated_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        cursor.execute('''
            UPDATE safety_incidents
            SET status = ?, updated_at = ?
            WHERE id = ?
        ''', (new_status, updated_at, incident_id))
        conn.commit()
        return cursor.rowcount > 0


# ============================================================================
# MIGRATION FUNCTION - Import data from JSON files
# ============================================================================

def migrate_from_json():
    """Migrate existing JSON data to SQLite database"""
    import json

    data_dir = os.path.join(os.path.dirname(__file__), "data")
    migrated = []

    # Migrate employees
    employees_file = os.path.join(data_dir, "employees.json")
    if os.path.exists(employees_file):
        try:
            with open(employees_file, 'r', encoding='utf-8') as f:
                employees = json.load(f)
            if employees:
                save_employees(employees)
                migrated.append(f"employees: {len(employees)} records")
        except Exception as e:
            print(f"Error migrating employees: {e}")

    # Migrate attendance history
    attendance_file = os.path.join(data_dir, "attendance_history.json")
    if os.path.exists(attendance_file):
        try:
            with open(attendance_file, 'r', encoding='utf-8') as f:
                attendance = json.load(f)
            count = 0
            for record in attendance:
                save_attendance_record(
                    record['date'],
                    record['employee_id'],
                    record['employee_name'],
                    record['status'],
                    record['shift'],
                    record.get('hours', 12.0)
                )
                count += 1
            migrated.append(f"attendance: {count} records")
        except Exception as e:
            print(f"Error migrating attendance: {e}")

    # Migrate safety settings
    safety_file = os.path.join(data_dir, "safety_settings.json")
    if os.path.exists(safety_file):
        try:
            with open(safety_file, 'r', encoding='utf-8') as f:
                settings = json.load(f)
            save_safety_settings(settings)
            migrated.append("safety_settings: 1 record")
        except Exception as e:
            print(f"Error migrating safety settings: {e}")

    # Migrate weekly targets
    targets_file = os.path.join(data_dir, "weekly_targets.json")
    if os.path.exists(targets_file):
        try:
            with open(targets_file, 'r', encoding='utf-8') as f:
                all_targets = json.load(f)
            count = 0
            for week_key, week_data in all_targets.items():
                for bu in ['volvo', 'cummins']:
                    if bu in week_data:
                        # Create a date from week_key
                        week_date = datetime.strptime(week_key, '%Y-%m-%d').date()
                        save_week_targets(week_date, bu, week_data[bu])
                        count += 1
            migrated.append(f"weekly_targets: {count} records")
        except Exception as e:
            print(f"Error migrating weekly targets: {e}")

    # Migrate weekly WIP
    wip_file = os.path.join(data_dir, "weekly_wip.json")
    if os.path.exists(wip_file):
        try:
            with open(wip_file, 'r', encoding='utf-8') as f:
                all_wip = json.load(f)
            count = 0
            for week_key, week_data in all_wip.items():
                for bu in ['volvo', 'cummins']:
                    if bu in week_data:
                        week_date = datetime.strptime(week_key, '%Y-%m-%d').date()
                        save_week_wip(week_date, bu, week_data[bu])
                        count += 1
            migrated.append(f"weekly_wip: {count} records")
        except Exception as e:
            print(f"Error migrating weekly WIP: {e}")

    # Migrate safety incidents
    incidents_file = os.path.join(data_dir, "safety_incidents.json")
    if os.path.exists(incidents_file):
        try:
            with open(incidents_file, 'r', encoding='utf-8') as f:
                incidents = json.load(f)
            if incidents:
                save_incidents(incidents)
                migrated.append(f"safety_incidents: {len(incidents)} records")
        except Exception as e:
            print(f"Error migrating safety incidents: {e}")

    return migrated


# Initialize database when module is imported
init_database()
