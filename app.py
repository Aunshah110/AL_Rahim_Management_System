import os
import re, io, base64
from functools import wraps
from datetime import timedelta
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from flask import Flask, current_app, render_template, request, redirect, url_for, session, flash, send_file
from flask_bcrypt import Bcrypt
from datetime import datetime
from flask_wtf.csrf import CSRFProtect
import psycopg2
from psycopg2.extras import RealDictCursor
from dotenv import load_dotenv

load_dotenv()

app = Flask(__name__)

# --- SECURITY CONFIGURATION ---
app.config['SECRET_KEY'] = os.getenv('SECRET_KEY')
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(minutes=30)
app.config['SESSION_COOKIE_SECURE'] = False  # Set to True in production (HTTPS)

# --- CONSTANTS ---
ALLOWED_ROLES = (
    'Weight Manager',
    'Store Manager',
    'Admin',
    'Production Manager',
    'Dispatch Manager',
    'Utilities Manager',
    'Lab Manager',
)
USER_ID_PATTERN = re.compile(r'^[A-Za-z0-9_-]{3,50}$')
WEIGHT_PRODUCTS = ('Tomato', 'Mango', 'Pulp', 'Guava')
VEHICLE_NO_PATTERN = re.compile(r'^[A-Za-z]{3,4}-[0-9]{3,4}$')
LAB_FRUITS = ('Tomato', 'Mango', 'Guava', 'Pulp')
LAB_FILLING_TYPES = ('Aseptic Filling', 'Non-Aseptic Filling')

bcrypt = Bcrypt(app)
csrf = CSRFProtect(app)

# --- DATABASE CONNECTION ---
def get_db_connection():
    conn = psycopg2.connect(os.getenv('DATABASE_URL'))
    conn.cursor_factory = RealDictCursor
    return conn

def init_db():
    """Initialize all tables with strict constraints and FKs."""
    conn = get_db_connection()
    cur = conn.cursor()

    # --- USERS ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            user_id VARCHAR(50) PRIMARY KEY,
            full_name VARCHAR(100) NOT NULL,
            role VARCHAR(50) NOT NULL,
            password_hash TEXT NOT NULL,
            is_active BOOLEAN DEFAULT TRUE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)

    # --- PRODUCTION BATCHES (Master batch table) ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS production_batches (
            id BIGSERIAL PRIMARY KEY,
            batch_no VARCHAR(50) NOT NULL UNIQUE,
            product_type VARCHAR(50) NOT NULL,
            brix NUMERIC(6,2),
            ph NUMERIC(6,2),
            acidity NUMERIC(6,2),
            color NUMERIC(6,2),
            consistency NUMERIC(6,2),
            avg_brix_raw_fruit NUMERIC(6,2),
            drum_type VARCHAR(50),
            party VARCHAR(100),
            production_date DATE,
            crushing_start TIMESTAMP,
            crushing_stop TIMESTAMP,
            total_crushing_time INTERVAL,
            filling_start TIMESTAMP,
            filling_end TIMESTAMP,
            total_filling_time INTERVAL,
            aseptic_qty INTEGER CHECK (aseptic_qty >= 0),
            aseptic_total INTEGER CHECK (aseptic_total >= 0),
            non_aseptic_qty INTEGER CHECK (non_aseptic_qty >= 0),
            non_aseptic_total INTEGER CHECK (non_aseptic_total >= 0),
            sample_packing INTEGER CHECK (sample_packing > 0),
            sample_qty INTEGER CHECK (sample_qty >= 0),
            sample_total INTEGER CHECK (sample_total >= 0),
            total_production INTEGER CHECK (total_production >= 0),
            hb_qty INTEGER,
            cb_qty INTEGER,
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)

    # --- WEIGHT RECORDS ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS weight_records (
            id BIGSERIAL PRIMARY KEY,
            batch_id BIGINT NOT NULL UNIQUE
                REFERENCES production_batches(id) ON DELETE RESTRICT,
            gross_input NUMERIC(10,2) NOT NULL CHECK (gross_input >= 0),
            sorted_tomato NUMERIC(10,2) NOT NULL CHECK (sorted_tomato >= 0),
            crushing_waste NUMERIC(10,2) NOT NULL CHECK (crushing_waste >= 0),
            tentative_process_waste NUMERIC(10,2) DEFAULT 0 CHECK (tentative_process_waste >= 0),
            other_waste NUMERIC(10,2) DEFAULT 0 CHECK (other_waste >= 0),
            total_waste NUMERIC(10,2) NOT NULL CHECK (total_waste >= 0),
            net_input NUMERIC(10,2) NOT NULL CHECK (net_input >= 0),
            waste_percent NUMERIC(6,2) DEFAULT 0 CHECK (waste_percent >= 0),
            net_percent   NUMERIC(6,2) DEFAULT 0 CHECK (net_percent >= 0),
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)

        # --- ELECTRICAL RECORDS ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS utilities_records (
        id BIGSERIAL PRIMARY KEY,
        batch_id BIGINT NOT NULL UNIQUE REFERENCES production_batches(id) ON DELETE RESTRICT,
        electricity_units NUMERIC(12,2) NOT NULL CHECK (electricity_units >= 0),
        furnace_oil_liters NUMERIC(12,2) NOT NULL CHECK (furnace_oil_liters >= 0),
        diesel_liters NUMERIC(12,2) NOT NULL CHECK (diesel_liters >= 0),
        created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    );
    """)

        # --- ADMIN RECORDS ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS admin_records (
            id BIGSERIAL PRIMARY KEY,
            batch_id BIGINT NOT NULL UNIQUE
                REFERENCES production_batches(id) ON DELETE RESTRICT,
            operating_labor INTEGER NOT NULL CHECK (operating_labor >= 0),
            boiling_operator INTEGER NOT NULL CHECK (boiling_operator >= 0),
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)

        # --- STORE RECORDS (all decimal) ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS store_records (
            id BIGSERIAL PRIMARY KEY,
            batch_id BIGINT NOT NULL UNIQUE
                REFERENCES production_batches(id) ON DELETE RESTRICT,
            citric_acid NUMERIC(12,2) NOT NULL CHECK (citric_acid >= 0),
            ascorbic_acid NUMERIC(12,2) NOT NULL CHECK (ascorbic_acid >= 0),
            caustic_soda NUMERIC(12,2) NOT NULL CHECK (caustic_soda >= 0),
            nitric_acid NUMERIC(12,2) NOT NULL CHECK (nitric_acid >= 0),
            drums NUMERIC(12,2) NOT NULL CHECK (drums >= 0),
            aseptic_bags_single_layer NUMERIC(12,2) NOT NULL CHECK (aseptic_bags_single_layer >= 0),
            polythene_bags NUMERIC(12,2) NOT NULL CHECK (polythene_bags >= 0),
            sample_bags_2_5_l NUMERIC(12,2) NOT NULL CHECK (sample_bags_2_5_l >= 0),
            sample_bags_3_l NUMERIC(12,2) NOT NULL CHECK (sample_bags_3_l >= 0),
            wooden_pallets NUMERIC(12,2) NOT NULL CHECK (wooden_pallets >= 0),
            drum_wrapping NUMERIC(12,2) NOT NULL CHECK (drum_wrapping >= 0),
            shrink_wrapping NUMERIC(12,2) NOT NULL CHECK (shrink_wrapping >= 0),
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)

        # --- WEIGHT MANAGER: WEIGHT DATA ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS weight_data (
            serial_no BIGSERIAL PRIMARY KEY,
            date DATE NOT NULL,
            party_name VARCHAR(120) NOT NULL,
            product VARCHAR(30) NOT NULL
                CHECK (product IN ('Tomato', 'Mango', 'Pulp', 'Guava')),
            net_weight NUMERIC(12,2) NOT NULL CHECK (net_weight >= 0),
            vehicle_no VARCHAR(20) NOT NULL,
            outward_no INTEGER NOT NULL CHECK (outward_no >= 0),
            rejection NUMERIC(12,2) DEFAULT 0 CHECK (rejection >= 0),
            location_code VARCHAR(50),
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_weight_data_date  ON weight_data(date);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_weight_data_party ON weight_data(party_name);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_weight_data_user  ON weight_data(created_by);")

    # --- WEIGHT MANAGER: WASTE DATA ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS waste_data (
            serial_no BIGSERIAL PRIMARY KEY,
            date DATE NOT NULL,
            party_name VARCHAR(120) NOT NULL,
            product VARCHAR(30) NOT NULL DEFAULT 'Waste',
            quantity NUMERIC(12,2) NOT NULL CHECK (quantity >= 0),
            vehicle_no VARCHAR(20),
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_waste_data_date ON waste_data(date);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_waste_data_user ON waste_data(created_by);")

    # --- WEIGHT MANAGER: REJECTION DATA ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS rejection_data (
            serial_no BIGSERIAL PRIMARY KEY,
            date DATE NOT NULL,
            party_name VARCHAR(120) NOT NULL,
            product VARCHAR(30) NOT NULL DEFAULT 'Waste',
            quantity NUMERIC(12,2) NOT NULL CHECK (quantity >= 0),
            vehicle_no VARCHAR(20),
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)

        # ---------- LAB MANAGER: TANK ANALYSIS ----------
    cur.execute("""
        CREATE TABLE IF NOT EXISTS lab_tank_analysis (
            serial_no BIGSERIAL PRIMARY KEY,
            batch_id BIGINT NOT NULL REFERENCES production_batches(id) ON DELETE RESTRICT,
            fruit_type VARCHAR(20) NOT NULL,
            date DATE NOT NULL,
            start_time TIME NOT NULL,
            end_time TIME NOT NULL,
            t1_ph NUMERIC(5,2), t1_brix NUMERIC(6,2), t1_acidity NUMERIC(5,2), t1_remarks TEXT,
            t2_ph NUMERIC(5,2), t2_brix NUMERIC(6,2), t2_acidity NUMERIC(5,2), t2_remarks TEXT,
            t3_ph NUMERIC(5,2), t3_brix NUMERIC(6,2), t3_acidity NUMERIC(5,2), t3_remarks TEXT,
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_tank_date   ON lab_tank_analysis(date);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_tank_batch  ON lab_tank_analysis(batch_id);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_tank_user   ON lab_tank_analysis(created_by);")

    # ---------- LAB MANAGER: EVAPORATOR ANALYSIS ----------
    cur.execute("""
        CREATE TABLE IF NOT EXISTS lab_evaporator_analysis (
            serial_no BIGSERIAL PRIMARY KEY,
            batch_id BIGINT NOT NULL REFERENCES production_batches(id) ON DELETE RESTRICT,
            fruit_type VARCHAR(20) NOT NULL,
            date DATE NOT NULL,
            time TIME NOT NULL,
            ph NUMERIC(5,2), brix NUMERIC(6,2), acidity NUMERIC(5,2),
            color_ab NUMERIC(6,2), consistency NUMERIC(6,2),
            remarks TEXT,
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_evap_date  ON lab_evaporator_analysis(date);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_evap_batch ON lab_evaporator_analysis(batch_id);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_evap_user  ON lab_evaporator_analysis(created_by);")

    # ---------- LAB MANAGER: FILLING ANALYSIS ----------
    cur.execute("""
        CREATE TABLE IF NOT EXISTS lab_filling_analysis (
            serial_no BIGSERIAL PRIMARY KEY,
            batch_id BIGINT NOT NULL REFERENCES production_batches(id) ON DELETE RESTRICT,
            fruit_type VARCHAR(20) NOT NULL,
            filling_type VARCHAR(30) NOT NULL
                CHECK (filling_type IN ('Aseptic Filling', 'Non-Aseptic Filling')),
            date DATE NOT NULL,
            time TIME NOT NULL,
            drum_no INTEGER NOT NULL CHECK (drum_no >= 0),
            ph NUMERIC(5,2), brix NUMERIC(6,2), acidity NUMERIC(5,2),
            consistency NUMERIC(6,2),
            color_l NUMERIC(6,2), color_a NUMERIC(6,2),
            color_b NUMERIC(6,2), color_ab NUMERIC(6,2),
            remarks TEXT,
            created_by VARCHAR(50) NOT NULL REFERENCES users(user_id) ON UPDATE CASCADE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_fill_date  ON lab_filling_analysis(date);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_fill_batch ON lab_filling_analysis(batch_id);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_lab_fill_user  ON lab_filling_analysis(created_by);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_rejection_data_date ON rejection_data(date);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_rejection_data_user ON rejection_data(created_by);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_store_created_by ON store_records(created_by);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_admin_created_by ON admin_records(created_by);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_utilities_created_by ON utilities_records(created_by);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_weight_created_by ON weight_records(created_by);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_batches_created_by ON production_batches(created_by);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_batches_production_date ON production_batches(production_date);")

    # Default Super Admin
    cur.execute("SELECT user_id FROM users WHERE user_id = %s", ('SA-001',))
    if not cur.fetchone():
        hashed_pw = bcrypt.generate_password_hash('Admin@123').decode('utf-8')
        cur.execute("""
            INSERT INTO users (user_id, full_name, role, password_hash)
            VALUES (%s, %s, %s, %s)
        """, ('SA-001', 'System Super Admin', 'SUPER_ADMIN', hashed_pw))

    conn.commit()
    cur.close()
    conn.close()

# --- ACCESS CONTROL DECORATORS --- aun
def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash('Please log in to access this page.', 'danger')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

#--- ROLE-BASED ACCESS CONTROL DECORATOR --- aun
def role_required(allowed_roles):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if 'user_id' not in session:
                return redirect(url_for('login'))
            if session.get('role') not in allowed_roles:
                flash('Unauthorized access! You do not have permission to view this dashboard.', 'danger')
                return redirect(url_for('logout'))
            return f(*args, **kwargs)
        return decorated_function
    return decorator


# --- ROUTES --- aun
@app.route('/')
def index():
    """Directly redirect to login as per requirement."""
    if 'user_id' in session:
        return redirect(url_for('route_by_role'))
    return redirect(url_for('login'))

#--- LOGIN ROUTE --- aun
@app.route('/login', methods=['GET', 'POST'])
def login():
    if 'user_id' in session:
        return redirect(url_for('route_by_role'))

    if request.method == 'POST':
        user_id = request.form.get('user_id', '').strip()
        password = request.form.get('password', '')

        if not user_id or not password:
            flash('User ID and Password are required.', 'danger')
            return render_template('login.html')

        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("SELECT * FROM users WHERE user_id = %s AND is_active = TRUE", (user_id,))
        user = cur.fetchone()
        cur.close()
        conn.close()

        if user and bcrypt.check_password_hash(user['password_hash'], password):
            session.clear()  # Prevent session fixation
            session.permanent = True
            session['user_id'] = user['user_id']
            session['full_name'] = user['full_name']
            session['role'] = user['role']
            return redirect(url_for('route_by_role'))
        else:
            flash('Invalid User ID or Password, or account is inactive.', 'danger')

    return render_template('login.html')
# --- HELPER: validate password ---
def is_valid_password(pw: str) -> bool:
    return isinstance(pw, str) and len(pw) >= 6


# --- ROLE DISPATCH ---
@app.route('/dashboard')
@login_required
def route_by_role():
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(
        "SELECT is_active, role, full_name FROM users WHERE user_id = %s",
        (session['user_id'],)
    )
    user = cur.fetchone()
    cur.close()
    conn.close()

    if not user or not user['is_active']:
        session.clear()
        flash('Your account has been deactivated. Contact Super Admin.', 'danger')
        return redirect(url_for('login'))

    session['role'] = user['role']
    session['full_name'] = user['full_name']

    if session['role'] == 'SUPER_ADMIN':
        return redirect(url_for('super_admin_dashboard'))

    return redirect(url_for('user_dashboard'))


@app.route('/user/dashboard')
@login_required
def user_dashboard():
    """Unified dashboard for all non-super-admin roles."""
    if session.get('role') == 'SUPER_ADMIN':
        return redirect(url_for('super_admin_dashboard'))
    return render_template('user_dashboard.html')


@app.route('/logout')
def logout():
    session.clear()
    flash('You have been logged out.', 'success')
    return redirect(url_for('login'))


# --- SUPER ADMIN: CREATE USER ---
@app.route('/super_admin/dashboard', methods=['GET', 'POST'])
@login_required
@role_required(['SUPER_ADMIN'])
def super_admin_dashboard():
    conn = get_db_connection()
    cur = conn.cursor()

    if request.method == 'POST':
        new_id = request.form.get('new_user_id', '').strip()
        new_name = request.form.get('new_full_name', '').strip()
        new_role = request.form.get('new_role', '').strip()
        new_password = request.form.get('new_password', '')
        confirm_password = request.form.get('confirm_password', '')

        if not USER_ID_PATTERN.match(new_id):
            flash('Invalid User ID. Use 3–50 alphanumeric, hyphen or underscore characters.', 'danger')
        elif not new_name:
            flash('Full Name is required.', 'danger')
        elif new_role not in ALLOWED_ROLES:
            flash('Invalid role selected. Only approved roles can be assigned.', 'danger')
        elif not is_valid_password(new_password):
            flash('Password must be at least 6 characters.', 'danger')
        elif new_password != confirm_password:
            flash('Password and Confirm Password do not match.', 'danger')
        else:
            try:
                hashed_pw = bcrypt.generate_password_hash(new_password).decode('utf-8')
                cur.execute("""
                    INSERT INTO users (user_id, full_name, role, password_hash, is_active)
                    VALUES (%s, %s, %s, %s, TRUE)
                """, (new_id, new_name, new_role, hashed_pw))
                conn.commit()
                flash(f'User "{new_name}" ({new_id}) created successfully as {new_role}.', 'success')
            except psycopg2.errors.UniqueViolation:
                conn.rollback()
                flash(f'User ID "{new_id}" already exists. Primary key must be unique.', 'danger')
            except Exception:
                conn.rollback()
                flash('Database error occurred while creating user.', 'danger')

    cur.execute("SELECT user_id, full_name, role, is_active, created_at FROM users ORDER BY created_at DESC")
    users = cur.fetchall()
    cur.close()
    conn.close()
    return render_template('super_admin.html', users=users, allowed_roles=ALLOWED_ROLES)


# --- SUPER ADMIN: EDIT USER (ID, Name, Role, optional Password) ---
@app.route('/super_admin/user/<path:user_id>/edit', methods=['POST'])
@login_required
@role_required(['SUPER_ADMIN'])
def edit_user(user_id):
    new_id = request.form.get('user_id', '').strip()
    new_name = request.form.get('full_name', '').strip()
    new_role = request.form.get('role', '').strip()
    new_password = request.form.get('new_password', '')
    confirm_password = request.form.get('confirm_password', '')

    # Validation
    if not USER_ID_PATTERN.match(new_id):
        flash('Invalid User ID format (3–50 alphanumeric, hyphen or underscore).', 'danger')
        return redirect(url_for('super_admin_dashboard'))
    if not new_name:
        flash('Full Name is required.', 'danger')
        return redirect(url_for('super_admin_dashboard'))

    # Self-protection: cannot downgrade own role
    if user_id == session['user_id'] and new_role != 'SUPER_ADMIN':
        flash('You cannot change your own Super Admin role.', 'danger')
        return redirect(url_for('super_admin_dashboard'))

    # Role whitelist
    if new_role != 'SUPER_ADMIN' and new_role not in ALLOWED_ROLES:
        flash('Invalid role selected.', 'danger')
        return redirect(url_for('super_admin_dashboard'))

    # Optional password change
    updating_password = bool(new_password or confirm_password)
    if updating_password:
        if not is_valid_password(new_password):
            flash('New password must be at least 6 characters.', 'danger')
            return redirect(url_for('super_admin_dashboard'))
        if new_password != confirm_password:
            flash('Password and Confirm Password do not match.', 'danger')
            return redirect(url_for('super_admin_dashboard'))

    conn = get_db_connection()
    cur = conn.cursor()
    try:
        if updating_password:
            hashed_pw = bcrypt.generate_password_hash(new_password).decode('utf-8')
            cur.execute("""
                UPDATE users
                SET user_id = %s, full_name = %s, role = %s, password_hash = %s
                WHERE user_id = %s
            """, (new_id, new_name, new_role, hashed_pw, user_id))
        else:
            cur.execute("""
                UPDATE users
                SET user_id = %s, full_name = %s, role = %s
                WHERE user_id = %s
            """, (new_id, new_name, new_role, user_id))

        if cur.rowcount == 0:
            conn.rollback()
            flash('User not found.', 'danger')
        else:
            conn.commit()
            flash(f'User {user_id} updated successfully.', 'success')
            # Refresh session if editing self
            if user_id == session['user_id']:
                session['user_id'] = new_id
                session['full_name'] = new_name
                session['role'] = new_role
    except psycopg2.errors.UniqueViolation:
        conn.rollback()
        flash(f'User ID "{new_id}" is already taken. Choose a unique ID.', 'danger')
    except Exception:
        conn.rollback()
        flash('Error updating user.', 'danger')
    finally:
        cur.close()
        conn.close()

    return redirect(url_for('super_admin_dashboard'))


# --- SUPER ADMIN: TOGGLE ACTIVE/INACTIVE ---
@app.route('/super_admin/user/<path:user_id>/toggle', methods=['POST'])
@login_required
@role_required(['SUPER_ADMIN'])
def toggle_user_status(user_id):
    if user_id == session['user_id']:
        flash('You cannot deactivate your own account.', 'danger')
        return redirect(url_for('super_admin_dashboard'))

    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute("SELECT is_active FROM users WHERE user_id = %s", (user_id,))
        user = cur.fetchone()
        if not user:
            flash('User not found.', 'danger')
        else:
            new_status = not user['is_active']
            cur.execute("UPDATE users SET is_active = %s WHERE user_id = %s", (new_status, user_id))
            conn.commit()
            state = 'activated' if new_status else 'deactivated'
            flash(f'User {user_id} has been {state}.', 'success')
    except Exception:
        conn.rollback()
        flash('Error updating user status.', 'danger')
    finally:
        cur.close()
        conn.close()

    return redirect(url_for('super_admin_dashboard'))


# --- SUPER ADMIN: PROFILE / CHANGE PASSWORD ---
@app.route('/super_admin/profile', methods=['GET', 'POST'])
@login_required
@role_required(['SUPER_ADMIN'])
def change_password():
    conn = get_db_connection()
    cur = conn.cursor()

    if request.method == 'POST':
        action = request.form.get('action')

        if action == 'update_profile':
            new_name = request.form.get('full_name', '').strip()
            new_id = request.form.get('user_id', '').strip()

            if not new_name or not new_id:
                flash('Name and ID cannot be empty.', 'danger')
            elif not USER_ID_PATTERN.match(new_id):
                flash('Invalid User ID format.', 'danger')
            else:
                try:
                    cur.execute("""
                        UPDATE users SET full_name = %s, user_id = %s WHERE user_id = %s
                    """, (new_name, new_id, session['user_id']))
                    conn.commit()
                    session['full_name'] = new_name
                    session['user_id'] = new_id
                    flash('Profile information updated successfully.', 'success')
                except psycopg2.errors.UniqueViolation:
                    conn.rollback()
                    flash('That User ID is already taken. Choose a unique ID.', 'danger')
                except Exception:
                    conn.rollback()
                    flash('Error updating profile.', 'danger')

        elif action == 'change_password':
            current_pw = request.form.get('current_password', '')
            new_pw = request.form.get('new_password', '')
            confirm_pw = request.form.get('confirm_password', '')

            cur.execute("SELECT password_hash FROM users WHERE user_id = %s", (session['user_id'],))
            user = cur.fetchone()

            if not user or not bcrypt.check_password_hash(user['password_hash'], current_pw):
                flash('Current password is incorrect.', 'danger')
            elif not is_valid_password(new_pw):
                flash('New password must be at least 6 characters.', 'danger')
            elif new_pw != confirm_pw:
                flash('New passwords do not match.', 'danger')
            else:
                hashed_pw = bcrypt.generate_password_hash(new_pw).decode('utf-8')
                cur.execute("UPDATE users SET password_hash = %s WHERE user_id = %s",
                            (hashed_pw, session['user_id']))
                conn.commit()
                flash('Password changed successfully.', 'success')
                return redirect(url_for('change_password'))

    cur.execute("SELECT user_id, full_name, role, created_at FROM users WHERE user_id = %s",
                (session['user_id'],))
    admin_info = cur.fetchone()
    cur.close()
    conn.close()
    return render_template('change_password.html', admin=admin_info)


# --- USER (NON-SUPER-ADMIN): PROFILE / CHANGE PASSWORD ---
@app.route('/user/profile', methods=['GET', 'POST'])
@login_required
def user_profile():
    """Non-super-admin users can change Full Name and Password only.
    User ID and Role are read-only and enforced server-side."""
    if session.get('role') == 'SUPER_ADMIN':
        return redirect(url_for('change_password'))

    conn = get_db_connection()
    cur = conn.cursor()

    if request.method == 'POST':
        action = request.form.get('action')

        if action == 'update_profile':
            new_name = request.form.get('full_name', '').strip()
            if not new_name:
                flash('Full Name is required.', 'danger')
            else:
                try:
                    cur.execute("UPDATE users SET full_name = %s WHERE user_id = %s",
                                (new_name, session['user_id']))
                    conn.commit()
                    session['full_name'] = new_name
                    flash('Profile information updated successfully.', 'success')
                except Exception:
                    conn.rollback()
                    flash('Error updating profile.', 'danger')

        elif action == 'change_password':
            current_pw = request.form.get('current_password', '')
            new_pw = request.form.get('new_password', '')
            confirm_pw = request.form.get('confirm_password', '')

            cur.execute("SELECT password_hash FROM users WHERE user_id = %s", (session['user_id'],))
            user = cur.fetchone()

            if not user or not bcrypt.check_password_hash(user['password_hash'], current_pw):
                flash('Current password is incorrect.', 'danger')
            elif not is_valid_password(new_pw):
                flash('New password must be at least 6 characters.', 'danger')
            elif new_pw != confirm_pw:
                flash('New passwords do not match.', 'danger')
            else:
                hashed_pw = bcrypt.generate_password_hash(new_pw).decode('utf-8')
                cur.execute("UPDATE users SET password_hash = %s WHERE user_id = %s",
                            (hashed_pw, session['user_id']))
                conn.commit()
                flash('Password changed successfully.', 'success')
                return redirect(url_for('user_profile'))

    cur.execute("SELECT user_id, full_name, role, created_at FROM users WHERE user_id = %s",
                (session['user_id'],))
    info = cur.fetchone()
    cur.close()
    conn.close()
    return render_template('user_profile.html', user=info)

from datetime import datetime

PRODUCT_TYPES = ('Tomato Paste H.B', 'Tomato Paste C.B')
ASEPTIC_MULTIPLIER = 220
NON_ASEPTIC_MULTIPLIER = 200
SAMPLE_MULTIPLIER = 1  # multiplied by packing number


def _parse_dt(value: str):
    """Parse HTML datetime-local ('YYYY-MM-DDTHH:MM') into datetime."""
    if not value:
        return None
    try:
        return datetime.strptime(value, '%Y-%m-%dT%H:%M')
    except ValueError:
        try:
            return datetime.strptime(value, '%Y-%m-%d %H:%M')
        except ValueError:
            return None


def _fmt_hms(delta):
    """Format timedelta as HH:MM:SS."""
    total = int(delta.total_seconds())
    if total < 0:
        return None
    h, rem = divmod(total, 3600)
    m, s = divmod(rem, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


# =========================================================
# PRODUCTION MANAGER — STEP 1: CREATE BATCH HEADER
# =========================================================
from decimal import Decimal, InvalidOperation


def _to_dec(value, field_name):
    """Safely convert form value to Decimal. Returns (Decimal|None, error|None)."""
    v = (value or '').strip()
    if v == '':
        return None, None
    try:
        return Decimal(v), None
    except (InvalidOperation, ValueError):
        return None, f'{field_name} must be a valid number.'


def _to_int(value, field_name, required=False):
    v = (value or '').strip()
    if v == '':
        return (None, f'{field_name} is required.') if required else (None, None)
    try:
        return int(v), None
    except ValueError:
        return None, f'{field_name} must be a whole number.'


def _fmt_hms_from_dec(delta_seconds):
    total = int(delta_seconds)
    if total < 0:
        return None
    h, rem = divmod(total, 3600)
    m, s = divmod(rem, 60)
    return f'{h:02d}:{m:02d}:{s:02d}'

def _calc_weight_percentages(gross_input, total_waste, net_input):
    """Return (waste_percent, net_percent) rounded to 2 dp. Safe against zero gross."""
    if not gross_input or gross_input == 0:
        return Decimal('0.00'), Decimal('0.00')
    waste_pct = (total_waste / gross_input) * Decimal('100')
    net_pct   = (net_input / gross_input) * Decimal('100')
    return waste_pct.quantize(Decimal('0.01')), net_pct.quantize(Decimal('0.01'))

# =========================================================
# PRODUCTION MANAGER — STEP 1: CREATE BATCH HEADER
# =========================================================
@app.route('/production/enter', methods=['GET', 'POST'])
@login_required
@role_required(['Production Manager'])
def production_enter():
    if request.method == 'POST':
        f = lambda k: request.form.get(k, '').strip()
        batch_no  = f('batch_no')
        product   = f('product_type')
        drum_type = f('drum_type')
        party     = f('party')
        prod_date = f('production_date')

        errors = []
        if not batch_no:
            errors.append('Batch No. is required.')
        elif not re.match(r'^[A-Za-z0-9_\-/]{2,50}$', batch_no):
            errors.append('Batch No. format is invalid.')
        if product not in PRODUCT_TYPES:
            errors.append('Invalid Product Type.')
        if not drum_type or not party:
            errors.append('Drum Type and Party are required.')

        try:
            prod_date_obj = datetime.strptime(prod_date, '%Y-%m-%d').date()
        except (ValueError, TypeError):
            errors.append('Production Date is invalid.')
            prod_date_obj = None

        if errors:
            for e in errors:
                flash(e, 'danger')
            return redirect(url_for('production_enter'))

        conn = get_db_connection()
        cur = conn.cursor()
        try:
            cur.execute("""
                INSERT INTO production_batches (
                    batch_no, product_type, drum_type, party, production_date, created_by
                ) VALUES (%s,%s,%s,%s,%s,%s)
            """, (batch_no, product, drum_type, party, prod_date_obj, session['user_id']))
            conn.commit()
            flash(f'Batch "{batch_no}" created. You can now enter full production details.', 'success')
            return redirect(url_for('production_enter', batch=batch_no))
        except psycopg2.errors.UniqueViolation:
            conn.rollback()
            flash(f'Batch No. "{batch_no}" already exists. It must be unique.', 'danger')
        except Exception:
            conn.rollback()
            flash('Database error while creating batch.', 'danger')
        finally:
            cur.close()
            conn.close()

    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("""
        SELECT batch_no
        FROM production_batches
        WHERE created_by = %s
        ORDER BY production_date DESC, batch_no ASC
    """, (session['user_id'],))
    my_batches = [r['batch_no'] for r in cur.fetchall()]

    selected_batch = request.args.get('batch', '').strip()
    existing_weight = None
    if selected_batch:
        cur.execute("""
            SELECT wr.gross_input, wr.sorted_tomato, wr.crushing_waste,
                   wr.tentative_process_waste, wr.other_waste,
                   wr.total_waste, wr.net_input,
                   wr.waste_percent, wr.net_percent
            FROM weight_records wr
            JOIN production_batches pb ON pb.id = wr.batch_id
            WHERE pb.batch_no = %s AND pb.created_by = %s
        """, (selected_batch, session['user_id']))
        existing_weight = cur.fetchone()

    cur.close()
    conn.close()

    return render_template(
        'production_enter.html',
        product_types=PRODUCT_TYPES,
        my_batches=my_batches,
        existing_weight=existing_weight,
    )

@app.route('/production/details', methods=['POST'])
@login_required
@role_required(['Production Manager'])
def production_details_save():
    """
    Step 2: Save remaining production details + Weight measurements for
    an already-created batch. Upserts weight_records atomically.
    """
    f = lambda k: request.form.get(k, '').strip()
    batch_no = f('batch_no')

    if not batch_no:
        flash('Please select a Batch No.', 'danger')
        return redirect(url_for('production_enter'))

    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute("SELECT id FROM production_batches WHERE batch_no=%s AND created_by=%s",
                (batch_no, session['user_id']))
    row = cur.fetchone()
    if not row:
        cur.close(); conn.close()
        flash('Batch not found or not accessible.', 'danger')
        return redirect(url_for('production_enter'))
    batch_id = row['id']

    # ---- Production numeric inputs ----
    try:
        brix        = float(f('brix'))
        ph          = float(f('ph'))
        acidity     = float(f('acidity'))
        color       = float(f('color'))
        consistency = float(f('consistency'))
        avg_brix    = float(f('avg_brix_raw_fruit'))
        aseptic_qty     = int(f('aseptic_qty') or 0)
        non_aseptic_qty = int(f('non_aseptic_qty') or 0)
        sample_packing  = int(f('sample_packing') or 1)
        sample_qty      = int(f('sample_qty') or 0)
        hb_qty = int(f('hb_qty')) if f('hb_qty') else None
        cb_qty = int(f('cb_qty')) if f('cb_qty') else None
    except (ValueError, TypeError):
        cur.close(); conn.close()
        flash('One or more numeric fields are invalid.', 'danger')
        return redirect(url_for('production_enter', batch=batch_no))

    crushing_start = _parse_dt(f('crushing_start'))
    crushing_stop  = _parse_dt(f('crushing_stop'))
    filling_start  = _parse_dt(f('filling_start'))
    filling_end    = _parse_dt(f('filling_end'))

    errors = []
    if not all([crushing_start, crushing_stop, filling_start, filling_end]):
        errors.append('All start/stop times must be valid date-time values.')
    if crushing_start and crushing_stop and crushing_stop <= crushing_start:
        errors.append('Crushing Stopped must be after Crushing Started.')
    if filling_start and filling_end and filling_end <= filling_start:
        errors.append('Filling Completed must be after Filling Started.')
    if aseptic_qty < 0 or non_aseptic_qty < 0 or sample_qty < 0:
        errors.append('Quantities cannot be negative.')
    if sample_packing <= 0:
        errors.append('Sample Packing must be at least 1.')

    # ---- Weight inputs (now part of Step 2) ----
    weight_present = any(f(k) for k in (
        'gross_input', 'sorted_tomato', 'crushing_waste',
        'tentative_process_waste', 'other_waste'
    ))

    w = None
    if weight_present:
        gross,    e = _to_dec(f('gross_input'), 'Gross Input');             errors += [e] if e else []
        sorted_t, e = _to_dec(f('sorted_tomato'), 'Sorted Tomato');         errors += [e] if e else []
        cw,       e = _to_dec(f('crushing_waste'), 'Crushing Waste');       errors += [e] if e else []
        tpw,      e = _to_dec(f('tentative_process_waste'), 'Tentative Process Waste'); errors += [e] if e else []
        ow,       e = _to_dec(f('other_waste'), 'Other Waste');             errors += [e] if e else []

        if gross is None or sorted_t is None or cw is None:
            errors.append('Gross Input, Sorted Tomato, and Crushing Waste are required for weight record.')
        else:
            tpw = tpw or Decimal('0')
            ow  = ow  or Decimal('0')
            if any(x < 0 for x in (gross, sorted_t, cw, tpw, ow)):
                errors.append('All weight quantities must be non-negative.')
            else:
                total_waste = cw + tpw + ow
                net_input = gross - total_waste
                if net_input < 0:
                    errors.append('Net Input cannot be negative (Total Waste exceeds Gross Input).')
                else:
                    waste_pct, net_pct = _calc_weight_percentages(gross, total_waste, net_input)
                    w = {
                        'gross_input': gross, 'sorted_tomato': sorted_t,
                        'crushing_waste': cw, 'tentative_process_waste': tpw,
                        'other_waste': ow, 'total_waste': total_waste,
                        'net_input': net_input,
                        'waste_percent': waste_pct, 'net_percent': net_pct,
                    }

    if errors:
        for e in errors:
            flash(e, 'danger')
        cur.close(); conn.close()
        return redirect(url_for('production_enter', batch=batch_no))

    # ---- Derived values ----
    total_crushing = _fmt_hms(crushing_stop - crushing_start)
    total_filling  = _fmt_hms(filling_end - filling_start)
    aseptic_total     = aseptic_qty * ASEPTIC_MULTIPLIER
    non_aseptic_total = non_aseptic_qty * NON_ASEPTIC_MULTIPLIER
    sample_total      = sample_qty * sample_packing
    total_production  = aseptic_total + non_aseptic_total + sample_total

    try:
        cur.execute("""
            UPDATE production_batches SET
                brix=%s, ph=%s, acidity=%s, color=%s, consistency=%s,
                avg_brix_raw_fruit=%s,
                crushing_start=%s, crushing_stop=%s, total_crushing_time=%s,
                filling_start=%s, filling_end=%s, total_filling_time=%s,
                aseptic_qty=%s, aseptic_total=%s,
                non_aseptic_qty=%s, non_aseptic_total=%s,
                sample_packing=%s, sample_qty=%s, sample_total=%s,
                total_production=%s, hb_qty=%s, cb_qty=%s,
                updated_at=CURRENT_TIMESTAMP
            WHERE id=%s
        """, (
            brix, ph, acidity, color, consistency, avg_brix,
            crushing_start, crushing_stop, total_crushing,
            filling_start, filling_end, total_filling,
            aseptic_qty, aseptic_total, non_aseptic_qty, non_aseptic_total,
            sample_packing, sample_qty, sample_total, total_production,
            hb_qty, cb_qty, batch_id
        ))

        # Upsert weight record
        if w is not None:
            cur.execute("SELECT id FROM weight_records WHERE batch_id = %s", (batch_id,))
            if cur.fetchone():
                cur.execute("""
                    UPDATE weight_records SET
                        gross_input=%s, sorted_tomato=%s,
                        crushing_waste=%s, tentative_process_waste=%s, other_waste=%s,
                        total_waste=%s, net_input=%s,
                        waste_percent=%s, net_percent=%s,
                        updated_at=CURRENT_TIMESTAMP
                    WHERE batch_id=%s
                """, (
                    w['gross_input'], w['sorted_tomato'], w['crushing_waste'],
                    w['tentative_process_waste'], w['other_waste'],
                    w['total_waste'], w['net_input'],
                    w['waste_percent'], w['net_percent'], batch_id
                ))
            else:
                cur.execute("""
                    INSERT INTO weight_records (
                        batch_id, gross_input, sorted_tomato,
                        crushing_waste, tentative_process_waste, other_waste,
                        total_waste, net_input,
                        waste_percent, net_percent, created_by
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                """, (
                    batch_id, w['gross_input'], w['sorted_tomato'], w['crushing_waste'],
                    w['tentative_process_waste'], w['other_waste'],
                    w['total_waste'], w['net_input'],
                    w['waste_percent'], w['net_percent'], session['user_id']
                ))

        conn.commit()
        flash(f'Production and weight details saved for batch "{batch_no}".', 'success')
    except Exception:
        conn.rollback()
        flash('Database error while saving details.', 'danger')
    finally:
        cur.close()
        conn.close()

    return redirect(url_for('production_enter', batch=batch_no))

# =========================================================
# PRODUCTION MANAGER — VIEW RECORDS (aggregated, NULL-safe)
# =========================================================
@app.route('/production/records', methods=['GET'])
@login_required
@role_required(['Production Manager'])
def production_records():
    selected_batch_no = request.args.get('batch', '').strip()

    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT batch_no, product_type, production_date
        FROM production_batches
        WHERE created_by = %s
        ORDER BY production_date DESC, batch_no ASC
    """, (session['user_id'],))
    batch_options = cur.fetchall()

    record = weight = store = admin = utilities = None
    is_partial = False

    if selected_batch_no:
        cur.execute("""
            SELECT
                id, batch_no, product_type, brix, ph, acidity, color, consistency,
                avg_brix_raw_fruit, drum_type, party, production_date,
                crushing_start, crushing_stop, total_crushing_time,
                filling_start, filling_end, total_filling_time,
                aseptic_qty, aseptic_total,
                non_aseptic_qty, non_aseptic_total,
                sample_packing, sample_qty, sample_total,
                total_production, hb_qty, cb_qty,
                created_by, created_at
            FROM production_batches
            WHERE batch_no = %s AND created_by = %s
        """, (selected_batch_no, session['user_id']))
        record = cur.fetchone()

        if record:
            bid = record['id']
            is_partial = record['crushing_start'] is None or record['brix'] is None

            cur.execute("""
                SELECT gross_input, sorted_tomato,
                       crushing_waste, tentative_process_waste, other_waste,
                       total_waste, net_input, waste_percent, net_percent
                FROM weight_records WHERE batch_id = %s
            """, (bid,))
            weight = cur.fetchone()

            cur.execute("""
                SELECT citric_acid, ascorbic_acid, caustic_soda, nitric_acid,
                       drums, aseptic_bags_single_layer, polythene_bags,
                       sample_bags_2_5_l, sample_bags_3_l, wooden_pallets,
                       drum_wrapping, shrink_wrapping
                FROM store_records WHERE batch_id = %s
            """, (bid,))
            store = cur.fetchone()

            cur.execute("""
                SELECT operating_labor, boiling_operator
                FROM admin_records WHERE batch_id = %s
            """, (bid,))
            admin = cur.fetchone()

            cur.execute("""
                SELECT electricity_units, furnace_oil_liters, diesel_liters
                FROM utilities_records WHERE batch_id = %s
            """, (bid,))
            utilities = cur.fetchone()
        else:
            flash(f'Batch "{selected_batch_no}" was not found or is not accessible.', 'danger')

    cur.close()
    conn.close()

    return render_template(
        'production_records.html',
        batch_options=batch_options,
        selected_batch_no=selected_batch_no,
        record=record,
        weight=weight,
        store=store,
        admin=admin,
        utilities=utilities,
        is_partial=is_partial,
        product_types=PRODUCT_TYPES,
    )


# =========================================================
# PRODUCTION MANAGER — UPDATE RECORD (supports partial save)
# =========================================================
@app.route('/production/records/update', methods=['POST'])
@login_required
@role_required(['Production Manager'])
def production_record_update():
    """
    Atomic update of a production batch + all linked department records:
      - production_batches
      - weight_records
      - store_records
      - admin_records
      - utilities_records
    Derived fields are recalculated server-side. Supports partial saves
    (times optional). Only updates departments whose fields were submitted.
    """
    f = lambda k: request.form.get(k, '').strip()
    batch_no = f('batch_no')

    if not batch_no:
        flash('Batch No. is required.', 'danger')
        return redirect(url_for('production_records'))

    conn = get_db_connection()
    cur = conn.cursor()

    # Ownership check
    cur.execute(
        "SELECT id FROM production_batches WHERE batch_no=%s AND created_by=%s",
        (batch_no, session['user_id'])
    )
    row = cur.fetchone()
    if not row:
        cur.close(); conn.close()
        flash('Batch not found or not accessible.', 'danger')
        return redirect(url_for('production_records'))
    batch_id = row['id']

    errors = []

    # =====================================================
    # PRODUCTION FIELDS
    # =====================================================
    num_fields = {
        'brix': 'Brix', 'ph': 'pH', 'acidity': 'Acidity',
        'color': 'Color', 'consistency': 'Consistency',
        'avg_brix_raw_fruit': 'Avg Brix Raw Fruit',
    }
    nums = {}
    for key, label in num_fields.items():
        val, err = _to_dec(f(key), label)
        if err: errors.append(err)
        elif val is None: errors.append(f'{label} is required.')
        else: nums[key] = val

    aseptic_qty, e     = _to_int(f('aseptic_qty'),     'Aseptic Quantity',     required=True); errors += [e] if e else []
    non_aseptic_qty, e = _to_int(f('non_aseptic_qty'), 'Non-Aseptic Quantity', required=True); errors += [e] if e else []
    sample_packing, e  = _to_int(f('sample_packing'),  'Sample Packing',       required=True); errors += [e] if e else []
    sample_qty, e      = _to_int(f('sample_qty'),      'Sample Quantity',      required=True); errors += [e] if e else []
    hb_qty, e          = _to_int(f('hb_qty'),          'H.B Quantity');        errors += [e] if e else []
    cb_qty, e          = _to_int(f('cb_qty'),          'C.B Quantity');        errors += [e] if e else []

    if aseptic_qty is not None and aseptic_qty < 0:
        errors.append('Aseptic Quantity cannot be negative.')
    if non_aseptic_qty is not None and non_aseptic_qty < 0:
        errors.append('Non-Aseptic Quantity cannot be negative.')
    if sample_packing is not None and sample_packing <= 0:
        errors.append('Sample Packing must be at least 1.')
    if sample_qty is not None and sample_qty < 0:
        errors.append('Sample Quantity cannot be negative.')

    times_present = any(f(k) for k in
                        ('crushing_start', 'crushing_stop', 'filling_start', 'filling_end'))
    crushing_start = _parse_dt(f('crushing_start'))
    crushing_stop  = _parse_dt(f('crushing_stop'))
    filling_start  = _parse_dt(f('filling_start'))
    filling_end    = _parse_dt(f('filling_end'))

    if times_present:
        if not all([crushing_start, crushing_stop, filling_start, filling_end]):
            errors.append('All start/stop times must be valid date-time values.')
        else:
            if crushing_stop <= crushing_start:
                errors.append('Crushing Stopped must be after Crushing Started.')
            if filling_end <= filling_start:
                errors.append('Filling Completed must be after Filling Started.')

    prod_date = f('production_date')
    try:
        prod_date_obj = datetime.strptime(prod_date, '%Y-%m-%d').date()
    except (ValueError, TypeError):
        errors.append('Production Date is invalid.')
        prod_date_obj = None

    # =====================================================
    # WEIGHT MANAGER FIELDS
    # =====================================================
    weight_keys = ('gross_input', 'sorted_tomato', 'crushing_waste',
                   'tentative_process_waste', 'other_waste')
    weight_present = any(f(k) for k in weight_keys)
    w = None
    if weight_present:
        gross,   e = _to_dec(f('gross_input'), 'Gross Input');           errors += [e] if e else []
        sorted_t, e = _to_dec(f('sorted_tomato'), 'Sorted Tomato');      errors += [e] if e else []
        cw,      e = _to_dec(f('crushing_waste'), 'Crushing Waste');     errors += [e] if e else []
        tpw,     e = _to_dec(f('tentative_process_waste'), 'Tentative Process Waste'); errors += [e] if e else []
        ow,      e = _to_dec(f('other_waste'), 'Other Waste');           errors += [e] if e else []

        if gross is None or sorted_t is None or cw is None:
            errors.append('Gross Input, Sorted Tomato, and Crushing Waste are required for weight record.')
        else:
            tpw = tpw or Decimal('0')
            ow  = ow  or Decimal('0')
            if any(x < 0 for x in (gross, sorted_t, cw, tpw, ow)):
                errors.append('All weight quantities must be non-negative.')
            total_waste = sorted_t + cw + tpw + ow
            net_input   = gross - total_waste
            if net_input < 0:
                errors.append('Net Input cannot be negative (Total Waste exceeds Gross Input).')
            waste_pct, net_pct = _calc_weight_percentages(gross, total_waste, net_input)
            w = {
                'gross_input': gross, 'sorted_tomato': sorted_t,
                'crushing_waste': cw, 'tentative_process_waste': tpw,
                'other_waste': ow, 'total_waste': total_waste, 'net_input': net_input,
                'waste_percent': waste_pct, 'net_percent': net_pct,
            }

    # =====================================================
    # STORE MANAGER FIELDS (all decimal)
    # =====================================================
    store_keys = (
        'citric_acid', 'ascorbic_acid', 'caustic_soda', 'nitric_acid',
        'drums', 'aseptic_bags_single_layer', 'polythene_bags',
        'sample_bags_2_5_l', 'sample_bags_3_l', 'wooden_pallets',
        'drum_wrapping', 'shrink_wrapping',
    )
    store_present = any(f(k) for k in store_keys)
    s = None
    if store_present:
        s = {}
        for key in store_keys:
            val, err = _to_dec(f(key), key.replace('_', ' ').title())
            if err: errors.append(err)
            elif val is None:
                errors.append(f'{key.replace("_", " ").title()} is required for store record.')
            elif val < 0:
                errors.append(f'{key.replace("_", " ").title()} must be non-negative.')
            else:
                s[key] = val

    # =====================================================
    # ADMIN FIELDS
    # =====================================================
    admin_present = any(f(k) for k in ('operating_labor', 'boiling_operator'))
    a = None
    if admin_present:
        ol, e = _to_int(f('operating_labor'), 'Operating Labor', required=True); errors += [e] if e else []
        bo, e = _to_int(f('boiling_operator'), 'Boiling Operator', required=True); errors += [e] if e else []
        if ol is not None and bo is not None:
            if ol < 0 or bo < 0:
                errors.append('Operating Labor and Boiling Operator must be non-negative.')
            else:
                a = {'operating_labor': ol, 'boiling_operator': bo}

    # =====================================================
    # UTILITIES FIELDS
    # =====================================================
    util_present = any(f(k) for k in
                       ('electricity_units', 'furnace_oil_liters', 'diesel_liters'))
    u = None
    if util_present:
        eu, e = _to_dec(f('electricity_units'), 'Electricity (units)');    errors += [e] if e else []
        fo, e = _to_dec(f('furnace_oil_liters'), 'Furnace Oil (liters)');  errors += [e] if e else []
        dl, e = _to_dec(f('diesel_liters'), 'Diesel (liters)');            errors += [e] if e else []
        if eu is None or fo is None or dl is None:
            errors.append('Electricity, Furnace Oil, and Diesel are required for utilities record.')
        elif any(x < 0 for x in (eu, fo, dl)):
            errors.append('All utilities values must be non-negative.')
        else:
            u = {'electricity_units': eu, 'furnace_oil_liters': fo, 'diesel_liters': dl}

    if errors:
        for e in errors:
            flash(e, 'danger')
        cur.close(); conn.close()
        return redirect(url_for('production_records', batch=batch_no))

    # =====================================================
    # DERIVED PRODUCTION VALUES
    # =====================================================
    aseptic_total     = aseptic_qty * 220
    non_aseptic_total = non_aseptic_qty * 200
    sample_total      = sample_qty * sample_packing
    total_production  = aseptic_total + non_aseptic_total + sample_total

    try:
        # ---- Update production batch ----
        if times_present:
            total_crushing = _fmt_hms(crushing_stop - crushing_start)
            total_filling  = _fmt_hms(filling_end - filling_start)
            cur.execute("""
                UPDATE production_batches SET
                    product_type=%s, brix=%s, ph=%s, acidity=%s, color=%s, consistency=%s,
                    avg_brix_raw_fruit=%s, drum_type=%s, party=%s, production_date=%s,
                    crushing_start=%s, crushing_stop=%s, total_crushing_time=%s,
                    filling_start=%s, filling_end=%s, total_filling_time=%s,
                    aseptic_qty=%s, aseptic_total=%s,
                    non_aseptic_qty=%s, non_aseptic_total=%s,
                    sample_packing=%s, sample_qty=%s, sample_total=%s,
                    total_production=%s, hb_qty=%s, cb_qty=%s,
                    updated_at=CURRENT_TIMESTAMP
                WHERE id=%s
            """, (
                f('product_type'), nums['brix'], nums['ph'], nums['acidity'], nums['color'],
                nums['consistency'], nums['avg_brix_raw_fruit'], f('drum_type'), f('party'),
                prod_date_obj, crushing_start, crushing_stop, total_crushing,
                filling_start, filling_end, total_filling,
                aseptic_qty, aseptic_total, non_aseptic_qty, non_aseptic_total,
                sample_packing, sample_qty, sample_total, total_production,
                hb_qty, cb_qty, batch_id
            ))
            flash(f'Batch "{batch_no}" updated successfully.', 'success')
        else:
            cur.execute("""
                UPDATE production_batches SET
                    product_type=%s, brix=%s, ph=%s, acidity=%s, color=%s, consistency=%s,
                    avg_brix_raw_fruit=%s, drum_type=%s, party=%s, production_date=%s,
                    aseptic_qty=%s, aseptic_total=%s,
                    non_aseptic_qty=%s, non_aseptic_total=%s,
                    sample_packing=%s, sample_qty=%s, sample_total=%s,
                    total_production=%s, hb_qty=%s, cb_qty=%s,
                    updated_at=CURRENT_TIMESTAMP
                WHERE id=%s
            """, (
                f('product_type'), nums['brix'], nums['ph'], nums['acidity'], nums['color'],
                nums['consistency'], nums['avg_brix_raw_fruit'], f('drum_type'), f('party'),
                prod_date_obj, aseptic_qty, aseptic_total,
                non_aseptic_qty, non_aseptic_total,
                sample_packing, sample_qty, sample_total, total_production,
                hb_qty, cb_qty, batch_id
            ))
            flash(f'Partial production details saved for batch "{batch_no}".', 'success')

        # ---- Upsert Weight ----
        if w is not None:
            cur.execute("SELECT id FROM weight_records WHERE batch_id=%s", (batch_id,))
            if cur.fetchone():
                cur.execute("""
                    UPDATE weight_records SET
                        gross_input=%s, sorted_tomato=%s,
                        crushing_waste=%s, tentative_process_waste=%s, other_waste=%s,
                        total_waste=%s, net_input=%s,
                        waste_percent=%s, net_percent=%s,
                        updated_at=CURRENT_TIMESTAMP
                    WHERE batch_id=%s
                """, (
                    w['gross_input'], w['sorted_tomato'], w['crushing_waste'],
                    w['tentative_process_waste'], w['other_waste'],
                    w['total_waste'], w['net_input'],
                    w['waste_percent'], w['net_percent'], batch_id
                ))
            else:
                cur.execute("""
                    INSERT INTO weight_records (
                        batch_id, gross_input, sorted_tomato,
                        crushing_waste, tentative_process_waste, other_waste,
                        total_waste, net_input, waste_percent, net_percent, created_by
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                """, (
                    batch_id, w['gross_input'], w['sorted_tomato'], w['crushing_waste'],
                    w['tentative_process_waste'], w['other_waste'],
                    w['total_waste'], w['net_input'],
                    w['waste_percent'], w['net_percent'], session['user_id']
                ))

        # ---- Upsert Store ----
        if s is not None:
            cur.execute("SELECT id FROM store_records WHERE batch_id=%s", (batch_id,))
            if cur.fetchone():
                set_clause = ', '.join([f'{k}=%s' for k in s.keys()])
                cur.execute(
                    f"UPDATE store_records SET {set_clause}, updated_at=CURRENT_TIMESTAMP "
                    f"WHERE batch_id=%s",
                    [s[k] for k in s.keys()] + [batch_id]
                )
            else:
                cols = ['batch_id'] + list(s.keys()) + ['created_by']
                placeholders = ','.join(['%s'] * len(cols))
                cur.execute(
                    f"INSERT INTO store_records ({','.join(cols)}) VALUES ({placeholders})",
                    [batch_id] + [s[k] for k in s.keys()] + [session['user_id']]
                )

        # ---- Upsert Admin ----
        if a is not None:
            cur.execute("SELECT id FROM admin_records WHERE batch_id=%s", (batch_id,))
            if cur.fetchone():
                cur.execute("""
                    UPDATE admin_records SET
                        operating_labor=%s, boiling_operator=%s,
                        updated_at=CURRENT_TIMESTAMP
                    WHERE batch_id=%s
                """, (a['operating_labor'], a['boiling_operator'], batch_id))
            else:
                cur.execute("""
                    INSERT INTO admin_records (
                        batch_id, operating_labor, boiling_operator, created_by
                    ) VALUES (%s,%s,%s,%s)
                """, (batch_id, a['operating_labor'], a['boiling_operator'], session['user_id']))

        # ---- Upsert Utilities ----
        if u is not None:
            cur.execute("SELECT id FROM utilities_records WHERE batch_id=%s", (batch_id,))
            if cur.fetchone():
                cur.execute("""
                    UPDATE utilities_records SET
                        electricity_units=%s, furnace_oil_liters=%s, diesel_liters=%s,
                        updated_at=CURRENT_TIMESTAMP
                    WHERE batch_id=%s
                """, (u['electricity_units'], u['furnace_oil_liters'],
                      u['diesel_liters'], batch_id))
            else:
                cur.execute("""
                    INSERT INTO utilities_records (
                        batch_id, electricity_units, furnace_oil_liters, diesel_liters, created_by
                    ) VALUES (%s,%s,%s,%s,%s)
                """, (batch_id, u['electricity_units'], u['furnace_oil_liters'],
                      u['diesel_liters'], session['user_id']))

        conn.commit()
    except Exception:
        conn.rollback()
        flash('Database error while updating the record.', 'danger')
    finally:
        cur.close(); conn.close()

    return redirect(url_for('production_records', batch=batch_no))

# =========================================================
# PRODUCTION MANAGER — BATCH REPORT
# =========================================================
def _load_batch_report_data(batch_no, user_id):
    """
    Fetch a production batch + all linked department records for the
    given Production Manager (ownership enforced).
    Returns a dict with all values + derived fields, or None if not found.
    """
    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT * FROM production_batches
        WHERE batch_no = %s AND created_by = %s
    """, (batch_no, user_id))
    pb = cur.fetchone()
    if not pb:
        cur.close(); conn.close()
        return None

    bid = pb['id']

    cur.execute("SELECT * FROM weight_records WHERE batch_id = %s", (bid,))
    weight = cur.fetchone()

    cur.execute("SELECT * FROM store_records WHERE batch_id = %s", (bid,))
    store = cur.fetchone()

    cur.execute("SELECT * FROM admin_records WHERE batch_id = %s", (bid,))
    admin = cur.fetchone()

    cur.execute("SELECT * FROM utilities_records WHERE batch_id = %s", (bid,))
    utilities = cur.fetchone()

    cur.close(); conn.close()

    # ---------- Derived calculations (server-side, authoritative) ----------
    def _f(v):
        try:
            return float(v) if v is not None else 0.0
        except (TypeError, ValueError):
            return 0.0

    gross      = _f(weight['gross_input']) if weight else 0.0
    sorted_kg  = _f(weight['sorted_tomato']) if weight else 0.0
    cw         = _f(weight['crushing_waste']) if weight else 0.0
    tpw        = _f(weight['tentative_process_waste']) if weight else 0.0
    ow         = _f(weight['other_waste']) if weight else 0.0
    total_waste = sorted_kg + cw + tpw + ow
    net_input   = gross - total_waste

    aseptic_qty     = int(pb['aseptic_qty'] or 0)
    non_aseptic_qty = int(pb['non_aseptic_qty'] or 0)
    sample_packing  = int(pb['sample_packing'] or 1)
    sample_qty      = int(pb['sample_qty'] or 0)

    aseptic_total     = aseptic_qty * 220
    non_aseptic_total = non_aseptic_qty * 200
    sample_total      = sample_qty * sample_packing
    total_production  = aseptic_total + non_aseptic_total + sample_total

    # Yield % = Total Production / (Gross - Sorting) * 100
    denominator = gross - sorted_kg
    yield_pct = (total_production / denominator * 100) if denominator > 0 else 0.0

    # Expected drums = Net Input / 220 (per template)
    expected_drums = (net_input / 220) if net_input > 0 else 0.0

    # Expected drums cross-check (from template note): raw * avg brix / 28.5
    avg_brix = _f(pb['avg_brix_raw_fruit'])
    brix_note = (gross * avg_brix) if gross else 0.0
    brix_note_drums = (brix_note / 28.5) if brix_note else 0.0

    # Total time from first crushing start to last filling end
    total_hours = None
    if pb['crushing_start'] and pb['filling_end']:
        delta = pb['filling_end'] - pb['crushing_start']
        total_hours = delta

    return {
        'pb': pb,
        'weight': weight,
        'store': store,
        'admin': admin,
        'utilities': utilities,
        'derived': {
            'gross': gross,
            'sorted': sorted_kg,
            'cw': cw,
            'tpw': tpw,
            'ow': ow,
            'total_waste': total_waste,
            'net_input': net_input,
            'aseptic_qty': aseptic_qty,
            'aseptic_total': aseptic_total,
            'non_aseptic_qty': non_aseptic_qty,
            'non_aseptic_total': non_aseptic_total,
            'sample_packing': sample_packing,
            'sample_qty': sample_qty,
            'sample_total': sample_total,
            'total_production': total_production,
            'yield_pct': yield_pct,
            'expected_drums': expected_drums,
            'brix_note_drums': brix_note_drums,
            'total_hours': total_hours,
        },
    }


@app.route('/production/report', methods=['GET'])
@login_required
@role_required(['Production Manager'])
def production_report():
    """Batch Report page: dropdown + Generate Report button + on-page report."""
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("""
        SELECT batch_no, product_type, production_date
        FROM production_batches
        WHERE created_by = %s
        ORDER BY production_date DESC, batch_no ASC
    """, (session['user_id'],))
    batches = cur.fetchall()
    cur.close(); conn.close()

    selected_batch_no = request.args.get('batch', '').strip()
    report = None

    if selected_batch_no:
        report = _load_batch_report_data(selected_batch_no, session['user_id'])
        if not report:
            flash(f'Batch "{selected_batch_no}" was not found or is not accessible.', 'danger')

    return render_template(
        'production_report.html',
        batches=batches,
        selected_batch_no=selected_batch_no,
        report=report,
    )


@app.route('/production/report/excel', methods=['GET'])
@login_required
@role_required(['Production Manager'])
def production_report_excel():
    batch_no = request.args.get('batch', '').strip()
    if not batch_no:
        flash('Please select a Batch first.', 'danger')
        return redirect(url_for('production_report'))

    data = _load_batch_report_data(batch_no, session['user_id'])
    if not data:
        flash('Batch not found.', 'danger')
        return redirect(url_for('production_report'))

    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    pb, weight, store, admin, utilities, d = (
        data['pb'], data['weight'], data['store'],
        data['admin'], data['utilities'], data['derived']
    )

    wb = Workbook()
    ws = wb.active
    logo_path = os.path.join(current_app.root_path, 'static', 'img', 'logo.png')
    if os.path.exists(logo_path):
        img = XLImage(logo_path)
        # Responsive sizing: fit within 90x90 px box, preserve aspect ratio
        max_w, max_h = 90, 90
        scale = min(max_w / img.width, max_h / img.height)
        img.width  = int(img.width  * scale)
        img.height = int(img.height * scale)
        # Anchor near the top-left header area
        ws.add_image(img, 'A2')
        # Give the header rows some height so the logo fits cleanly
        ws.row_dimensions[2].height = 50
        ws.row_dimensions[3].height = 22
        ws.row_dimensions[4].height = 18
    ws.title = f"Batch Report {batch_no}"

    # --- Styles ---
    green_fill = PatternFill('solid', fgColor='1B5E20')
    gold_fill  = PatternFill('solid', fgColor='FBC02D')
    light_fill = PatternFill('solid', fgColor='F1F8E9')
    bold_white = Font(bold=True, color='FFFFFF', size=12)
    bold_dark  = Font(bold=True, color='1B5E20', size=11)
    title_font = Font(bold=True, size=16, color='1B5E20')
    thin = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left   = Alignment(horizontal='left', vertical='center', wrap_text=True)

    # --- Title ---
    ws.merge_cells('B2:H2')
    ws['B2'] = "AL-RAHIM AGRI PROCESSING PVT. LTD."
    ws['B2'].font = title_font
    ws['B2'].alignment = center

    ws.merge_cells('B3:H3')
    ws['B3'] = "Batch Production Report"
    ws['B3'].font = Font(bold=True, size=13, color='263238')
    ws['B3'].alignment = center

    ws.merge_cells('B4:H4')
    ws['B4'] = f"Batch: {pb['batch_no']}   |   Product: {pb['product_type']}   |   Date: {pb['production_date']}"
    ws['B4'].font = Font(italic=True, size=10, color='546E7A')
    ws['B4'].alignment = center

    row = 6

    def section(title):
        nonlocal row
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=8)
        c = ws.cell(row=row, column=2, value=title)
        c.font = bold_white
        c.fill = green_fill
        c.alignment = left
        for col in range(2, 9):
            ws.cell(row=row, column=col).border = border
            ws.cell(row=row, column=col).fill = green_fill
        row += 1

    def kv(label, value, label2=None, value2=None):
        nonlocal row
        ws.cell(row=row, column=2, value=label).font = bold_dark
        ws.cell(row=row, column=2).fill = light_fill
        ws.cell(row=row, column=2).border = border
        ws.cell(row=row, column=2).alignment = left
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
        v = ws.cell(row=row, column=3, value=value)
        v.border = border
        v.alignment = left
        ws.cell(row=row, column=4).border = border

        if label2 is not None:
            ws.cell(row=row, column=5, value=label2).font = bold_dark
            ws.cell(row=row, column=5).fill = light_fill
            ws.cell(row=row, column=5).border = border
            ws.cell(row=row, column=5).alignment = left
            ws.merge_cells(start_row=row, start_column=6, end_row=row, end_column=8)
            v2 = ws.cell(row=row, column=6, value=value2)
            v2.border = border
            v2.alignment = left
            for col in range(7, 9):
                ws.cell(row=row, column=col).border = border
        else:
            ws.merge_cells(start_row=row, start_column=5, end_row=row, end_column=8)
            for col in range(5, 9):
                ws.cell(row=row, column=col).border = border
        row += 1

    # --- Section: Product / Batch ---
    section("PRODUCT & BATCH INFORMATION")
    kv("Product Type", pb['product_type'], "Batch No.", pb['batch_no'])
    kv("Drum Type", pb['drum_type'], "Party", pb['party'])
    kv("Production Date", str(pb['production_date']) if pb['production_date'] else "—")

    # --- Section: Quality ---
    section("QUALITY PARAMETERS")
    kv("Brix", pb['brix'], "pH", pb['ph'])
    kv("Acidity", pb['acidity'], "Color", pb['color'])
    kv("Consistency", pb['consistency'], "Avg Brix Raw Fruit", pb['avg_brix_raw_fruit'])

    # --- Section: Crushing & Filling ---
    section("CRUSHING & FILLING TIMES")
    def _fmt_dt(dt):
        return dt.strftime('%d-%m-%Y %I:%M %p') if dt else '—'
    kv("Crushing Started", _fmt_dt(pb['crushing_start']), "Crushing Stopped", _fmt_dt(pb['crushing_stop']))
    kv("Total Crushing Time", pb['total_crushing_time'] or '—',
       "Filling Started", _fmt_dt(pb['filling_start']))
    kv("Filling Completed", _fmt_dt(pb['filling_end']),
       "Total Filling Time", pb['total_filling_time'] or '—')

    # --- Section: Weigh Bridge ---
    section("WEIGH BRIDGE / RAW FRUIT BALANCE")
    kv("Gross Input (kg)", d['gross'], "Sorted Tomato (kg)", d['sorted'])
    kv("Crushing Waste (kg)", d['cw'], "Tentative Process Waste (kg)", d['tpw'])
    kv("Other Waste (kg)", d['ow'], "Total Waste (kg)", round(d['total_waste'], 2))
    kv("Net Input (kg)", round(d['net_input'], 2),
       "Waste % of Gross", f"{(d['total_waste']/d['gross']*100 if d['gross'] else 0):.2f} %")
    kv("Net Input % of Gross", f"{(d['net_input']/d['gross']*100 if d['gross'] else 0):.2f} %")

    # --- Section: Production ---
    section("PRODUCTION OUTPUT")
    kv("Aseptic Quantity (Drums)", d['aseptic_qty'], "Aseptic Total (kg) [×220]", d['aseptic_total'])
    kv("Non-Aseptic Quantity", d['non_aseptic_qty'], "Non-Aseptic Total (kg) [×200]", d['non_aseptic_total'])
    kv("Sample Packing", d['sample_packing'], "Sample Quantity", d['sample_qty'])
    kv("Sample Total (kg)", d['sample_total'], "Total Production (kg)", d['total_production'])
    kv("Yield %", f"{d['yield_pct']:.2f} %",
       "Expected Drums (Net ÷ 220)", f"{d['expected_drums']:.2f}")

    # --- Section: Store ---
    section("STORE / CHEMICALS & PACKAGING")
    if store:
        kv("Citric Acid (kg)", store['citric_acid'], "Ascorbic Acid (kg)", store['ascorbic_acid'])
        kv("Caustic Soda (kg)", store['caustic_soda'], "Nitric Acid (kg)", store['nitric_acid'])
        kv("Drums (No.)", store['drums'], "Aseptic Bags Single Layer (No.)", store['aseptic_bags_single_layer'])
        kv("Polythene Bags (kg)", store['polythene_bags'], "Sample Bags 2.5 L (No.)", store['sample_bags_2_5_l'])
        kv("Sample Bags 3 L (No.)", store['sample_bags_3_l'], "Wooden Pallets (No.)", store['wooden_pallets'])
        kv("Drum Wrapping (Roll)", store['drum_wrapping'], "Shrink Wrapping (Roll)", store['shrink_wrapping'])
    else:
        kv("Store Record", "Not entered yet")

    # --- Section: Utilities ---
    section("UTILITIES (ELECTRICAL & FUEL)")
    if utilities:
        kv("Electricity (units)", utilities['electricity_units'], "Furnace Oil (liters)", utilities['furnace_oil_liters'])
        kv("Diesel (liters)", utilities['diesel_liters'])
    else:
        kv("Utilities Record", "Not entered yet")

    # --- Section: Admin ---
    section("ADMIN / WORK FORCE")
    if admin:
        kv("Operating Labor (No.)", admin['operating_labor'], "Boiling Operator (No.)", admin['boiling_operator'])
    else:
        kv("Admin Record", "Not entered yet")

    # --- Footer note ---
    row += 1
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=8)
    note = ws.cell(row=row, column=2,
                   value="Note: Total Yield is obtained from Net Input (Gross Input − Sorting Waste) & Total Production.")
    note.font = Font(italic=True, size=9, color='607D8B')
    note.alignment = left

    # --- Column widths ---
    ws.column_dimensions['A'].width = 2
    ws.column_dimensions['B'].width = 28
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 8
    ws.column_dimensions['E'].width = 28
    ws.column_dimensions['F'].width = 20
    ws.column_dimensions['G'].width = 8
    ws.column_dimensions['H'].width = 12

    # --- Save to memory ---
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f"Batch_Report_{batch_no}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

def _logo_data_uri():
    """
    Return the logo as a base64 data URI, or '' if the file is missing.
    This is the most portable way to include an image in PDFs —
    no file paths, no HTTP fetching, no base_url issues.
    """
    path = os.path.join(current_app.root_path, 'static', 'img', 'logo.png')
    if not os.path.exists(path):
        return ''
    with open(path, 'rb') as f:
        b64 = base64.b64encode(f.read()).decode('ascii')
    return f"data:image/png;base64,{b64}"


@app.route('/production/report/pdf', methods=['GET'])
@login_required
@role_required(['Production Manager'])
def production_report_pdf():
    batch_no = request.args.get('batch', '').strip()
    if not batch_no:
        flash('Please select a Batch first.', 'danger')
        return redirect(url_for('production_report'))

    data = _load_batch_report_data(batch_no, session['user_id'])
    if not data:
        flash('Batch not found.', 'danger')
        return redirect(url_for('production_report'))

    html = render_template(
        'production_report_pdf.html',
        report=data,
        batch_no=batch_no,
        logo_url=_logo_data_uri(),   # <-- base64 data URI
    )

    from xhtml2pdf import pisa
    result = io.BytesIO()
    pisa_status = pisa.CreatePDF(html, dest=result, encoding='utf-8')

    if pisa_status.err:
        flash('PDF generation failed.', 'danger')
        return redirect(url_for('production_report', batch=batch_no))

    result.seek(0)
    return send_file(
        result,
        as_attachment=True,
        download_name=f"Batch_Report_{batch_no}.pdf",
        mimetype='application/pdf',
    )

# =========================================================
# PRODUCTION MANAGER — STATISTICS & REPORTS (ALL BATCHES)
# =========================================================

def _load_overall_report_data(user_id, date_from=None, date_to=None):
    """
    Return a list of dicts — one per batch created by this Production Manager —
    with all department data joined and derived fields computed.
    Optionally filtered by production_date range (inclusive).
    """
    conn = get_db_connection()
    cur = conn.cursor()

    sql = """
        SELECT
            pb.id AS batch_id,
            pb.batch_no,
            pb.product_type,
            pb.production_date,
            pb.avg_brix_raw_fruit,
            pb.aseptic_qty,
            pb.non_aseptic_qty,
            pb.sample_packing,
            pb.sample_qty,
            pb.aseptic_total,
            pb.non_aseptic_total,
            pb.sample_total,
            pb.total_production,
            wr.gross_input,
            wr.sorted_tomato,
            wr.crushing_waste,
            wr.tentative_process_waste,
            wr.other_waste,
            sr.citric_acid,
            sr.ascorbic_acid,
            sr.caustic_soda,
            sr.nitric_acid,
            sr.drums,
            sr.aseptic_bags_single_layer,
            sr.polythene_bags,
            sr.sample_bags_2_5_l,
            sr.sample_bags_3_l,
            sr.wooden_pallets,
            sr.drum_wrapping,
            sr.shrink_wrapping,
            er.electricity_units,
            er.furnace_oil_liters,
            er.diesel_liters,
            ar.operating_labor,
            ar.boiling_operator
        FROM production_batches pb
        LEFT JOIN weight_records     wr ON wr.batch_id = pb.id
        LEFT JOIN store_records      sr ON sr.batch_id = pb.id
        LEFT JOIN utilities_records er ON er.batch_id = pb.id
        LEFT JOIN admin_records      ar ON ar.batch_id = pb.id
        WHERE pb.created_by = %s
    """
    params = [user_id]

    if date_from:
        sql += " AND pb.production_date >= %s"
        params.append(date_from)
    if date_to:
        sql += " AND pb.production_date <= %s"
        params.append(date_to)

    sql += " ORDER BY pb.production_date ASC, pb.batch_no ASC"

    cur.execute(sql, params)
    rows = cur.fetchall()
    cur.close()
    conn.close()

    def _f(v):
        try:
            return float(v) if v is not None else 0.0
        except (TypeError, ValueError):
            return 0.0

    result = []
    for r in rows:
        gross = _f(r['gross_input'])
        sorted_kg = _f(r['sorted_tomato'])
        cw = _f(r['crushing_waste'])
        tpw = _f(r['tentative_process_waste'])
        ow = _f(r['other_waste'])
        total_waste = sorted_kg + cw + tpw + ow
        net_input = gross - total_waste

        total_prod = _f(r['total_production'])
        denom = gross - sorted_kg
        yield_pct = (total_prod / denom * 100) if denom > 0 else 0.0

        result.append({
            'batch_no': r['batch_no'],
            'product_type': r['product_type'],
            'production_date': r['production_date'],
            # Raw Fruit Balance
            'gross': gross,
            'sorted': sorted_kg,
            'cw': cw,
            'tpw': tpw,
            'ow': ow,
            'total_waste': total_waste,
            'net_input': net_input,
            'total_production': total_prod,
            'yield_pct': yield_pct,
            # Production Material
            'drums': _f(r['drums']),
            'aseptic_bags': _f(r['aseptic_bags_single_layer']),
            'sample_bags_2_5': _f(r['sample_bags_2_5_l']),
            'sample_bags_3': _f(r['sample_bags_3_l']),
            'wooden_pallets': _f(r['wooden_pallets']),
            'shrink_roll': _f(r['shrink_wrapping']),
            'plastic_wrapping': _f(r['drum_wrapping']),
            'poly_bags': _f(r['polythene_bags']),
            # Chemicals
            'citric': _f(r['citric_acid']),
            'ascorbic': _f(r['ascorbic_acid']),
            'caustic': _f(r['caustic_soda']),
            'nitric': _f(r['nitric_acid']),
            # Utilities
            'electricity': _f(r['electricity_units']),
            'furnace_oil': _f(r['furnace_oil_liters']),
            'diesel': _f(r['diesel_liters']),
            # Work Force
            'boiler_staff': _f(r['boiling_operator']),
            'operating_labour': _f(r['operating_labor']),
        })
    return result


def _overall_totals(rows):
    """Aggregate totals across all batch rows."""
    def _sum(key):
        return sum(r[key] for r in rows)

    total_gross = _sum('gross')
    total_sorted = _sum('sorted')
    total_waste = _sum('total_waste')
    total_net = _sum('net_input')
    total_prod = _sum('total_production')
    denom = total_gross - total_sorted
    yield_pct = (total_prod / denom * 100) if denom > 0 else 0.0

    return {
        'gross': total_gross,
        'sorted': total_sorted,
        'cw': _sum('cw'),
        'tpw': _sum('tpw'),
        'ow': _sum('ow'),
        'total_waste': total_waste,
        'net_input': total_net,
        'total_production': total_prod,
        'yield_pct': yield_pct,
        'drums': _sum('drums'),
        'aseptic_bags': _sum('aseptic_bags'),
        'sample_bags_2_5': _sum('sample_bags_2_5'),
        'sample_bags_3': _sum('sample_bags_3'),
        'wooden_pallets': _sum('wooden_pallets'),
        'shrink_roll': _sum('shrink_roll'),
        'plastic_wrapping': _sum('plastic_wrapping'),
        'poly_bags': _sum('poly_bags'),
        'citric': _sum('citric'),
        'ascorbic': _sum('ascorbic'),
        'caustic': _sum('caustic'),
        'nitric': _sum('nitric'),
        'electricity': _sum('electricity'),
        'furnace_oil': _sum('furnace_oil'),
        'diesel': _sum('diesel'),
        'boiler_staff': _sum('boiler_staff'),
        'operating_labour': _sum('operating_labour'),
    }


@app.route('/production/statistics', methods=['GET'])
@login_required
@role_required(['Production Manager'])
def production_statistics():
    """Overall statistics page: date range filter + responsive table."""
    date_from_raw = request.args.get('from', '').strip()
    date_to_raw   = request.args.get('to', '').strip()
    submitted     = bool(date_from_raw or date_to_raw)

    date_from = date_to = None
    errors = []
    try:
        if date_from_raw:
            date_from = datetime.strptime(date_from_raw, '%Y-%m-%d').date()
    except ValueError:
        errors.append('Invalid From Date.')
    try:
        if date_to_raw:
            date_to = datetime.strptime(date_to_raw, '%Y-%m-%d').date()
    except ValueError:
        errors.append('Invalid To Date.')
    if date_from and date_to and date_from > date_to:
        errors.append('From Date must be before or equal to To Date.')

    rows = []
    totals = None
    if submitted and not errors:
        rows = _load_overall_report_data(session['user_id'], date_from, date_to)
        if rows:
            totals = _overall_totals(rows)

    return render_template(
        'production_statistics.html',
        date_from=date_from_raw,
        date_to=date_to_raw,
        submitted=submitted,
        rows=rows,
        totals=totals,
        errors=errors,
    )


@app.route('/production/statistics/excel', methods=['GET'])
@login_required
@role_required(['Production Manager'])
def production_statistics_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.drawing.image import Image as XLImage

    date_from_raw = request.args.get('from', '').strip()
    date_to_raw   = request.args.get('to', '').strip()
    date_from = date_to = None
    try:
        if date_from_raw: date_from = datetime.strptime(date_from_raw, '%Y-%m-%d').date()
        if date_to_raw:   date_to   = datetime.strptime(date_to_raw,   '%Y-%m-%d').date()
    except ValueError:
        flash('Invalid date range.', 'danger')
        return redirect(url_for('production_statistics'))

    rows = _load_overall_report_data(session['user_id'], date_from, date_to)
    totals = _overall_totals(rows) if rows else None

    wb = Workbook()
    ws = wb.active
    ws.title = "Material Consumption Data"

    # ---- Logo ----
    logo_path = os.path.join(current_app.root_path, 'static', 'img', 'logo.png')
    if os.path.exists(logo_path):
        img = XLImage(logo_path)
        scale = min(90 / img.width, 90 / img.height)
        img.width  = int(img.width  * scale)
        img.height = int(img.height * scale)
        ws.add_image(img, 'A1')
        ws.row_dimensions[1].height = 50

    # ---- Styles ----
    green_fill = PatternFill('solid', fgColor='1B5E20')
    gold_fill  = PatternFill('solid', fgColor='FBC02D')
    light_fill = PatternFill('solid', fgColor='F1F8E9')
    bold_white = Font(bold=True, color='FFFFFF', size=11)
    bold_dark  = Font(bold=True, color='1B5E20', size=10)
    title_font = Font(bold=True, size=15, color='1B5E20')
    thin = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left   = Alignment(horizontal='left',   vertical='center', wrap_text=True)

    # ---- Title block ----
    ws.merge_cells('B2:AI2')
    ws['B2'] = "Material Consumption Data Sheet 2025-2026"
    ws['B2'].font = title_font
    ws['B2'].alignment = center

    ws.merge_cells('B3:AI3')
    if date_from or date_to:
        ws['B3'] = f"Report Range: {date_from or '—'} to {date_to or '—'}"
    else:
        ws['B3'] = "All Batches"
    ws['B3'].font = Font(italic=True, size=10, color='546E7A')
    ws['B3'].alignment = center

    # ---- Column groups (header rows 5-6) ----
    group_row = 5
    header_row = 6
    data_start = 7

    # Group headers (merged)
    ws.merge_cells(start_row=group_row, start_column=3, end_row=group_row, end_column=7)   # Lot Details
    ws.cell(row=group_row, column=3, value="Lot Details")
    ws.merge_cells(start_row=group_row, start_column=9, end_row=group_row, end_column=16)  # Raw Fruit Balance
    ws.cell(row=group_row, column=9, value="Raw Fruit Balance")
    ws.merge_cells(start_row=group_row, start_column=17, end_row=group_row, end_column=24) # Production Material
    ws.cell(row=group_row, column=17, value="Production Material Consumption")
    ws.merge_cells(start_row=group_row, start_column=25, end_row=group_row, end_column=28) # Chemicals
    ws.cell(row=group_row, column=25, value="Chemical Consumption")
    ws.merge_cells(start_row=group_row, start_column=29, end_row=group_row, end_column=31) # Utilities
    ws.cell(row=group_row, column=29, value="Utilities")
    ws.merge_cells(start_row=group_row, start_column=32, end_row=group_row, end_column=34) # Work Force
    ws.cell(row=group_row, column=32, value="Work Force")

    for col in range(3, 35):
        c = ws.cell(row=group_row, column=col)
        c.fill = gold_fill
        c.font = bold_dark
        c.border = border
        c.alignment = center

    # Column headers
    headers = {
        3: "No",
        5: "Product Name",
        6: "Batch",
        7: "Production Date",
        9: "Raw Fruit (kg)",
        10: "Sorting (kg) (Green / Damage)",
        11: "Crushing Waste (kg)",
        12: "Tentative Process Waste (kg)",
        13: "Total Waste (kg)",
        14: "Net Input. Fruit Processed (kg)",
        15: "Total Production (kg)",
        16: "%",
        17: "Metal Drums",
        18: "Aseptic Bags",
        19: "Sample Bags",
        20: "Wooden Pallets",
        21: "Shrink Roll",
        22: "Plastic Wrapping",
        23: "Poly Bags",
        24: "Total Plastic (kg)",
        25: "Citric Acid",
        26: "Ascorbic Acid",
        27: "Caustic Soda",
        28: "Nitric Acid",
        29: "Electricity UNIT",
        30: "Furnace Oil Liters",
        31: "Diesel Liters",
        32: "Boiler Staff",
        33: "Operating Labour",
        34: "Remarks",
    }
    for col, label in headers.items():
        c = ws.cell(row=header_row, column=col, value=label)
        c.fill = green_fill
        c.font = bold_white
        c.border = border
        c.alignment = center

    # Merge blank columns of lot details (col 4, 8) with header styling
    for col in (4, 8):
        ws.cell(row=header_row, column=col).fill = green_fill
        ws.cell(row=header_row, column=col).border = border

    # ---- Data rows ----
    r_idx = data_start
    for i, row in enumerate(rows, start=1):
        ws.cell(row=r_idx, column=3, value=i)
        ws.cell(row=r_idx, column=5, value=row['product_type'])
        ws.cell(row=r_idx, column=6, value=row['batch_no'])
        ws.cell(row=r_idx, column=7, value=str(row['production_date']) if row['production_date'] else '')
        ws.cell(row=r_idx, column=9,  value=round(row['gross'], 2))
        ws.cell(row=r_idx, column=10, value=round(row['sorted'], 2))
        ws.cell(row=r_idx, column=11, value=round(row['cw'], 2))
        ws.cell(row=r_idx, column=12, value=round(row['tpw'], 2))
        ws.cell(row=r_idx, column=13, value=round(row['total_waste'], 2))
        ws.cell(row=r_idx, column=14, value=round(row['net_input'], 2))
        ws.cell(row=r_idx, column=15, value=round(row['total_production'], 2))
        ws.cell(row=r_idx, column=16, value=f"{row['yield_pct']:.2f}")
        ws.cell(row=r_idx, column=17, value=row['drums'])
        ws.cell(row=r_idx, column=18, value=row['aseptic_bags'])
        ws.cell(row=r_idx, column=19, value=row['sample_bags_2_5'] + row['sample_bags_3'])
        ws.cell(row=r_idx, column=20, value=row['wooden_pallets'])
        ws.cell(row=r_idx, column=21, value=row['shrink_roll'])
        ws.cell(row=r_idx, column=22, value=row['plastic_wrapping'])
        ws.cell(row=r_idx, column=23, value=row['poly_bags'])
        ws.cell(row=r_idx, column=24, value=round(row['plastic_wrapping'] + row['poly_bags'], 2))
        ws.cell(row=r_idx, column=25, value=round(row['citric'], 2))
        ws.cell(row=r_idx, column=26, value=round(row['ascorbic'], 2))
        ws.cell(row=r_idx, column=27, value=round(row['caustic'], 2))
        ws.cell(row=r_idx, column=28, value=round(row['nitric'], 2))
        ws.cell(row=r_idx, column=29, value=round(row['electricity'], 2))
        ws.cell(row=r_idx, column=30, value=round(row['furnace_oil'], 2))
        ws.cell(row=r_idx, column=31, value=round(row['diesel'], 2))
        ws.cell(row=r_idx, column=32, value=row['boiler_staff'])
        ws.cell(row=r_idx, column=33, value=row['operating_labour'])
        ws.cell(row=r_idx, column=34, value="")

        for col in range(3, 35):
            ws.cell(row=r_idx, column=col).border = border
            ws.cell(row=r_idx, column=col).alignment = center if col not in (5, 6, 7) else left
        r_idx += 1

    # ---- Totals row ----
    if totals:
        ws.cell(row=r_idx, column=6, value="Total").font = bold_dark
        ws.cell(row=r_idx, column=9,  value=round(totals['gross'], 2))
        ws.cell(row=r_idx, column=10, value=round(totals['sorted'], 2))
        ws.cell(row=r_idx, column=11, value=round(totals['cw'], 2))
        ws.cell(row=r_idx, column=12, value=round(totals['tpw'], 2))
        ws.cell(row=r_idx, column=13, value=round(totals['total_waste'], 2))
        ws.cell(row=r_idx, column=14, value=round(totals['net_input'], 2))
        ws.cell(row=r_idx, column=15, value=round(totals['total_production'], 2))
        ws.cell(row=r_idx, column=16, value=f"{totals['yield_pct']:.2f}")
        ws.cell(row=r_idx, column=17, value=totals['drums'])
        ws.cell(row=r_idx, column=18, value=totals['aseptic_bags'])
        ws.cell(row=r_idx, column=19, value=totals['sample_bags_2_5'] + totals['sample_bags_3'])
        ws.cell(row=r_idx, column=20, value=totals['wooden_pallets'])
        ws.cell(row=r_idx, column=21, value=totals['shrink_roll'])
        ws.cell(row=r_idx, column=22, value=totals['plastic_wrapping'])
        ws.cell(row=r_idx, column=23, value=totals['poly_bags'])
        ws.cell(row=r_idx, column=24, value=round(totals['plastic_wrapping'] + totals['poly_bags'], 2))
        ws.cell(row=r_idx, column=25, value=round(totals['citric'], 2))
        ws.cell(row=r_idx, column=26, value=round(totals['ascorbic'], 2))
        ws.cell(row=r_idx, column=27, value=round(totals['caustic'], 2))
        ws.cell(row=r_idx, column=28, value=round(totals['nitric'], 2))
        ws.cell(row=r_idx, column=29, value=round(totals['electricity'], 2))
        ws.cell(row=r_idx, column=30, value=round(totals['furnace_oil'], 2))
        ws.cell(row=r_idx, column=31, value=round(totals['diesel'], 2))
        ws.cell(row=r_idx, column=32, value=totals['boiler_staff'])
        ws.cell(row=r_idx, column=33, value=totals['operating_labour'])

        for col in range(3, 35):
            ws.cell(row=r_idx, column=col).fill = light_fill
            ws.cell(row=r_idx, column=col).border = border
            ws.cell(row=r_idx, column=col).font = bold_dark
            ws.cell(row=r_idx, column=col).alignment = center

    # ---- Column widths ----
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 2
    for col_idx in range(3, 35):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = 14

    # ---- Save to memory ----
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f"Material_Consumption_Report_{date_from_raw or 'all'}_{date_to_raw or 'all'}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/production/statistics/pdf', methods=['GET'])
@login_required
@role_required(['Production Manager'])
def production_statistics_pdf():
    date_from_raw = request.args.get('from', '').strip()
    date_to_raw   = request.args.get('to', '').strip()
    date_from = date_to = None
    try:
        if date_from_raw: date_from = datetime.strptime(date_from_raw, '%Y-%m-%d').date()
        if date_to_raw:   date_to   = datetime.strptime(date_to_raw,   '%Y-%m-%d').date()
    except ValueError:
        flash('Invalid date range.', 'danger')
        return redirect(url_for('production_statistics'))

    rows = _load_overall_report_data(session['user_id'], date_from, date_to)
    totals = _overall_totals(rows) if rows else None

    logo_path = os.path.join(current_app.root_path, 'static', 'img', 'logo.png')
    logo_url = 'file:///' + logo_path.replace('\\', '/') if os.path.exists(logo_path) else ''

    html = render_template(
        'production_statistics_pdf.html',
        rows=rows,
        totals=totals,
        date_from=date_from_raw,
        date_to=date_to_raw,
        logo_url=logo_url,
    )

    from xhtml2pdf import pisa

    def link_callback(uri, rel):
        if uri.startswith('file:///'):
            return uri.replace('file:///', '')
        if uri.startswith('/'):
            return os.path.join(current_app.root_path, uri.lstrip('/').replace('/', os.sep))
        if os.path.exists(uri):
            return uri
        return os.path.join(current_app.root_path, 'static', uri)

    result = io.BytesIO()
    pisa_status = pisa.CreatePDF(html, dest=result, encoding='utf-8', link_callback=link_callback)

    if pisa_status.err:
        flash('PDF generation failed.', 'danger')
        return redirect(url_for('production_statistics'))

    result.seek(0)
    return send_file(
        result,
        as_attachment=True,
        download_name=f"Material_Consumption_Report_{date_from_raw or 'all'}_{date_to_raw or 'all'}.pdf",
        mimetype='application/pdf'
    )

# =========================================================
# WEIGHT MANAGER
# =========================================================

def _batch_options_all():
    """All batches for department dropdowns (ordered newest first)."""
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("""
        SELECT id, batch_no, product_type, production_date
        FROM production_batches
        ORDER BY production_date DESC, batch_no ASC
    """)
    rows = cur.fetchall()
    cur.close()
    conn.close()
    return rows

def _parse_date(s):
    try:
        return datetime.strptime((s or '').strip(), '%Y-%m-%d').date()
    except (ValueError, TypeError):
        return None

def _vehicle_ok(v):
    return bool(v) and bool(VEHICLE_NO_PATTERN.match(v.strip()))


@app.route('/weight/enter', methods=['GET'])
@login_required
@role_required(['Weight Manager'])
def weight_enter():
    return render_template('weight_enter.html', products=WEIGHT_PRODUCTS)


# ---------- Section 1: Weight Data ----------
@app.route('/weight/data/save', methods=['POST'])
@login_required
@role_required(['Weight Manager'])
def weight_data_save():
    f = lambda k: request.form.get(k, '').strip()
    date_obj = _parse_date(f('date'))
    party    = f('party_name')
    product  = f('product')
    vehicle  = f('vehicle_no')
    loc      = f('location_code') or None

    errors = []
    if not date_obj:                     errors.append('Date is required and must be valid.')
    if not party:                        errors.append('Party Name is required.')
    if product not in WEIGHT_PRODUCTS:   errors.append('Invalid Product.')
    if not _vehicle_ok(vehicle):         errors.append('Vehicle No. must match format LLL-NNN or LLLL-NNNN (e.g. ABC-123).')

    net_w, e  = _to_dec(f('net_weight'), 'Net Weight'); errors += [e] if e else []
    rej, e    = _to_dec(f('rejection') or '0', 'Rejection'); errors += [e] if e else []
    out_no, e = _to_int(f('outward_no'), 'Outward No.', required=True); errors += [e] if e else []

    if net_w is None or net_w < 0: errors.append('Net Weight must be a non-negative number.')
    if rej is None: rej = Decimal('0')
    if rej < 0: errors.append('Rejection must be non-negative.')
    if out_no is not None and out_no < 0: errors.append('Outward No. must be non-negative.')

    if errors:
        for e in errors:
            flash(e, 'danger')
        return redirect(url_for('weight_enter'))

    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            INSERT INTO weight_data
                (date, party_name, product, net_weight, vehicle_no,
                 outward_no, rejection, location_code, created_by)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
            RETURNING serial_no
        """, (date_obj, party, product, net_w, vehicle.upper(),
              out_no, rej, loc, session['user_id']))
        serial = cur.fetchone()['serial_no']
        conn.commit()
        flash(f'Weight Data saved (Serial No. {serial}).', 'success')
    except Exception:
        conn.rollback()
        flash('Database error while saving Weight Data.', 'danger')
    finally:
        cur.close(); conn.close()

    return redirect(url_for('weight_enter'))


# ---------- Section 2: Waste Data ----------
@app.route('/weight/waste/save', methods=['POST'])
@login_required
@role_required(['Weight Manager'])
def waste_data_save():
    f = lambda k: request.form.get(k, '').strip()
    date_obj = _parse_date(f('date'))
    party    = f('party_name')
    vehicle  = f('vehicle_no') or None

    errors = []
    if not date_obj: errors.append('Date is required and must be valid.')
    if not party:    errors.append('Party Name is required.')
    if vehicle and not _vehicle_ok(vehicle):
        errors.append('Vehicle No. must match format LLL-NNN or LLLL-NNNN if provided.')

    qty, e = _to_dec(f('quantity'), 'Quantity'); errors += [e] if e else []
    if qty is None or qty < 0: errors.append('Quantity must be a non-negative number.')

    if errors:
        for e in errors:
            flash(e, 'danger')
        return redirect(url_for('weight_enter'))

    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            INSERT INTO waste_data
                (date, party_name, product, quantity, vehicle_no, created_by)
            VALUES (%s,%s,'Waste',%s,%s,%s)
            RETURNING serial_no
        """, (date_obj, party, qty, vehicle.upper() if vehicle else None, session['user_id']))
        serial = cur.fetchone()['serial_no']
        conn.commit()
        flash(f'Waste Data saved (Serial No. {serial}).', 'success')
    except Exception:
        conn.rollback()
        flash('Database error while saving Waste Data.', 'danger')
    finally:
        cur.close(); conn.close()

    return redirect(url_for('weight_enter'))


# ---------- Section 3: Rejection Data ----------
@app.route('/weight/rejection/save', methods=['POST'])
@login_required
@role_required(['Weight Manager'])
def rejection_data_save():
    f = lambda k: request.form.get(k, '').strip()
    date_obj = _parse_date(f('date'))
    party    = f('party_name')
    vehicle  = f('vehicle_no') or None

    errors = []
    if not date_obj: errors.append('Date is required and must be valid.')
    if not party:    errors.append('Party Name is required.')
    if vehicle and not _vehicle_ok(vehicle):
        errors.append('Vehicle No. must match format LLL-NNN or LLLL-NNNN if provided.')

    qty, e = _to_dec(f('quantity'), 'Quantity'); errors += [e] if e else []
    if qty is None or qty < 0: errors.append('Quantity must be a non-negative number.')

    if errors:
        for e in errors:
            flash(e, 'danger')
        return redirect(url_for('weight_enter'))

    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            INSERT INTO rejection_data
                (date, party_name, product, quantity, vehicle_no, created_by)
            VALUES (%s,%s,'Waste',%s,%s,%s)
            RETURNING serial_no
        """, (date_obj, party, qty, vehicle.upper() if vehicle else None, session['user_id']))
        serial = cur.fetchone()['serial_no']
        conn.commit()
        flash(f'Rejection Data saved (Serial No. {serial}).', 'success')
    except Exception:
        conn.rollback()
        flash('Database error while saving Rejection Data.', 'danger')
    finally:
        cur.close(); conn.close()

    return redirect(url_for('weight_enter'))


# ---------- View Records ----------
@app.route('/weight/records', methods=['GET'])
@login_required
@role_required(['Weight Manager'])
def weight_records():
    """
    Filter: start date, end date (required pair) + optional party (Section 1 only).
    Returns three lists + aggregate totals for each section.
    """
    start_raw = request.args.get('start', '').strip()
    end_raw   = request.args.get('end',   '').strip()
    party     = request.args.get('party', '').strip()
    submitted = bool(start_raw or end_raw)

    start_date = _parse_date(start_raw)
    end_date   = _parse_date(end_raw)

    errors = []
    if submitted:
        if not start_date: errors.append('Start Date is required.')
        if not end_date:   errors.append('End Date is required.')
        if start_date and end_date and start_date > end_date:
            errors.append('Start Date must be before or equal to End Date.')

    weight_rows = waste_rows = rejection_rows = []
    weight_totals = waste_totals = rejection_totals = None

    if submitted and not errors:
        conn = get_db_connection()
        cur = conn.cursor()

        # ---------- WEIGHT DATA ----------
        wsql = """
            SELECT serial_no, date, party_name, product, net_weight, vehicle_no,
                   outward_no, rejection, location_code
            FROM weight_data
            WHERE created_by = %s AND date BETWEEN %s AND %s
        """
        wparams = [session['user_id'], start_date, end_date]
        if party:
            wsql += " AND party_name ILIKE %s"
            wparams.append(f"%{party}%")
        wsql += " ORDER BY date ASC, serial_no ASC"
        cur.execute(wsql, wparams)
        weight_rows = cur.fetchall()

        # Weight totals (same filters as the list)
        tsql = """
            SELECT COUNT(*) AS cnt,
                   COALESCE(SUM(net_weight), 0) AS total_net,
                   COALESCE(SUM(rejection), 0)  AS total_rejection
            FROM weight_data
            WHERE created_by = %s AND date BETWEEN %s AND %s
        """
        tparams = [session['user_id'], start_date, end_date]
        if party:
            tsql += " AND party_name ILIKE %s"
            tparams.append(f"%{party}%")
        cur.execute(tsql, tparams)
        weight_totals = cur.fetchone()

        # ---------- WASTE DATA (party filter does NOT apply) ----------
        cur.execute("""
            SELECT serial_no, date, party_name, product, quantity, vehicle_no
            FROM waste_data
            WHERE created_by = %s AND date BETWEEN %s AND %s
            ORDER BY date ASC, serial_no ASC
        """, (session['user_id'], start_date, end_date))
        waste_rows = cur.fetchall()

        cur.execute("""
            SELECT COUNT(*) AS cnt, COALESCE(SUM(quantity), 0) AS total_quantity
            FROM waste_data
            WHERE created_by = %s AND date BETWEEN %s AND %s
        """, (session['user_id'], start_date, end_date))
        waste_totals = cur.fetchone()

        # ---------- REJECTION DATA (party filter does NOT apply) ----------
        cur.execute("""
            SELECT serial_no, date, party_name, product, quantity, vehicle_no
            FROM rejection_data
            WHERE created_by = %s AND date BETWEEN %s AND %s
            ORDER BY date ASC, serial_no ASC
        """, (session['user_id'], start_date, end_date))
        rejection_rows = cur.fetchall()

        cur.execute("""
            SELECT COUNT(*) AS cnt, COALESCE(SUM(quantity), 0) AS total_quantity
            FROM rejection_data
            WHERE created_by = %s AND date BETWEEN %s AND %s
        """, (session['user_id'], start_date, end_date))
        rejection_totals = cur.fetchone()

        cur.close(); conn.close()

    return render_template(
        'weight_records.html',
        start=start_raw, end=end_raw, party=party,
        submitted=submitted, errors=errors,
        weight_rows=weight_rows,
        waste_rows=waste_rows,
        rejection_rows=rejection_rows,
        weight_totals=weight_totals,
        waste_totals=waste_totals,
        rejection_totals=rejection_totals,
    )

def _weight_fetch(section, user_id, start_date, end_date, party=None):
    conn = get_db_connection()
    cur = conn.cursor()
    rows = []
    if section == 'weight':
        sql = """SELECT serial_no, date, party_name, product, net_weight,
                        vehicle_no, outward_no, rejection, location_code
                 FROM weight_data
                 WHERE created_by=%s AND date BETWEEN %s AND %s"""
        params = [user_id, start_date, end_date]
        if party:
            sql += " AND party_name ILIKE %s"; params.append(f"%{party}%")
        sql += " ORDER BY date ASC, serial_no ASC"
        cur.execute(sql, params); rows = cur.fetchall()
    elif section == 'waste':
        cur.execute("""SELECT serial_no, date, party_name, product, quantity, vehicle_no
                       FROM waste_data WHERE created_by=%s AND date BETWEEN %s AND %s
                       ORDER BY date ASC, serial_no ASC""",
                    (user_id, start_date, end_date)); rows = cur.fetchall()
    elif section == 'rejection':
        cur.execute("""SELECT serial_no, date, party_name, product, quantity, vehicle_no
                       FROM rejection_data WHERE created_by=%s AND date BETWEEN %s AND %s
                       ORDER BY date ASC, serial_no ASC""",
                    (user_id, start_date, end_date)); rows = cur.fetchall()
    cur.close(); conn.close()
    return rows


@app.route('/weight/records/excel', methods=['GET'])
@login_required
@role_required(['Weight Manager'])
def weight_records_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.utils import get_column_letter

    start_date = _parse_date(request.args.get('start'))
    end_date   = _parse_date(request.args.get('end'))
    party      = (request.args.get('party') or '').strip()
    section    = (request.args.get('section') or 'all').strip()

    if not start_date or not end_date or start_date > end_date:
        flash('Invalid date range.', 'danger')
        return redirect(url_for('weight_records'))

    sections = ['weight', 'waste', 'rejection'] if section == 'all' else [section]

    wb = Workbook()
    ws = wb.active
    ws.title = "Weight Records"

    green = PatternFill('solid', fgColor='1B5E20')
    gold  = PatternFill('solid', fgColor='FBC02D')
    light = PatternFill('solid', fgColor='F1F8E9')
    bw    = Font(bold=True, color='FFFFFF', size=11)
    bd    = Font(bold=True, color='1B5E20', size=10)
    tf    = Font(bold=True, size=15, color='1B5E20')
    thin  = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)

    logo_path = os.path.join(current_app.root_path, 'static', 'img', 'logo.png')
    if os.path.exists(logo_path):
        img = XLImage(logo_path)
        scale = min(90 / img.width, 90 / img.height)
        img.width  = int(img.width  * scale)
        img.height = int(img.height * scale)
        ws.add_image(img, 'A1')
        ws.row_dimensions[1].height = 50

    ws.merge_cells('B2:J2')
    ws['B2'] = "AL-RAHIM AGRI PROCESSING PVT. LTD."
    ws['B2'].font = tf; ws['B2'].alignment = center
    ws.merge_cells('B3:J3')
    ws['B3'] = f"Weight Manager Records — {start_date} to {end_date}"
    ws['B3'].font = Font(italic=True, size=10, color='546E7A'); ws['B3'].alignment = center

    row = 5
    headers_map = {
        'weight':    ["Serial No.", "Date", "Party Name", "Product", "Net Weight (KG)",
                      "Vehicle No.", "Outward No.", "Rejection (KG)", "Location Code"],
        'waste':     ["Serial No.", "Date", "Party Name", "Product", "Quantity (KG)", "Vehicle No."],
        'rejection': ["Serial No.", "Date", "Party Name", "Product", "Quantity (KG)", "Vehicle No."],
    }
    titles = {'weight': "1. Weight Data", 'waste': "2. Waste Data", 'rejection': "3. Rejection Data"}

    for sec in sections:
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=10)
        c = ws.cell(row=row, column=2, value=titles[sec])
        c.font = bw; c.fill = green; c.alignment = center
        for col in range(2, 11):
            ws.cell(row=row, column=col).fill = green
            ws.cell(row=row, column=col).border = border
        row += 1

        headers = headers_map[sec]
        for i, h in enumerate(headers, start=2):
            c = ws.cell(row=row, column=i, value=h)
            c.font = bw; c.fill = gold; c.border = border; c.alignment = center
        row += 1

        rows = _weight_fetch(sec, session['user_id'], start_date, end_date, party)
        for r in rows:
            vals = [r['serial_no'], str(r['date']), r['party_name'], r['product']]
            if sec == 'weight':
                vals += [float(r['net_weight']), r['vehicle_no'], r['outward_no'],
                         float(r['rejection'] or 0), r['location_code'] or '']
            else:
                vals += [float(r['quantity']), r['vehicle_no'] or '']
            for i, v in enumerate(vals, start=2):
                c = ws.cell(row=row, column=i, value=v)
                c.border = border; c.alignment = center
            row += 1
        if not rows:
            ws.cell(row=row, column=2, value="No records.").font = Font(italic=True, color='607D8B')
            row += 1
        row += 1

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 24
    ws.column_dimensions['E'].width = 14
    for i in range(6, 11):
        ws.column_dimensions[get_column_letter(i)].width = 16

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return send_file(
        output, as_attachment=True,
        download_name=f"Weight_Records_{section}_{start_date}_{end_date}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/weight/records/pdf', methods=['GET'])
@login_required
@role_required(['Weight Manager'])
def weight_records_pdf():
    start_date = _parse_date(request.args.get('start'))
    end_date   = _parse_date(request.args.get('end'))
    party      = (request.args.get('party') or '').strip()
    section    = (request.args.get('section') or 'all').strip()

    if not start_date or not end_date or start_date > end_date:
        flash('Invalid date range.', 'danger')
        return redirect(url_for('weight_records'))

    sections = ['weight', 'waste', 'rejection'] if section == 'all' else [section]
    data = {}
    for sec in sections:
        data[sec] = _weight_fetch(sec, session['user_id'], start_date, end_date, party)

    logo_path = os.path.join(current_app.root_path, 'static', 'img', 'logo.png')
    logo_url = 'file:///' + logo_path.replace('\\', '/') if os.path.exists(logo_path) else ''

    html = render_template(
        'weight_records_pdf.html',
        data=data, sections=sections, party=party,
        start_date=start_date, end_date=end_date, logo_url=logo_url,
    )

    from xhtml2pdf import pisa

    def link_callback(uri, rel):
        if uri.startswith('file:///'):
            return uri.replace('file:///', '')
        if uri.startswith('/'):
            return os.path.join(current_app.root_path, uri.lstrip('/').replace('/', os.sep))
        if os.path.exists(uri):
            return uri
        return os.path.join(current_app.root_path, 'static', uri)

    result = io.BytesIO()
    pisa_status = pisa.CreatePDF(html, dest=result, encoding='utf-8', link_callback=link_callback)
    if pisa_status.err:
        flash('PDF generation failed.', 'danger')
        return redirect(url_for('weight_records'))

    result.seek(0)
    return send_file(
        result, as_attachment=True,
        download_name=f"Weight_Records_{section}_{start_date}_{end_date}.pdf",
        mimetype='application/pdf'
    )
# =========================================================
# UTILITIES MANAGER (formerly Electrical Manager)
# =========================================================

@app.route('/utilities/enter', methods=['GET', 'POST'])
@login_required
@role_required(['Utilities Manager'])
def utilities_enter():
    if request.method == 'POST':
        f = lambda k: request.form.get(k, '').strip()
        batch_id_raw = f('batch_id')

        if not batch_id_raw.isdigit():
            flash('Please select a valid Batch.', 'danger')
            return redirect(url_for('utilities_enter'))
        batch_id = int(batch_id_raw)

        eu, e = _to_dec(f('electricity_units'), 'Electricity (units)');  errors = [e] if e else []
        fo, e = _to_dec(f('furnace_oil_liters'), 'Furnace Oil (liters)'); errors += [e] if e else []
        dl, e = _to_dec(f('diesel_liters'), 'Diesel (liters)');           errors += [e] if e else []

        if eu is None and not errors:
            errors.append('Electricity (units) is required.')
        if fo is None and not errors:
            errors.append('Furnace Oil (liters) is required.')
        if dl is None and not errors:
            errors.append('Diesel (liters) is required.')
        if any(x is not None and x < 0 for x in (eu, fo, dl)):
            errors.append('All values must be non-negative.')

        if errors:
            for err in errors:
                flash(err, 'danger')
            return redirect(url_for('utilities_enter'))

        conn = get_db_connection()
        cur = conn.cursor()
        try:
            cur.execute("SELECT id, batch_no FROM production_batches WHERE id = %s", (batch_id,))
            batch = cur.fetchone()
            if not batch:
                conn.rollback()
                flash('Selected batch does not exist.', 'danger')
                return redirect(url_for('utilities_enter'))

            cur.execute("""
                INSERT INTO utilities_records (
                    batch_id, electricity_units, furnace_oil_liters, diesel_liters, created_by
                ) VALUES (%s,%s,%s,%s,%s)
            """, (batch_id, eu, fo, dl, session['user_id']))
            conn.commit()
            flash(f'Utilities record for batch "{batch["batch_no"]}" saved successfully.', 'success')
            return redirect(url_for('utilities_enter'))
        except psycopg2.errors.UniqueViolation:
            conn.rollback()
            flash('A utilities record already exists for this batch.', 'danger')
        except Exception:
            conn.rollback()
            flash('Database error while saving utilities record.', 'danger')
        finally:
            cur.close()
            conn.close()

    return render_template('utilities_enter.html', batches=_batch_options_all())


@app.route('/utilities/records', methods=['GET', 'POST'])
@login_required
@role_required(['Utilities Manager'])
def utilities_records():
    """
    GET  -> dropdown + read-only record + editable form.
    POST -> update the record for the selected batch.
    """
    conn = get_db_connection()
    cur = conn.cursor()

    if request.method == 'POST':
        f = lambda k: request.form.get(k, '').strip()
        batch_id_raw = f('batch_id')

        if not batch_id_raw.isdigit():
            flash('Invalid batch selection.', 'danger')
            cur.close(); conn.close()
            return redirect(url_for('utilities_records'))
        batch_id = int(batch_id_raw)

        eu, e = _to_dec(f('electricity_units'), 'Electricity (units)');  errors = [e] if e else []
        fo, e = _to_dec(f('furnace_oil_liters'), 'Furnace Oil (liters)'); errors += [e] if e else []
        dl, e = _to_dec(f('diesel_liters'), 'Diesel (liters)');           errors += [e] if e else []

        if eu is None and not errors:
            errors.append('Electricity (units) is required.')
        if fo is None and not errors:
            errors.append('Furnace Oil (liters) is required.')
        if dl is None and not errors:
            errors.append('Diesel (liters) is required.')
        if any(x is not None and x < 0 for x in (eu, fo, dl)):
            errors.append('All values must be non-negative.')

        if errors:
            for err in errors:
                flash(err, 'danger')
            cur.close(); conn.close()
            return redirect(url_for('utilities_records', batch=batch_id))

        try:
            cur.execute("SELECT id FROM utilities_records WHERE batch_id = %s", (batch_id,))
            existing = cur.fetchone()
            if existing:
                cur.execute("""
                    UPDATE utilities_records SET
                        electricity_units=%s, furnace_oil_liters=%s, diesel_liters=%s,
                        updated_at=CURRENT_TIMESTAMP
                    WHERE batch_id=%s
                """, (eu, fo, dl, batch_id))
                msg = 'Utilities record updated successfully.'
            else:
                cur.execute("""
                    INSERT INTO utilities_records (
                        batch_id, electricity_units, furnace_oil_liters, diesel_liters, created_by
                    ) VALUES (%s,%s,%s,%s,%s)
                """, (batch_id, eu, fo, dl, session['user_id']))
                msg = 'Utilities record saved successfully.'
            conn.commit()
            flash(msg, 'success')
        except Exception:
            conn.rollback()
            flash('Database error while saving utilities record.', 'danger')
        finally:
            cur.close(); conn.close()

        return redirect(url_for('utilities_records', batch=batch_id))

    # ---------- GET ----------
    selected_batch_id = request.args.get('batch', '').strip()
    batches = _batch_options_all()
    record = None

    if selected_batch_id and selected_batch_id.isdigit():
        cur.execute("""
            SELECT
                pb.id AS batch_id, pb.batch_no, pb.product_type, pb.production_date,
                er.electricity_units, er.furnace_oil_liters, er.diesel_liters,
                er.created_by, er.created_at
            FROM utilities_records er
            JOIN production_batches pb ON pb.id = er.batch_id
            WHERE er.batch_id = %s
        """, (int(selected_batch_id),))
        record = cur.fetchone()
        if not record:
            flash('No utilities record found for the selected batch.', 'danger')

    cur.close(); conn.close()
    return render_template(
        'utilities_records.html',
        batches=batches,
        selected_batch_id=selected_batch_id,
        record=record,
    )
# =========================================================
# ADMIN MANAGER
# =========================================================

@app.route('/admin/enter', methods=['GET', 'POST'])
@login_required
@role_required(['Admin'])
def admin_enter():
    if request.method == 'POST':
        f = lambda k: request.form.get(k, '').strip()
        batch_id_raw = f('batch_id')

        if not batch_id_raw.isdigit():
            flash('Please select a valid Batch.', 'danger')
            return redirect(url_for('admin_enter'))
        batch_id = int(batch_id_raw)

        # Integer parsing (whole people counts)
        try:
            operating_labor  = int(f('operating_labor'))
            boiling_operator = int(f('boiling_operator'))
        except (ValueError, TypeError):
            flash('Operating Labor and Boiling Operator must be whole numbers.', 'danger')
            return redirect(url_for('admin_enter'))

        if operating_labor < 0 or boiling_operator < 0:
            flash('Values must be non-negative.', 'danger')
            return redirect(url_for('admin_enter'))

        conn = get_db_connection()
        cur = conn.cursor()
        try:
            cur.execute("SELECT id, batch_no FROM production_batches WHERE id = %s", (batch_id,))
            batch = cur.fetchone()
            if not batch:
                conn.rollback()
                flash('Selected batch does not exist.', 'danger')
                return redirect(url_for('admin_enter'))

            cur.execute("""
                INSERT INTO admin_records (
                    batch_id, operating_labor, boiling_operator, created_by
                ) VALUES (%s,%s,%s,%s)
            """, (batch_id, operating_labor, boiling_operator, session['user_id']))
            conn.commit()
            flash(f'Admin record for batch "{batch["batch_no"]}" saved successfully.', 'success')
            return redirect(url_for('admin_enter'))
        except psycopg2.errors.UniqueViolation:
            conn.rollback()
            flash('An admin record already exists for this batch.', 'danger')
        except Exception:
            conn.rollback()
            flash('Database error while saving admin record.', 'danger')
        finally:
            cur.close()
            conn.close()

    return render_template('admin_enter.html', batches=_batch_options_all())


@app.route('/admin/records', methods=['GET', 'POST'])
@login_required
@role_required(['Admin'])
def admin_records():
    """
    GET  -> dropdown + read-only record + editable form.
    POST -> update the record for the selected batch.
    """
    conn = get_db_connection()
    cur = conn.cursor()

    if request.method == 'POST':
        f = lambda k: request.form.get(k, '').strip()
        batch_id_raw = f('batch_id')

        if not batch_id_raw.isdigit():
            flash('Invalid batch selection.', 'danger')
            cur.close(); conn.close()
            return redirect(url_for('admin_records'))
        batch_id = int(batch_id_raw)

        try:
            operating_labor  = int(f('operating_labor'))
            boiling_operator = int(f('boiling_operator'))
        except (ValueError, TypeError):
            flash('Operating Labor and Boiling Operator must be whole numbers.', 'danger')
            cur.close(); conn.close()
            return redirect(url_for('admin_records', batch=batch_id))

        if operating_labor < 0 or boiling_operator < 0:
            flash('Values must be non-negative.', 'danger')
            cur.close(); conn.close()
            return redirect(url_for('admin_records', batch=batch_id))

        try:
            cur.execute("SELECT id FROM admin_records WHERE batch_id = %s", (batch_id,))
            existing = cur.fetchone()
            if existing:
                cur.execute("""
                    UPDATE admin_records SET
                        operating_labor=%s, boiling_operator=%s,
                        updated_at=CURRENT_TIMESTAMP
                    WHERE batch_id=%s
                """, (operating_labor, boiling_operator, batch_id))
                msg = 'Admin record updated successfully.'
            else:
                cur.execute("""
                    INSERT INTO admin_records (
                        batch_id, operating_labor, boiling_operator, created_by
                    ) VALUES (%s,%s,%s,%s)
                """, (batch_id, operating_labor, boiling_operator, session['user_id']))
                msg = 'Admin record saved successfully.'
            conn.commit()
            flash(msg, 'success')
        except Exception:
            conn.rollback()
            flash('Database error while saving admin record.', 'danger')
        finally:
            cur.close(); conn.close()

        return redirect(url_for('admin_records', batch=batch_id))

    # ---------- GET ----------
    selected_batch_id = request.args.get('batch', '').strip()
    batches = _batch_options_all()
    record = None

    if selected_batch_id and selected_batch_id.isdigit():
        cur.execute("""
            SELECT
                pb.id AS batch_id, pb.batch_no, pb.product_type, pb.production_date,
                ar.operating_labor, ar.boiling_operator,
                ar.created_by, ar.created_at
            FROM admin_records ar
            JOIN production_batches pb ON pb.id = ar.batch_id
            WHERE ar.batch_id = %s
        """, (int(selected_batch_id),))
        record = cur.fetchone()
        if not record:
            flash('No admin record found for the selected batch.', 'danger')

    cur.close(); conn.close()
    return render_template(
        'admin_records.html',
        batches=batches,
        selected_batch_id=selected_batch_id,
        record=record,
    )

# =========================================================
# STORE MANAGER
# =========================================================
STORE_DECIMAL_FIELDS = (
    'citric_acid', 'ascorbic_acid', 'caustic_soda', 'nitric_acid',
    'drums', 'aseptic_bags_single_layer', 'polythene_bags',
    'sample_bags_2_5_l', 'sample_bags_3_l', 'wooden_pallets',
    'drum_wrapping', 'shrink_wrapping',
)


def _parse_store_form(form):
    """Validate and parse Store Manager form (all decimal). Returns (data_dict, errors_list)."""
    f = lambda k: (form.get(k) or '').strip()
    errors = []
    data = {}

    for key in STORE_DECIMAL_FIELDS:
        v = f(key)
        label = key.replace('_', ' ').title()
        if v == '':
            errors.append(f'{label} is required.')
            continue
        try:
            val = Decimal(v)
            if val < 0:
                errors.append(f'{label} must be non-negative.')
            else:
                data[key] = val
        except InvalidOperation:
            errors.append(f'{label} must be a valid number.')

    return data, errors

@app.route('/store/enter', methods=['GET', 'POST'])
@login_required
@role_required(['Store Manager'])
def store_enter():
    if request.method == 'POST':
        batch_id_raw = (request.form.get('batch_id') or '').strip()
        if not batch_id_raw.isdigit():
            flash('Please select a valid Batch.', 'danger')
            return redirect(url_for('store_enter'))
        batch_id = int(batch_id_raw)

        data, errors = _parse_store_form(request.form)
        if errors:
            for e in errors:
                flash(e, 'danger')
            return redirect(url_for('store_enter'))

        conn = get_db_connection()
        cur = conn.cursor()
        try:
            cur.execute("SELECT id, batch_no FROM production_batches WHERE id = %s", (batch_id,))
            batch = cur.fetchone()
            if not batch:
                conn.rollback()
                flash('Selected batch does not exist.', 'danger')
                return redirect(url_for('store_enter'))

            cols = ['batch_id'] + list(data.keys()) + ['created_by']
            placeholders = ','.join(['%s'] * len(cols))
            values = [batch_id] + [data[k] for k in data.keys()] + [session['user_id']]

            cur.execute(
                f"INSERT INTO store_records ({','.join(cols)}) VALUES ({placeholders})",
                values
            )
            conn.commit()
            flash(f'Store record for batch "{batch["batch_no"]}" saved successfully.', 'success')
            return redirect(url_for('store_enter'))
        except psycopg2.errors.UniqueViolation:
            conn.rollback()
            flash('A store record already exists for this batch.', 'danger')
        except Exception:
            conn.rollback()
            flash('Database error while saving store record.', 'danger')
        finally:
            cur.close()
            conn.close()

    return render_template('store_enter.html', batches=_batch_options_all())


@app.route('/store/records', methods=['GET', 'POST'])
@login_required
@role_required(['Store Manager'])
def store_records():
    """
    GET  -> dropdown + read-only record + editable form.
    POST -> update the record for the selected batch.
    """
    conn = get_db_connection()
    cur = conn.cursor()

    if request.method == 'POST':
        batch_id_raw = (request.form.get('batch_id') or '').strip()
        if not batch_id_raw.isdigit():
            flash('Invalid batch selection.', 'danger')
            cur.close(); conn.close()
            return redirect(url_for('store_records'))
        batch_id = int(batch_id_raw)

        data, errors = _parse_store_form(request.form)
        if errors:
            for e in errors:
                flash(e, 'danger')
            cur.close(); conn.close()
            return redirect(url_for('store_records', batch=batch_id))

        try:
            cur.execute("SELECT id FROM store_records WHERE batch_id = %s", (batch_id,))
            existing = cur.fetchone()

            set_clause = ', '.join([f'{k}=%s' for k in data.keys()])
            values = [data[k] for k in data.keys()]

            if existing:
                cur.execute(
                    f"UPDATE store_records SET {set_clause}, updated_at=CURRENT_TIMESTAMP "
                    f"WHERE batch_id=%s",
                    values + [batch_id]
                )
                msg = 'Store record updated successfully.'
            else:
                cols = ['batch_id'] + list(data.keys()) + ['created_by']
                placeholders = ','.join(['%s'] * len(cols))
                cur.execute(
                    f"INSERT INTO store_records ({','.join(cols)}) VALUES ({placeholders})",
                    [batch_id] + values + [session['user_id']]
                )
                msg = 'Store record saved successfully.'

            conn.commit()
            flash(msg, 'success')
        except Exception:
            conn.rollback()
            flash('Database error while saving store record.', 'danger')
        finally:
            cur.close(); conn.close()

        return redirect(url_for('store_records', batch=batch_id))

    # ---------- GET ----------
    selected_batch_id = request.args.get('batch', '').strip()
    batches = _batch_options_all()
    record = None

    if selected_batch_id and selected_batch_id.isdigit():
        cur.execute("""
            SELECT
                pb.id AS batch_id, pb.batch_no, pb.product_type, pb.production_date,
                sr.citric_acid, sr.ascorbic_acid, sr.caustic_soda, sr.nitric_acid,
                sr.drums, sr.aseptic_bags_single_layer, sr.polythene_bags,
                sr.sample_bags_2_5_l, sr.sample_bags_3_l, sr.wooden_pallets,
                sr.drum_wrapping, sr.shrink_wrapping,
                sr.created_by, sr.created_at
            FROM store_records sr
            JOIN production_batches pb ON pb.id = sr.batch_id
            WHERE sr.batch_id = %s
        """, (int(selected_batch_id),))
        record = cur.fetchone()
        if not record:
            flash('No store record found for the selected batch.', 'danger')

    cur.close(); conn.close()
    return render_template(
        'store_records.html',
        batches=batches,
        selected_batch_id=selected_batch_id,
        record=record,
    )

# =========================================================
# PRODUCTION MANAGER — INSIGHTS & VISUAL GRAPHS
# =========================================================

def _compute_insights(rows):
    """
    Build KPI aggregates + per-batch performance scores.
    Returns a dict ready for JSON serialization to Chart.js.
    """
    if not rows:
        return None

    def _pct_waste(r):
        return (r['total_waste'] / r['gross'] * 100) if r['gross'] else 0.0

    # Attach waste % to each row for downstream use
    for r in rows:
        r['waste_pct'] = _pct_waste(r)

    # ---- Min/Max for normalization ----
    yields   = [r['yield_pct'] for r in rows]
    wastes   = [r['waste_pct'] for r in rows]
    prods    = [r['total_production'] for r in rows]
    nets     = [r['net_input'] for r in rows]

    def _norm(val, lo, hi, invert=False):
        if hi == lo:
            return 0.5  # neutral
        n = (val - lo) / (hi - lo)
        return (1 - n) if invert else n

    y_lo, y_hi = min(yields), max(yields)
    w_lo, w_hi = min(wastes), max(wastes)
    p_lo, p_hi = min(prods), max(prods)
    n_lo, n_hi = min(nets), max(nets)

    for r in rows:
        s_yield = _norm(r['yield_pct'], y_lo, y_hi)
        s_waste = _norm(r['waste_pct'], w_lo, w_hi, invert=True)
        s_prod  = _norm(r['total_production'], p_lo, p_hi)
        s_net   = _norm(r['net_input'], n_lo, n_hi)
        score = (s_yield * 0.40 + s_waste * 0.25 + s_prod * 0.20 + s_net * 0.15) * 100
        r['score'] = round(score, 2)

    # Rank (1 = best)
    ranked = sorted(rows, key=lambda x: x['score'], reverse=True)
    for i, r in enumerate(ranked, start=1):
        r['rank'] = i

    best = ranked[0]
    worst = ranked[-1]

    totals = _overall_totals(rows)
    avg_yield = sum(yields) / len(yields)
    avg_waste_pct = sum(wastes) / len(wastes)

    return {
        'rows': rows,
        'totals': totals,
        'best': best,
        'worst': worst,
        'count': len(rows),
        'avg_yield': round(avg_yield, 2),
        'avg_waste_pct': round(avg_waste_pct, 2),
    }


@app.route('/production/insights', methods=['GET'])
@login_required
@role_required(['Production Manager'])
def production_insights():
    """Insights & Visual Graphs page."""
    date_from_raw = request.args.get('from', '').strip()
    date_to_raw   = request.args.get('to', '').strip()
    submitted     = bool(date_from_raw or date_to_raw)

    date_from = date_to = None
    errors = []
    try:
        if date_from_raw:
            date_from = datetime.strptime(date_from_raw, '%Y-%m-%d').date()
    except ValueError:
        errors.append('Invalid From Date.')
    try:
        if date_to_raw:
            date_to = datetime.strptime(date_to_raw, '%Y-%m-%d').date()
    except ValueError:
        errors.append('Invalid To Date.')
    if date_from and date_to and date_from > date_to:
        errors.append('From Date must be before or equal to To Date.')

    insights = None
    if submitted and not errors:
        rows = _load_overall_report_data(session['user_id'], date_from, date_to)
        insights = _compute_insights(rows)

    return render_template(
        'production_insights.html',
        date_from=date_from_raw,
        date_to=date_to_raw,
        submitted=submitted,
        insights=insights,
        errors=errors,
    )

# =========================================================
# LAB MANAGER
# =========================================================

def _parse_time(v):
    """Parse HTML time ('HH:MM' or 'HH:MM:SS') into datetime.time."""
    v = (v or '').strip()
    if not v:
        return None
    for fmt in ('%H:%M', '%H:%M:%S'):
        try:
            return datetime.strptime(v, fmt).time()
        except ValueError:
            continue
    return None


def _lab_batches():
    """All batches for lab dropdowns: id + display label."""
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("""
        SELECT id, batch_no, product_type, production_date
        FROM production_batches
        ORDER BY production_date DESC, batch_no ASC
    """)
    rows = cur.fetchall()
    cur.close(); conn.close()
    return rows


def _batch_by_id(batch_id):
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("SELECT id, batch_no, product_type, production_date FROM production_batches WHERE id = %s", (batch_id,))
    row = cur.fetchone()
    cur.close(); conn.close()
    return row

@app.route('/lab/enter', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_enter():
    return render_template(
        'lab_enter.html',
        batches=_lab_batches(),
        fruits=LAB_FRUITS,
        filling_types=LAB_FILLING_TYPES,
    )


# ---------- Section 1: Tank Analysis ----------
@app.route('/lab/tank/save', methods=['POST'])
@login_required
@role_required(['Lab Manager'])
def lab_tank_save():
    f = lambda k: request.form.get(k, '').strip()

    batch_id_raw = f('batch_id')
    fruit = f('fruit_type')
    date_obj = _parse_date(f('date'))
    start_t = _parse_time(f('start_time'))
    end_t   = _parse_time(f('end_time'))

    errors = []
    if not batch_id_raw.isdigit():
        errors.append('Batch No. is required.')
        batch_id = None
    else:
        batch_id = int(batch_id_raw)
        if not _batch_by_id(batch_id):
            errors.append('Selected batch does not exist.')

    if fruit not in LAB_FRUITS: errors.append('Invalid Fruit Type.')
    if not date_obj: errors.append('Date is required.')
    if not start_t:  errors.append('Start Time is required.')
    if not end_t:    errors.append('End Time is required.')

    tanks = {}
    for n in (1, 2, 3):
        ph, e = _to_dec(f(f't{n}_ph'), f'Tank {n} pH');      errors += [e] if e else []
        br, e = _to_dec(f(f't{n}_brix'), f'Tank {n} Brix');  errors += [e] if e else []
        ac, e = _to_dec(f(f't{n}_acidity'), f'Tank {n} Acidity'); errors += [e] if e else []
        rem = f(f't{n}_remarks') or None
        if ph is None: errors.append(f'Tank {n} pH is required.')
        if br is None: errors.append(f'Tank {n} Brix is required.')
        if ac is None: errors.append(f'Tank {n} Acidity is required.')
        if ph is not None and ph < 0: errors.append(f'Tank {n} pH must be non-negative.')
        if br is not None and br < 0: errors.append(f'Tank {n} Brix must be non-negative.')
        if ac is not None and ac < 0: errors.append(f'Tank {n} Acidity must be non-negative.')
        tanks[n] = {'ph': ph, 'brix': br, 'acidity': ac, 'remarks': rem}

    if errors:
        for e in errors: flash(e, 'danger')
        return redirect(url_for('lab_enter'))

    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            INSERT INTO lab_tank_analysis (
                batch_id, fruit_type, date, start_time, end_time,
                t1_ph, t1_brix, t1_acidity, t1_remarks,
                t2_ph, t2_brix, t2_acidity, t2_remarks,
                t3_ph, t3_brix, t3_acidity, t3_remarks,
                created_by
            ) VALUES (%s,%s,%s,%s,%s, %s,%s,%s,%s, %s,%s,%s,%s, %s,%s,%s,%s, %s)
            RETURNING serial_no
        """, (
            batch_id, fruit, date_obj, start_t, end_t,
            tanks[1]['ph'], tanks[1]['brix'], tanks[1]['acidity'], tanks[1]['remarks'],
            tanks[2]['ph'], tanks[2]['brix'], tanks[2]['acidity'], tanks[2]['remarks'],
            tanks[3]['ph'], tanks[3]['brix'], tanks[3]['acidity'], tanks[3]['remarks'],
            session['user_id']
        ))
        serial = cur.fetchone()['serial_no']
        conn.commit()
        flash(f'Tank Analysis saved (Serial No. {serial}).', 'success')
    except Exception:
        conn.rollback()
        flash('Database error while saving Tank Analysis.', 'danger')
    finally:
        cur.close(); conn.close()

    return redirect(url_for('lab_enter'))


# ---------- Section 2: Evaporator Analysis ----------
@app.route('/lab/evaporator/save', methods=['POST'])
@login_required
@role_required(['Lab Manager'])
def lab_evaporator_save():
    f = lambda k: request.form.get(k, '').strip()
    batch_id_raw = f('batch_id')
    fruit = f('fruit_type')
    date_obj = _parse_date(f('date'))
    time_obj = _parse_time(f('time'))

    errors = []
    if not batch_id_raw.isdigit():
        errors.append('Batch No. is required.'); batch_id = None
    else:
        batch_id = int(batch_id_raw)
        if not _batch_by_id(batch_id):
            errors.append('Selected batch does not exist.')
    if fruit not in LAB_FRUITS: errors.append('Invalid Fruit Type.')
    if not date_obj: errors.append('Date is required.')
    if not time_obj: errors.append('Time is required.')

    ph, e = _to_dec(f('ph'), 'pH'); errors += [e] if e else []
    br, e = _to_dec(f('brix'), 'Brix'); errors += [e] if e else []
    ac, e = _to_dec(f('acidity'), 'Acidity'); errors += [e] if e else []
    cab, e = _to_dec(f('color_ab'), 'Color a/b'); errors += [e] if e else []
    con, e = _to_dec(f('consistency'), 'Consistency'); errors += [e] if e else []

    if ph is None: errors.append('pH is required.')
    if br is None: errors.append('Brix is required.')
    if ac is None: errors.append('Acidity is required.')
    if ph is not None and ph < 0: errors.append('pH must be non-negative.')
    if br is not None and br < 0: errors.append('Brix must be non-negative.')
    if ac is not None and ac < 0: errors.append('Acidity must be non-negative.')

    if errors:
        for e in errors: flash(e, 'danger')
        return redirect(url_for('lab_enter'))

    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            INSERT INTO lab_evaporator_analysis (
                batch_id, fruit_type, date, time, ph, brix, acidity,
                color_ab, consistency, remarks, created_by
            ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            RETURNING serial_no
        """, (
            batch_id, fruit, date_obj, time_obj, ph, br, ac,
            cab, con, f('remarks') or None, session['user_id']
        ))
        serial = cur.fetchone()['serial_no']
        conn.commit()
        flash(f'Evaporator Analysis saved (Serial No. {serial}).', 'success')
    except Exception:
        conn.rollback()
        flash('Database error while saving Evaporator Analysis.', 'danger')
    finally:
        cur.close(); conn.close()

    return redirect(url_for('lab_enter'))


# ---------- Section 3: Filling Analysis ----------
@app.route('/lab/filling/save', methods=['POST'])
@login_required
@role_required(['Lab Manager'])
def lab_filling_save():
    f = lambda k: request.form.get(k, '').strip()
    batch_id_raw = f('batch_id')
    fruit = f('fruit_type')
    filling_type = f('filling_type')
    date_obj = _parse_date(f('date'))
    time_obj = _parse_time(f('time'))

    errors = []
    if not batch_id_raw.isdigit():
        errors.append('Batch No. is required.'); batch_id = None
    else:
        batch_id = int(batch_id_raw)
        if not _batch_by_id(batch_id):
            errors.append('Selected batch does not exist.')
    if fruit not in LAB_FRUITS: errors.append('Invalid Fruit Type.')
    if filling_type not in LAB_FILLING_TYPES: errors.append('Invalid Filling Type.')
    if not date_obj: errors.append('Date is required.')
    if not time_obj: errors.append('Time is required.')

    drum_no, e = _to_int(f('drum_no'), 'Drum No.', required=True); errors += [e] if e else []
    if drum_no is not None and drum_no < 0: errors.append('Drum No. must be non-negative.')

    ph, e = _to_dec(f('ph'), 'pH'); errors += [e] if e else []
    br, e = _to_dec(f('brix'), 'Brix'); errors += [e] if e else []
    ac, e = _to_dec(f('acidity'), 'Acidity'); errors += [e] if e else []
    con, e = _to_dec(f('consistency'), 'Consistency'); errors += [e] if e else []
    cl, e = _to_dec(f('color_l'), 'Color L'); errors += [e] if e else []
    ca, e = _to_dec(f('color_a'), 'Color a'); errors += [e] if e else []
    cb, e = _to_dec(f('color_b'), 'Color b'); errors += [e] if e else []
    cab, e = _to_dec(f('color_ab'), 'Color a/b'); errors += [e] if e else []

    if ph is None: errors.append('pH is required.')
    if br is None: errors.append('Brix is required.')
    if ac is None: errors.append('Acidity is required.')
    if con is None: errors.append('Consistency is required.')
    if cl is None: errors.append('Color L is required.')
    if ca is None: errors.append('Color a is required.')
    if cb is None: errors.append('Color b is required.')
    if cab is None: errors.append('Color a/b is required.')
    for label, v in [('pH', ph), ('Brix', br), ('Acidity', ac), ('Consistency', con),
                     ('Color L', cl), ('Color a', ca), ('Color b', cb), ('Color a/b', cab)]:
        if v is not None and v < 0:
            errors.append(f'{label} must be non-negative.')

    if errors:
        for e in errors: flash(e, 'danger')
        return redirect(url_for('lab_enter'))

    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute("""
            INSERT INTO lab_filling_analysis (
                batch_id, fruit_type, filling_type, date, time, drum_no,
                ph, brix, acidity, consistency,
                color_l, color_a, color_b, color_ab,
                remarks, created_by
            ) VALUES (%s,%s,%s,%s,%s,%s, %s,%s,%s,%s, %s,%s,%s,%s, %s,%s)
            RETURNING serial_no
        """, (
            batch_id, fruit, filling_type, date_obj, time_obj, drum_no,
            ph, br, ac, con, cl, ca, cb, cab,
            f('remarks') or None, session['user_id']
        ))
        serial = cur.fetchone()['serial_no']
        conn.commit()
        flash(f'Filling Analysis saved (Serial No. {serial}).', 'success')
    except Exception:
        conn.rollback()
        flash('Database error while saving Filling Analysis.', 'danger')
    finally:
        cur.close(); conn.close()

    return redirect(url_for('lab_enter'))

def _lab_query(table, user_id, batch_id, start_date, end_date, fruit_type):
    """Generic filtered query for a lab table."""
    sql = f"SELECT la.*, pb.batch_no, pb.product_type FROM {table} la JOIN production_batches pb ON pb.id = la.batch_id WHERE la.created_by = %s"
    params = [user_id]
    if batch_id:
        sql += " AND la.batch_id = %s"; params.append(batch_id)
    if start_date:
        sql += " AND la.date >= %s"; params.append(start_date)
    if end_date:
        sql += " AND la.date <= %s"; params.append(end_date)
    if fruit_type:
        sql += " AND la.fruit_type = %s"; params.append(fruit_type)
    sql += " ORDER BY la.date ASC, la.serial_no ASC"

    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(sql, params)
    rows = cur.fetchall()
    cur.close(); conn.close()
    return rows


@app.route('/lab/tank/records', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_tank_records():
    batch_id_raw = request.args.get('batch_id', '').strip()
    start_raw = request.args.get('start', '').strip()
    end_raw   = request.args.get('end', '').strip()
    fruit_type = request.args.get('fruit_type', '').strip()

    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(start_raw)
    end_date   = _parse_date(end_raw)

    rows = _lab_query('lab_tank_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type or None)

    return render_template('lab_tank_records.html',
        batches=_lab_batches(), fruits=LAB_FRUITS,
        batch_id=batch_id_raw, start=start_raw, end=end_raw,
        fruit_type=fruit_type, rows=rows)


@app.route('/lab/evaporator/records', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_evaporator_records():
    batch_id_raw = request.args.get('batch_id', '').strip()
    start_raw = request.args.get('start', '').strip()
    end_raw   = request.args.get('end', '').strip()
    fruit_type = request.args.get('fruit_type', '').strip()

    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(start_raw)
    end_date   = _parse_date(end_raw)

    rows = _lab_query('lab_evaporator_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type or None)

    return render_template('lab_evaporator_records.html',
        batches=_lab_batches(), fruits=LAB_FRUITS,
        batch_id=batch_id_raw, start=start_raw, end=end_raw,
        fruit_type=fruit_type, rows=rows)


@app.route('/lab/filling/records', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_filling_records():
    batch_id_raw = request.args.get('batch_id', '').strip()
    start_raw = request.args.get('start', '').strip()
    end_raw   = request.args.get('end', '').strip()
    fruit_type = request.args.get('fruit_type', '').strip()

    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(start_raw)
    end_date   = _parse_date(end_raw)

    rows = _lab_query('lab_filling_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type or None)

    return render_template('lab_filling_records.html',
        batches=_lab_batches(), fruits=LAB_FRUITS,
        batch_id=batch_id_raw, start=start_raw, end=end_raw,
        fruit_type=fruit_type, rows=rows)

# ---------- Tank PDF ----------
@app.route('/lab/tank/records/pdf', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_tank_pdf():
    batch_id_raw = request.args.get('batch_id', '').strip()
    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(request.args.get('start'))
    end_date   = _parse_date(request.args.get('end'))
    fruit_type = (request.args.get('fruit_type') or '').strip() or None

    rows = _lab_query('lab_tank_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type)

    html = render_template('lab_tank_pdf.html', rows=rows)

    from xhtml2pdf import pisa
    result = io.BytesIO()
    pisa_status = pisa.CreatePDF(html, dest=result, encoding='utf-8')
    if pisa_status.err:
        flash('PDF generation failed.', 'danger')
        return redirect(url_for('lab_tank_records'))

    result.seek(0)
    return send_file(
        result, as_attachment=True,
        download_name=f"Tank_Analysis_{start_date or 'all'}_{end_date or 'all'}.pdf",
        mimetype='application/pdf'
    )

@app.route('/lab/tank/records/excel', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_tank_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    batch_id_raw = request.args.get('batch_id', '').strip()
    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(request.args.get('start'))
    end_date   = _parse_date(request.args.get('end'))
    fruit_type = (request.args.get('fruit_type') or '').strip() or None

    rows = _lab_query('lab_tank_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type)

    wb = Workbook(); ws = wb.active; ws.title = "Tank Analysis"
    green = PatternFill('solid', fgColor='1B5E20')
    gold  = PatternFill('solid', fgColor='FBC02D')
    bw = Font(bold=True, color='FFFFFF', size=11)
    bd = Font(bold=True, color='1B5E20', size=10)
    thin = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.merge_cells('A1:S1')
    ws['A1'] = "AL-RAHIM AGRI PROCESSING PVT. LTD. — Tank Analysis"
    ws['A1'].font = Font(bold=True, size=14, color='1B5E20'); ws['A1'].alignment = center

    headers = ["Serial No.","Batch","Fruit","Date","Start","End",
               "T1 pH","T1 Brix","T1 Acidity","T1 Remarks",
               "T2 pH","T2 Brix","T2 Acidity","T2 Remarks",
               "T3 pH","T3 Brix","T3 Acidity","T3 Remarks"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=i, value=h)
        c.font = bw; c.fill = green; c.border = border; c.alignment = center

    r_idx = 4
    for r in rows:
        vals = [r['serial_no'], r['batch_no'], r['fruit_type'], str(r['date']),
                str(r['start_time']), str(r['end_time']),
                r['t1_ph'], r['t1_brix'], r['t1_acidity'], r['t1_remarks'] or '',
                r['t2_ph'], r['t2_brix'], r['t2_acidity'], r['t2_remarks'] or '',
                r['t3_ph'], r['t3_brix'], r['t3_acidity'], r['t3_remarks'] or '']
        for i, v in enumerate(vals, start=1):
            c = ws.cell(row=r_idx, column=i, value=v)
            c.border = border; c.alignment = center
        r_idx += 1

    output = io.BytesIO(); wb.save(output); output.seek(0)
    return send_file(
        output, as_attachment=True,
        download_name=f"Tank_Analysis_{start_date or 'all'}_{end_date or 'all'}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

# ---------- Evaporator Excel ----------
@app.route('/lab/evaporator/records/excel', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_evaporator_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    batch_id_raw = request.args.get('batch_id', '').strip()
    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(request.args.get('start'))
    end_date   = _parse_date(request.args.get('end'))
    fruit_type = (request.args.get('fruit_type') or '').strip() or None

    rows = _lab_query('lab_evaporator_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type)

    wb = Workbook(); ws = wb.active; ws.title = "Evaporator Analysis"
    green = PatternFill('solid', fgColor='1B5E20')
    bw = Font(bold=True, color='FFFFFF', size=11)
    thin = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.merge_cells('A1:K1')
    ws['A1'] = "AL-RAHIM AGRI PROCESSING PVT. LTD. — Evaporator Analysis"
    ws['A1'].font = Font(bold=True, size=14, color='1B5E20'); ws['A1'].alignment = center

    headers = ["Serial No.","Batch","Fruit","Date","Time",
               "pH","Brix","Acidity","Color a/b","Consistency","Remarks"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=i, value=h)
        c.font = bw; c.fill = green; c.border = border; c.alignment = center

    r_idx = 4
    for r in rows:
        vals = [r['serial_no'], r['batch_no'], r['fruit_type'], str(r['date']), str(r['time']),
                r['ph'], r['brix'], r['acidity'],
                r['color_ab'] if r['color_ab'] is not None else '',
                r['consistency'] if r['consistency'] is not None else '',
                r['remarks'] or '']
        for i, v in enumerate(vals, start=1):
            c = ws.cell(row=r_idx, column=i, value=v)
            c.border = border; c.alignment = center
        r_idx += 1

    output = io.BytesIO(); wb.save(output); output.seek(0)
    return send_file(
        output, as_attachment=True,
        download_name=f"Evaporator_Analysis_{start_date or 'all'}_{end_date or 'all'}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


# ---------- Evaporator PDF ----------
@app.route('/lab/evaporator/records/pdf', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_evaporator_pdf():
    batch_id_raw = request.args.get('batch_id', '').strip()
    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(request.args.get('start'))
    end_date   = _parse_date(request.args.get('end'))
    fruit_type = (request.args.get('fruit_type') or '').strip() or None

    rows = _lab_query('lab_evaporator_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type)

    html = render_template('lab_evaporator_pdf.html', rows=rows)

    from xhtml2pdf import pisa
    result = io.BytesIO()
    pisa_status = pisa.CreatePDF(html, dest=result, encoding='utf-8')
    if pisa_status.err:
        flash('PDF generation failed.', 'danger')
        return redirect(url_for('lab_evaporator_records'))

    result.seek(0)
    return send_file(
        result, as_attachment=True,
        download_name=f"Evaporator_Analysis_{start_date or 'all'}_{end_date or 'all'}.pdf",
        mimetype='application/pdf'
    )


# ---------- Filling Excel ----------
@app.route('/lab/filling/records/excel', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_filling_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    batch_id_raw = request.args.get('batch_id', '').strip()
    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(request.args.get('start'))
    end_date   = _parse_date(request.args.get('end'))
    fruit_type = (request.args.get('fruit_type') or '').strip() or None

    rows = _lab_query('lab_filling_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type)

    wb = Workbook(); ws = wb.active; ws.title = "Filling Analysis"
    green = PatternFill('solid', fgColor='1B5E20')
    bw = Font(bold=True, color='FFFFFF', size=11)
    thin = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.merge_cells('A1:P1')
    ws['A1'] = "AL-RAHIM AGRI PROCESSING PVT. LTD. — Filling Analysis"
    ws['A1'].font = Font(bold=True, size=14, color='1B5E20'); ws['A1'].alignment = center

    headers = ["Serial No.","Batch","Fruit","Filling Type","Date","Time","Drum No.",
               "pH","Brix","Acidity","Consistency","Color L","Color a","Color b","Color a/b","Remarks"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=i, value=h)
        c.font = bw; c.fill = green; c.border = border; c.alignment = center

    r_idx = 4
    for r in rows:
        vals = [r['serial_no'], r['batch_no'], r['fruit_type'], r['filling_type'],
                str(r['date']), str(r['time']), r['drum_no'],
                r['ph'], r['brix'], r['acidity'], r['consistency'],
                r['color_l'], r['color_a'], r['color_b'], r['color_ab'],
                r['remarks'] or '']
        for i, v in enumerate(vals, start=1):
            c = ws.cell(row=r_idx, column=i, value=v)
            c.border = border; c.alignment = center
        r_idx += 1

    output = io.BytesIO(); wb.save(output); output.seek(0)
    return send_file(
        output, as_attachment=True,
        download_name=f"Filling_Analysis_{start_date or 'all'}_{end_date or 'all'}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


# ---------- Filling PDF ----------
@app.route('/lab/filling/records/pdf', methods=['GET'])
@login_required
@role_required(['Lab Manager'])
def lab_filling_pdf():
    batch_id_raw = request.args.get('batch_id', '').strip()
    batch_id = int(batch_id_raw) if batch_id_raw.isdigit() else None
    start_date = _parse_date(request.args.get('start'))
    end_date   = _parse_date(request.args.get('end'))
    fruit_type = (request.args.get('fruit_type') or '').strip() or None

    rows = _lab_query('lab_filling_analysis', session['user_id'],
                      batch_id, start_date, end_date, fruit_type)

    html = render_template('lab_filling_pdf.html', rows=rows)

    from xhtml2pdf import pisa
    result = io.BytesIO()
    pisa_status = pisa.CreatePDF(html, dest=result, encoding='utf-8')
    if pisa_status.err:
        flash('PDF generation failed.', 'danger')
        return redirect(url_for('lab_filling_records'))

    result.seek(0)
    return send_file(
        result, as_attachment=True,
        download_name=f"Filling_Analysis_{start_date or 'all'}_{end_date or 'all'}.pdf",
        mimetype='application/pdf'
    )

if __name__ == '__main__':
    init_db()
    #app.run(debug=True)
    app.run(host="0.0.0.0", port=5000, debug=True)