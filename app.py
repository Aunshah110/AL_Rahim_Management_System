import os
import re
from functools import wraps
from datetime import timedelta
from flask import Flask, render_template, request, redirect, url_for, session, flash
from flask_bcrypt import Bcrypt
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

bcrypt = Bcrypt(app)
csrf = CSRFProtect(app)

# --- DATABASE CONNECTION ---
def get_db_connection():
    conn = psycopg2.connect(os.getenv('DATABASE_URL'))
    conn.cursor_factory = RealDictCursor
    return conn

def init_db():
    """Initialize the Users table with strict constraints."""
    conn = get_db_connection()
    cur = conn.cursor()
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
    # Create default Super Admin if not exists (ID: SA-001, Pass: Admin@123)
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

# --- ACCESS CONTROL DECORATORS ---
def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash('Please log in to access this page.', 'danger')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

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

# --- ROUTES ---

# --- ROUTES ---

@app.route('/')
def index():
    """Directly redirect to login as per requirement."""
    if 'user_id' in session:
        return redirect(url_for('route_by_role'))
    return redirect(url_for('login'))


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


@app.route('/dashboard')
@login_required
def route_by_role():
    """Route user to their authorized dashboard based on role."""
    role = session.get('role')

    if role == 'SUPER_ADMIN':
        return redirect(url_for('super_admin_dashboard'))

    # Placeholders for next phases (Production, Inventory, Sales, Finance)
    elif role == 'PRODUCTION_MANAGER':
        return f"<h1>Welcome Production Manager: {session['full_name']}</h1>"
    elif role == 'INVENTORY_MANAGER':
        return f"<h1>Welcome Inventory Manager: {session['full_name']}</h1>"
    elif role == 'SALES_MANAGER':
        return f"<h1>Welcome Sales Manager: {session['full_name']}</h1>"
    elif role == 'FINANCE_MANAGER':
        return f"<h1>Welcome Finance Manager: {session['full_name']}</h1>"
    else:
        flash('Unknown role assigned. Contact Super Admin.', 'danger')
        return redirect(url_for('logout'))

@app.route('/logout')
def logout():
    session.clear()
    flash('You have been securely logged out.', 'success')
    return redirect(url_for('login'))

# --- SUPER ADMIN ROUTES ---

@app.route('/super_admin/dashboard', methods=['GET', 'POST'])
@login_required
@role_required(['SUPER_ADMIN'])
def super_admin_dashboard():
    conn = get_db_connection()
    cur = conn.cursor()

    if request.method == 'POST':
        # Create New User logic
        new_id = request.form.get('new_user_id', '').strip()
        new_name = request.form.get('new_full_name', '').strip()
        new_role = request.form.get('new_role', '').strip()
        new_password = request.form.get('new_password', '')

        if not re.match(r'^[A-Za-z0-9_-]{3,50}$', new_id):
            flash('Invalid User ID format. Use alphanumeric, hyphens, or underscores (3-50 chars).', 'danger')
        elif len(new_password) < 6:
            flash('Password must be at least 6 characters long.', 'danger')
        else:
            try:
                hashed_pw = bcrypt.generate_password_hash(new_password).decode('utf-8')
                cur.execute("""
                    INSERT INTO users (user_id, full_name, role, password_hash)
                    VALUES (%s, %s, %s, %s)
                """, (new_id, new_name, new_role, hashed_pw))
                conn.commit()
                flash(f'User "{new_name}" ({new_id}) created successfully as {new_role}.', 'success')
            except psycopg2.errors.UniqueViolation:
                conn.rollback()
                flash(f'User ID "{new_id}" already exists! Primary key must be unique.', 'danger')
            except Exception as e:
                conn.rollback()
                flash('Database error occurred while creating user.', 'danger')

    # Fetch all users for display
    cur.execute("SELECT user_id, full_name, role, is_active, created_at FROM users ORDER BY created_at DESC")
    users = cur.fetchall()
    cur.close()
    conn.close()

    return render_template('super_admin.html', users=users)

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
            else:
                try:
                    # Update Name and Primary Key ID (Cascading or direct update)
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

            if not bcrypt.check_password_hash(user['password_hash'], current_pw):
                flash('Current password is incorrect.', 'danger')
            elif new_pw != confirm_pw:
                flash('New passwords do not match.', 'danger')
            elif len(new_pw) < 6:
                flash('New password must be at least 6 characters.', 'danger')
            else:
                hashed_pw = bcrypt.generate_password_hash(new_pw).decode('utf-8')
                cur.execute("UPDATE users SET password_hash = %s WHERE user_id = %s", (hashed_pw, session['user_id']))
                conn.commit()
                flash('Password changed successfully.', 'success')
                return redirect(url_for('change_password'))

    cur.execute("SELECT user_id, full_name, role, created_at FROM users WHERE user_id = %s", (session['user_id'],))
    admin_info = cur.fetchone()
    cur.close()
    conn.close()

    return render_template('change_password.html', admin=admin_info)

if __name__ == '__main__':
    init_db()
    app.run(debug=True)