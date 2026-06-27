"""
Cloud-Based Bus Pass System - Backend API
Flask + SQLite (persistent) + Excel Export
"""

from flask import Flask, request, jsonify, send_file, send_from_directory
import sqlite3
import os
import json
import uuid
import datetime
import hashlib
import hmac
import base64
import random
import string
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io

app = Flask(__name__, static_folder='../frontend', static_url_path='')

# ─── Config ────────────────────────────────────────────────────────────────────
DB_PATH = os.path.join(os.path.dirname(__file__), 'buspass.db')
SECRET_KEY = 'buspass-secret-2024-internship-key'

# ─── Database Setup ─────────────────────────────────────────────────────────────
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn

def init_db():
    conn = get_db()
    c = conn.cursor()

    c.executescript("""
    CREATE TABLE IF NOT EXISTS users (
        id          TEXT PRIMARY KEY,
        name        TEXT NOT NULL,
        email       TEXT UNIQUE NOT NULL,
        phone       TEXT NOT NULL,
        password_hash TEXT NOT NULL,
        role        TEXT DEFAULT 'passenger',
        created_at  TEXT DEFAULT (datetime('now')),
        last_login  TEXT
    );

    CREATE TABLE IF NOT EXISTS routes (
        id          TEXT PRIMARY KEY,
        route_no    TEXT UNIQUE NOT NULL,
        from_city   TEXT NOT NULL,
        to_city     TEXT NOT NULL,
        via         TEXT,
        distance_km REAL NOT NULL,
        duration_min INTEGER NOT NULL,
        base_fare   REAL NOT NULL,
        bus_type    TEXT DEFAULT 'AC',
        status      TEXT DEFAULT 'active'
    );

    CREATE TABLE IF NOT EXISTS schedules (
        id          TEXT PRIMARY KEY,
        route_id    TEXT NOT NULL,
        departure   TEXT NOT NULL,
        arrival     TEXT NOT NULL,
        total_seats INTEGER DEFAULT 40,
        available_seats INTEGER DEFAULT 40,
        travel_date TEXT NOT NULL,
        FOREIGN KEY (route_id) REFERENCES routes(id)
    );

    CREATE TABLE IF NOT EXISTS bookings (
        id              TEXT PRIMARY KEY,
        booking_ref     TEXT UNIQUE NOT NULL,
        user_id         TEXT NOT NULL,
        user_name       TEXT NOT NULL,
        user_email      TEXT NOT NULL,
        user_phone      TEXT NOT NULL,
        route_id        TEXT NOT NULL,
        schedule_id     TEXT NOT NULL,
        from_city       TEXT NOT NULL,
        to_city         TEXT NOT NULL,
        travel_date     TEXT NOT NULL,
        departure_time  TEXT NOT NULL,
        arrival_time    TEXT NOT NULL,
        seat_numbers    TEXT NOT NULL,
        passengers      INTEGER NOT NULL,
        bus_type        TEXT NOT NULL,
        fare_per_seat   REAL NOT NULL,
        total_fare      REAL NOT NULL,
        status          TEXT DEFAULT 'confirmed',
        payment_method  TEXT DEFAULT 'card',
        payment_id      TEXT,
        qr_code         TEXT,
        booked_at       TEXT DEFAULT (datetime('now')),
        FOREIGN KEY (user_id) REFERENCES users(id),
        FOREIGN KEY (route_id) REFERENCES routes(id),
        FOREIGN KEY (schedule_id) REFERENCES schedules(id)
    );

    CREATE TABLE IF NOT EXISTS passengers (
        id          TEXT PRIMARY KEY,
        booking_id  TEXT NOT NULL,
        name        TEXT NOT NULL,
        age         INTEGER NOT NULL,
        gender      TEXT NOT NULL,
        seat_no     TEXT NOT NULL,
        id_type     TEXT,
        id_number   TEXT,
        FOREIGN KEY (booking_id) REFERENCES bookings(id)
    );

    CREATE TABLE IF NOT EXISTS passes (
        id          TEXT PRIMARY KEY,
        pass_ref    TEXT UNIQUE NOT NULL,
        user_id     TEXT NOT NULL,
        user_name   TEXT NOT NULL,
        user_email  TEXT NOT NULL,
        pass_type   TEXT NOT NULL,
        route_id    TEXT,
        from_city   TEXT,
        to_city     TEXT,
        valid_from  TEXT NOT NULL,
        valid_until TEXT NOT NULL,
        fare        REAL NOT NULL,
        status      TEXT DEFAULT 'active',
        issued_at   TEXT DEFAULT (datetime('now')),
        FOREIGN KEY (user_id) REFERENCES users(id)
    );

    CREATE TABLE IF NOT EXISTS payments (
        id          TEXT PRIMARY KEY,
        booking_id  TEXT,
        pass_id     TEXT,
        amount      REAL NOT NULL,
        method      TEXT NOT NULL,
        status      TEXT DEFAULT 'success',
        transaction_id TEXT,
        paid_at     TEXT DEFAULT (datetime('now'))
    );

    CREATE TABLE IF NOT EXISTS feedback (
        id          TEXT PRIMARY KEY,
        user_id     TEXT,
        user_name   TEXT,
        booking_id  TEXT,
        rating      INTEGER,
        comment     TEXT,
        created_at  TEXT DEFAULT (datetime('now'))
    );
    """)

    # ── Always seed admin user ──────────────────────────────────────────
    admin_hash = hash_password('admin@123')
    c.execute(
        "INSERT OR IGNORE INTO users(id,name,email,phone,password_hash,role) VALUES(?,?,?,?,?,?)",
        (str(uuid.uuid4()), 'Admin User', 'admin@buspass.com', '9999999999', admin_hash, 'admin')
    )

    # ── Seed routes if empty ─────────────────────────────────────────────
    c.execute("SELECT COUNT(*) FROM routes")
    if c.fetchone()[0] == 0:
        routes = [
            # Chennai origins
            (str(uuid.uuid4()), 'RT-001', 'Chennai',     'Bangalore',    'Vellore, Krishnagiri',   346, 360, 450, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-002', 'Chennai',     'Coimbatore',   'Salem, Erode',            497, 480, 550, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-003', 'Chennai',     'Madurai',      'Trichy',                  462, 450, 500, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-004', 'Chennai',     'Hyderabad',    'Nellore, Ongole',         627, 600, 700, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-005', 'Chennai',     'Pondicherry',  'Mahabalipuram',           162, 180, 200, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-006', 'Chennai',     'Tirupati',     'Chittoor',                143, 160, 280, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-007', 'Chennai',     'Mysore',       'Bangalore',               496, 480, 520, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-008', 'Chennai',     'Ooty',         'Salem, Coimbatore',       540, 540, 600, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-009', 'Chennai',     'Trichy',       'Villupuram',              330, 330, 380, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-010', 'Chennai',     'Vellore',      'Kanchipuram',             145, 150, 180, 'Non-AC'),
            # Bangalore origins
            (str(uuid.uuid4()), 'RT-011', 'Bangalore',   'Chennai',      'Krishnagiri, Vellore',    346, 360, 450, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-012', 'Bangalore',   'Mysore',       'Channapatna',             143, 150, 250, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-013', 'Bangalore',   'Coimbatore',   'Hosur, Salem',            360, 340, 400, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-014', 'Bangalore',   'Hyderabad',    'Kurnool',                 568, 540, 620, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-015', 'Bangalore',   'Madurai',      'Salem, Dindigul',         460, 450, 490, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-016', 'Bangalore',   'Ooty',         'Mysore',                  280, 300, 350, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-017', 'Bangalore',   'Tirupati',     'Kolar',                   250, 270, 320, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-018', 'Bangalore',   'Pondicherry',  'Chennai',                 340, 360, 380, 'AC Seater'),
            # Coimbatore origins
            (str(uuid.uuid4()), 'RT-019', 'Coimbatore',  'Chennai',      'Erode, Salem',            497, 480, 550, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-020', 'Coimbatore',  'Bangalore',    'Salem, Hosur',            360, 340, 400, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-021', 'Coimbatore',  'Hyderabad',    'Bangalore, Kurnool',      900, 840, 950, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-022', 'Coimbatore',  'Madurai',      'Dindigul',                215, 210, 260, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-023', 'Coimbatore',  'Ooty',         'Mettupalayam',            105, 150, 220, 'Non-AC'),
            (str(uuid.uuid4()), 'RT-024', 'Coimbatore',  'Trichy',       'Karur',                   175, 180, 220, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-025', 'Coimbatore',  'Mysore',       'Gudalur',                 170, 210, 280, 'AC Seater'),
            # Hyderabad origins
            (str(uuid.uuid4()), 'RT-026', 'Hyderabad',   'Chennai',      'Ongole, Nellore',         627, 600, 700, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-027', 'Hyderabad',   'Bangalore',    'Kurnool',                 568, 540, 620, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-028', 'Hyderabad',   'Coimbatore',   'Kurnool, Bangalore',      900, 840, 950, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-029', 'Hyderabad',   'Madurai',      'Chennai',                 940, 900, 980, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-030', 'Hyderabad',   'Tirupati',     'Kurnool',                 400, 390, 450, 'AC Seater'),
            # Madurai origins
            (str(uuid.uuid4()), 'RT-031', 'Madurai',     'Chennai',      'Trichy',                  462, 450, 500, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-032', 'Madurai',     'Trichy',       'Dindigul',                133, 130, 180, 'Non-AC'),
            (str(uuid.uuid4()), 'RT-033', 'Madurai',     'Bangalore',    'Dindigul, Salem',         460, 450, 490, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-034', 'Madurai',     'Coimbatore',   'Dindigul',                215, 210, 260, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-035', 'Madurai',     'Hyderabad',    'Trichy, Chennai',         940, 900, 980, 'AC Sleeper'),
            # Other routes
            (str(uuid.uuid4()), 'RT-036', 'Trichy',      'Chennai',      'Villupuram',              330, 330, 380, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-037', 'Trichy',      'Bangalore',    'Salem',                   370, 370, 420, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-038', 'Trichy',      'Madurai',      'Dindigul',                133, 130, 180, 'Non-AC'),
            (str(uuid.uuid4()), 'RT-039', 'Mysore',      'Bangalore',    'Channapatna',             143, 150, 250, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-040', 'Mysore',      'Chennai',      'Bangalore',               496, 480, 520, 'AC Sleeper'),
            (str(uuid.uuid4()), 'RT-041', 'Tirupati',    'Chennai',      'Chittoor',                143, 160, 280, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-042', 'Tirupati',    'Bangalore',    'Kolar',                   250, 270, 320, 'Volvo AC'),
            (str(uuid.uuid4()), 'RT-043', 'Pondicherry', 'Chennai',      'Mahabalipuram',           162, 180, 200, 'AC Seater'),
            (str(uuid.uuid4()), 'RT-044', 'Ooty',        'Coimbatore',   'Mettupalayam',            105, 150, 220, 'Non-AC'),
            (str(uuid.uuid4()), 'RT-045', 'Ooty',        'Bangalore',    'Mysore',                  280, 300, 350, 'AC Seater'),
        ]
        c.executemany(
            "INSERT INTO routes(id,route_no,from_city,to_city,via,distance_km,duration_min,base_fare,bus_type) VALUES(?,?,?,?,?,?,?,?,?)",
            routes
        )
        print(f"✅ Seeded {len(routes)} routes")

    # ── Always refresh schedules for next 30 days ────────────────────────
    # Delete schedules older than today to keep DB clean
    c.execute("DELETE FROM schedules WHERE travel_date < date('now')")

    dep_times = ['05:30','06:30','07:00','08:00','09:30','11:00','12:30',
                 '14:00','15:30','17:00','18:30','20:00','21:30','23:00']

    c.execute("SELECT id, duration_min FROM routes WHERE status='active'")
    route_rows = c.fetchall()

    # Only add schedules for dates that don't already have them
    for day_offset in range(30):
        travel_date = (datetime.date.today() + datetime.timedelta(days=day_offset)).isoformat()
        existing = c.execute(
            "SELECT COUNT(*) FROM schedules WHERE travel_date=?", (travel_date,)
        ).fetchone()[0]
        if existing == 0:
            for route in route_rows:
                for dep in dep_times:
                    dep_dt = datetime.datetime.strptime(f"{travel_date} {dep}", "%Y-%m-%d %H:%M")
                    arr_dt = dep_dt + datetime.timedelta(minutes=route['duration_min'])
                    c.execute(
                        "INSERT INTO schedules(id,route_id,departure,arrival,total_seats,available_seats,travel_date) VALUES(?,?,?,?,?,?,?)",
                        (str(uuid.uuid4()), route['id'], dep, arr_dt.strftime('%H:%M'), 45, random.randint(8, 45), travel_date)
                    )

    conn.commit()
    conn.close()
    print(f"✅ Database ready at {DB_PATH}")

# ─── Auth Helpers ────────────────────────────────────────────────────────────────
def hash_password(pw):
    return hashlib.sha256((pw + SECRET_KEY).encode()).hexdigest()

def generate_token(user_id, role):
    payload = {'user_id': user_id, 'role': role, 'exp': (datetime.datetime.utcnow() + datetime.timedelta(days=7)).isoformat()}
    token = base64.b64encode(json.dumps(payload).encode()).decode()
    return token

def decode_token(token):
    try:
        payload = json.loads(base64.b64decode(token).decode())
        exp = datetime.datetime.fromisoformat(payload['exp'])
        if datetime.datetime.utcnow() > exp:
            return None
        return payload
    except:
        return None

def require_auth(f):
    from functools import wraps
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.headers.get('Authorization', '').replace('Bearer ', '')
        if not token:
            return jsonify({'error': 'Unauthorized'}), 401
        payload = decode_token(token)
        if not payload:
            return jsonify({'error': 'Invalid or expired token'}), 401
        request.user = payload
        return f(*args, **kwargs)
    return decorated

def gen_ref(prefix='BK'):
    return prefix + ''.join(random.choices(string.ascii_uppercase + string.digits, k=8))

# ─── CORS ───────────────────────────────────────────────────────────────────────
@app.after_request
def add_cors(response):
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Methods'] = 'GET,POST,PUT,DELETE,OPTIONS'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type,Authorization'
    return response

@app.route('/', defaults={'path': ''})
@app.route('/<path:path>')
def serve_frontend(path):
    frontend_dir = os.path.join(os.path.dirname(__file__), '..', 'frontend')
    if path and os.path.exists(os.path.join(frontend_dir, path)):
        return send_from_directory(frontend_dir, path)
    return send_from_directory(frontend_dir, 'index.html')

# ─── Auth Routes ─────────────────────────────────────────────────────────────────
@app.route('/api/auth/register', methods=['POST', 'OPTIONS'])
def register():
    if request.method == 'OPTIONS': return jsonify({}), 200
    d = request.json or {}
    name, email, phone, password = d.get('name'), d.get('email'), d.get('phone'), d.get('password')
    if not all([name, email, phone, password]):
        return jsonify({'error': 'All fields required'}), 400
    conn = get_db()
    try:
        user_id = str(uuid.uuid4())
        conn.execute(
            "INSERT INTO users(id,name,email,phone,password_hash) VALUES(?,?,?,?,?)",
            (user_id, name, email, phone, hash_password(password))
        )
        conn.commit()
        token = generate_token(user_id, 'passenger')
        return jsonify({'token': token, 'user': {'id': user_id, 'name': name, 'email': email, 'role': 'passenger'}}), 201
    except sqlite3.IntegrityError:
        return jsonify({'error': 'Email already registered'}), 409
    finally:
        conn.close()

@app.route('/api/auth/login', methods=['POST', 'OPTIONS'])
def login():
    if request.method == 'OPTIONS': return jsonify({}), 200
    d = request.json or {}
    email, password = d.get('email'), d.get('password')
    conn = get_db()
    try:
        user = conn.execute("SELECT * FROM users WHERE email=?", (email,)).fetchone()
        if not user or user['password_hash'] != hash_password(password):
            return jsonify({'error': 'Invalid credentials'}), 401
        conn.execute("UPDATE users SET last_login=datetime('now') WHERE id=?", (user['id'],))
        conn.commit()
        token = generate_token(user['id'], user['role'])
        return jsonify({'token': token, 'user': {'id': user['id'], 'name': user['name'], 'email': user['email'], 'phone': user['phone'], 'role': user['role']}})
    finally:
        conn.close()

@app.route('/api/auth/me', methods=['GET', 'OPTIONS'])
@require_auth
def me():
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        user = conn.execute("SELECT id,name,email,phone,role,created_at FROM users WHERE id=?", (request.user['user_id'],)).fetchone()
        return jsonify(dict(user))
    finally:
        conn.close()

# ─── Routes ─────────────────────────────────────────────────────────────────────
@app.route('/api/routes/search', methods=['GET', 'OPTIONS'])
def search_routes():
    if request.method == 'OPTIONS': return jsonify({}), 200
    from_city = request.args.get('from', '')
    to_city   = request.args.get('to', '')
    date      = request.args.get('date', datetime.date.today().isoformat())
    passengers = int(request.args.get('passengers', 1))

    conn = get_db()
    try:
        rows = conn.execute("""
            SELECT r.id as route_id, r.route_no, r.from_city, r.to_city, r.via,
                   r.distance_km, r.duration_min, r.base_fare, r.bus_type, r.status,
                   s.id as schedule_id, s.departure, s.arrival,
                   s.available_seats, s.travel_date
            FROM routes r
            JOIN schedules s ON s.route_id = r.id
            WHERE LOWER(r.from_city) LIKE LOWER(?)
              AND LOWER(r.to_city)   LIKE LOWER(?)
              AND s.travel_date = ?
              AND s.available_seats >= ?
              AND r.status = 'active'
            ORDER BY s.departure
        """, (f'%{from_city}%', f'%{to_city}%', date, passengers)).fetchall()
        return jsonify([dict(r) for r in rows])
    finally:
        conn.close()

@app.route('/api/routes/cities', methods=['GET'])
def get_cities():
    conn = get_db()
    try:
        rows = conn.execute("SELECT DISTINCT from_city as city FROM routes UNION SELECT DISTINCT to_city FROM routes ORDER BY city").fetchall()
        return jsonify([r['city'] for r in rows])
    finally:
        conn.close()

@app.route('/api/routes', methods=['GET'])
def get_all_routes():
    conn = get_db()
    try:
        rows = conn.execute("SELECT * FROM routes ORDER BY route_no").fetchall()
        return jsonify([dict(r) for r in rows])
    finally:
        conn.close()

# ─── Bookings ────────────────────────────────────────────────────────────────────
@app.route('/api/bookings', methods=['POST', 'OPTIONS'])
@require_auth
def create_booking():
    if request.method == 'OPTIONS': return jsonify({}), 200
    d = request.json or {}
    conn = get_db()
    try:
        # Validate schedule availability
        schedule = conn.execute("SELECT * FROM schedules WHERE id=?", (d.get('schedule_id'),)).fetchone()
        if not schedule:
            return jsonify({'error': 'Schedule not found'}), 404
        passengers_count = d.get('passengers', 1)
        if schedule['available_seats'] < passengers_count:
            return jsonify({'error': 'Not enough seats available'}), 400

        # Get route_id — use schedule's route_id as the authoritative source
        route_id = schedule['route_id']
        # Also accept explicit route_id from frontend if provided
        if d.get('route_id') and d.get('route_id') != d.get('schedule_id'):
            route_id = d.get('route_id')

        route = conn.execute("SELECT * FROM routes WHERE id=?", (route_id,)).fetchone()
        if not route:
            return jsonify({'error': f'Route not found for id: {route_id}'}), 404

        user  = conn.execute("SELECT * FROM users WHERE id=?", (request.user['user_id'],)).fetchone()
        if not user:
            return jsonify({'error': 'User not found'}), 404

        booking_id  = str(uuid.uuid4())
        booking_ref = gen_ref('BK')
        fare_per    = d.get('fare') or route['base_fare']
        total_fare  = fare_per * passengers_count

        # Generate simple QR placeholder
        qr_data = f"REF:{booking_ref}|FROM:{route['from_city']}|TO:{route['to_city']}|DATE:{d.get('travel_date')}|SEATS:{d.get('seat_numbers')}"

        conn.execute("""
            INSERT INTO bookings(id,booking_ref,user_id,user_name,user_email,user_phone,
                route_id,schedule_id,from_city,to_city,travel_date,departure_time,arrival_time,
                seat_numbers,passengers,bus_type,fare_per_seat,total_fare,payment_method,qr_code)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """, (
            booking_id, booking_ref,
            request.user['user_id'], user['name'], user['email'], user['phone'],
            route_id, d.get('schedule_id'),
            route['from_city'], route['to_city'],
            d.get('travel_date'), d.get('departure_time'), d.get('arrival_time'),
            d.get('seat_numbers'), passengers_count,
            route['bus_type'], fare_per, total_fare,
            d.get('payment_method', 'card'), qr_data
        ))

        # Insert passengers
        for p in d.get('passenger_details', []):
            conn.execute(
                "INSERT INTO passengers(id,booking_id,name,age,gender,seat_no,id_type,id_number) VALUES(?,?,?,?,?,?,?,?)",
                (str(uuid.uuid4()), booking_id, p.get('name'), p.get('age'), p.get('gender'), p.get('seat'), p.get('id_type',''), p.get('id_number',''))
            )

        # Update available seats
        conn.execute("UPDATE schedules SET available_seats = available_seats - ? WHERE id=?",
                     (passengers_count, d.get('schedule_id')))

        # Payment record
        conn.execute(
            "INSERT INTO payments(id,booking_id,amount,method,transaction_id) VALUES(?,?,?,?,?)",
            (str(uuid.uuid4()), booking_id, total_fare, d.get('payment_method','card'), 'TXN' + gen_ref(''))
        )

        conn.commit()
        return jsonify({'booking_id': booking_id, 'booking_ref': booking_ref, 'total_fare': total_fare, 'qr_code': qr_data}), 201
    except Exception as e:
        conn.rollback()
        return jsonify({'error': str(e)}), 500
    finally:
        conn.close()

@app.route('/api/bookings/my', methods=['GET', 'OPTIONS'])
@require_auth
def my_bookings():
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        rows = conn.execute(
            "SELECT * FROM bookings WHERE user_id=? ORDER BY booked_at DESC",
            (request.user['user_id'],)
        ).fetchall()
        return jsonify([dict(r) for r in rows])
    finally:
        conn.close()

@app.route('/api/bookings/<booking_ref>', methods=['GET', 'OPTIONS'])
def get_booking(booking_ref):
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        booking = conn.execute("SELECT * FROM bookings WHERE booking_ref=?", (booking_ref,)).fetchone()
        if not booking:
            return jsonify({'error': 'Booking not found'}), 404
        passengers = conn.execute("SELECT * FROM passengers WHERE booking_id=?", (booking['id'],)).fetchall()
        result = dict(booking)
        result['passenger_details'] = [dict(p) for p in passengers]
        return jsonify(result)
    finally:
        conn.close()

@app.route('/api/bookings/<booking_id>/cancel', methods=['POST', 'OPTIONS'])
@require_auth
def cancel_booking(booking_id):
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        booking = conn.execute("SELECT * FROM bookings WHERE id=? AND user_id=?",
                               (booking_id, request.user['user_id'])).fetchone()
        if not booking:
            return jsonify({'error': 'Booking not found'}), 404
        if booking['status'] == 'cancelled':
            return jsonify({'error': 'Already cancelled'}), 400
        conn.execute("UPDATE bookings SET status='cancelled' WHERE id=?", (booking_id,))
        conn.execute("UPDATE schedules SET available_seats = available_seats + ? WHERE id=?",
                     (booking['passengers'], booking['schedule_id']))
        conn.commit()
        return jsonify({'message': 'Booking cancelled successfully'})
    finally:
        conn.close()

# ─── Bus Passes ──────────────────────────────────────────────────────────────────
@app.route('/api/passes', methods=['POST', 'OPTIONS'])
@require_auth
def create_pass():
    if request.method == 'OPTIONS': return jsonify({}), 200
    d = request.json or {}
    conn = get_db()
    try:
        user = conn.execute("SELECT * FROM users WHERE id=?", (request.user['user_id'],)).fetchone()
        pass_id  = str(uuid.uuid4())
        pass_ref = gen_ref('BP')
        valid_from  = datetime.date.today().isoformat()
        pass_type   = d.get('pass_type', 'Monthly')
        durations   = {'Weekly': 7, 'Monthly': 30, 'Quarterly': 90, 'Annual': 365}
        days        = durations.get(pass_type, 30)
        valid_until = (datetime.date.today() + datetime.timedelta(days=days)).isoformat()
        fares       = {'Weekly': 350, 'Monthly': 1200, 'Quarterly': 3200, 'Annual': 11000}
        fare        = fares.get(pass_type, 1200)

        conn.execute("""
            INSERT INTO passes(id,pass_ref,user_id,user_name,user_email,pass_type,
                route_id,from_city,to_city,valid_from,valid_until,fare)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?)
        """, (
            pass_id, pass_ref,
            request.user['user_id'], user['name'], user['email'],
            pass_type, d.get('route_id'), d.get('from_city'), d.get('to_city'),
            valid_from, valid_until, fare
        ))
        conn.execute(
            "INSERT INTO payments(id,pass_id,amount,method,transaction_id) VALUES(?,?,?,?,?)",
            (str(uuid.uuid4()), pass_id, fare, d.get('payment_method', 'card'), 'TXN' + gen_ref(''))
        )
        conn.commit()
        return jsonify({'pass_id': pass_id, 'pass_ref': pass_ref, 'valid_until': valid_until, 'fare': fare}), 201
    except Exception as e:
        conn.rollback()
        return jsonify({'error': str(e)}), 500
    finally:
        conn.close()

@app.route('/api/passes/my', methods=['GET', 'OPTIONS'])
@require_auth
def my_passes():
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        rows = conn.execute("SELECT * FROM passes WHERE user_id=? ORDER BY issued_at DESC", (request.user['user_id'],)).fetchall()
        return jsonify([dict(r) for r in rows])
    finally:
        conn.close()

# ─── Admin / Stats ────────────────────────────────────────────────────────────────
@app.route('/api/admin/stats', methods=['GET', 'OPTIONS'])
@require_auth
def admin_stats():
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        stats = {}
        stats['total_bookings']    = conn.execute("SELECT COUNT(*) FROM bookings").fetchone()[0]
        stats['active_bookings']   = conn.execute("SELECT COUNT(*) FROM bookings WHERE status='confirmed'").fetchone()[0]
        stats['total_revenue']     = conn.execute("SELECT COALESCE(SUM(amount),0) FROM payments WHERE status='success'").fetchone()[0]
        stats['total_users']       = conn.execute("SELECT COUNT(*) FROM users WHERE role='passenger'").fetchone()[0]
        stats['total_routes']      = conn.execute("SELECT COUNT(*) FROM routes").fetchone()[0]
        stats['active_passes']     = conn.execute("SELECT COUNT(*) FROM passes WHERE status='active'").fetchone()[0]
        stats['today_bookings']    = conn.execute("SELECT COUNT(*) FROM bookings WHERE DATE(booked_at)=DATE('now')").fetchone()[0]
        stats['today_revenue']     = conn.execute("SELECT COALESCE(SUM(amount),0) FROM payments WHERE DATE(paid_at)=DATE('now')").fetchone()[0]

        # Monthly revenue chart data
        monthly = conn.execute("""
            SELECT strftime('%Y-%m', paid_at) as month, SUM(amount) as revenue
            FROM payments WHERE status='success'
            GROUP BY month ORDER BY month DESC LIMIT 6
        """).fetchall()
        stats['monthly_revenue'] = [dict(r) for r in reversed(monthly)]

        # Popular routes
        pop_routes = conn.execute("""
            SELECT from_city || ' → ' || to_city as route, COUNT(*) as count
            FROM bookings WHERE status='confirmed'
            GROUP BY route ORDER BY count DESC LIMIT 5
        """).fetchall()
        stats['popular_routes'] = [dict(r) for r in pop_routes]

        return jsonify(stats)
    finally:
        conn.close()

@app.route('/api/admin/bookings', methods=['GET', 'OPTIONS'])
@require_auth
def all_bookings():
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        rows = conn.execute("SELECT * FROM bookings ORDER BY booked_at DESC LIMIT 200").fetchall()
        return jsonify([dict(r) for r in rows])
    finally:
        conn.close()

@app.route('/api/admin/users', methods=['GET', 'OPTIONS'])
@require_auth
def all_users():
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        rows = conn.execute("SELECT id,name,email,phone,role,created_at,last_login FROM users ORDER BY created_at DESC").fetchall()
        return jsonify([dict(r) for r in rows])
    finally:
        conn.close()

# ─── Feedback ─────────────────────────────────────────────────────────────────────
@app.route('/api/feedback', methods=['POST', 'OPTIONS'])
def submit_feedback():
    if request.method == 'OPTIONS': return jsonify({}), 200
    d = request.json or {}
    conn = get_db()
    try:
        conn.execute(
            "INSERT INTO feedback(id,user_id,user_name,booking_id,rating,comment) VALUES(?,?,?,?,?,?)",
            (str(uuid.uuid4()), d.get('user_id'), d.get('user_name'), d.get('booking_id'), d.get('rating'), d.get('comment'))
        )
        conn.commit()
        return jsonify({'message': 'Feedback submitted'})
    finally:
        conn.close()

# ─── Excel Export ─────────────────────────────────────────────────────────────────
def style_header_row(ws, row_num, columns, fill_color='1A3C6E', font_color='FFFFFF'):
    header_fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
    header_font = Font(bold=True, color=font_color, name='Calibri', size=11)
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin = Side(style='thin', color='FFFFFF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col_idx, col_name in enumerate(columns, 1):
        cell = ws.cell(row=row_num, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = border
    ws.row_dimensions[row_num].height = 30

def style_data_row(ws, row_num, values, alt=False):
    fill_color = 'EBF0FA' if alt else 'FFFFFF'
    data_fill  = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
    data_font  = Font(name='Calibri', size=10)
    data_align = Alignment(horizontal='left', vertical='center')
    thin = Side(style='thin', color='D0D7E8')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col_idx, val in enumerate(values, 1):
        cell = ws.cell(row=row_num, column=col_idx, value=val)
        cell.fill = data_fill
        cell.font = data_font
        cell.alignment = data_align
        cell.border = border
    ws.row_dimensions[row_num].height = 22

@app.route('/api/export/excel', methods=['GET', 'OPTIONS'])
def export_excel():
    if request.method == 'OPTIONS': return jsonify({}), 200
    conn = get_db()
    try:
        wb = openpyxl.Workbook()

        # ── Sheet 1: Bookings ──────────────────────────────────
        ws1 = wb.active
        ws1.title = "Bookings"

        # Title
        ws1.merge_cells('A1:P1')
        title_cell = ws1['A1']
        title_cell.value = '🚌  CLOUD BUS PASS SYSTEM — BOOKINGS REPORT'
        title_cell.font = Font(bold=True, size=14, color='1A3C6E', name='Calibri')
        title_cell.alignment = Alignment(horizontal='center', vertical='center')
        title_cell.fill = PatternFill(start_color='D6E4F7', end_color='D6E4F7', fill_type='solid')
        ws1.row_dimensions[1].height = 40

        ws1.merge_cells('A2:P2')
        date_cell = ws1['A2']
        date_cell.value = f'Generated on: {datetime.datetime.now().strftime("%d %B %Y, %I:%M %p")}'
        date_cell.font = Font(italic=True, size=10, color='666666', name='Calibri')
        date_cell.alignment = Alignment(horizontal='center')
        ws1.row_dimensions[2].height = 18

        booking_cols = ['#','Booking Ref','Passenger Name','Email','Phone','From','To',
                        'Travel Date','Departure','Arrival','Seats','Passengers',
                        'Bus Type','Fare/Seat (₹)','Total Fare (₹)','Status','Payment','Booked At']
        style_header_row(ws1, 4, booking_cols)

        bookings = conn.execute("SELECT * FROM bookings ORDER BY booked_at DESC").fetchall()
        for idx, b in enumerate(bookings, 1):
            vals = [
                idx, b['booking_ref'], b['user_name'], b['user_email'], b['user_phone'],
                b['from_city'], b['to_city'], b['travel_date'], b['departure_time'], b['arrival_time'],
                b['seat_numbers'], b['passengers'], b['bus_type'],
                b['fare_per_seat'], b['total_fare'], b['status'].upper(),
                b['payment_method'], b['booked_at']
            ]
            style_data_row(ws1, idx + 4, vals, alt=(idx % 2 == 0))

            # Color code status
            status_cell = ws1.cell(row=idx+4, column=16)
            if b['status'] == 'confirmed':
                status_cell.font = Font(color='1A7A4A', bold=True, name='Calibri', size=10)
            elif b['status'] == 'cancelled':
                status_cell.font = Font(color='C0392B', bold=True, name='Calibri', size=10)

        # Auto-fit columns
        col_widths = [5,14,22,28,14,14,14,13,12,12,16,12,14,14,14,12,12,20]
        for i, w in enumerate(col_widths, 1):
            ws1.column_dimensions[get_column_letter(i)].width = w

        # Summary box
        summary_row = len(bookings) + 7
        ws1.merge_cells(f'A{summary_row}:D{summary_row}')
        ws1[f'A{summary_row}'] = '📊 SUMMARY'
        ws1[f'A{summary_row}'].font = Font(bold=True, size=11, color='1A3C6E', name='Calibri')

        totals = conn.execute("SELECT COUNT(*) as cnt, COALESCE(SUM(total_fare),0) as rev FROM bookings").fetchone()
        confirmed = conn.execute("SELECT COUNT(*) FROM bookings WHERE status='confirmed'").fetchone()[0]
        cancelled = conn.execute("SELECT COUNT(*) FROM bookings WHERE status='cancelled'").fetchone()[0]
        for label, val in [('Total Bookings', totals['cnt']), ('Confirmed', confirmed),
                           ('Cancelled', cancelled), ('Total Revenue (₹)', f"₹{totals['rev']:,.2f}")]:
            summary_row += 1
            ws1[f'A{summary_row}'] = label
            ws1[f'B{summary_row}'] = val
            ws1[f'A{summary_row}'].font = Font(bold=True, name='Calibri', size=10)

        # ── Sheet 2: Users ─────────────────────────────────────
        ws2 = wb.create_sheet("Users")
        ws2.merge_cells('A1:G1')
        ws2['A1'].value = '👤  REGISTERED USERS'
        ws2['A1'].font = Font(bold=True, size=14, color='1A3C6E', name='Calibri')
        ws2['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws2['A1'].fill = PatternFill(start_color='D6E4F7', end_color='D6E4F7', fill_type='solid')
        ws2.row_dimensions[1].height = 38

        user_cols = ['#','Name','Email','Phone','Role','Registered On','Last Login']
        style_header_row(ws2, 3, user_cols)
        users = conn.execute("SELECT * FROM users ORDER BY created_at DESC").fetchall()
        for idx, u in enumerate(users, 1):
            style_data_row(ws2, idx+3, [idx, u['name'], u['email'], u['phone'], u['role'].upper(), u['created_at'], u['last_login'] or 'Never'], alt=(idx%2==0))
        for i, w in enumerate([5,22,28,14,10,22,22], 1):
            ws2.column_dimensions[get_column_letter(i)].width = w

        # ── Sheet 3: Passes ────────────────────────────────────
        ws3 = wb.create_sheet("Bus Passes")
        ws3.merge_cells('A1:I1')
        ws3['A1'].value = '🎫  BUS PASSES ISSUED'
        ws3['A1'].font = Font(bold=True, size=14, color='1A3C6E', name='Calibri')
        ws3['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws3['A1'].fill = PatternFill(start_color='D6E4F7', end_color='D6E4F7', fill_type='solid')
        ws3.row_dimensions[1].height = 38

        pass_cols = ['#','Pass Ref','Holder Name','Email','Pass Type','From','To','Valid From','Valid Until','Fare (₹)','Status','Issued At']
        style_header_row(ws3, 3, pass_cols)
        passes = conn.execute("SELECT * FROM passes ORDER BY issued_at DESC").fetchall()
        for idx, p in enumerate(passes, 1):
            style_data_row(ws3, idx+3, [idx, p['pass_ref'], p['user_name'], p['user_email'],
                p['pass_type'], p['from_city'] or '-', p['to_city'] or '-',
                p['valid_from'], p['valid_until'], p['fare'], p['status'].upper(), p['issued_at']], alt=(idx%2==0))
        for i, w in enumerate([5,14,22,28,12,14,14,13,13,12,12,20], 1):
            ws3.column_dimensions[get_column_letter(i)].width = w

        # ── Sheet 4: Routes ────────────────────────────────────
        ws4 = wb.create_sheet("Routes")
        ws4.merge_cells('A1:H1')
        ws4['A1'].value = '🗺️  BUS ROUTES'
        ws4['A1'].font = Font(bold=True, size=14, color='1A3C6E', name='Calibri')
        ws4['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws4['A1'].fill = PatternFill(start_color='D6E4F7', end_color='D6E4F7', fill_type='solid')
        ws4.row_dimensions[1].height = 38

        route_cols = ['#','Route No','From','Via','To','Distance (km)','Duration (min)','Base Fare (₹)','Bus Type','Status']
        style_header_row(ws4, 3, route_cols)
        routes = conn.execute("SELECT * FROM routes ORDER BY route_no").fetchall()
        for idx, r in enumerate(routes, 1):
            style_data_row(ws4, idx+3, [idx, r['route_no'], r['from_city'], r['via'] or '-', r['to_city'],
                r['distance_km'], r['duration_min'], r['base_fare'], r['bus_type'], r['status'].upper()], alt=(idx%2==0))
        for i, w in enumerate([5,10,14,26,14,14,14,14,14,10], 1):
            ws4.column_dimensions[get_column_letter(i)].width = w

        # ── Sheet 5: Payments ──────────────────────────────────
        ws5 = wb.create_sheet("Payments")
        ws5.merge_cells('A1:G1')
        ws5['A1'].value = '💳  PAYMENT RECORDS'
        ws5['A1'].font = Font(bold=True, size=14, color='1A3C6E', name='Calibri')
        ws5['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws5['A1'].fill = PatternFill(start_color='D6E4F7', end_color='D6E4F7', fill_type='solid')
        ws5.row_dimensions[1].height = 38

        pay_cols = ['#','Booking/Pass ID','Amount (₹)','Payment Method','Status','Transaction ID','Paid At']
        style_header_row(ws5, 3, pay_cols)
        payments = conn.execute("SELECT * FROM payments ORDER BY paid_at DESC").fetchall()
        for idx, p in enumerate(payments, 1):
            ref = p['booking_id'] or p['pass_id'] or '-'
            style_data_row(ws5, idx+3, [idx, ref, p['amount'], p['method'].upper(), p['status'].upper(), p['transaction_id'], p['paid_at']], alt=(idx%2==0))
        for i, w in enumerate([5,38,14,16,12,22,22], 1):
            ws5.column_dimensions[get_column_letter(i)].width = w

        # Freeze header rows
        for ws in [ws1, ws2, ws3, ws4, ws5]:
            ws.freeze_panes = ws.cell(row=5 if ws == ws1 else 4, column=1)
            ws.sheet_view.showGridLines = True

        # Save to buffer
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        filename = f"BusPass_Report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                         as_attachment=True, download_name=filename)
    finally:
        conn.close()

# ─── Health Check ─────────────────────────────────────────────────────────────────
@app.route('/api/health', methods=['GET'])
def health():
    return jsonify({'status': 'ok', 'db': DB_PATH, 'time': datetime.datetime.now().isoformat()})

if __name__ == '__main__':
    init_db()
    print("🚌 BusPass Server running on http://localhost:5000")
    app.run(debug=False, port=5000, host='0.0.0.0')
