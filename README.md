# 🚌 CloudBus — Cloud-Based Bus Pass System

> **Internship Project** | Full-Stack Web Application  
> **Tech Stack:** Python (Flask) · SQLite · HTML/CSS/JavaScript · OpenPyXL  

---

## 📋 Project Overview

CloudBus is a fully functional **cloud-based online bus ticket booking and pass management system**. It addresses all key requirements:

| Requirement | Implementation |
|---|---|
| Online ticket booking | Real-time search, seat selection, instant e-tickets |
| Ticket loss/theft prevention | Unique QR-coded e-tickets, bookings stored in cloud DB |
| Incorrect pricing prevention | Fixed fares from database, transparent GST breakdown |
| High traffic handling | Flask + SQLite WAL mode; stateless API ready for load balancing |
| Scalability | RESTful API architecture, can be deployed on AWS/GCP/Azure |
| Data persistence | SQLite database survives server restarts; all data stored permanently |
| Excel export | Full reports with 5 formatted sheets downloadable as .xlsx |

---

## 🚀 Quick Start

### Prerequisites
- Python **3.9+** installed ([download](https://www.python.org/downloads/))

### Windows
```
Double-click:  start_windows.bat
```

### Mac / Linux
```bash
chmod +x start_mac_linux.sh
./start_mac_linux.sh
```

### Manual Start
```bash
cd backend
pip install flask openpyxl pandas PyJWT xlsxwriter
python app.py
```

Then open **http://localhost:5000** in your browser.

---

## 🔑 Demo Credentials

| Role | Email | Password |
|---|---|---|
| Admin | admin@buspass.com | admin@123 |
| Passenger | Register a new account | Any password |

---

## 📁 Project Structure

```
cloudbus/
├── backend/
│   ├── app.py              ← Flask API server (all routes + logic)
│   ├── buspass.db          ← SQLite database (auto-created on first run)
│   └── requirements.txt    ← Python dependencies
├── frontend/
│   └── index.html          ← Complete single-page application
├── start_windows.bat       ← One-click Windows launcher
├── start_mac_linux.sh      ← One-click Mac/Linux launcher
└── README.md               ← This file
```

---

## 🏗️ Architecture

```
Browser (HTML/CSS/JS)
        │
        ▼  HTTP REST API calls
Flask Backend (app.py) ──► SQLite Database (buspass.db)
        │                         │
        ▼                         ▼
  Excel Export               Persistent Data
  (OpenPyXL)               (survives restarts)
```

### Key Design Decisions

**Why SQLite?**
- Zero configuration — no separate database server needed
- **WAL (Write-Ahead Logging)** mode enabled for concurrent access
- All data persists permanently on disk even after server/computer restarts
- Easily migrated to PostgreSQL/MySQL for production

**Why Single HTML File?**
- No build tools required (no npm, webpack, etc.)
- Works immediately on any machine with Python
- All CSS and JavaScript are self-contained

**Data Persistence Strategy**
- Database file `buspass.db` is created in the `backend/` folder
- All bookings, users, passes, and payments survive:
  - Server restarts ✅
  - Computer reboots ✅
  - Application crashes ✅

---

## 🌐 API Endpoints

### Authentication
| Method | Endpoint | Description |
|---|---|---|
| POST | /api/auth/register | Register new user |
| POST | /api/auth/login | Login and get JWT token |
| GET | /api/auth/me | Get current user info |

### Routes & Schedules
| Method | Endpoint | Description |
|---|---|---|
| GET | /api/routes/search?from=&to=&date=&passengers= | Search available buses |
| GET | /api/routes/cities | Get all city names |
| GET | /api/routes | Get all routes |

### Bookings
| Method | Endpoint | Description |
|---|---|---|
| POST | /api/bookings | Create a new booking |
| GET | /api/bookings/my | Get current user's bookings |
| GET | /api/bookings/:ref | Get booking by reference |
| POST | /api/bookings/:id/cancel | Cancel a booking |

### Bus Passes
| Method | Endpoint | Description |
|---|---|---|
| POST | /api/passes | Purchase a new bus pass |
| GET | /api/passes/my | Get user's passes |

### Admin
| Method | Endpoint | Description |
|---|---|---|
| GET | /api/admin/stats | Dashboard statistics |
| GET | /api/admin/bookings | All bookings |
| GET | /api/admin/users | All registered users |

### Reports
| Method | Endpoint | Description |
|---|---|---|
| GET | /api/export/excel | Download full Excel report |

---

## 📊 Database Schema

```
users         → id, name, email, phone, password_hash, role, created_at
routes        → id, route_no, from_city, to_city, via, distance_km, base_fare, bus_type
schedules     → id, route_id, departure, arrival, available_seats, travel_date
bookings      → id, booking_ref, user_id, from_city, to_city, seat_numbers, total_fare, status
passengers    → id, booking_id, name, age, gender, seat_no, id_type
passes        → id, pass_ref, user_id, pass_type, valid_from, valid_until, fare, status
payments      → id, booking_id/pass_id, amount, method, transaction_id
feedback      → id, user_id, booking_id, rating, comment
```

---

## 🎯 Features Implemented

### Passenger Features
- ✅ **Registration & Login** with secure SHA-256 password hashing
- ✅ **Bus Search** by source, destination, date, and passenger count
- ✅ **Interactive Seat Selection** with visual seat map (44 seats)
- ✅ **Multi-Passenger Booking** with individual passenger details
- ✅ **Payment Gateway Simulation** (Card, UPI, Net Banking, Wallet)
- ✅ **E-Ticket Generation** with QR code placeholder and booking reference
- ✅ **My Bookings** dashboard with cancellation support
- ✅ **Bus Pass Purchase** (Weekly / Monthly / Quarterly / Annual)
- ✅ **Active Pass Tracking** with validity progress bar
- ✅ **Print Ticket** functionality

### Admin Features
- ✅ **Analytics Dashboard** with real-time stats
- ✅ **Revenue Charts** (monthly bar chart)
- ✅ **Popular Routes** visualization
- ✅ **Bookings Management** table with search/filter
- ✅ **User Management** table
- ✅ **Excel Export** — 5-sheet formatted report:
  - Sheet 1: All Bookings (with summary)
  - Sheet 2: Registered Users
  - Sheet 3: Bus Passes
  - Sheet 4: Routes
  - Sheet 5: Payment Records

### System Features
- ✅ **10 Pre-seeded Routes** (South India cities)
- ✅ **7-Day Schedule Generation** (auto-generated on startup)
- ✅ **JWT Token Authentication** (7-day expiry)
- ✅ **CORS Support** for cross-origin API access
- ✅ **Responsive Design** (mobile, tablet, desktop)
- ✅ **Real-time Toast Notifications**
- ✅ **Animated Loading States**
- ✅ **Data persists forever** in SQLite

---

## 🔒 Security Features

- Passwords hashed with SHA-256 + secret key
- JWT tokens for stateless authentication
- SQL injection prevention via parameterised queries
- Input validation on all forms (frontend + backend)
- CORS headers properly configured

---

## 🌍 Deployment Options

### Local (Development)
```bash
python app.py   # Runs on http://localhost:5000
```

### Cloud (Production-Ready)
```bash
# AWS EC2 / DigitalOcean / Azure VM
pip install gunicorn
gunicorn -w 4 -b 0.0.0.0:5000 app:app

# Or with Docker:
FROM python:3.11-slim
COPY . /app
WORKDIR /app/backend
RUN pip install flask openpyxl pandas PyJWT xlsxwriter gunicorn
EXPOSE 5000
CMD ["gunicorn", "-w", "4", "-b", "0.0.0.0:5000", "app:app"]
```

---

## 📈 Scalability Notes

- **Horizontal scaling**: Replace SQLite with PostgreSQL; run multiple Flask instances behind Nginx
- **Vertical scaling**: SQLite WAL mode supports concurrent reads efficiently
- **Caching**: Add Redis for session/schedule caching
- **CDN**: Serve `index.html` via CloudFront/Cloudflare for global delivery
- **Load Balancing**: AWS ALB or Nginx upstream for multi-server setups

---

## 📝 Technologies Used

| Layer | Technology |
|---|---|
| Backend Framework | Flask (Python) |
| Database | SQLite 3 (WAL mode) |
| Authentication | JWT (JSON Web Tokens) |
| Excel Generation | OpenPyXL |
| Frontend | Vanilla HTML5 / CSS3 / JavaScript |
| Fonts | Plus Jakarta Sans (Google Fonts) |
| Icons | Font Awesome 6 |

---

*Built for internship demonstration — CloudBus © 2024*
