# ⚡ Quick Start Guide - 5 Minutes Setup

## 🚀 Fastest Way to Get Started

### Step 1: Install Dependencies (2 min)

```bash
# Clone repository
git clone <your-repo>
cd backlink-audit-api

# Create virtual environment
python -m venv venv
source venv/bin/activate  # Windows: venv\Scripts\activate

# Install packages
pip install -r requirements.txt
```

### Step 2: Configure Environment (1 min)

```bash
# Create .env file
cp .env.example .env

# Edit database credentials (use nano, vim, or any text editor)
nano .env
```

**Minimum required changes in .env:**
```
DB_USERNAME=your_oracle_username
DB_PASSWORD=your_oracle_password
DB_HOSTNAME=your_database_ip
JWT_SECRET_KEY=generate_using_openssl_rand_hex_32
```

### Step 3: Setup Database (1 min)

```sql
-- Connect to Oracle
sqlplus username/password@hostname:port/service

-- Run schema
@database_schema.sql

-- Verify tables
SELECT table_name FROM user_tables WHERE table_name LIKE 'T_%';
```

### Step 4: Start Server (30 sec)

```bash
python main.py
```

**Server will start at:** http://localhost:8000

### Step 5: Test API (30 sec)

Open browser: http://localhost:8000/docs

---

## 🎯 First API Call

### 1. Register User

**Endpoint:** `POST /api/v1/auth/register`

```json
{
  "email": "admin@example.com",
  "password": "Admin@123",
  "full_name": "Admin User"
}
```

**Response:**
```json
{
  "success": true,
  "message": "User registered successfully",
  "user_id": 1,
  "email": "admin@example.com"
}
```

### 2. Login

**Endpoint:** `POST /api/v1/auth/login`

```json
{
  "email": "admin@example.com",
  "password": "Admin@123"
}
```

**Response:**
```json
{
  "access_token": "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9...",
  "token_type": "bearer",
  "expires_in": 86400,
  "user_email": "admin@example.com",
  "user_name": "Admin User"
}
```

**Copy the `access_token` value!**

### 3. Run Your First Audit

**Endpoint:** `POST /api/v1/audit/run`

**Click "Authorize" button in Swagger UI and paste your token**

```json
{
  "website_name": "Example Blog",
  "target_url": "https://www.example.com",
  "anchor_text": "Example Domain",
  "source_url": "https://www.iana.org/domains/example",
  "client_name": "Test Client",
  "cost_paid": 100.00
}
```

**Response:**
```json
{
  "success": true,
  "message": "Backlink audit completed successfully",
  "audit_summary": {
    "website_name": "Example Blog",
    "source_status": "✓ LIVE & Working",
    "target_status": "✓ LIVE & Working",
    "backlink_found": true,
    "backlink_status": "✓ Backlink EXISTS",
    "placement_type": "Inner Page - Main Content",
    "anchor_text_correct": "YES",
    "link_type": "DoFollow",
    "country": "United States"
  }
}
```

---

## 📊 Test Excel Upload

### Sample Excel Format

Create `test_backlinks.xlsx` with these columns:

| S.No | Date | website_name | target_url | anchor_text | source_url | client_name | Client_Email | Client_Website | IFCost_Paid | Verified_by |
|------|------|--------------|------------|-------------|------------|-------------|--------------|----------------|-------------|-------------|
| 1 | 2025-10-27 | Example Blog | https://www.example.com | Example Domain | https://www.iana.org/domains/example | Test Client | test@client.com | https://testclient.com | 100.00 | John Doe |

### Upload via Swagger UI

1. Go to: http://localhost:8000/docs
2. Find `POST /api/v1/audit/upload-excel`
3. Click "Authorize" and enter your token
4. Click "Try it out"
5. Upload your Excel file
6. Click "Execute"

---

## 🔍 View Your Results

### Dashboard Stats
**GET** `/api/v1/stats/dashboard`

Returns:
- Total audits performed
- Today's audits
- Success rate
- Backlinks found vs missing

### Audit History
**GET** `/api/v1/user/history?limit=10`

Returns your last 10 audits with details

---

## 💡 Pro Tips

### 1. Use Postman Collection

Import this to Postman:

```json
{
  "info": {
    "name": "Backlink Audit API",
    "schema": "https://schema.getpostman.com/json/collection/v2.1.0/collection.json"
  },
  "item": [
    {
      "name": "Register",
      "request": {
        "method": "POST",
        "url": "http://localhost:8000/api/v1/auth/register",
        "body": {
          "mode": "raw",
          "raw": "{\"email\":\"user@example.com\",\"password\":\"User@123\",\"full_name\":\"Test User\"}"
        }
      }
    }
  ]
}
```

### 2. Save Token as Environment Variable

In Postman:
- Create environment "Backlink API"
- Add variable: `auth_token`
- Use in headers: `Authorization: Bearer {{auth_token}}`

### 3. Test with cURL

```bash
# Store token
TOKEN="your_token_here"

# Run audit
curl -X POST http://localhost:8000/api/v1/audit/run \
  -H "Authorization: Bearer $TOKEN" \
  -H "Content-Type: application/json" \
  -d '{
    "website_name":"Test",
    "target_url":"https://example.com",
    "anchor_text":"example",
    "source_url":"https://iana.org/domains/example"
  }'
```

---

## ⚠️ Common First-Time Issues

### Issue 1: "Database connection failed"
```bash
# Check database is running
sqlplus username/password@hostname:port/service

# Test Python connection
python -c "import cx_Oracle; print(cx_Oracle.clientversion())"
```

### Issue 2: "cx_Oracle module not found"
```bash
# Reinstall
pip uninstall cx-Oracle
pip install cx-Oracle==8.3.0

# Check Oracle Instant Client is installed
```

### Issue 3: "Invalid API Key" or "Unauthorized"
- Make sure you copied the FULL token from login response
- Token should start with "eyJ..."
- Token expires after 24 hours - re-login if needed

### Issue 4: "Rate limit exceeded"
- Wait 1 minute
- Default: 10 requests/minute per user

---

## 🎓 Next Steps

1. **Read Full Documentation**: Check README.md
2. **Explore API**: Try all endpoints in Swagger UI
3. **Test Excel Upload**: Process batch audits
4. **Monitor Database**: Check tables in Oracle
5. **Customize**: Modify rate limits, add features

---

## 📞 Need Help?

- **Swagger UI**: http://localhost:8000/docs (Built-in API documentation)
- **ReDoc**: http://localhost:8000/redoc (Alternative documentation)
- **Health Check**: http://localhost:8000/ (Server status)
- **Database Health**: http://localhost:8000/api/v1/health

---

**You're all set! 🎉**

Start auditing backlinks like a pro!


# 100 Backlinks Audit Karne Mein Time:

Setting	Time per Record	Total Time
Fast (0.5, 1)	~3 seconds	5 minutes
Normal (1, 3)	~7 seconds	12 minutes
Safe (2, 5)	~13 seconds	22 minutes
Slow (3, 10)	~22 seconds	37 minutes


class ReportType(str, Enum):
    ERRORS_ONLY = "ERRORS_ONLY"    # Sirf errors pe email
    FULL_REPORT = "FULL_REPORT" 


2️⃣ Dashboard - 13 Naye Metrics ✅
✅ TOTAL TARGET URL
✅ TOTAL TARGET URL LIVE  
✅ TOTAL TARGET URL ERROR
✅ TOTAL SOURCE URL
✅ TOTAL SOURCE URL LIVE
✅ TOTAL SOURCE URL ERROR
✅ TOTAL CORRECT ANCHOR TEXT
✅ TOTAL WRONG ANCHOR TEXT
✅ TOTAL ERROR ANCHOR TEXT
✅ TOTAL CORRECT PLACEMENT TYPE
✅ TOTAL ERROR PLACEMENT TYPE
✅ TOTAL CORRECT LINK TYPE
✅ TOTAL ERROR LINK TYPE


/api/v1/auth/register
/api/v1/auth/login
/api/v1/audit/run
/api/v1/audit/upload-excel
/api/v1/export/excel/{session_id}
/api/v1/export/csv/{session_id}
/api/v1/export/pdf/{session_id}
/api/v1/export-range/excel
/api/v1/export-range/csv
/api/v1/export-range/pdf
/api/v1/view-range/data
/api/v1/view-range/summary
/api/v1/view-range/preview
/api/v1/user/history
/api/v1/stats/dashboard

{
  "email": "rohitkhemani29@gmail.com",
  "password": "Rohitkhemani29"
}