# 🔗 Backlink Audit API - Enhanced Version

Multi-user cloud-based backlink auditing system with JWT authentication, Excel upload, and comprehensive reporting.

## 🚀 Features

### Core Functionality
- ✅ **JWT Authentication** - Secure token-based login system
- ✅ **User Registration** - Password hashing with bcrypt
- ✅ **Single Audit** - Check individual backlinks
- ✅ **Batch Processing** - Upload Excel files (up to 100 rows)
- ✅ **Multiple Export Formats** - Excel, CSV, PDF downloads
- ✅ **Rate Limiting** - Prevent abuse (10 requests/minute)
- ✅ **User Dashboard** - Statistics and history tracking
- ✅ **Oracle Database** - Enterprise-grade data storage

### Audit Capabilities
- URL status verification (source & target)
- Backlink existence detection
- Anchor text validation
- Link type analysis (DoFollow/NoFollow)
- Placement detection (Header, Footer, Main Content, etc.)
- Country detection from IP
- Client information tracking
- Cost tracking

---

## 📋 Prerequisites

```bash
Python 3.8+
Oracle Database 11g/12c/19c/21c
Oracle Instant Client (for cx_Oracle)
```

---

## 🛠️ Installation

### 1. Clone Repository
```bash
git clone <your-repo-url>
cd backlink-audit-api
```

### 2. Create Virtual Environment
```bash
python -m venv venv

# Windows
venv\Scripts\activate

# Linux/Mac
source venv/bin/activate
```

### 3. Install Dependencies
```bash
pip install -r requirements.txt
```

### 4. Setup Oracle Instant Client

**Windows:**
```bash
# Download from: https://www.oracle.com/database/technologies/instant-client/downloads.html
# Extract to: C:\oracle\instantclient_19_x
# Add to PATH environment variable
```

**Linux:**
```bash
sudo apt-get install libaio1
wget https://download.oracle.com/otn_software/linux/instantclient/instantclient-basic-linux.x64-19.x.x.x.zip
unzip instantclient-basic-linux.x64-19.x.x.x.zip
sudo mv instantclient_19_x /opt/oracle/
echo /opt/oracle/instantclient_19_x > /etc/ld.so.conf.d/oracle-instantclient.conf
sudo ldconfig
```

### 5. Configure Environment Variables

Create `.env` file in project root:

```bash
# Copy from .env.example
cp .env.example .env

# Edit with your credentials
nano .env
```

**Important**: Update these values:
- `DB_USERNAME` - Your Oracle username
- `DB_PASSWORD` - Your Oracle password
- `DB_HOSTNAME` - Database server IP
- `JWT_SECRET_KEY` - Generate new secret: `openssl rand -hex 32`

### 6. Setup Database

Run the SQL schema script:

```bash
# Connect to Oracle SQL*Plus or SQL Developer
sqlplus username/password@hostname:port/service_name

# Run schema file
@database_schema.sql
```

---

## 🚀 Running the Application

### Development Mode
```bash
python main.py
```

### Production Mode (using Gunicorn)
```bash
pip install gunicorn
gunicorn main:app --workers 4 --worker-class uvicorn.workers.UvicornWorker --bind 0.0.0.0:8000
```

### Using Docker (Optional)
```bash
docker build -t backlink-api .
docker run -p 8000:8000 --env-file .env backlink-api
```

---

## 📚 API Documentation

Once server is running, access:

- **Swagger UI**: http://localhost:8000/docs
- **ReDoc**: http://localhost:8000/redoc

---

## 🔐 API Endpoints

### Authentication

#### Register User
```http
POST /api/v1/auth/register
Content-Type: application/json

{
  "email": "user@example.com",
  "password": "SecurePass123",
  "full_name": "John Doe"
}
```

#### Login
```http
POST /api/v1/auth/login
Content-Type: application/json

{
  "email": "user@example.com",
  "password": "SecurePass123"
}

Response:
{
  "access_token": "eyJhbGciOiJIUzI1NiIs...",
  "token_type": "bearer",
  "expires_in": 86400,
  "user_email": "user@example.com",
  "user_name": "John Doe"
}
```

### Audit Operations

#### Single Audit
```http
POST /api/v1/audit/run
Authorization: Bearer <your_token>
Content-Type: application/json

{
  "website_name": "Tech Blog",
  "target_url": "https://example.com/product",
  "anchor_text": "best software",
  "source_url": "https://blog.com/review",
  "client_name": "ABC Corp",
  "client_email": "client@abc.com",
  "cost_paid": 150.00
}
```

#### Excel Upload (Batch Audit)
```http
POST /api/v1/audit/upload-excel
Authorization: Bearer <your_token>
Content-Type: multipart/form-data

file: <excel_file>
```

**Excel Format:**

| S.No | Date | website_name | target_url | anchor_text | source_url | client_name | Client_Email | Client_Website | IFCost_Paid | Verified_by |
|------|------|--------------|------------|-------------|------------|-------------|--------------|----------------|-------------|-------------|
| 1 | 2025-10-27 | Tech Blog | https://... | best tools | https://... | ABC Corp | abc@mail.com | https://... | 150.00 | John |

S.No	Date	website_name	target_url	anchor_text	source_url	client_name	Client_Email	Client_Website	IFCost_Paid	Verified_by

#### Download Results
```http
GET /api/v1/export/excel/{session_id}
Authorization: Bearer <your_token>

GET /api/v1/export/csv/{session_id}
Authorization: Bearer <your_token>

GET /api/v1/export/pdf/{session_id}
Authorization: Bearer <your_token>
```

### User Data

#### Get Audit History
```http
GET /api/v1/user/history?limit=20
Authorization: Bearer <your_token>
```

#### Get Dashboard Stats
```http
GET /api/v1/stats/dashboard
Authorization: Bearer <your_token>
```

---

## 🎨 Frontend Integration Guide

### 1. User Registration Screen

```javascript
// React Example
const registerUser = async (email, password, fullName) => {
  const response = await fetch('http://localhost:8000/api/v1/auth/register', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ email, password, full_name: fullName })
  });
  return await response.json();
};
```

### 2. Login Screen

```javascript
const loginUser = async (email, password) => {
  const response = await fetch('http://localhost:8000/api/v1/auth/login', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ email, password })
  });
  
  const data = await response.json();
  
  // Store token in localStorage
  localStorage.setItem('auth_token', data.access_token);
  localStorage.setItem('user_email', data.user_email);
  
  return data;
};
```

### 3. Excel Upload Screen

```javascript
const uploadExcel = async (file) => {
  const token = localStorage.getItem('auth_token');
  const formData = new FormData();
  formData.append('file', file);
  
  const response = await fetch('http://localhost:8000/api/v1/audit/upload-excel', {
    method: 'POST',
    headers: {
      'Authorization': `Bearer ${token}`
    },
    body: formData
  });
  
  return await response.json();
};
```

### 4. Download Results

```javascript
const downloadExcel = async (sessionId) => {
  const token = localStorage.getItem('auth_token');
  
  const response = await fetch(
    `http://localhost:8000/api/v1/export/excel/${sessionId}`,
    {
      headers: { 'Authorization': `Bearer ${token}` }
    }
  );
  
  const blob = await response.blob();
  const url = window.URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `audit_results_${sessionId}.xlsx`;
  a.click();
};
```

---

## 🔒 Security Best Practices

### Production Deployment Checklist

1. **Environment Variables**
   ```bash
   # Generate strong JWT secret
   openssl rand -hex 32
   
   # Never commit .env file
   echo ".env" >> .gitignore
   ```

2. **Database Security**
   - Use strong database passwords
   - Enable SSL/TLS for database connections
   - Restrict database access by IP
   - Regular backups

3. **API Security**
   - Set `DEBUG_MODE=False` in production
   - Configure proper CORS origins
   - Use HTTPS (SSL/TLS)
   - Implement API key rotation
   - Monitor rate limits

4. **Password Policy**
   - Minimum 8 characters
   - At least 1 uppercase, 1 lowercase, 1 digit
   - Password hashing with bcrypt (cost factor 12)

5. **Token Management**
   - JWT tokens expire after 24 hours (configurable)
   - Implement token refresh mechanism
   - Store tokens securely in frontend (httpOnly cookies recommended)

---

## 📊 Database Schema Overview

```
T_USERS_AUTH
├── USER_AUTH_KID (PK)
├── USER_EMAIL (Unique)
├── USER_PASSWORD_HASH
├── USER_FULLNAME
├── USER_ACTIVE
└── USER_CREATED_DATE

T_BACKLINKSINPUT
├── BACKLINKSINPUT_KID (PK)
├── BACKLINKSINPUT_DATE
├── BACKLINKSINPUT_TIME
├── BACKLINKSINPUT_WEBSITENAME
├── BACKLINKSINPUT_TARGET_URL
├── BACKLINKSINPUT_ANCHORTEXT
├── BACKLINKSINPUT_SOURCEURL
├── BACKLINKSINPUT_CREATEDBY
├── BACKLINKSINPUT_CREATEDDATE
├── BACKLINKSINPUT_CLIENTNAME
├── BACKLINKSINPUT_CLIENTEMAIL
├── BACKLINKSINPUT_CLIENTWEBSITE
├── BACKLINKSINPUT_COSTPAID
└── BACKLINKSINPUT_VERIFIEDBY

T_BACKLINKSAUDITOUTPUT
├── BACKLINKSAUDITOUTPUT_KID (PK)
├── BL_AUDIT_INPUT_KID (FK)
├── BL_AUDIT_OUT_DATE
├── BL_AUDIT_OUT_TIME
├── BL_AUDIT_OUT_SOURCE_STATUS
├── BL_AUDIT_OUT_TARGET_STATUS
├── BL_AUDIT_OUT_LINK_STATUS
├── BL_AUDIT_OUT_PLACEMENT_TYPE
├── BL_AUDIT_OUT_ANCHOR_EXPECTED
├── BL_AUDIT_OUT_ANCHOR_CORRECT
├── BL_AUDIT_OUT_ACTUAL_ANCHOR
├── BL_AUDIT_OUT_LINKTYPE
├── BL_AUDIT_OUT_COUNTRY
└── BL_AUDIT_OUT_VERIFIED_BY

T_USER (Activity Log)
├── USER_KID (PK)
├── USER_BACKLINKSINPUTKID (FK)
├── USER_BACKLINKSAUDITOUTPUTKID (FK)
├── BL_ACTIVITY_USERID
├── BL_ACTIVITY_TYPE
└── BL_ACTIVITY_TIMESTAMP

T_BACKLINKSERRORLOG
├── BACKLINKSERRORLOG_KID (PK)
├── BL_ERRORLOG_INPUTKID (FK)
├── BACKLINKSERRORLOG_SOURCEURL
├── BACKLINKSERRORLOG_TARGETURL
├── BACKLINKSERRORLOG_ERRORTYPE
├── BACKLINKSERRORLOG_ERRORMESSAGE
├── BACKLINKSERRORLOG_ERRORDETAILS
├── BACKLINKSERRORLOG_CHECKSTEP
├── BACKLINKSERRORLOG_TIMESTAMP
└── BACKLINKSERRORLOG_RESOLVED
```

---

## 🧪 Testing

### Manual Testing

1. **Register User**
```bash
curl -X POST http://localhost:8000/api/v1/auth/register \
  -H "Content-Type: application/json" \
  -d '{"email":"test@example.com","password":"Test@123","full_name":"Test User"}'
```

2. **Login**
```bash
curl -X POST http://localhost:8000/api/v1/auth/login \
  -H "Content-Type: application/json" \
  -d '{"email":"test@example.com","password":"Test@123"}'
```

3. **Run Audit (with token)**
```bash
curl -X POST http://localhost:8000/api/v1/audit/run \
  -H "Authorization: Bearer YOUR_TOKEN_HERE" \
  -H "Content-Type: application/json" \
  -d '{
    "website_name":"Tech Blog",
    "target_url":"https://example.com",
    "anchor_text":"example",
    "source_url":"https://techblog.com"
  }'
```

### Unit Testing (TODO)
```bash
# Install pytest
pip install pytest pytest-asyncio

# Run tests
pytest tests/
```

---

## 🐛 Troubleshooting

### Common Issues

#### 1. **cx_Oracle: DPI-1047: Cannot locate Oracle Client library**

**Solution:**
- Install Oracle Instant Client
- Add to system PATH
- Restart terminal/IDE

**Windows:**
```cmd
set PATH=C:\oracle\instantclient_19_x;%PATH%
```

**Linux:**
```bash
export LD_LIBRARY_PATH=/opt/oracle/instantclient_19_x:$LD_LIBRARY_PATH
```

#### 2. **Database Connection Failed**

**Check:**
```python
# Test connection
import cx_Oracle
dsn = cx_Oracle.makedsn('192.168.0.2', '1521', service_name='db11g1')
conn = cx_Oracle.connect(user='rohit', password='rohit', dsn=dsn)
print("Connected!")
```

#### 3. **JWT Token Invalid**

**Solution:**
- Check if token is expired
- Verify JWT_SECRET_KEY in .env matches
- Re-login to get new token

#### 4. **Rate Limit Exceeded**

**Solution:**
- Wait 1 minute before retrying
- Increase rate limit in .env (not recommended for production)
- Contact admin for increased quota

#### 5. **Excel Upload Fails**

**Check:**
- File size < 10MB
- File format: .xlsx, .xls, or .csv
- Required columns present
- No special characters in URLs

---

## 📈 Performance Optimization

### For Large-Scale Deployments

1. **Database Connection Pooling**
```python
# Add to main.py
from cx_Oracle import SessionPool

pool = SessionPool(
    user=DB_CONFIG['username'],
    password=DB_CONFIG['password'],
    dsn=dsn,
    min=2,
    max=10,
    increment=1
)
```

2. **Async Processing**
```python
# Use background tasks for batch processing
from fastapi import BackgroundTasks

@app.post("/api/v1/audit/batch-async")
async def batch_audit_async(
    file: UploadFile,
    background_tasks: BackgroundTasks
):
    background_tasks.add_task(process_excel_async, file)
    return {"message": "Processing started"}
```

3. **Caching**
```python
# Install redis
pip install redis

# Add caching for frequently accessed data
from redis import Redis
cache = Redis(host='localhost', port=6379, db=0)
```

4. **Load Balancing**
```bash
# Use Nginx as reverse proxy
upstream backlink_api {
    server 127.0.0.1:8000;
    server 127.0.0.1:8001;
    server 127.0.0.1:8002;
}
```

---

## 📝 Monitoring & Logging

### Setup Logging

```python
# Configure in main.py
import logging
from logging.handlers import RotatingFileHandler

handler = RotatingFileHandler(
    'backlink_api.log',
    maxBytes=10485760,  # 10MB
    backupCount=5
)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[handler, logging.StreamHandler()]
)
```

### Monitor Database

```sql
-- Active sessions
SELECT username, status, COUNT(*) 
FROM v$session 
GROUP BY username, status;

-- Table sizes
SELECT table_name, num_rows 
FROM user_tables 
WHERE table_name LIKE 'T_%';

-- Recent errors
SELECT * FROM T_BACKLINKSERRORLOG 
WHERE BACKLINKSERRORLOG_RESOLVED = 'N'
ORDER BY BACKLINKSERRORLOG_TIMESTAMP DESC
FETCH FIRST 10 ROWS ONLY;
```

---

## 🤝 Contributing

1. Fork the repository
2. Create feature branch (`git checkout -b feature/AmazingFeature`)
3. Commit changes (`git commit -m 'Add some AmazingFeature'`)
4. Push to branch (`git push origin feature/AmazingFeature`)
5. Open Pull Request

---

## 📄 License

This project is licensed under the MIT License.

---

## 👨‍💻 Support

For issues, questions, or contributions:
- Email: support@yourdomain.com
- GitHub Issues: [Create an issue](https://github.com/yourrepo/issues)

---

## 🎯 Roadmap

### Version 2.1 (Planned)
- [ ] WebSocket support for real-time audit progress
- [ ] Email notifications for batch completion
- [ ] Advanced filtering and search
- [ ] API usage analytics dashboard
- [ ] Multi-language support

### Version 2.2 (Future)
- [ ] AI-powered backlink quality scoring
- [ ] Automated backlink monitoring (scheduled audits)
- [ ] Mobile app (React Native)
- [ ] Third-party integrations (Ahrefs, SEMrush)

---

## 📚 Additional Resources

- [FastAPI Documentation](https://fastapi.tiangolo.com/)
- [Oracle cx_Oracle Guide](https://cx-oracle.readthedocs.io/)
- [JWT Best Practices](https://jwt.io/introduction)
- [Python Security Guide](https://python.readthedocs.io/en/stable/library/security_warnings.html)

---

**Made with ❤️ for SEO professionals**