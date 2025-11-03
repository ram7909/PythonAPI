"""
Backlink Audit FastAPI Web Application - COMPLETE VERSION
Multi-user cloud-based backlink auditing system with Oracle DB
Features: JWT Auth, Excel Upload, Rate Limiting, PDF Export
"""

from fastapi import FastAPI, HTTPException, Depends, Security, status, UploadFile, File, BackgroundTasks, Request
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, FileResponse
from pydantic import BaseModel, Field, EmailStr, validator
from typing import Optional, Dict, Any, List
from datetime import datetime, timedelta
import requests
from bs4 import BeautifulSoup
from urllib.parse import urlparse
import time
import cx_Oracle
import traceback
import logging
from contextlib import asynccontextmanager
import os
from dotenv import load_dotenv
import jwt
from passlib.context import CryptContext
import pandas as pd
import io
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import secrets
from typing import Optional, Dict, Any, List, Set
import uuid
from threading import Thread
from enum import Enum
from reportlab.lib.pagesizes import landscape, A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import Paragraph
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
import re
from urllib.parse import urljoin
from slowapi import Limiter, _rate_limit_exceeded_handler
from slowapi.util import get_remote_address
from slowapi.errors import RateLimitExceeded
import hashlib

# Load environment variables
load_dotenv()

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# =============================================================================
# CONFIGURATION
# =============================================================================

# Oracle Database Configuration (from .env)
DB_CONFIG = {
    "username": os.getenv("DB_USERNAME", "rohi"),
    "password": os.getenv("DB_PASSWORD", "roh"),
    "hostname": os.getenv("DB_HOSTNAME", "192"),
    "port": os.getenv("DB_PORT", "1521"),
    "service_name": os.getenv("DB_SERVICE_NAME", "d")
}

#ROHIT 02

# Email Configuration (from .env)
SUPER_ADMIN_EMAILS = os.getenv("SUPER_ADMIN_EMAILS", "admin@company.com").split(',')
SMTP_HOST = os.getenv("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SMTP_USERNAME = os.getenv("SMTP_USERNAME", "")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "")
SMTP_FROM_EMAIL = os.getenv("SMTP_FROM_EMAIL", "noreply@company.com")
SMTP_FROM_NAME = os.getenv("SMTP_FROM_NAME", "Backlink Audit System")

#KHEMANI 02

# JWT Configuration
SECRET_KEY = os.getenv("JWT_SECRET_KEY", "your-super-secret-jwt-key-change-in-production")
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = int(os.getenv("JWT_EXPIRE_MINUTES", "1440"))  # 24 hours

# Password hashing
pwd_context = CryptContext(schemes=["bcrypt"], deprecated="auto")

# Rate Limiter
limiter = Limiter(key_func=get_remote_address)

# Excel Upload Configuration
MAX_FILE_SIZE_MB = int(os.getenv("MAX_EXCEL_SIZE_MB", "10"))
ALLOWED_EXTENSIONS = {'.xlsx', '.xls', '.csv'}

# Export cache (in production, use Redis)
_export_cache = {}

#ROHIT 01

# Task storage for async processing
task_storage = {}
active_tasks: Set[str] = set()

# KHEMANI 01

# =============================================================================
# PYDANTIC MODELS
# =============================================================================

class UserRegistration(BaseModel):
    """User registration model"""
    email: EmailStr = Field(..., description="User email address")
    password: str = Field(..., min_length=8, description="Password (min 8 characters)")
    full_name: str = Field(..., min_length=2, max_length=200, description="Full name")
    
    @validator('password')
    def validate_password(cls, v):
        if not re.search(r'[A-Z]', v):
            raise ValueError('Password must contain at least one uppercase letter')
        if not re.search(r'[a-z]', v):
            raise ValueError('Password must contain at least one lowercase letter')
        if not re.search(r'[0-9]', v):
            raise ValueError('Password must contain at least one digit')
        return v
    
    class Config:
        json_schema_extra = {
            "example": {
                "email": "user@example.com",
                "password": "SecurePass123",
                "full_name": "John Doe"
            }
        }


class UserLogin(BaseModel):
    """User login model"""
    email: EmailStr
    password: str
    
    class Config:
        json_schema_extra = {
            "example": {
                "email": "rohitkhemani29@gmail.com",
                "password": "Rohitkhemani29"
            }
        }


class Token(BaseModel):
    """JWT Token response"""
    access_token: str
    token_type: str
    expires_in: int
    user_email: str
    user_name: str


class BacklinkAuditRequest(BaseModel):
    """Input model for single backlink audit request"""
    website_name: str = Field(..., description="Website name", max_length=500)
    target_url: str = Field(..., description="URL of the target page")
    anchor_text: str = Field(..., description="Expected anchor text", max_length=1000)
    source_url: str = Field(..., description="Source URL where backlink should exist")
    date: Optional[str] = Field(None, description="Date in YYYY-MM-DD format")
    client_name: Optional[str] = Field(None, max_length=200)
    client_email: Optional[str] = Field(None, max_length=200)
    client_website: Optional[str] = Field(None, max_length=500)
    cost_paid: Optional[float] = Field(None, ge=0)
    verified_by: Optional[str] = Field(None, max_length=200)
    
    @validator('target_url', 'source_url', 'client_website')
    def validate_url(cls, v):
        if v and not v.startswith(('http://', 'https://')):
            raise ValueError('URL must start with http:// or https://')
        return v
    
    class Config:
        json_schema_extra = {
            "example": {
                "website_name": "Example Tech Blog",
                "target_url": "https://example.com/product-page",
                "anchor_text": "best software tools",
                "source_url": "https://techblog.com/article/software-review",
                "date": "2025-10-17",
                "client_name": "ABC Corp",
                "client_email": "client@abc.com",
                "client_website": "https://abc.com",
                "cost_paid": 150.00,
                "verified_by": "John Smith"
            }
        }


class ExcelUploadResponse(BaseModel):
    """Response model for Excel upload"""
    success: bool
    message: str
    total_rows: int
    processed: int
    successful: int
    failed: int
    results: List[Dict[str, Any]]
    session_id: str


class AuditResponse(BaseModel):
    """Response model for audit results"""
    success: bool
    message: str
    data: Optional[Dict[str, Any]] = None
    audit_summary: Optional[Dict[str, Any]] = None
    error: Optional[str] = None

#ROHIT 01
class TaskStatus(str, Enum):
    """Enum for task status"""
    PENDING = "pending"
    RUNNING = "running"
    COMPLETED = "completed"
    FAILED = "failed"
    CANCELLED = "cancelled"


class UserProfileResponse(BaseModel):
    """User profile response model"""
    success: bool
    user_info: Dict[str, Any]
    statistics: Dict[str, Any]


class ChangePasswordRequest(BaseModel):
    """Change password request model"""
    old_password: str = Field(..., min_length=8)
    new_password: str = Field(..., min_length=8)
    
    @validator('new_password')
    def validate_password(cls, v):
        if not re.search(r'[A-Z]', v):
            raise ValueError('Password must contain at least one uppercase letter')
        if not re.search(r'[a-z]', v):
            raise ValueError('Password must contain at least one lowercase letter')
        if not re.search(r'[0-9]', v):
            raise ValueError('Password must contain at least one digit')
        return v


class TaskStatusResponse(BaseModel):
    """Task status response model"""
    success: bool
    task_id: str
    status: str
    progress: Optional[int] = None
    message: str
    session_id: Optional[str] = None
    results: Optional[List[Dict[str, Any]]] = None
    error: Optional[str] = None

#KHEMANI 01

#ROHIT 02

class ForgotPasswordRequest(BaseModel):
    """Forgot password request model"""
    email: EmailStr
    
    class Config:
        json_schema_extra = {
            "example": {
                "email": "user@example.com"
            }
        }


class VerifyOTPRequest(BaseModel):
    """Verify OTP request model"""
    email: EmailStr
    otp: str = Field(..., min_length=6, max_length=6, description="6-digit OTP")
    
    @validator('otp')
    def validate_otp(cls, v):
        if not v.isdigit():
            raise ValueError('OTP must contain only digits')
        if len(v) != 6:
            raise ValueError('OTP must be exactly 6 digits')
        return v
    
    class Config:
        json_schema_extra = {
            "example": {
                "email": "user@example.com",
                "otp": "123456"
            }
        }

class ResetPasswordRequest(BaseModel):
    """Reset password with OTP model"""
    email: EmailStr
    otp: str = Field(..., min_length=6, max_length=6, description="6-digit OTP")
    new_password: str = Field(..., min_length=8, description="New password")
    
    @validator('otp')
    def validate_otp(cls, v):
        if not v.isdigit():
            raise ValueError('OTP must contain only digits')
        if len(v) != 6:
            raise ValueError('OTP must be exactly 6 digits')
        return v
    
    @validator('new_password')
    def validate_password(cls, v):
        if not re.search(r'[A-Z]', v):
            raise ValueError('Password must contain at least one uppercase letter')
        if not re.search(r'[a-z]', v):
            raise ValueError('Password must contain at least one lowercase letter')
        if not re.search(r'[0-9]', v):
            raise ValueError('Password must contain at least one digit')
        return v
    
class AdminResetPasswordRequest(BaseModel):
    """Admin reset user password request model"""
    user_email: EmailStr = Field(..., description="Email of user to reset password")
    new_password: str = Field(..., min_length=8, description="New password")
    confirm_password: str = Field(..., min_length=8, description="Confirm new password")
    
    @validator('new_password')
    def validate_password(cls, v):
        if not re.search(r'[A-Z]', v):
            raise ValueError('Password must contain at least one uppercase letter')
        if not re.search(r'[a-z]', v):
            raise ValueError('Password must contain at least one lowercase letter')
        if not re.search(r'[0-9]', v):
            raise ValueError('Password must contain at least one digit')
        return v
    
    @validator('confirm_password')
    def passwords_match(cls, v, values):
        if 'new_password' in values and v != values['new_password']:
            raise ValueError('Passwords do not match')
        return v
    
    class Config:
        json_schema_extra = {
            "example": {
                "user_email": "user@example.com",
                "new_password": "NewSecurePass123",
                "confirm_password": "NewSecurePass123"
            }
        }

    class Config:
        json_schema_extra = {
            "example": {
                "email": "user@example.com",
                "otp": "123456",
                "new_password": "NewSecurePass123"
            }
        }

def send_email(to_email: str, subject: str, body: str) -> bool:
    """Send email using SMTP"""
    try:
        message = MIMEMultipart()
        message['From'] = f"{SMTP_FROM_NAME} <{SMTP_FROM_EMAIL}>"
        message['To'] = to_email
        message['Subject'] = subject
        
        message.attach(MIMEText(body, 'html'))
        
        server = smtplib.SMTP(SMTP_HOST, SMTP_PORT)
        server.starttls()
        server.login(SMTP_USERNAME, SMTP_PASSWORD)
        server.send_message(message)
        server.quit()
        
        logger.info(f"✓ Email sent to {to_email}")
        return True
        
    except Exception as e:
        logger.error(f"✗ Email send failed: {str(e)}")
        return False


def generate_otp() -> str:
    """Generate 6-digit OTP"""
    return ''.join([str(secrets.randbelow(10)) for _ in range(6)])


def send_forgot_password_otp_email(user_email: str, user_name: str, otp: str) -> bool:
    """Send OTP to all Super Admins for password reset approval"""
    
    subject = f"🔐 Password Reset OTP - {user_email}"
    
    body = f"""
    <html>
    <body style="font-family: Arial, sans-serif; padding: 20px; background-color: #f4f4f4;">
        <div style="max-width: 600px; margin: 0 auto; background-color: white; padding: 30px; border-radius: 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1);">
            
            <h2 style="color: #366092; border-bottom: 3px solid #366092; padding-bottom: 10px;">
                🔐 Password Reset Request
            </h2>
            
            <p style="font-size: 16px; color: #333;">
                A user has requested to reset their password:
            </p>
            
            <div style="background-color: #f8f9fa; padding: 20px; border-left: 4px solid #366092; margin: 20px 0;">
                <p style="margin: 5px 0;"><strong>👤 User Email:</strong> <span style="color: #366092;">{user_email}</span></p>
                <p style="margin: 5px 0;"><strong>📝 Full Name:</strong> {user_name}</p>
                <p style="margin: 5px 0;"><strong>🕐 Request Time:</strong> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
            </div>
            
            <div style="background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); padding: 30px; text-align: center; border-radius: 8px; margin: 30px 0;">
                <p style="color: white; font-size: 14px; margin: 0 0 10px 0; text-transform: uppercase; letter-spacing: 2px;">
                    One-Time Password (OTP)
                </p>
                <h1 style="color: white; font-size: 48px; margin: 10px 0; letter-spacing: 8px; font-family: 'Courier New', monospace;">
                    {otp}
                </h1>
                <p style="color: #e0e0e0; font-size: 12px; margin: 10px 0 0 0;">
                    ⏰ Valid for 24 hours only
                </p>
            </div>
            
            <div style="background-color: #fff3cd; border: 1px solid #ffc107; padding: 15px; border-radius: 5px; margin: 20px 0;">
                <p style="margin: 0; color: #856404; font-size: 14px;">
                    ⚠️ <strong>Important:</strong> Please share this OTP with the user only after verifying their identity.
                </p>
            </div>
            
            <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid #ddd;">
                <p style="color: #666; font-size: 13px; margin: 5px 0;">
                    🔒 This OTP is confidential and should not be shared publicly.
                </p>
                <p style="color: #666; font-size: 13px; margin: 5px 0;">
                    📧 If you did not authorize this request, please contact the IT department immediately.
                </p>
            </div>
            
            <hr style="margin-top: 30px; border: none; border-top: 1px solid #ddd;">
            
            <p style="color: #999; font-size: 12px; text-align: center; margin-top: 20px;">
                This is an automated message from <strong>Backlink Audit System</strong><br>
                Please do not reply to this email
            </p>
        </div>
    </body>
    </html>
    """
    
    success_count = 0
    failed_emails = []
    
    for admin_email in SUPER_ADMIN_EMAILS:
        admin_email = admin_email.strip()
        if send_email(admin_email, subject, body):
            success_count += 1
            logger.info(f"✓ OTP sent to admin: {admin_email}")
        else:
            failed_emails.append(admin_email)
            logger.error(f"✗ Failed to send OTP to: {admin_email}")
    
    if failed_emails:
        logger.warning(f"Failed to send OTP to: {', '.join(failed_emails)}")
    
    return success_count > 0

#KHEMANI 02

# =============================================================================
# AUTHENTICATION UTILITIES
# =============================================================================

def hash_password(password: str) -> str:
    """Hash password using bcrypt"""
    return pwd_context.hash(password)


def verify_password(plain_password: str, hashed_password: str) -> bool:
    """Verify password against hash"""
    return pwd_context.verify(plain_password, hashed_password)


def create_access_token(data: dict, expires_delta: Optional[timedelta] = None) -> str:
    """Create JWT access token"""
    to_encode = data.copy()
    if expires_delta:
        expire = datetime.utcnow() + expires_delta
    else:
        expire = datetime.utcnow() + timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)
    
    to_encode.update({"exp": expire})
    encoded_jwt = jwt.encode(to_encode, SECRET_KEY, algorithm=ALGORITHM)
    return encoded_jwt


def decode_access_token(token: str) -> Dict[str, Any]:
    """Decode and validate JWT token"""
    try:
        payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        return payload
    except jwt.ExpiredSignatureError:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Token has expired"
        )
    except jwt.JWTError:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Could not validate credentials"
        )


# Security dependency
security = HTTPBearer()

async def get_current_user(credentials: HTTPAuthorizationCredentials = Security(security)) -> Dict[str, Any]:
    """Validate JWT token and return user info"""
    token = credentials.credentials
    payload = decode_access_token(token)
    
    if not payload.get("sub"):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Invalid authentication credentials"
        )
    
    return payload


# =============================================================================
# ORACLE DATABASE MANAGER
# =============================================================================

class OracleDBManager:
    """Enhanced Oracle Database Manager with user activity tracking"""
    
    def __init__(self, username: str, password: str, hostname: str, port: str, service_name: str):
        self.username = username
        self.password = password
        self.hostname = hostname
        self.port = port
        self.service_name = service_name
        self.connection = None
        self.cursor = None
    
    def connect(self) -> bool:
        """Establish Oracle database connection"""
        try:
            dsn = cx_Oracle.makedsn(self.hostname, self.port, service_name=self.service_name)
            self.connection = cx_Oracle.connect(
                user=self.username, 
                password=self.password, 
                dsn=dsn,
                encoding="UTF-8"
            )
            self.cursor = self.connection.cursor()
            logger.info("✓ Oracle Database connected successfully!")
            return True
        except Exception as e:
            logger.error(f"✗ Database connection failed: {str(e)}")
            raise HTTPException(
                status_code=status.HTTP_503_SERVICE_UNAVAILABLE,
                detail=f"Database connection failed: {str(e)}"
            )
    
    def disconnect(self):
        """Close database connection"""
        try:
            if self.cursor:
                self.cursor.close()
            if self.connection:
                self.connection.close()
            logger.info("✓ Database disconnected")
        except Exception as e:
            logger.error(f"Error disconnecting: {str(e)}")
    
    def generate_and_save_otp(self, user_email: str) -> Optional[str]:
        """Generate 6-digit OTP and save in database (valid for 24 hours)"""
        try:
            otp = generate_otp()
            otp_hash = hash_password(otp)
            expiry_time = datetime.now() + timedelta(hours=24)
        
            update_query = """
                UPDATE T_USERS_AUTH 
                SET PASSWORD_RESET_TOKEN = :1,
                    PASSWORD_RESET_EXPIRY = :2,
                    USER_MODIFIED_DATE = :3
                WHERE USER_EMAIL = :4
            """
        
            self.cursor.execute(update_query, [
                otp_hash,
                expiry_time,
                datetime.now(),
                user_email
            ])
        
            self.connection.commit()
            logger.info(f"✓ OTP generated for: {user_email} (expires: {expiry_time.strftime('%Y-%m-%d %H:%M:%S')})")
        
            return otp
        
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error generating OTP: {str(e)}")
            return None
    
    def verify_otp(self, user_email: str, otp: str) -> bool:
        """Verify OTP and check if it's still valid"""
        try:
            query = """
                SELECT PASSWORD_RESET_TOKEN, PASSWORD_RESET_EXPIRY 
                FROM T_USERS_AUTH
                WHERE USER_EMAIL = :1 AND USER_ACTIVE = 'Y'
            """
            
            self.cursor.execute(query, [user_email])
            result = self.cursor.fetchone()
            
            if not result:
                logger.warning(f"✗ User not found: {user_email}")
                return False
            
            stored_otp_hash, expiry_time = result
            
            if not stored_otp_hash or not expiry_time:
                logger.warning(f"✗ No OTP found for: {user_email}")
                return False
            
            if datetime.now() > expiry_time:
                logger.warning(f"✗ OTP expired for: {user_email}")
                return False
            
            if not verify_password(otp, stored_otp_hash):
                logger.warning(f"✗ Invalid OTP for: {user_email}")
                return False
            
            logger.info(f"✓ OTP verified successfully for: {user_email}")
            return True
            
        except Exception as e:
            logger.error(f"✗ Error verifying OTP: {str(e)}")
            return False
    
    def reset_password_with_otp(self, user_email: str, new_password_hash: str) -> bool:
        """Reset password after OTP verification and clear OTP"""
        try:
            update_query = """
                UPDATE T_USERS_AUTH 
                SET USER_PASSWORD_HASH = :1,
                    PASSWORD_RESET_TOKEN = NULL,
                    PASSWORD_RESET_EXPIRY = NULL,
                    USER_MODIFIED_DATE = :2
                WHERE USER_EMAIL = :3
            """
            
            self.cursor.execute(update_query, [
                new_password_hash,
                datetime.now(),
                user_email
            ])
            
            self.connection.commit()
            logger.info(f"✓ Password reset successfully for: {user_email}")
            return True
            
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error resetting password: {str(e)}")
            return False
    
    def get_users_registered_by_admin(self, admin_kid: int) -> List[Dict[str, Any]]:
        """Get all users registered by this super admin"""
        try:
            query = """
                SELECT 
                    USER_AUTH_KID,
                    USER_EMAIL,
                    USER_FULLNAME,
                    USER_CREATED_DATE,
                    USER_ACTIVE
                FROM T_USERS_AUTH
                WHERE REGISTERED_BY = :1
                ORDER BY USER_CREATED_DATE DESC
            """
            
            self.cursor.execute(query, [admin_kid])
            rows = self.cursor.fetchall()
            
            users = []
            for row in rows:
                users.append({
                    "user_kid": row[0],
                    "email": row[1],
                    "full_name": row[2],
                    "created_date": row[3].isoformat() if row[3] else None,
                    "is_active": row[4] == 'Y'
                })
            
            return users
            
        except Exception as e:
            logger.error(f"✗ Error fetching registered users: {str(e)}")
            return []
    
    def register_user(self, email: str, password_hash: str, full_name: str, registered_by_kid: int) -> int:
        """Register new user (only by Super Admin)"""
        try:
            self.cursor.execute(
                "SELECT COUNT(*) FROM T_USERS_AUTH WHERE USER_EMAIL = :1",
                 [email]
            )
            if self.cursor.fetchone()[0] > 0:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Email already registered"
                )
        
            insert_query = """
                INSERT INTO T_USERS_AUTH 
                (USER_EMAIL, USER_PASSWORD_HASH, USER_FULLNAME, 
                USER_ROLE, USER_ACTIVE, USER_CREATED_DATE, REGISTERED_BY)
                VALUES (:1, :2, :3, :4, :5, :6, :7)
                RETURNING USER_AUTH_KID INTO :8
            """
        
            user_kid_var = self.cursor.var(cx_Oracle.NUMBER)
        
            self.cursor.execute(insert_query, [
               email,
               password_hash,
               full_name,
               'USER',
               'Y',
               datetime.now(),
               registered_by_kid,
               user_kid_var
            ])
        
            self.connection.commit()
            user_kid = int(user_kid_var.getvalue()[0])
            logger.info(f"✓ User registered with KID: {user_kid} by Super Admin KID: {registered_by_kid}")
            return user_kid
        
        except HTTPException:
            raise
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error registering user: {str(e)}")
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail=f"User registration failed: {str(e)}"
            )
    
    def authenticate_user(self, email: str, password: str) -> Optional[Dict[str, Any]]:
        """Authenticate user - handles both SUPER_ADMIN (plain) and USER (hashed)"""
        try:
            query = """
                SELECT USER_AUTH_KID, USER_EMAIL, USER_PASSWORD_HASH, 
                       USER_FULLNAME, USER_ACTIVE, USER_ROLE
                FROM T_USERS_AUTH
                WHERE USER_EMAIL = :1
             """
        
            self.cursor.execute(query, [email])
            result = self.cursor.fetchone()
        
            if not result:
               return None
        
            user_kid, user_email, password_hash, full_name, is_active, user_role = result
        
            if is_active != 'Y':
               raise HTTPException(
                   status_code=status.HTTP_403_FORBIDDEN,
                   detail="User account is inactive"
                )
        
            # SUPER ADMIN: PLAIN TEXT PASSWORD COMPARISON
            if user_role == 'SUPER_ADMIN':
                if password != password_hash:
                    return None
        
            # NORMAL USER: HASHED PASSWORD VERIFICATION
            else:
                if not verify_password(password, password_hash):
                    return None
        
            return {
                "user_kid": user_kid,
                "email": user_email,
                "full_name": full_name,
                "role": user_role
            }
        
        except HTTPException:
            raise
        except Exception as e:
            logger.error(f"✗ Error authenticating user: {str(e)}")
            return None
    
    def insert_backlink_input(self, data: BacklinkAuditRequest, user_email: str) -> int:
        """Insert backlink input record with all new columns"""
        try:
            insert_query = """
                INSERT INTO T_BACKLINKSINPUT 
                (BACKLINKSINPUT_DATE, BACKLINKSINPUT_TIME, BACKLINKSINPUT_WEBSITENAME, 
                 BACKLINKSINPUT_TARGET_URL, BACKLINKSINPUT_ANCHORTEXT, 
                 BACKLINKSINPUT_SOURCEURL, BACKLINKSINPUT_CREATEDBY,
                 BACKLINKSINPUT_CREATEDDATE, BACKLINKSINPUT_CLIENTNAME,
                 BACKLINKSINPUT_CLIENTEMAIL, BACKLINKSINPUT_CLIENTWEBSITE,
                 BACKLINKSINPUT_COSTPAID, BACKLINKSINPUT_VERIFIEDBY)
                VALUES (:1, :2, :3, :4, :5, :6, :7, :8, :9, :10, :11, :12, :13)
                RETURNING BACKLINKSINPUT_KID INTO :14
            """
            
            record_id_var = self.cursor.var(cx_Oracle.NUMBER)
            current_date = data.date if data.date else datetime.now().strftime('%Y-%m-%d')
            current_time = datetime.now().strftime('%H:%M:%S')
            
            self.cursor.execute(insert_query, [
                current_date,
                current_time,
                data.website_name[:500],
                data.target_url[:2000],
                data.anchor_text[:1000],
                data.source_url[:2000],
                user_email[:100],
                datetime.now(),
                data.client_name[:200] if data.client_name else None,
                data.client_email[:200] if data.client_email else None,
                data.client_website[:500] if data.client_website else None,
                data.cost_paid,
                data.verified_by[:200] if data.verified_by else None,
                record_id_var
            ])

            self.connection.commit()
            input_kid = int(record_id_var.getvalue()[0])
            logger.info(f"✓ Input record inserted with KID: {input_kid}")
            return input_kid
            
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error inserting input data: {str(e)}")
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail=f"Failed to insert input data: {str(e)}"
            )

    def insert_audit_output(self, audit_data: Dict[str, Any]) -> int:
        """Insert audit output record"""
        try:
            insert_query = """
                INSERT INTO T_BACKLINKSAUDITOUTPUT (
                    BL_AUDIT_INPUT_KID, BL_AUDIT_OUT_DATE, BL_AUDIT_OUT_TIME,
                    BL_AUDIT_OUT_SOURCE_STATUS, BL_AUDIT_OUT_TARGET_STATUS,
                    BL_AUDIT_OUT_LINK_STATUS, BL_AUDIT_OUT_PLACEMENT_TYPE,
                    BL_AUDIT_OUT_ANCHOR_EXPECTED, BL_AUDIT_OUT_ANCHOR_CORRECT,
                    BL_AUDIT_OUT_ACTUAL_ANCHOR, BL_AUDIT_OUT_LINKTYPE,
                    BL_AUDIT_OUT_COUNTRY, BL_AUDIT_OUT_VERIFIED_BY
                ) VALUES (
                    :1, :2, :3, :4, :5, :6, :7, :8, :9, :10, :11, :12, :13
                )
                RETURNING BACKLINKSAUDITOUTPUT_KID INTO :14
            """
            
            output_kid_var = self.cursor.var(cx_Oracle.NUMBER)
            
            self.cursor.execute(insert_query, [
                audit_data['input_record_id'],
                audit_data['audit_date'],
                audit_data['audit_time'],
                audit_data['source_status'][:500],
                audit_data['target_status'][:500],
                audit_data['backlink_status'][:500],
                audit_data['placement_type'][:500],
                audit_data['expected_anchor'][:1000],
                audit_data['anchor_correct'][:10],
                audit_data['actual_anchor'][:2000],
                audit_data['link_type'][:100],
                audit_data['country'][:200],
                audit_data['verified_by'][:100],
                output_kid_var
            ])
            
            self.connection.commit()
            output_kid = int(output_kid_var.getvalue()[0])
            logger.info(f"✓ Audit output inserted with KID: {output_kid}")
            return output_kid
            
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error inserting audit output: {str(e)}")
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail=f"Failed to insert audit output: {str(e)}"
            )

    def log_user_activity(self, input_kid: int, user_email: str, activity_type: str, 
                          output_kid: Optional[int] = None) -> int:
        """Log user activity in T_USER table"""
        try:
            insert_query = """
                INSERT INTO T_USER (
                    USER_BACKLINKSINPUTKID, USER_BACKLINKSAUDITOUTPUTKID,
                    BL_ACTIVITY_USERID, BL_ACTIVITY_TYPE, BL_ACTIVITY_TIMESTAMP
                ) VALUES (:1, :2, :3, :4, :5)
                RETURNING USER_KID INTO :6
            """
            
            user_kid_var = self.cursor.var(cx_Oracle.NUMBER)
            
            self.cursor.execute(insert_query, [
                input_kid,
                output_kid,
                user_email[:100],
                activity_type,
                datetime.now(),
                user_kid_var
            ])
            
            self.connection.commit()
            user_kid = int(user_kid_var.getvalue()[0])
            logger.info(f"✓ Activity logged - USER_KID: {user_kid}")
            return user_kid
            
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error logging activity: {str(e)}")
            return -1
    
    def save_session_metadata(self, session_id: str, user_email: str, 
                              total_rows: int, successful: int, failed: int) -> int:
        """Save session metadata to T_SESSION_METADATA table"""
        try:
            insert_query = """
                INSERT INTO T_SESSION_METADATA (
                    SESSION_ID, SESSION_USER_EMAIL, SESSION_CREATED_DATE,
                    SESSION_TOTAL_ROWS, SESSION_SUCCESSFUL, SESSION_FAILED,
                    SESSION_STATUS
                ) VALUES (:1, :2, :3, :4, :5, :6, :7)
                RETURNING SESSION_KID INTO :8
            """
            
            session_kid_var = self.cursor.var(cx_Oracle.NUMBER)
            
            self.cursor.execute(insert_query, [
                session_id,
                user_email[:100],
                datetime.now(),
                total_rows,
                successful,
                failed,
                'COMPLETED',
                session_kid_var
            ])
            
            self.connection.commit()
            session_kid = int(session_kid_var.getvalue()[0])
            logger.info(f"✓ Session metadata saved with KID: {session_kid}")
            return session_kid
            
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error saving session metadata: {str(e)}")
            return -1

    def get_user_profile(self, user_email: str) -> Optional[Dict[str, Any]]:
        """Get user profile with statistics"""
        try:
            query = """
                SELECT USER_AUTH_KID, USER_EMAIL, USER_FULLNAME, 
                       USER_CREATED_DATE, USER_ACTIVE
                FROM T_USERS_AUTH
                WHERE USER_EMAIL = :1
            """
            
            self.cursor.execute(query, [user_email])
            result = self.cursor.fetchone()
            
            if not result:
                return None
            
            user_kid, email, full_name, created_date, is_active = result
            
            self.cursor.execute("""
                SELECT COUNT(*) FROM T_USER 
                WHERE BL_ACTIVITY_USERID = :1
            """, [user_email])
            total_audits = self.cursor.fetchone()[0] or 0
            
            self.cursor.execute("""
                SELECT COUNT(*) FROM T_USER 
                WHERE BL_ACTIVITY_USERID = :1 
                AND TRUNC(BL_ACTIVITY_TIMESTAMP) = TRUNC(SYSDATE)
            """, [user_email])
            today_audits = self.cursor.fetchone()[0] or 0
            
            return {
                "user_kid": user_kid,
                "email": email,
                "full_name": full_name,
                "created_date": created_date.isoformat() if created_date else None,
                "is_active": is_active == 'Y',
                "total_audits": total_audits,
                "today_audits": today_audits
            }
            
        except Exception as e:
            logger.error(f"✗ Error fetching user profile: {str(e)}")
            return None

    def update_user_password(self, user_email: str, new_password_hash: str) -> bool:
        """Update user password"""
        try:
            update_query = """
                UPDATE T_USERS_AUTH 
                SET USER_PASSWORD_HASH = :1,
                    USER_MODIFIED_DATE = :2
                WHERE USER_EMAIL = :3
            """
            
            self.cursor.execute(update_query, [
                new_password_hash,
                datetime.now(),
                user_email
            ])
            
            self.connection.commit()
            logger.info(f"✓ Password updated for user: {user_email}")
            return True
            
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error updating password: {str(e)}")
            return False

    def delete_session_data(self, session_id: str, user_email: str) -> bool:
        """Delete session metadata"""
        try:
            update_query = """
                UPDATE T_SESSION_METADATA 
                SET SESSION_STATUS = 'DELETED',
                    SESSION_DELETED_DATE = :1
                WHERE SESSION_ID = :2 
                AND SESSION_USER_EMAIL = :3
            """
            
            self.cursor.execute(update_query, [
                datetime.now(),
                session_id,
                user_email
            ])
            
            self.connection.commit()
            logger.info(f"✓ Session deleted: {session_id}")
            return True
            
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error deleting session: {str(e)}")
            return False

    def invalidate_user_token(self, user_email: str) -> bool:
        """Mark user as logged out"""
        try:
            update_query = """
                UPDATE T_USERS_AUTH 
                SET USER_LAST_LOGOUT = :1
                WHERE USER_EMAIL = :2
            """
            
            self.cursor.execute(update_query, [
                datetime.now(),
                user_email
            ])
            
            self.connection.commit()
            return True
            
        except Exception as e:
            self.connection.rollback()
            logger.error(f"✗ Error logging out user: {str(e)}")
            return False
        
        # KHEMANI 01
# =============================================================================
# BACKLINK AUDIT FUNCTIONS
# =============================================================================

def check_url_status(url: str) -> tuple:
    """Check if URL is accessible"""
    try:
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
        response = requests.get(url, headers=headers, timeout=15, allow_redirects=True)
        status_code = response.status_code
        
        status_messages = {
            200: "✓ LIVE & Working",
            404: "✗ 404 - Page Not Found",
            403: "✗ 403 - Access Forbidden",
            410: "✗ 410 - Page Permanently Removed",
            500: "✗ 500 - Server Error",
            503: "✗ 503 - Service Unavailable"
        }
        
        is_live = status_code == 200
        message = status_messages.get(status_code, f"✗ {status_code} - Unusual Status")
        
        return is_live, status_code, message
            
    except requests.exceptions.Timeout:
        return False, 0, "✗ Timeout - Page didn't respond"
    except requests.exceptions.ConnectionError:
        return False, 0, "✗ Connection Error - Cannot reach"
    except Exception as e:
        return False, 0, f"✗ Error: {str(e)[:40]}"


def check_if_backlink_exists(source_url: str, target_url: str) -> tuple:
    """Check if backlink exists on source page"""
    try:
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
        response = requests.get(source_url, headers=headers, timeout=15)
        
        if response.status_code != 200:
            return False, f"Source page error: {response.status_code}", "", None
        
        soup = BeautifulSoup(response.content, 'html.parser')
        target_clean = target_url.replace('http://', '').replace('https://', '').strip().rstrip('/')
        all_links = soup.find_all('a', href=True)
        
        found_anchors = []
        for link in all_links:
            href = link.get('href', '')
            href_clean = href.replace('http://', '').replace('https://', '').strip().rstrip('/')
            
            if target_clean in href_clean or href_clean in target_clean:
                anchor_text = link.get_text(strip=True)
                if anchor_text:
                    found_anchors.append(anchor_text)
        
        if found_anchors:
            return True, "✓ Backlink EXISTS", " | ".join(found_anchors[:3]), soup
        else:
            return False, "✗ Backlink NOT FOUND", "", soup
        
    except Exception as e:
        return False, f"Error: {str(e)[:40]}", "", None


def detect_placement_type(source_url: str, target_url: str, soup=None) -> str:
    """Detect where backlink is placed on the page"""
    try:
        parsed_url = urlparse(source_url)
        path = parsed_url.path.lower().strip('/')
        
        if not path or path in ['index.html', 'index.php']:
            page_type = "Homepage"
        elif any(keyword in path for keyword in ['blog', 'news', 'article', 'post']):
            page_type = "Blog/Article Page"
        else:
            page_type = "Inner Page"
        
        if soup:
            target_clean = target_url.replace('http://', '').replace('https://', '').strip().rstrip('/')
            all_links = soup.find_all('a', href=True)
            link_element = None
            
            for link in all_links:
                href = link.get('href', '')
                href_clean = href.replace('http://', '').replace('https://', '').strip().rstrip('/')
                
                if target_clean in href_clean or href_clean in target_clean:
                    link_element = link
                    break
            
            if link_element:
                parent = link_element.parent
                section_type = None
                
                for _ in range(10):
                    if not parent:
                        break
                    
                    parent_class = ' '.join(parent.get('class', [])).lower()
                    parent_id = parent.get('id', '').lower()
                    parent_tag = parent.name.lower()
                    combined = f"{parent_class} {parent_id} {parent_tag}"
                    
                    if any(kw in combined for kw in ['footer', 'bottom', 'foot']):
                        section_type = "Footer"
                        break
                    elif any(kw in combined for kw in ['sidebar', 'side-bar', 'widget', 'aside']):
                        section_type = "Sidebar"
                        break
                    elif any(kw in combined for kw in ['main', 'content', 'article', 'post-content']):
                        section_type = "Main Content"
                        break
                    elif any(kw in combined for kw in ['header', 'nav', 'menu', 'top']):
                        section_type = "Header/Navigation"
                        break
                    
                    parent = parent.parent
                
                if section_type:
                    return f"{page_type} - {section_type}"
        
        return page_type
        
    except Exception:
        return "Unknown"


# Global cache dictionary
html_cache = {}

def check_anchor_text(source_url: str, target_url: str, expected_anchor: str) -> tuple:
    """
    Verify anchor text correctness with EXACT matching and smart caching
    Returns: (is_correct: bool, actual_anchor: str)
    """
    try:
        # Validate URLs
        if not source_url or not target_url or not source_url.startswith('http'):
            return False, ""
        
        # Step 1: Check cache or download HTML
        if source_url in html_cache:
            # Use cached HTML ⚡
            html_content = html_cache[source_url]
        else:
            # Download fresh HTML
            headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
            response = requests.get(source_url, headers=headers, timeout=15)
            
            if response.status_code != 200:
                return False, ""
            
            # Save to cache for future use
            html_content = response.content
            html_cache[source_url] = html_content
        
        # Step 2: Parse HTML
        soup = BeautifulSoup(html_content, 'html.parser')
        all_links = soup.find_all('a', href=True)
        
        # Step 3: Normalize target URL for EXACT matching
        target_normalized = target_url.replace('http://', '').replace('https://', '').strip().rstrip('/')
        
        # Step 4: Collect ALL matching anchors for this target URL
        found_anchors = []
        
        for link in all_links:
            href = link.get('href', '')
            
            # Handle relative URLs
            if href.startswith('/'):
                href = urljoin(source_url, href)
            
            # Normalize href for EXACT comparison
            href_normalized = href.replace('http://', '').replace('https://', '').strip().rstrip('/')
            
            # ✅ EXACT URL MATCH
            if target_normalized == href_normalized:
                actual_anchor = link.get_text(strip=True)
                if actual_anchor:  # Only add non-empty anchors
                    found_anchors.append(actual_anchor)
        
        # Step 5: No links found
        if not found_anchors:
            return False, ""
        
        # Step 6: If no expected anchor provided, return first found
        if not expected_anchor or expected_anchor.strip() == "":
            return True, found_anchors[0]
        
        # Step 7: Check if expected anchor matches ANY of the found anchors
        expected_lower = expected_anchor.strip().lower()
        for actual_anchor in found_anchors:
            if expected_lower == actual_anchor.strip().lower():
                return True, actual_anchor  # ✅ Perfect match!
        
        # Step 8: No match found - return all found anchors separated by " | "
        return False, " | ".join(found_anchors)
        
    except Exception as e:
        return False, ""

def check_link_type(source_url: str, target_url: str) -> str:
    """Check if link is dofollow or nofollow"""
    try:
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
        response = requests.get(source_url, headers=headers, timeout=15)
        soup = BeautifulSoup(response.content, 'html.parser')
        
        meta_robots = soup.find('meta', {'name': 'robots'})
        if meta_robots and 'nofollow' in meta_robots.get('content', '').lower():
            return "NoFollow"
        
        target_clean = target_url.replace('http://', '').replace('https://', '').strip().rstrip('/')
        all_links = soup.find_all('a', href=True)
        
        for link in all_links:
            href = link.get('href', '')
            href_clean = href.replace('http://', '').replace('https://', '').strip().rstrip('/')
            
            if target_clean in href_clean or href_clean in target_clean:
                rel = link.get('rel', [])
                if 'nofollow' in rel or 'nofollow' in str(rel).lower():
                    return "NoFollow"
                return "DoFollow"
        
        return "DoFollow"
    except:
        return "Unknown"


def get_country_from_ip(url: str) -> str:
    """Detect country from IP/domain"""
    try:
        domain = urlparse(url).netloc.replace('www.', '')
        
        try:
            import socket
            ip = socket.gethostbyname(domain)
            response = requests.get(f'https://ipapi.co/{ip}/json/', timeout=5)
            data = response.json()
            country = data.get('country_name', 'Unknown')
            if country and country != 'Unknown':
                return country
        except:
            pass
        
        country_map = {
            '.in': 'India', '.uk': 'United Kingdom', '.co.uk': 'United Kingdom',
            '.au': 'Australia', '.com.au': 'Australia', '.ca': 'Canada',
            '.de': 'Germany', '.fr': 'France', '.jp': 'Japan',
            '.cn': 'China', '.br': 'Brazil', '.ru': 'Russia', '.us': 'USA'
        }
        
        domain_lower = domain.lower()
        for ext, country in country_map.items():
            if domain_lower.endswith(ext):
                return country
        
        return "Unknown"
            
    except Exception:
        return "Unknown"


# =============================================================================
# CORE AUDIT PROCESS
# =============================================================================

def process_single_backlink_audit(
    request_data: BacklinkAuditRequest, 
    db_manager: OracleDBManager,
    user_email: str
) -> Dict[str, Any]:
    """Main audit processing function"""
    
    logger.info(f"Starting audit for user: {user_email}")
    
    input_kid = None
    audit_output_kid = None
    
    try:
        # STEP 1: Insert input data
        logger.info("[1/8] Inserting input data...")
        input_kid = db_manager.insert_backlink_input(request_data, user_email)
        
        # STEP 2: Check source URL
        logger.info("[2/8] Checking source URL...")
        source_is_live, source_code, source_status = check_url_status(request_data.source_url)
        time.sleep(1)
        
        # STEP 3: Check target URL
        logger.info("[3/8] Checking target URL...")
        target_is_live, target_code, target_status = check_url_status(request_data.target_url)
        time.sleep(1)
        
        # STEP 4: Check backlink existence
        soup_object = None
        if source_is_live:
            logger.info("[4/8] Checking backlink existence...")
            backlink_found, backlink_status, found_anchors, soup_object = check_if_backlink_exists(
                request_data.source_url, 
                request_data.target_url
            )
            time.sleep(1)
        else:
            backlink_found = False
            backlink_status = "N/A (Source not accessible)"
            found_anchors = ""
        
        # STEP 5: Detect placement
        if source_is_live and backlink_found:
            logger.info("[5/8] Detecting placement type...")
            placement_type = detect_placement_type(
                request_data.source_url, 
                request_data.target_url, 
                soup_object
            )
        else:
            placement_type = "N/A"
        
        # STEP 6: Verify anchor text
        if source_is_live and backlink_found:
            logger.info("[6/8] Verifying anchor text...")
            is_correct, actual_anchor = check_anchor_text(
                request_data.source_url,
                request_data.target_url,
                request_data.anchor_text
            )
            anchor_status = "YES" if is_correct else "NO"
            actual_anchor_column = "" if is_correct else actual_anchor
            time.sleep(1)
        else:
            anchor_status = "N/A"
            actual_anchor_column = "Cannot verify"
        
        # STEP 7: Check link type
        if source_is_live and backlink_found:
            logger.info("[7/8] Checking link type...")
            link_type = check_link_type(request_data.source_url, request_data.target_url)
            time.sleep(1)
        else:
            link_type = "N/A"
        
        # Detect country
        country = get_country_from_ip(request_data.source_url)
        
        # STEP 8: Save audit output
        logger.info("[8/8] Saving audit output...")
        audit_data = {
            'input_record_id': input_kid,
            'audit_date': datetime.now().strftime('%Y-%m-%d'),
            'audit_time': datetime.now().strftime('%H:%M:%S'),
            'source_status': source_status,
            'target_status': target_status,
            'backlink_status': backlink_status,
            'placement_type': placement_type,
            'expected_anchor': request_data.anchor_text,
            'anchor_correct': anchor_status,
            'actual_anchor': actual_anchor_column,
            'link_type': link_type,
            'country': country,
            'verified_by': f'{user_email}'
        }
        
        audit_output_kid = db_manager.insert_audit_output(audit_data)
        
        # Log user activity
        db_manager.log_user_activity(input_kid, user_email, 'AUDIT_COMPLETE', audit_output_kid)
        
        logger.info("✓ Audit completed successfully!")
        
        # Prepare response
        return {
            "success": True,
            "message": "Backlink audit completed successfully",
            "data": {
                "input_record_id": input_kid,
                "audit_output_id": audit_output_kid
            },
            "audit_summary": {
                "website_name": request_data.website_name,
                "source_url": request_data.source_url,
                "target_url": request_data.target_url,
                "source_status": source_status,
                "target_status": target_status,
                "backlink_found": backlink_found,
                "backlink_status": backlink_status,
                "placement_type": placement_type,
                "anchor_text_correct": anchor_status,
                "expected_anchor": request_data.anchor_text,
                "actual_anchor": actual_anchor_column,
                "link_type": link_type,
                "country": country,
                "client_name": request_data.client_name,
                "client_email": request_data.client_email,
                "cost_paid": request_data.cost_paid,
                "audit_timestamp": datetime.now().isoformat()
            }
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"✗ Audit process error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Audit process failed: {str(e)}"
        )


# =============================================================================
# EXCEL PROCESSING UTILITIES
# =============================================================================

def validate_excel_file(file: UploadFile) -> bool:
    """Validate uploaded Excel file"""
    file_ext = os.path.splitext(file.filename)[1].lower()
    if file_ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Invalid file format. Allowed: {', '.join(ALLOWED_EXTENSIONS)}"
        )
    return True


def parse_excel_file(file_content: bytes, filename: str) -> pd.DataFrame:
    """Parse Excel file and return DataFrame"""
    try:
        file_ext = os.path.splitext(filename)[1].lower()
        
        if file_ext == '.csv':
            df = pd.read_csv(io.BytesIO(file_content))
        else:
            df = pd.read_excel(io.BytesIO(file_content))
        
        # Validate required columns
        required_columns = ['website_name', 'target_url', 'anchor_text', 'source_url']
        missing_columns = [col for col in required_columns if col not in df.columns]
        
        if missing_columns:
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail=f"Missing required columns: {', '.join(missing_columns)}"
            )
        
        df.columns = df.columns.str.strip()
        df = df.fillna('')
        
        return df
        
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Failed to parse Excel file: {str(e)}"
        )


def create_excel_output(results: List[Dict[str, Any]]) -> bytes:
    """Create Excel file from results with formatting"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Audit Results"
    
    headers = [
        "S.No", "Date", "Website Name", "Target URL", "Source URL",
        "Anchor Text", "Source Status", "Target Status", "Backlink Status",
        "Placement Type", "Anchor Correct", "Actual Anchor", "Link Type",
        "Country", "Client Name", "Client Email", "Cost Paid", "Verified By"
    ]
    
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    for idx, result in enumerate(results, 2):
        summary = result.get('audit_summary', {})
        ws.cell(row=idx, column=1, value=idx-1)
        ws.cell(row=idx, column=2, value=summary.get('audit_timestamp', '')[:10])
        ws.cell(row=idx, column=3, value=summary.get('website_name', ''))
        ws.cell(row=idx, column=4, value=summary.get('target_url', ''))
        ws.cell(row=idx, column=5, value=summary.get('source_url', ''))
        ws.cell(row=idx, column=6, value=summary.get('expected_anchor', ''))
        ws.cell(row=idx, column=7, value=summary.get('source_status', ''))
        ws.cell(row=idx, column=8, value=summary.get('target_status', ''))
        ws.cell(row=idx, column=9, value=summary.get('backlink_status', ''))
        ws.cell(row=idx, column=10, value=summary.get('placement_type', ''))
        ws.cell(row=idx, column=11, value=summary.get('anchor_text_correct', ''))
        ws.cell(row=idx, column=12, value=summary.get('actual_anchor', ''))
        ws.cell(row=idx, column=13, value=summary.get('link_type', ''))
        ws.cell(row=idx, column=14, value=summary.get('country', ''))
        ws.cell(row=idx, column=15, value=summary.get('client_name', ''))
        ws.cell(row=idx, column=16, value=summary.get('client_email', ''))
        ws.cell(row=idx, column=17, value=summary.get('cost_paid', ''))
        ws.cell(row=idx, column=18, value=summary.get('verified_by', ''))
    
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    excel_buffer = io.BytesIO()
    wb.save(excel_buffer)
    excel_buffer.seek(0)
    
    return excel_buffer.getvalue()


def create_csv_output(results: List[Dict[str, Any]]) -> bytes:
    """Create CSV file from results"""
    data = []
    for idx, result in enumerate(results, 1):
        summary = result.get('audit_summary', {})
        data.append({
            "S.No": idx,
            "Date": summary.get('audit_timestamp', '')[:10],
            "Website Name": summary.get('website_name', ''),
            "Target URL": summary.get('target_url', ''),
            "Source URL": summary.get('source_url', ''),
            "Anchor Text": summary.get('expected_anchor', ''),
            "Source Status": summary.get('source_status', ''),
            "Target Status": summary.get('target_status', ''),
            "Backlink Status": summary.get('backlink_status', ''),
            "Placement Type": summary.get('placement_type', ''),
            "Anchor Correct": summary.get('anchor_text_correct', ''),
            "Actual Anchor": summary.get('actual_anchor', ''),
            "Link Type": summary.get('link_type', ''),
            "Country": summary.get('country', ''),
            "Client Name": summary.get('client_name', ''),
            "Cost Paid": summary.get('cost_paid', ''),
        })
    
    df = pd.DataFrame(data)
    csv_buffer = io.StringIO()
    df.to_csv(csv_buffer, index=False)
    csv_buffer.seek(0)
    
    return csv_buffer.getvalue().encode('utf-8')


def create_pdf_output(results: List[Dict[str, Any]]) -> bytes:
    """Create comprehensive PDF file from results with text wrapping + AUDIT DATE"""
    pdf_buffer = io.BytesIO()
    # Use LANDSCAPE mode for wider columns
    doc = SimpleDocTemplate(pdf_buffer, pagesize=landscape(A4), topMargin=20, bottomMargin=20)
    elements = []
    styles = getSampleStyleSheet()
    
    # Title
    title = Paragraph("<b>Backlink Audit Report</b>", styles['Title'])
    elements.append(title)
    elements.append(Spacer(1, 12))
    
    # Summary
    summary_text = f"<b>Total Audits:</b> {len(results)} | <b>Generated:</b> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    summary = Paragraph(summary_text, styles['Normal'])
    elements.append(summary)
    elements.append(Spacer(1, 12))
    
    # Custom style for wrapped text
    wrap_style = ParagraphStyle(
        'wrap',
        parent=styles['Normal'],
        fontSize=6,
        leading=7,
        wordWrap='CJK'
    )
    
    # Table headers (✅ DATE COLUMN ADDED)
    table_data = [[
        Paragraph('<b>#</b>', styles['Normal']),
        Paragraph('<b>Date</b>', styles['Normal']),  # ✅ NEW COLUMN
        Paragraph('<b>Target URL</b>', styles['Normal']),
        Paragraph('<b>Source URL</b>', styles['Normal']),
        Paragraph('<b>Source Status</b>', styles['Normal']),
        Paragraph('<b>Target Status</b>', styles['Normal']),
        Paragraph('<b>Backlink Status</b>', styles['Normal']),
        Paragraph('<b>Anchor Text</b>', styles['Normal']),
        Paragraph('<b>Placement</b>', styles['Normal']),
        Paragraph('<b>Link Type</b>', styles['Normal'])
    ]]
    
    # Add data rows with text wrapping
    #AAGAR PDF MAI LIMIT LGA NA HO TOO LIKE FIRST 50 ROWS HE PRINT KARE GA TOO results[:50], 1 KR DO 
    # Add data rows with text wrapping (✅ DATE COLUMN ADDED)
    for idx, result in enumerate(results, 1):
        summary = result.get('audit_summary', {})
        audit_date = summary.get('audit_timestamp', '')[:10] if summary.get('audit_timestamp') else ''  # ✅ EXTRACT DATE
        
        table_data.append([
            Paragraph(str(idx), wrap_style),
            Paragraph(audit_date, wrap_style),  # ✅ NEW DATE COLUMN
            Paragraph(summary.get('target_url', '')[:60], wrap_style),
            Paragraph(summary.get('source_url', '')[:60], wrap_style),
            Paragraph(summary.get('source_status', '')[:20], wrap_style),
            Paragraph(summary.get('target_status', '')[:20], wrap_style),
            Paragraph(summary.get('backlink_status', '')[:20], wrap_style),
            Paragraph(summary.get('expected_anchor', '')[:30], wrap_style),
            Paragraph(summary.get('placement_type', '')[:25], wrap_style),
            Paragraph(summary.get('link_type', ''), wrap_style)
        ])
    
    # Column widths optimized for landscape A4 (✅ ADJUSTED FOR DATE COLUMN)
    col_widths = [25, 55, 100, 100, 65, 65, 65, 80, 80, 55]  # Total = ~690
    table = Table(table_data, colWidths=col_widths, repeatRows=1)
    
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 7),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
        ('TOPPADDING', (0, 0), (-1, 0), 6),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4)
    ]))
    
    elements.append(table)
    
    if len(results) > 50:
        elements.append(Spacer(1, 10))
        note = Paragraph(f"<i>Note: Showing all {len(results)} results</i>", styles['Normal'])
        elements.append(note)
    
    doc.build(elements)
    pdf_buffer.seek(0)
    
    return pdf_buffer.getvalue()

def create_summary_pdf(summary_data: Dict[str, Any], user_info: Dict[str, Any], filter_info: Dict[str, Any]) -> bytes:
    """Create PDF report for summary statistics with user details"""
    pdf_buffer = io.BytesIO()
    doc = SimpleDocTemplate(pdf_buffer, pagesize=A4, topMargin=30, bottomMargin=30)
    elements = []
    styles = getSampleStyleSheet()
    
    # Title
    title = Paragraph("<b>Backlink Audit Summary Report</b>", styles['Title'])
    elements.append(title)
    elements.append(Spacer(1, 20))
    
    # User Information
    user_text = f"""
    <b>User Details:</b><br/>
    <b>Name:</b> {user_info.get('name', 'N/A')}<br/>
    <b>Email:</b> {user_info.get('email', 'N/A')}<br/>
    <b>Report Generated:</b> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
    """
    user_para = Paragraph(user_text, styles['Normal'])
    elements.append(user_para)
    elements.append(Spacer(1, 15))
    
    # Filter Information
    if filter_info.get('filter_applied'):
        filter_text = f"<b>Date Range:</b> {filter_info.get('start_date', 'N/A')} to {filter_info.get('end_date', 'N/A')}"
    else:
        filter_text = "<b>Date Range:</b> All Records"
    
    filter_para = Paragraph(filter_text, styles['Normal'])
    elements.append(filter_para)
    elements.append(Spacer(1, 20))
    
    # Summary Statistics Table
    summary_table_data = [
        ['Metric', 'Count', 'Percentage'],
        ['Total Audits', str(summary_data.get('total_audits', 0)), '100%'],
        ['Backlinks Found', str(summary_data.get('backlinks_found', 0)), f"{summary_data.get('success_rate', 0)}%"],
        ['Backlinks Missing', str(summary_data.get('backlinks_missing', 0)), f"{100 - summary_data.get('success_rate', 0):.1f}%"],
        ['Source URLs Live', str(summary_data.get('source_live_count', 0)), ''],
        ['Target URLs Live', str(summary_data.get('target_live_count', 0)), ''],
        ['Correct Anchor Text', str(summary_data.get('anchor_correct_count', 0)), ''],
        ['Wrong Anchor Text', str(summary_data.get('anchor_wrong_count', 0)), ''],
        ['DoFollow Links', str(summary_data.get('dofollow_links', 0)), ''],
        ['NoFollow Links', str(summary_data.get('nofollow_links', 0)), ''],
        ['Total Cost Paid', f"${summary_data.get('total_cost_paid', 0):.2f}", ''],
    ]
    
    summary_table = Table(summary_table_data, colWidths=[250, 100, 100])
    summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
    ]))
    
    elements.append(summary_table)
    elements.append(Spacer(1, 20))
    
    # Footer
    footer = Paragraph("<i>Generated by Backlink Audit System</i>", styles['Normal'])
    elements.append(footer)
    
    doc.build(elements)
    pdf_buffer.seek(0)
    
    return pdf_buffer.getvalue()


def create_dashboard_pdf(summary_data: Dict[str, Any], user_info: Dict[str, Any], filter_info: Dict[str, Any]) -> bytes:
    """Create comprehensive dashboard PDF report with all statistics"""
    pdf_buffer = io.BytesIO()
    doc = SimpleDocTemplate(pdf_buffer, pagesize=A4, topMargin=30, bottomMargin=30, leftMargin=30, rightMargin=30)
    elements = []
    styles = getSampleStyleSheet()
    
    # Title
    title = Paragraph("<b>Dashboard Statistics Report</b>", styles['Title'])
    elements.append(title)
    elements.append(Spacer(1, 20))
    
    # User Information Box
    user_text = f"""
    <b>User Details:</b><br/>
    <b>Full Name:</b> {user_info.get('name', 'N/A')}<br/>
    <b>Email:</b> {user_info.get('email', 'N/A')}<br/>
    <b>Report Generated:</b> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
    """
    user_para = Paragraph(user_text, styles['Normal'])
    elements.append(user_para)
    elements.append(Spacer(1, 15))
    
    # Filter Information
    if filter_info.get('filter_applied'):
        filter_text = f"<b>Date Range:</b> {filter_info.get('start_date', 'N/A')} to {filter_info.get('end_date', 'N/A')}"
    else:
        filter_text = "<b>Date Range:</b> All Records"
    
    filter_para = Paragraph(filter_text, styles['Normal'])
    elements.append(filter_para)
    elements.append(Spacer(1, 20))
    
    # Section 1: Basic Audit Counts
    section1_title = Paragraph("<b>1. Basic Audit Statistics</b>", styles['Heading2'])
    elements.append(section1_title)
    elements.append(Spacer(1, 10))
    
    basic_data = [
        ['Metric', 'Count'],
        ['Total Audits', str(summary_data.get('total_audits', 0))],
        ['Today\'s Audits', str(summary_data.get('today_audits', 0))],
        ['Weekly Audits', str(summary_data.get('weekly_audits', 0))],
    ]
    
    basic_table = Table(basic_data, colWidths=[300, 150])
    basic_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
    ]))
    
    elements.append(basic_table)
    elements.append(Spacer(1, 20))
    
    # Section 2: Target URL Statistics
    section2_title = Paragraph("<b>2. Target URL Status</b>", styles['Heading2'])
    elements.append(section2_title)
    elements.append(Spacer(1, 10))
    
    target_data = [
        ['Metric', 'Count', 'Percentage'],
        ['Total Target URLs', str(summary_data.get('total_target_url', 0)), '100%'],
        ['Live Target URLs', str(summary_data.get('total_target_url_live', 0)), f"{summary_data.get('target_live_percentage', 0)}%"],
        ['Error Target URLs', str(summary_data.get('total_target_url_error', 0)), f"{100 - summary_data.get('target_live_percentage', 0):.1f}%"],
    ]
    
    target_table = Table(target_data, colWidths=[250, 100, 100])
    target_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
    ]))
    
    elements.append(target_table)
    elements.append(Spacer(1, 20))
    
    # Section 3: Source URL Statistics
    section3_title = Paragraph("<b>3. Source URL Status</b>", styles['Heading2'])
    elements.append(section3_title)
    elements.append(Spacer(1, 10))
    
    source_data = [
        ['Metric', 'Count', 'Percentage'],
        ['Total Source URLs', str(summary_data.get('total_source_url', 0)), '100%'],
        ['Live Source URLs', str(summary_data.get('total_source_url_live', 0)), f"{summary_data.get('source_live_percentage', 0)}%"],
        ['Error Source URLs', str(summary_data.get('total_source_url_error', 0)), f"{100 - summary_data.get('source_live_percentage', 0):.1f}%"],
    ]
    
    source_table = Table(source_data, colWidths=[250, 100, 100])
    source_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
    ]))
    
    elements.append(source_table)
    elements.append(Spacer(1, 20))
    
    # Section 4: Anchor Text Statistics
    section4_title = Paragraph("<b>4. Anchor Text Accuracy</b>", styles['Heading2'])
    elements.append(section4_title)
    elements.append(Spacer(1, 10))
    
    anchor_data = [
        ['Metric', 'Count', 'Percentage'],
        ['Correct Anchor Text', str(summary_data.get('total_correct_anchor_text', 0)), f"{summary_data.get('anchor_correct_percentage', 0)}%"],
        ['Wrong Anchor Text', str(summary_data.get('total_wrong_anchor_text', 0)), f"{100 - summary_data.get('anchor_correct_percentage', 0):.1f}%"],
        ['Error/N/A Anchor', str(summary_data.get('total_error_anchor_text', 0)), ''],
    ]
    
    anchor_table = Table(anchor_data, colWidths=[250, 100, 100])
    anchor_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
    ]))
    
    elements.append(anchor_table)
    elements.append(Spacer(1, 20))
    
    # Section 5: Placement & Link Type
    section5_title = Paragraph("<b>5. Placement & Link Type Analysis</b>", styles['Heading2'])
    elements.append(section5_title)
    elements.append(Spacer(1, 10))
    
    placement_data = [
        ['Metric', 'Count'],
        ['Correct Placement Type', str(summary_data.get('total_correct_placement_type', 0))],
        ['Error/Unknown Placement', str(summary_data.get('total_error_placement_type', 0))],
        ['Correct Link Type', str(summary_data.get('total_correct_link_type', 0))],
        ['Error/Unknown Link Type', str(summary_data.get('total_error_link_type', 0))],
        ['DoFollow Links', str(summary_data.get('dofollow_links', 0))],
        ['NoFollow Links', str(summary_data.get('nofollow_links', 0))],
    ]
    
    placement_table = Table(placement_data, colWidths=[300, 150])
    placement_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
    ]))
    
    elements.append(placement_table)
    elements.append(Spacer(1, 20))
    
    # Section 6: Backlink Success Rate
    section6_title = Paragraph("<b>6. Backlink Success Rate</b>", styles['Heading2'])
    elements.append(section6_title)
    elements.append(Spacer(1, 10))
    
    success_data = [
        ['Metric', 'Count', 'Percentage'],
        ['Backlinks Found', str(summary_data.get('backlinks_found', 0)), f"{summary_data.get('success_rate', 0)}%"],
        ['Backlinks Missing', str(summary_data.get('backlinks_missing', 0)), f"{100 - summary_data.get('success_rate', 0):.1f}%"],
    ]
    
    success_table = Table(success_data, colWidths=[250, 100, 100])
    success_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
    ]))
    
    elements.append(success_table)
    elements.append(Spacer(1, 20))
    
    # Section 7: Cost Summary
    section7_title = Paragraph("<b>7. Cost Summary</b>", styles['Heading2'])
    elements.append(section7_title)
    elements.append(Spacer(1, 10))
    
    cost_data = [
        ['Metric', 'Amount'],
        ['Total Cost Paid', f"${summary_data.get('total_cost_paid', 0):.2f}"],
    ]
    
    cost_table = Table(cost_data, colWidths=[300, 150])
    cost_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
    ]))
    
    elements.append(cost_table)
    elements.append(Spacer(1, 20))
    
    # Footer
    footer = Paragraph("<i>Generated by Backlink Audit System - Dashboard Report</i>", styles['Normal'])
    elements.append(footer)
    
    doc.build(elements)
    pdf_buffer.seek(0)
    
    return pdf_buffer.getvalue()

# ROHIT 01

def background_audit_processor(
    task_id: str,
    df: pd.DataFrame,
    user_email: str,
    db_config: Dict[str, str]
):
    """
    Background task to process Excel audits asynchronously with detailed progress tracking
    """
    
    try:
        # Update status to RUNNING
        task_storage[task_id]["status"] = TaskStatus.RUNNING
        task_storage[task_id]["message"] = "Processing started..."
        
        # Connect to database
        db_manager = OracleDBManager(**db_config)
        db_manager.connect()
        
        results = []
        successful = 0
        failed = 0
        
        # Process each row
        for idx, row in df.iterrows():
            # ✅ CHECK IF TASK WAS CANCELLED
            if task_id not in active_tasks:
                task_storage[task_id]["status"] = TaskStatus.CANCELLED
                task_storage[task_id]["message"] = "Task cancelled by user"
                task_storage[task_id]["progress"] = int((idx / len(df)) * 100)
                db_manager.disconnect()
                logger.info(f"Task {task_id} cancelled at row {idx+1}")
                return
            
            try:
                # Create audit request
                request_data = BacklinkAuditRequest(
                    website_name=str(row.get('website_name', '')),
                    target_url=str(row.get('target_url', '')),
                    anchor_text=str(row.get('anchor_text', '')),
                    source_url=str(row.get('source_url', '')),
                    date=str(row.get('Date', '')) if pd.notna(row.get('Date')) else None,
                    client_name=str(row.get('client_name', '')) if pd.notna(row.get('client_name')) else None,
                    client_email=str(row.get('Client_Email', '')) if pd.notna(row.get('Client_Email')) else None,
                    client_website=str(row.get('Client_Website', '')) if pd.notna(row.get('Client_Website')) else None,
                    cost_paid=float(row.get('IFCost_Paid', 0)) if pd.notna(row.get('IFCost_Paid')) else None,
                    verified_by=str(row.get('Verified_by', '')) if pd.notna(row.get('Verified_by')) else None
                )
                
                # Process audit
                result = process_single_backlink_audit(request_data, db_manager, user_email)
                
                results.append({
                    "row_number": idx + 1,
                    "status": "success",
                    **result
                })
                successful += 1
                
            except Exception as e:
                logger.error(f"Row {idx+1} failed: {str(e)}")
                results.append({
                    "row_number": idx + 1,
                    "status": "failed",
                    "error": str(e),
                    "website_name": str(row.get('website_name', ''))
                })
                failed += 1
            
            # ✅ UPDATE PROGRESS IN REAL-TIME
            processed = idx + 1
            progress = int((processed / len(df)) * 100)
            
            task_storage[task_id].update({
                "progress": progress,
                "processed": processed,
                "successful": successful,
                "failed": failed,
                "message": f"Processing row {processed}/{len(df)} - {successful} successful, {failed} failed"
            })
            
            # Add delay between requests (avoid rate limiting)
            if idx < len(df) - 1:
                time.sleep(2)
        
        # ✅ CREATE SESSION ID FOR EXPORT
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        session_id = f"{user_email}_{timestamp}_{task_id[:8]}"
        
        # Save session metadata to database
        db_manager.save_session_metadata(
            session_id=session_id,
            user_email=user_email,
            total_rows=len(df),
            successful=successful,
            failed=failed
        )
        
        # ✅ STORE RESULTS IN CACHE FOR EXPORT
        _export_cache[session_id] = results
        
        # ✅ MARK TASK AS COMPLETED
        task_storage[task_id].update({
            "status": TaskStatus.COMPLETED,
            "progress": 100,
            "message": f"Processing completed! {successful} successful, {failed} failed",
            "session_id": session_id,  # 🎯 SESSION ID FOR DOWNLOADING
            "results": results,
            "completed_at": datetime.now().isoformat()
        })
        
        # Remove from active tasks
        if task_id in active_tasks:
            active_tasks.remove(task_id)
        
        db_manager.disconnect()
        logger.info(f"✅ Task {task_id} completed successfully - Session: {session_id}")
        
    except Exception as e:
        logger.error(f"❌ Background task error: {str(e)}")
        logger.error(traceback.format_exc())
        
        task_storage[task_id].update({
            "status": TaskStatus.FAILED,
            "progress": 0,
            "message": f"Task failed: {str(e)}",
            "error": str(e),
            "failed_at": datetime.now().isoformat()
        })
        
        if task_id in active_tasks:
            active_tasks.remove(task_id)

# KHEMANI 01

# =============================================================================
# FASTAPI APPLICATION
# =============================================================================

app = FastAPI(
    title="Backlink Audit API - Enhanced",
    description="Multi-user cloud-based backlink auditing system with JWT authentication",
    version="2.0.0",
    docs_url="/docs",
    redoc_url="/redoc"
)

app.state.limiter = limiter
app.add_exception_handler(RateLimitExceeded, _rate_limit_exceeded_handler)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# =============================================================================
# API ENDPOINTS
# =============================================================================

@app.get("/" , tags=["5. Statistics & Health"])
async def root():
    """Health check endpoint"""
    return {
        "status": "online",
        "service": "Backlink Audit API Enhanced",
        "version": "2.0.0",
        "features": ["JWT Auth", "Excel Upload", "Rate Limiting", "PDF Export"],
        "timestamp": datetime.now().isoformat()
    }


@app.post("/api/v1/auth/register", response_model=Dict[str, Any], tags=["1. Authentication & Users"])
@limiter.limit("5/minute")
async def register_user(
    request: Request, 
    user_data: UserRegistration,
    current_user: Dict[str, Any] = Depends(get_current_user)  # ✅ REQUIRE LOGIN
):
    """Register new user (Super Admin only)"""
    db_manager = None
    
    try:
        # ✅ CHECK IF USER IS SUPER ADMIN
        if current_user.get('role') != 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Only Super Admin can register new users"
            )
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        password_hash = hash_password(user_data.password)
        
        user_kid = db_manager.register_user(
            email=user_data.email,
            password_hash=password_hash,
            full_name=user_data.full_name,
            registered_by_kid=current_user['user_kid']  # ✅ TRACK WHO REGISTERED
        )
        
        return {
            "success": True,
            "message": "User registered successfully by Super Admin",
            "user_id": user_kid,
            "email": user_data.email,
            "registered_by": current_user['sub'],
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Registration error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Registration failed: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.post("/api/v1/auth/login", response_model=Token, tags=["1. Authentication & Users"])
@limiter.limit("10/minute")
async def login_user(request: Request, login_data: UserLogin):
    """User login"""
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        user_data = db_manager.authenticate_user(login_data.email, login_data.password)
        
        if not user_data:
            raise HTTPException(
                status_code=status.HTTP_401_UNAUTHORIZED,
                detail="Invalid email or password"
            )
        
        token_data = {
            "sub": user_data["email"],
            "user_kid": user_data["user_kid"],
            "full_name": user_data["full_name"],
            "role": user_data["role"]  # ✅ ADD ROLE IN TOKEN
        }
        
        access_token = create_access_token(token_data)
        
        return Token(
            access_token=access_token,
            token_type="bearer",
            expires_in=ACCESS_TOKEN_EXPIRE_MINUTES * 60,
            user_email=user_data["email"],
            user_name=user_data["full_name"]
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Login error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Login failed: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.post("/api/v1/audit/run", response_model=AuditResponse, tags=["2. Run Audit (Single & Batch)"])
@limiter.limit("10/minute")
async def run_backlink_audit(
    request: Request,
    audit_request: BacklinkAuditRequest,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Run single backlink audit"""
    db_manager = None
    
    try:
        logger.info(f"=== NEW AUDIT REQUEST ===")
        logger.info(f"User: {current_user['sub']}")
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        result = process_single_backlink_audit(audit_request, db_manager, current_user['sub'])
        
        return AuditResponse(**result)
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Unexpected error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Internal server error: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.post("/api/v1/audit/upload-excel" , tags=["2. Run Audit (Single & Batch)"])
@limiter.limit("5/minute")
async def upload_excel_for_audit(
    request: Request,
    file: UploadFile = File(...),
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Upload Excel file for batch audit with real-time task tracking
    
    Returns:
    - task_id: Use this to check status or cancel task
    - Endpoints for status checking and cancellation
    """
    
    try:
        # Validate file
        validate_excel_file(file)
        
        # Read file
        file_content = await file.read()
        file_size_mb = len(file_content) / (1024 * 1024)
        
        if file_size_mb > MAX_FILE_SIZE_MB:
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail=f"File size ({file_size_mb:.2f}MB) exceeds maximum allowed ({MAX_FILE_SIZE_MB}MB)"
            )
        
        # Parse Excel
        df = parse_excel_file(file_content, file.filename)
        
        if len(df) > 100000:
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail=f"Maximum 100 rows allowed per file. Your file has {len(df)} rows."
            )
        
        # ✅ CREATE UNIQUE TASK ID
        task_id = str(uuid.uuid4())
        active_tasks.add(task_id)
        
        # ✅ INITIALIZE TASK STATUS
        task_storage[task_id] = {
            "status": TaskStatus.PENDING,
            "progress": 0,
            "total": len(df),
            "processed": 0,
            "successful": 0,
            "failed": 0,
            "message": "Task created, processing will start shortly...",
            "results": [],
            "session_id": None,
            "user_email": current_user['sub'],
            "filename": file.filename,
            "created_at": datetime.now().isoformat()
        }
        
        # ✅ START BACKGROUND PROCESSING IN SEPARATE THREAD
        thread = Thread(
            target=background_audit_processor,
            args=(task_id, df, current_user['sub'], DB_CONFIG)
        )
        thread.daemon = True
        thread.start()
        
        # ✅ RETURN TASK_ID IMMEDIATELY
        return {
            "success": True,
            "message": f"Audit task started successfully for {len(df)} rows",
            "task_id": task_id,  # 🎯 YEH TASK_ID MILEGA TURANT
            "total_rows": len(df),
            "estimated_time_minutes": max(1, len(df) * 2 // 60),  # ~2 seconds per row
            "filename": file.filename,
            "endpoints": {
                "check_status": f"/api/v1/audit/status/{task_id}",
                "cancel_task": f"/api/v1/audit/cancel/{task_id}"
            },
            "instructions": {
                "status": "Poll the status endpoint every 2-5 seconds to get progress",
                "cancel": "Call cancel endpoint if you want to stop processing",
                "download": "When status is COMPLETED, use session_id to download results"
            },
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Excel upload error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to process Excel file: {str(e)}"
        )


@app.get("/api/v1/export/excel/{session_id}" , tags=["3. Export (by Session ID)"])
async def export_excel(
    session_id: str,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Download audit results as Excel file"""
    
    results = _export_cache.get(session_id, [])
    
    if not results:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail="Export session not found or expired"
        )
    
    excel_bytes = create_excel_output(results)
    
    return StreamingResponse(
        io.BytesIO(excel_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f"attachment; filename=backlink_audit_{session_id}.xlsx"
        }
    )


@app.get("/api/v1/export/csv/{session_id}" , tags=["3. Export (by Session ID)"])
async def export_csv(
    session_id: str,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Download audit results as CSV file"""
    
    results = _export_cache.get(session_id, [])
    
    if not results:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail="Export session not found or expired"
        )
    
    csv_bytes = create_csv_output(results)
    
    return StreamingResponse(
        io.BytesIO(csv_bytes),
        media_type="text/csv",
        headers={
            "Content-Disposition": f"attachment; filename=backlink_audit_{session_id}.csv"
        }
    )


@app.get("/api/v1/export/pdf/{session_id}" , tags=["3. Export (by Session ID)"]) 
async def export_pdf(
    session_id: str,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Download audit results as PDF file"""
    
    results = _export_cache.get(session_id, [])
    
    if not results:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail="Export session not found or expired"
        )
    
    pdf_bytes = create_pdf_output(results)
    
    return StreamingResponse(
        io.BytesIO(pdf_bytes),
        media_type="application/pdf",
        headers={
            "Content-Disposition": f"attachment; filename=backlink_audit_{session_id}.pdf"
        }
    )


@app.get("/api/v1/user/history" , tags=["1. Authentication & Users"])
async def get_user_history(
    limit: Optional[int] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Get audit history for current user (✅ with TARGET_URL column)"""
    
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # If limit is None, fetch all records (no ROWNUM filter)
        if limit is None:
            query = """
                SELECT 
                    u.USER_KID,
                    u.USER_BACKLINKSINPUTKID,
                    u.BL_ACTIVITY_TIMESTAMP,
                    i.BACKLINKSINPUT_WEBSITENAME,
                    i.BACKLINKSINPUT_TARGET_URL,
                    i.BACKLINKSINPUT_SOURCEURL,
                    o.BL_AUDIT_OUT_LINK_STATUS,
                    o.BL_AUDIT_OUT_ANCHOR_CORRECT
                FROM T_USER u
                LEFT JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
                LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
                WHERE u.BL_ACTIVITY_USERID = :1
                ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
            """
            db_manager.cursor.execute(query, [current_user['sub']])
        else:
            # Use ROWNUM for limiting results
            query = """
                SELECT * FROM (
                    SELECT 
                        u.USER_KID,
                        u.USER_BACKLINKSINPUTKID,
                        u.BL_ACTIVITY_TIMESTAMP,
                        i.BACKLINKSINPUT_WEBSITENAME,
                        i.BACKLINKSINPUT_TARGET_URL,
                        i.BACKLINKSINPUT_SOURCEURL,
                        o.BL_AUDIT_OUT_LINK_STATUS,
                        o.BL_AUDIT_OUT_ANCHOR_CORRECT
                    FROM T_USER u
                    LEFT JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
                    LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
                    WHERE u.BL_ACTIVITY_USERID = :1
                    ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
                ) WHERE ROWNUM <= :2
            """
            db_manager.cursor.execute(query, [current_user['sub'], limit])
        
        columns = [col[0] for col in db_manager.cursor.description]
        rows = db_manager.cursor.fetchall()
        
        history = []
        for row in rows:
            record = dict(zip(columns, row))
            if record.get('BL_ACTIVITY_TIMESTAMP'):
                record['BL_ACTIVITY_TIMESTAMP'] = record['BL_ACTIVITY_TIMESTAMP'].isoformat()
            history.append(record)
        
        return {
            "success": True,
            "user_email": current_user['sub'],
            "total_records": len(history),
            "limit_applied": limit,
            "history": history,
            "timestamp": datetime.now().isoformat()
        }
        
    except Exception as e:
        logger.error(f"Error fetching history: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to fetch history: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

@app.get("/api/v1/user/history/download-excel" , tags=["1. Authentication & Users"])
async def download_user_history_excel(
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Download complete user history as Excel with TARGET_URL column"""
    
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # Fetch ALL history records with TARGET_URL
        query = """
            SELECT 
                u.BL_ACTIVITY_TIMESTAMP,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_LINKTYPE
            FROM T_USER u
            LEFT JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, [current_user['sub']])
        rows = db_manager.cursor.fetchall()
        
        if not rows:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No history records found"
            )
        
        # Create Excel workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Audit History"
        
        # Headers
        headers = [
            "Date & Time", "Website Name", "Target URL", "Source URL", 
            "Backlink Status", "Anchor Correct", "Source Status", 
            "Target Status", "Placement Type", "Link Type"
        ]
        
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Add data rows
        for idx, row in enumerate(rows, 2):
            ws.cell(row=idx, column=1, value=row[0].isoformat() if row[0] else "")
            ws.cell(row=idx, column=2, value=row[1] or "")
            ws.cell(row=idx, column=3, value=row[2] or "")  # ✅ TARGET URL
            ws.cell(row=idx, column=4, value=row[3] or "")
            ws.cell(row=idx, column=5, value=row[4] or "")
            ws.cell(row=idx, column=6, value=row[5] or "")
            ws.cell(row=idx, column=7, value=row[6] or "")
            ws.cell(row=idx, column=8, value=row[7] or "")
            ws.cell(row=idx, column=9, value=row[8] or "")
            ws.cell(row=idx, column=10, value=row[9] or "")
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Save to BytesIO
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        
        filename = f"user_history_{current_user['sub'].split('@')[0]}_{datetime.now().strftime('%Y%m%d')}.xlsx"
        
        return StreamingResponse(
            excel_buffer,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Download history Excel error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to download history: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

@app.get("/api/v1/stats/dashboard" , tags=["5. Statistics & Health"])
async def get_dashboard_stats(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Get comprehensive dashboard statistics for current user
    
    Parameters:
    - start_date: Filter start date (YYYY-MM-DD) - Optional
    - end_date: Filter end date (YYYY-MM-DD) - Optional
    - If no dates provided, shows ALL records
    
    Example URLs:
    - /api/v1/stats/dashboard (All records)
    - /api/v1/stats/dashboard?start_date=2025-10-01&end_date=2025-10-30
    - /api/v1/stats/dashboard?start_date=2025-10-30 (Today only if end_date not provided)
    """
    
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        user_email = current_user['sub']
        
        # Build date filter query
        date_filter = ""
        date_params = [user_email]
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:2, 'YYYY-MM-DD') AND TO_DATE(:3, 'YYYY-MM-DD')"
                    date_params.extend([start_date, end_date])
                else:
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:2, 'YYYY-MM-DD')"
                    date_params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format. Use YYYY-MM-DD"
                )
        
        # 1. TOTAL AUDITS
        query = f"""
            SELECT COUNT(*) FROM T_USER u
            WHERE BL_ACTIVITY_USERID = :1 
            AND BL_ACTIVITY_TYPE = 'AUDIT_COMPLETE'
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        total_audits = db_manager.cursor.fetchone()[0] or 0
        
        # 2. TODAY AUDITS
        db_manager.cursor.execute("""
            SELECT COUNT(*) FROM T_USER 
            WHERE BL_ACTIVITY_USERID = :1 
            AND TRUNC(BL_ACTIVITY_TIMESTAMP) = TRUNC(SYSDATE)
        """, [user_email])
        today_audits = db_manager.cursor.fetchone()[0] or 0
        
        # 3. WEEKLY AUDITS
        db_manager.cursor.execute("""
            SELECT COUNT(*) FROM T_USER 
            WHERE BL_ACTIVITY_USERID = :1 
            AND BL_ACTIVITY_TIMESTAMP >= TRUNC(SYSDATE, 'IW')
        """, [user_email])
        week_audits = db_manager.cursor.fetchone()[0] or 0
        
        # 4. TARGET URL STATISTICS
        query = f"""
            SELECT 
                COUNT(*) as total_target,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_TARGET_STATUS LIKE '%LIVE%' THEN 1 END) as target_live,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_TARGET_STATUS NOT LIKE '%LIVE%' THEN 1 END) as target_error
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_target_url = result[0] or 0
        total_target_live = result[1] or 0
        total_target_error = result[2] or 0
        
        # 5. SOURCE URL STATISTICS
        query = f"""
            SELECT 
                COUNT(*) as total_source,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_SOURCE_STATUS LIKE '%LIVE%' THEN 1 END) as source_live,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_SOURCE_STATUS NOT LIKE '%LIVE%' THEN 1 END) as source_error
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_source_url = result[0] or 0
        total_source_live = result[1] or 0
        total_source_error = result[2] or 0
        
        # 6. ANCHOR TEXT STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_ANCHOR_CORRECT = 'YES' THEN 1 END) as correct_anchor,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_ANCHOR_CORRECT = 'NO' THEN 1 END) as wrong_anchor,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_ANCHOR_CORRECT = 'N/A' OR o.BL_AUDIT_OUT_ANCHOR_CORRECT IS NULL THEN 1 END) as error_anchor
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_correct_anchor = result[0] or 0
        total_wrong_anchor = result[1] or 0
        total_error_anchor = result[2] or 0
        
        # 7. PLACEMENT TYPE STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_PLACEMENT_TYPE NOT IN ('N/A', 'Unknown', '') AND o.BL_AUDIT_OUT_PLACEMENT_TYPE IS NOT NULL THEN 1 END) as correct_placement,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_PLACEMENT_TYPE IN ('N/A', 'Unknown', '') OR o.BL_AUDIT_OUT_PLACEMENT_TYPE IS NULL THEN 1 END) as error_placement
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_correct_placement = result[0] or 0
        total_error_placement = result[1] or 0
        
        # 8. LINK TYPE STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE IN ('DoFollow', 'NoFollow') THEN 1 END) as correct_linktype,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE IN ('N/A', 'Unknown', '') OR o.BL_AUDIT_OUT_LINKTYPE IS NULL THEN 1 END) as error_linktype
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_correct_linktype = result[0] or 0
        total_error_linktype = result[1] or 0
        
        # 9. BACKLINK FOUND STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINK_STATUS LIKE '%EXISTS%' THEN 1 END) as found,
                COUNT(*) as total
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        backlinks_found = result[0] or 0
        total_count = result[1] or 1
        success_rate = round((backlinks_found / total_count) * 100, 1) if total_count > 0 else 0
        
        # 10. LINK TYPE (DoFollow/NoFollow) STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE = 'DoFollow' THEN 1 END) as dofollow,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE = 'NoFollow' THEN 1 END) as nofollow
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_dofollow = result[0] or 0
        total_nofollow = result[1] or 0
    
    
    # ==========================================================
    # YEH BHI NAYA CODE ADD KAREIN (Section 11)
    # ==========================================================
    # 11. TOTAL COST
        query = f"""
           SELECT 
               SUM(CASE WHEN i.BACKLINKSINPUT_COSTPAID IS NOT NULL THEN i.BACKLINKSINPUT_COSTPAID ELSE 0 END) as total_cost
           FROM T_USER u
           JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
           WHERE u.BL_ACTIVITY_USERID = :1
           {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        total_cost = db_manager.cursor.fetchone()[0] or 0.0


        # Calculate percentages
        target_live_pct = round((total_target_live / total_count) * 100, 1) if total_count > 0 else 0
        source_live_pct = round((total_source_live / total_count) * 100, 1) if total_count > 0 else 0
        anchor_correct_pct = round((total_correct_anchor / total_count) * 100, 1) if total_count > 0 else 0
        
        return {
            "success": True,
            "filter": {
                "start_date": start_date,
                "end_date": end_date,
                "filter_applied": bool(start_date)
            },
            "statistics": {
                # Basic counts
                "total_audits": total_audits,
                "today_audits": today_audits,
                "weekly_audits": week_audits,
                
                # Target URL stats
                "total_target_url": total_target_url,
                "total_target_url_live": total_target_live,
                "total_target_url_error": total_target_error,
                "target_live_percentage": target_live_pct,
                
                # Source URL stats
                "total_source_url": total_source_url,
                "total_source_url_live": total_source_live,
                "total_source_url_error": total_source_error,
                "source_live_percentage": source_live_pct,
                
                # Anchor text stats
                "total_correct_anchor_text": total_correct_anchor,
                "total_wrong_anchor_text": total_wrong_anchor,
                "total_error_anchor_text": total_error_anchor,
                "anchor_correct_percentage": anchor_correct_pct,
                
                # Placement type stats
                "total_correct_placement_type": total_correct_placement,
                "total_error_placement_type": total_error_placement,
                
                # Link type stats
                "total_correct_link_type": total_correct_linktype,
                "total_error_link_type": total_error_linktype,
                
                "dofollow_links": total_dofollow,
                "nofollow_links": total_nofollow,
                "total_cost_paid": float(total_cost),

                # Success rates
                "backlinks_found": backlinks_found,
                "backlinks_missing": total_count - backlinks_found,
                "success_rate": success_rate
            },
            "user": {
                "email": current_user['sub'],
                "name": current_user['full_name']
            },
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Error fetching stats: {str(e)}")
        logger.error(traceback.format_exc())
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to fetch statistics: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.get("/api/v1/stats/dashboard/download-pdf", tags=["5. Statistics & Health"])
async def download_dashboard_pdf(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Download dashboard statistics as PDF with user information
    
    Returns: PDF file with comprehensive dashboard stats
    
    Parameters:
    - start_date: Start date (YYYY-MM-DD) - Optional
    - end_date: End date (YYYY-MM-DD) - Optional
    
    Examples:
    - /api/v1/stats/dashboard/download-pdf (ALL data)
    - /api/v1/stats/dashboard/download-pdf?start_date=2025-10-01&end_date=2025-10-30
    """
    
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        user_email = current_user['sub']
        
        # Build date filter
        date_filter = ""
        date_params = [user_email]
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:2, 'YYYY-MM-DD') AND TO_DATE(:3, 'YYYY-MM-DD')"
                    date_params.extend([start_date, end_date])
                else:
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:2, 'YYYY-MM-DD')"
                    date_params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format. Use YYYY-MM-DD"
                )
        
        # 1. TOTAL AUDITS
        query = f"""
            SELECT COUNT(*) FROM T_USER u
            WHERE BL_ACTIVITY_USERID = :1 
            AND BL_ACTIVITY_TYPE = 'AUDIT_COMPLETE'
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        total_audits = db_manager.cursor.fetchone()[0] or 0
        
        # 2. TODAY AUDITS
        db_manager.cursor.execute("""
            SELECT COUNT(*) FROM T_USER 
            WHERE BL_ACTIVITY_USERID = :1 
            AND TRUNC(BL_ACTIVITY_TIMESTAMP) = TRUNC(SYSDATE)
        """, [user_email])
        today_audits = db_manager.cursor.fetchone()[0] or 0
        
        # 3. WEEKLY AUDITS
        db_manager.cursor.execute("""
            SELECT COUNT(*) FROM T_USER 
            WHERE BL_ACTIVITY_USERID = :1 
            AND BL_ACTIVITY_TIMESTAMP >= TRUNC(SYSDATE, 'IW')
        """, [user_email])
        week_audits = db_manager.cursor.fetchone()[0] or 0
        
        # 4. TARGET URL STATISTICS
        query = f"""
            SELECT 
                COUNT(*) as total_target,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_TARGET_STATUS LIKE '%LIVE%' THEN 1 END) as target_live,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_TARGET_STATUS NOT LIKE '%LIVE%' THEN 1 END) as target_error
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_target_url = result[0] or 0
        total_target_live = result[1] or 0
        total_target_error = result[2] or 0
        
        # 5. SOURCE URL STATISTICS
        query = f"""
            SELECT 
                COUNT(*) as total_source,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_SOURCE_STATUS LIKE '%LIVE%' THEN 1 END) as source_live,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_SOURCE_STATUS NOT LIKE '%LIVE%' THEN 1 END) as source_error
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_source_url = result[0] or 0
        total_source_live = result[1] or 0
        total_source_error = result[2] or 0
        
        # 6. ANCHOR TEXT STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_ANCHOR_CORRECT = 'YES' THEN 1 END) as correct_anchor,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_ANCHOR_CORRECT = 'NO' THEN 1 END) as wrong_anchor,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_ANCHOR_CORRECT = 'N/A' OR o.BL_AUDIT_OUT_ANCHOR_CORRECT IS NULL THEN 1 END) as error_anchor
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_correct_anchor = result[0] or 0
        total_wrong_anchor = result[1] or 0
        total_error_anchor = result[2] or 0
        
        # 7. PLACEMENT TYPE STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_PLACEMENT_TYPE NOT IN ('N/A', 'Unknown', '') AND o.BL_AUDIT_OUT_PLACEMENT_TYPE IS NOT NULL THEN 1 END) as correct_placement,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_PLACEMENT_TYPE IN ('N/A', 'Unknown', '') OR o.BL_AUDIT_OUT_PLACEMENT_TYPE IS NULL THEN 1 END) as error_placement
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_correct_placement = result[0] or 0
        total_error_placement = result[1] or 0
        
        # 8. LINK TYPE STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE IN ('DoFollow', 'NoFollow') THEN 1 END) as correct_linktype,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE IN ('N/A', 'Unknown', '') OR o.BL_AUDIT_OUT_LINKTYPE IS NULL THEN 1 END) as error_linktype
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_correct_linktype = result[0] or 0
        total_error_linktype = result[1] or 0
        
        # 9. BACKLINK FOUND STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINK_STATUS LIKE '%EXISTS%' THEN 1 END) as found,
                COUNT(*) as total
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        backlinks_found = result[0] or 0
        total_count = result[1] or 1
        success_rate = round((backlinks_found / total_count) * 100, 1) if total_count > 0 else 0
        
        # 10. LINK TYPE (DoFollow/NoFollow) STATISTICS
        query = f"""
            SELECT 
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE = 'DoFollow' THEN 1 END) as dofollow,
                COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE = 'NoFollow' THEN 1 END) as nofollow
            FROM T_USER u
            JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        result = db_manager.cursor.fetchone()
        total_dofollow = result[0] or 0
        total_nofollow = result[1] or 0
        
        # 11. TOTAL COST
        query = f"""
            SELECT 
                SUM(CASE WHEN i.BACKLINKSINPUT_COSTPAID IS NOT NULL THEN i.BACKLINKSINPUT_COSTPAID ELSE 0 END) as total_cost
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(query, date_params)
        total_cost = db_manager.cursor.fetchone()[0] or 0.0
        
        # Calculate percentages
        target_live_pct = round((total_target_live / total_count) * 100, 1) if total_count > 0 else 0
        source_live_pct = round((total_source_live / total_count) * 100, 1) if total_count > 0 else 0
        anchor_correct_pct = round((total_correct_anchor / total_count) * 100, 1) if total_count > 0 else 0
        
        # Prepare data for PDF
        summary_data = {
            "total_audits": total_audits,
            "today_audits": today_audits,
            "weekly_audits": week_audits,
            "total_target_url": total_target_url,
            "total_target_url_live": total_target_live,
            "total_target_url_error": total_target_error,
            "target_live_percentage": target_live_pct,
            "total_source_url": total_source_url,
            "total_source_url_live": total_source_live,
            "total_source_url_error": total_source_error,
            "source_live_percentage": source_live_pct,
            "total_correct_anchor_text": total_correct_anchor,
            "total_wrong_anchor_text": total_wrong_anchor,
            "total_error_anchor_text": total_error_anchor,
            "anchor_correct_percentage": anchor_correct_pct,
            "total_correct_placement_type": total_correct_placement,
            "total_error_placement_type": total_error_placement,
            "total_correct_link_type": total_correct_linktype,
            "total_error_link_type": total_error_linktype,
            "dofollow_links": total_dofollow,
            "nofollow_links": total_nofollow,
            "total_cost_paid": float(total_cost),
            "backlinks_found": backlinks_found,
            "backlinks_missing": total_count - backlinks_found,
            "success_rate": success_rate
        }
        
        user_info = {
            "email": current_user['sub'],
            "name": current_user.get('full_name', 'N/A')
        }
        
        filter_info = {
            "start_date": start_date,
            "end_date": end_date,
            "filter_applied": bool(start_date)
        }
        
        # Create enhanced dashboard PDF
        pdf_bytes = create_dashboard_pdf(summary_data, user_info, filter_info)
        
        # Generate filename
        filename = f"dashboard_report_{user_email.split('@')[0]}"
        if start_date:
            filename += f"_{start_date}"
            if end_date:
                filename += f"_to_{end_date}"
        filename += ".pdf"
        
        return StreamingResponse(
            io.BytesIO(pdf_bytes),
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Download dashboard PDF error: {str(e)}")
        logger.error(traceback.format_exc())
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to download dashboard PDF: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

# =============================================================================
# SUPER ADMIN SPECIFIC ENDPOINTS
# =============================================================================

@app.get("/api/v1/admin/registered-users", tags=["1. Authentication & Users"])
async def get_registered_users(
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Get all users registered by this Super Admin"""
    db_manager = None
    
    try:
        # ✅ CHECK IF USER IS SUPER ADMIN
        if current_user.get('role') != 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Super Admin access required"
            )
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        users = db_manager.get_users_registered_by_admin(current_user['user_kid'])
        
        return {
            "success": True,
            "super_admin": current_user['sub'],
            "total_users_registered": len(users),
            "users": users,
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Error fetching registered users: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to fetch users: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


# =============================================================================
# FORGOT PASSWORD ENDPOINTS
# =============================================================================

@app.post("/api/v1/auth/forgot-password", tags=["1. Authentication & Users"])
@limiter.limit("3/hour")
async def forgot_password(
    request: Request,
    forgot_request: ForgotPasswordRequest
):
    """
    Request password reset OTP
    
    Process:
    1. User enters email
    2. System generates 6-digit OTP (valid 24 hours)
    3. OTP sent to all Super Admins via email
    4. User contacts admin to get OTP
    5. User uses OTP to reset password
    """
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # Check if user exists
        query = """
            SELECT USER_FULLNAME, USER_ROLE, USER_ACTIVE
            FROM T_USERS_AUTH 
            WHERE USER_EMAIL = :1
        """
        db_manager.cursor.execute(query, [forgot_request.email])
        result = db_manager.cursor.fetchone()
        
        # Security: Don't reveal if email exists or not
        if not result:
            return {
                "success": True,
                "message": "If the email exists, OTP has been sent to Super Admins",
                "instruction": "Please contact your Super Admin to get the OTP",
                "timestamp": datetime.now().isoformat()
            }
        
        user_name, user_role, is_active = result
        
        # Check if user is active
        if is_active != 'Y':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Account is inactive. Please contact administrator."
            )
        
        # Super Admin cannot use forgot password
        if user_role == 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail="Super Admins cannot use forgot password feature"
            )
        
        # Generate OTP
        otp = db_manager.generate_and_save_otp(forgot_request.email)
        
        if not otp:
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail="Failed to generate OTP. Please try again."
            )
        
        # Send OTP to all Super Admins
        email_sent = send_forgot_password_otp_email(forgot_request.email, user_name, otp)
        
        if not email_sent:
            logger.error(f"Failed to send OTP email for {forgot_request.email}")
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail="Failed to send OTP. Please contact administrator."
            )
        
        logger.info(f"✓ OTP sent to Super Admins for user: {forgot_request.email}")
        
        return {
            "success": True,
            "message": "OTP sent successfully to Super Admins",
            "instruction": "Please contact your Super Admin to get the 6-digit OTP",
            "otp_validity": "24 hours",
            "next_step": "Use the OTP with your email and new password to reset",
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Forgot password error: {str(e)}")
        logger.error(traceback.format_exc())
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to process forgot password request: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

@app.post("/api/v1/auth/reset-password", tags=["1. Authentication & Users"])
@limiter.limit("5/hour")
async def reset_password(
    request: Request,
    reset_request: ResetPasswordRequest
):
    """
    Reset password using OTP
    
    Required:
    - Email address
    - 6-digit OTP (from Super Admin)
    - New password (min 8 chars, must have uppercase, lowercase, digit)
    """
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # Verify OTP
        otp_valid = db_manager.verify_otp(reset_request.email, reset_request.otp)
        
        if not otp_valid:
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail="Invalid or expired OTP. Please request a new one."
            )
        
        # Hash new password
        new_password_hash = hash_password(reset_request.new_password)
        
        # Reset password
        success = db_manager.reset_password_with_otp(
            reset_request.email,
            new_password_hash
        )
        
        if not success:
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail="Failed to reset password. Please try again."
            )
        
        logger.info(f"✓ Password reset successfully for: {reset_request.email}")
        
        return {
            "success": True,
            "message": "Password reset successfully!",
            "instruction": "You can now login with your new password",
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Reset password error: {str(e)}")
        logger.error(traceback.format_exc())
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to reset password: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.post("/api/v1/admin/reset-user-password", tags=["1. Authentication & Users"])
@limiter.limit("10/hour")
async def admin_reset_user_password(
    request: Request,
    reset_data: AdminResetPasswordRequest,  # ✅ USE PYDANTIC MODEL
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Super Admin can reset any user's password (without old password)
    
    Required:
    - user_email: Email of the user whose password needs reset
    - new_password: New password (min 8 chars, uppercase, lowercase, digit)
    - confirm_password: Must match new_password
    
    Only accessible by SUPER_ADMIN
    """
    db_manager = None
    
    try:
        # ✅ CHECK IF CURRENT USER IS SUPER ADMIN
        if current_user.get('role') != 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Only Super Admin can reset user passwords"
            )
        
        # ✅ PASSWORD VALIDATION ALREADY DONE BY PYDANTIC MODEL
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # ✅ CHECK IF TARGET USER EXISTS AND IS NOT SUPER ADMIN
        query = """
            SELECT USER_AUTH_KID, USER_FULLNAME, USER_ROLE, USER_ACTIVE
            FROM T_USERS_AUTH 
            WHERE USER_EMAIL = :1
        """
        db_manager.cursor.execute(query, [reset_data.user_email])
        result = db_manager.cursor.fetchone()
        
        if not result:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail=f"User with email {reset_data.user_email} not found"
            )
        
        user_kid, user_name, user_role, is_active = result
        
        # ✅ PREVENT RESETTING ANOTHER SUPER ADMIN'S PASSWORD
        if user_role == 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Cannot reset password for another Super Admin"
            )
        
        # ✅ HASH NEW PASSWORD
        new_password_hash = hash_password(reset_data.new_password)
        
        # ✅ UPDATE PASSWORD IN DATABASE
        update_query = """
            UPDATE T_USERS_AUTH 
            SET USER_PASSWORD_HASH = :1,
                USER_MODIFIED_DATE = :2
            WHERE USER_EMAIL = :3
        """
        
        db_manager.cursor.execute(update_query, [
            new_password_hash,
            datetime.now(),
            reset_data.user_email
        ])
        
        db_manager.connection.commit()
        
        logger.info(f"✓ Password reset by Super Admin {current_user['sub']} for user: {reset_data.user_email}")
        
        return {
            "success": True,
            "message": f"Password reset successfully for user: {reset_data.user_email}",
            "details": {
                "target_user_email": reset_data.user_email,
                "target_user_name": user_name,
                "reset_by_admin": current_user['sub'],
                "reset_timestamp": datetime.now().isoformat()
            },
            "instruction": "User can now login with the new password"
        }
        
    except HTTPException:
        raise
    except Exception as e:
        if db_manager and db_manager.connection:
            db_manager.connection.rollback()
        logger.error(f"Admin reset password error: {str(e)}")
        logger.error(traceback.format_exc())
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to reset user password: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

@app.post("/api/v1/auth/verify-otp", tags=["1. Authentication & Users"])
@limiter.limit("10/hour")
async def verify_otp_endpoint(
    request: Request,
    verify_request: VerifyOTPRequest  # ✅ Ab model use kar rahe hain
):
    """Verify OTP without resetting password (for testing)"""
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # Ab verify_request.email aur verify_request.otp use karo
        is_valid = db_manager.verify_otp(verify_request.email, verify_request.otp)
        
        if not is_valid:
            return {
                "success": False,
                "valid": False,
                "message": "Invalid or expired OTP",
                "timestamp": datetime.now().isoformat()
            }
        
        return {
            "success": True,
            "valid": True,
            "message": "OTP is valid and active",
            "timestamp": datetime.now().isoformat()
        }
        
    except Exception as e:
        logger.error(f"Verify OTP error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to verify OTP: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

#ROHIT ADDING NEW 6 API 





# =============================================================================
# NEW DATE RANGE EXPORT APIS
# =============================================================================

@app.get("/api/v1/export-range/excel" , tags=["4. View & Export (by Date Range)"])
async def export_range_excel(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Export audit data as Excel with date range filter
    
    Parameters:
    - start_date: Start date (YYYY-MM-DD) - Optional
    - end_date: End date (YYYY-MM-DD) - Optional
    - If both empty, exports ALL user data
    
    Examples:
    - /api/v1/export-range/excel (ALL data)
    - /api/v1/export-range/excel?start_date=2025-10-01&end_date=2025-10-30
    - /api/v1/export-range/excel?start_date=2025-10-30 (single day)
    """
    
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        user_email = current_user['sub']
        
        # Build date filter
        date_filter = ""
        date_params = [user_email]
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:2, 'YYYY-MM-DD') AND TO_DATE(:3, 'YYYY-MM-DD')"
                    date_params.extend([start_date, end_date])
                else:
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:2, 'YYYY-MM-DD')"
                    date_params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format. Use YYYY-MM-DD"
                )
        
        # Fetch all audit data with date filter
        query = f"""
            SELECT 
                i.BACKLINKSINPUT_DATE,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                i.BACKLINKSINPUT_ANCHORTEXT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                o.BL_AUDIT_OUT_LINKTYPE,
                o.BL_AUDIT_OUT_COUNTRY,
                i.BACKLINKSINPUT_CLIENTNAME,
                i.BACKLINKSINPUT_CLIENTEMAIL,
                i.BACKLINKSINPUT_COSTPAID,
                o.BL_AUDIT_OUT_VERIFIED_BY,
                u.BL_ACTIVITY_TIMESTAMP
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, date_params)
        rows = db_manager.cursor.fetchall()
        
        if not rows:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No audit data found for the specified date range"
            )
        
        # Convert to results format
        results = []
        for idx, row in enumerate(rows, 1):
            results.append({
                "audit_summary": {
                    "website_name": row[1] or "",
                    "target_url": row[2] or "",
                    "source_url": row[3] or "",
                    "expected_anchor": row[4] or "",
                    "source_status": row[5] or "",
                    "target_status": row[6] or "",
                    "backlink_status": row[7] or "",
                    "placement_type": row[8] or "",
                    "anchor_text_correct": row[9] or "",
                    "actual_anchor": row[10] or "",
                    "link_type": row[11] or "",
                    "country": row[12] or "",
                    "client_name": row[13] or "",
                    "client_email": row[14] or "",
                    "cost_paid": row[15] or "",
                    "verified_by": row[16] or "",
                    "audit_timestamp": row[17].isoformat() if row[17] else ""
                }
            })
        
        excel_bytes = create_excel_output(results)
        
        filename = f"backlink_audit_{user_email.split('@')[0]}"
        if start_date:
            filename += f"_{start_date}"
            if end_date:
                filename += f"_to_{end_date}"
        filename += ".xlsx"
        
        return StreamingResponse(
            io.BytesIO(excel_bytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Export Excel error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to export Excel: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.get("/api/v1/export-range/csv" , tags=["4. View & Export (by Date Range)"])
async def export_range_csv(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Export audit data as CSV with date range filter
    
    Parameters same as export-range/excel
    """
    
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        user_email = current_user['sub']
        
        # Build date filter
        date_filter = ""
        date_params = [user_email]
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:2, 'YYYY-MM-DD') AND TO_DATE(:3, 'YYYY-MM-DD')"
                    date_params.extend([start_date, end_date])
                else:
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:2, 'YYYY-MM-DD')"
                    date_params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format. Use YYYY-MM-DD"
                )
        
        # Fetch all audit data
        query = f"""
            SELECT 
                i.BACKLINKSINPUT_DATE,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                i.BACKLINKSINPUT_ANCHORTEXT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                o.BL_AUDIT_OUT_LINKTYPE,
                o.BL_AUDIT_OUT_COUNTRY,
                i.BACKLINKSINPUT_CLIENTNAME,
                i.BACKLINKSINPUT_CLIENTEMAIL,
                i.BACKLINKSINPUT_COSTPAID,
                u.BL_ACTIVITY_TIMESTAMP
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, date_params)
        rows = db_manager.cursor.fetchall()
        
        if not rows:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No audit data found for the specified date range"
            )
        
        # Convert to results format
        results = []
        for row in rows:
            results.append({
                "audit_summary": {
                    "website_name": row[1] or "",
                    "target_url": row[2] or "",
                    "source_url": row[3] or "",
                    "expected_anchor": row[4] or "",
                    "source_status": row[5] or "",
                    "target_status": row[6] or "",
                    "backlink_status": row[7] or "",
                    "placement_type": row[8] or "",
                    "anchor_text_correct": row[9] or "",
                    "actual_anchor": row[10] or "",
                    "link_type": row[11] or "",
                    "country": row[12] or "",
                    "client_name": row[13] or "",
                    "client_email": row[14] or "",
                    "cost_paid": row[15] or "",
                    "audit_timestamp": row[16].isoformat() if row[16] else ""
                }
            })
        
        csv_bytes = create_csv_output(results)
        
        filename = f"backlink_audit_{user_email.split('@')[0]}"
        if start_date:
            filename += f"_{start_date}"
            if end_date:
                filename += f"_to_{end_date}"
        filename += ".csv"
        
        return StreamingResponse(
            io.BytesIO(csv_bytes),
            media_type="text/csv",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Export CSV error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to export CSV: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.get("/api/v1/export-range/pdf" , tags=["4. View & Export (by Date Range)"])
async def export_range_pdf(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Export audit data as PDF with date range filter
    
    Parameters same as export-range/excel
    """
    
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        user_email = current_user['sub']
        
        # Build date filter
        date_filter = ""
        date_params = [user_email]
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:2, 'YYYY-MM-DD') AND TO_DATE(:3, 'YYYY-MM-DD')"
                    date_params.extend([start_date, end_date])
                else:
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:2, 'YYYY-MM-DD')"
                    date_params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format. Use YYYY-MM-DD"
                )
        
        # Fetch all audit data
        query = f"""
            SELECT 
                i.BACKLINKSINPUT_DATE,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                i.BACKLINKSINPUT_ANCHORTEXT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                o.BL_AUDIT_OUT_LINKTYPE,
                o.BL_AUDIT_OUT_COUNTRY,
                u.BL_ACTIVITY_TIMESTAMP
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, date_params)
        rows = db_manager.cursor.fetchall()
        
        if not rows:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No audit data found for the specified date range"
            )
        
        # Convert to results format
        results = []
        for row in rows:
            results.append({
                "audit_summary": {
                    "website_name": row[1] or "",
                    "target_url": row[2] or "",
                    "source_url": row[3] or "",
                    "expected_anchor": row[4] or "",
                    "source_status": row[5] or "",
                    "target_status": row[6] or "",
                    "backlink_status": row[7] or "",
                    "placement_type": row[8] or "",
                    "anchor_text_correct": row[9] or "",
                    "actual_anchor": row[10] or "",
                    "link_type": row[11] or "",
                    "country": row[12] or "",
                    "audit_timestamp": row[13].isoformat() if row[13] else ""
                }
            })
        
        pdf_bytes = create_pdf_output(results)
        
        filename = f"backlink_audit_{user_email.split('@')[0]}"
        if start_date:
            filename += f"_{start_date}"
            if end_date:
                filename += f"_to_{end_date}"
        filename += ".pdf"
        
        return StreamingResponse(
            io.BytesIO(pdf_bytes),
            media_type="application/pdf",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Export PDF error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to export PDF: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


# =============================================================================
# NEW DATE RANGE VIEW/PREVIEW APIS
# =============================================================================

@app.get("/api/v1/view-range/data" , tags=["4. View & Export (by Date Range)"])
async def view_range_data(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    View ALL audit data with date range filter (JSON response)
    
    Returns complete audit details for screen display
    
    Parameters:
    - start_date: Start date (YYYY-MM-DD) - Optional
    - end_date: End date (YYYY-MM-DD) - Optional
    - If both empty, returns ALL user data
    
    Examples:
    - /api/v1/view-range/data (ALL data)
    - /api/v1/view-range/data?start_date=2025-10-01&end_date=2025-10-30
    """
    
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        user_email = current_user['sub']
        
        # Build date filter
        date_filter = ""
        date_params = [user_email]
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:2, 'YYYY-MM-DD') AND TO_DATE(:3, 'YYYY-MM-DD')"
                    date_params.extend([start_date, end_date])
                else:
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:2, 'YYYY-MM-DD')"
                    date_params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format. Use YYYY-MM-DD"
                )
        
        # Fetch complete audit data
        query = f"""
            SELECT 
                u.USER_KID,
                i.BACKLINKSINPUT_KID,
                o.BACKLINKSAUDITOUTPUT_KID,
                i.BACKLINKSINPUT_DATE,
                i.BACKLINKSINPUT_TIME,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                i.BACKLINKSINPUT_ANCHORTEXT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                o.BL_AUDIT_OUT_LINKTYPE,
                o.BL_AUDIT_OUT_COUNTRY,
                i.BACKLINKSINPUT_CLIENTNAME,
                i.BACKLINKSINPUT_CLIENTEMAIL,
                i.BACKLINKSINPUT_CLIENTWEBSITE,
                i.BACKLINKSINPUT_COSTPAID,
                i.BACKLINKSINPUT_VERIFIEDBY,
                u.BL_ACTIVITY_TIMESTAMP,
                u.BL_ACTIVITY_TYPE
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, date_params)
        rows = db_manager.cursor.fetchall()
        
        # Format results
        audit_records = []
        for idx, row in enumerate(rows, 1):
            audit_records.append({
                "serial_no": idx,
                "record_ids": {
                    "user_kid": row[0],
                    "input_kid": row[1],
                    "output_kid": row[2]
                },
                "basic_info": {
                    "date": row[3],
                    "time": row[4],
                    "website_name": row[5],
                    "audit_timestamp": row[22].isoformat() if row[22] else None
                },
                "urls": {
                    "target_url": row[6],
                    "source_url": row[7]
                },
                "anchor_text": {
                    "expected": row[8],
                    "is_correct": row[13],
                    "actual": row[14]
                },
                "status": {
                    "source": row[9],
                    "target": row[10],
                    "backlink": row[11]
                },
                "details": {
                    "placement_type": row[12],
                    "link_type": row[15],
                    "country": row[16]
                },
                "client_info": {
                    "name": row[17],
                    "email": row[18],
                    "website": row[19],
                    "cost_paid": float(row[20]) if row[20] else None
                },
                "verification": {
                    "verified_by": row[21],
                    "activity_type": row[23]
                }
            })
        
        return {
            "success": True,
            "filter": {
                "start_date": start_date,
                "end_date": end_date,
                "filter_applied": bool(start_date)
            },
            "summary": {
                "total_records": len(audit_records),
                "user_email": user_email,
                "user_name": current_user.get('full_name')
            },
            "data": audit_records,
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"View data error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to fetch data: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()






@app.get("/api/v1/view-range/preview" , tags=["4. View & Export (by Date Range)"])
async def view_range_preview(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    page: int = 1,
    per_page: int = 50,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    View paginated preview of audit data with date range filter
    
    Returns limited records with pagination for large datasets
    
    Parameters:
    - start_date: Start date (YYYY-MM-DD) - Optional
    - end_date: End date (YYYY-MM-DD) - Optional
    - page: Page number (default: 1)
    - per_page: Records per page (default: 50, max: 100)
    
    Examples:
    - /api/v1/view-range/preview (First 50 records)
    - /api/v1/view-range/preview?page=2&per_page=25
    - /api/v1/view-range/preview?start_date=2025-10-01&page=1&per_page=100
    """
    
    db_manager = None
    
    try:
        # Validate pagination parameters
        if page < 1:
            page = 1
        if per_page < 1 or per_page > 100:
            per_page = 50
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        user_email = current_user['sub']
        
        # Build date filter
        date_filter = ""
        date_params = [user_email]
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:2, 'YYYY-MM-DD') AND TO_DATE(:3, 'YYYY-MM-DD')"
                    date_params.extend([start_date, end_date])
                else:
                    date_filter = "AND TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:2, 'YYYY-MM-DD')"
                    date_params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format. Use YYYY-MM-DD"
                )
        
        # Get total count first
        count_query = f"""
            SELECT COUNT(*) FROM T_USER u
            WHERE u.BL_ACTIVITY_USERID = :1
            {date_filter}
        """
        db_manager.cursor.execute(count_query, date_params)
        total_records = db_manager.cursor.fetchone()[0] or 0
        
        # Calculate pagination
        offset = (page - 1) * per_page
        total_pages = (total_records + per_page - 1) // per_page if total_records > 0 else 1
        
        # Fetch paginated data using ROWNUM (Oracle pagination)
        data_query = f"""
            SELECT * FROM (
                SELECT 
                    ROWNUM as rn,
                    i.BACKLINKSINPUT_WEBSITENAME,
                    i.BACKLINKSINPUT_TARGET_URL,
                    i.BACKLINKSINPUT_SOURCEURL,
                    i.BACKLINKSINPUT_ANCHORTEXT,
                    o.BL_AUDIT_OUT_SOURCE_STATUS,
                    o.BL_AUDIT_OUT_TARGET_STATUS,
                    o.BL_AUDIT_OUT_LINK_STATUS,
                    o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                    o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                    o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                    o.BL_AUDIT_OUT_LINKTYPE,
                    o.BL_AUDIT_OUT_COUNTRY,
                    i.BACKLINKSINPUT_CLIENTNAME,
                    i.BACKLINKSINPUT_COSTPAID,
                    u.BL_ACTIVITY_TIMESTAMP
                FROM (
                    SELECT 
                        u.USER_KID,
                        u.USER_BACKLINKSINPUTKID,
                        u.USER_BACKLINKSAUDITOUTPUTKID,
                        u.BL_ACTIVITY_TIMESTAMP
                    FROM T_USER u
                    WHERE u.BL_ACTIVITY_USERID = :1
                    {date_filter}
                    ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
                ) u
                JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
                LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            ) WHERE rn > :offset AND rn <= :limit
        """
        
        # Add pagination parameters
        params_with_pagination = date_params + [offset, offset + per_page]
        
        db_manager.cursor.execute(data_query, params_with_pagination)
        rows = db_manager.cursor.fetchall()
        
        # Format preview records
        preview_records = []
        for row in rows:
            preview_records.append({
                "serial_no": row[0],
                "website_name": row[1],
                "target_url": row[2],
                "source_url": row[3],
                "anchor_text": row[4],
                "source_status": row[5],
                "target_status": row[6],
                "backlink_status": row[7],
                "placement_type": row[8],
                "anchor_correct": row[9],
                "actual_anchor": row[10],
                "link_type": row[11],
                "country": row[12],
                "client_name": row[13],
                "cost_paid": float(row[14]) if row[14] else None,
                "audit_timestamp": row[15].isoformat() if row[15] else None
            })
        
        return {
            "success": True,
            "filter": {
                "start_date": start_date,
                "end_date": end_date,
                "filter_applied": bool(start_date)
            },
            "pagination": {
                "current_page": page,
                "per_page": per_page,
                "total_records": total_records,
                "total_pages": total_pages,
                "has_next": page < total_pages,
                "has_previous": page > 1,
                "showing_from": offset + 1 if total_records > 0 else 0,
                "showing_to": min(offset + per_page, total_records)
            },
            "data": preview_records,
            "user": {
                "email": user_email,
                "name": current_user.get('full_name')
            },
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"View preview error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to fetch preview: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

# =============================================================================
# SUPER ADMIN ADVANCED FILTERING APIS
# =============================================================================

@app.get("/api/v1/admin/view-all/data", tags=["6. Super Admin - View All Data"])
async def admin_view_all_data(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    user_email: Optional[str] = None,
    client_name: Optional[str] = None,
    client_website: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Super Admin: View ALL audit data with advanced filters
    
    Filters (all optional):
    - start_date: Start date (YYYY-MM-DD)
    - end_date: End date (YYYY-MM-DD)
    - user_email: Filter by specific user email
    - client_name: Filter by client name (partial match)
    - client_website: Filter by client website (partial match)
    
    Examples:
    - /api/v1/admin/view-all/data (ALL data from ALL users)
    - /api/v1/admin/view-all/data?user_email=user@example.com
    - /api/v1/admin/view-all/data?client_name=ABC&start_date=2025-10-01
    - /api/v1/admin/view-all/data?client_website=abc.com
    """
    
    db_manager = None
    
    try:
        # ✅ CHECK SUPER ADMIN ACCESS
        if current_user.get('role') != 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Super Admin access required"
            )
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # ✅ BUILD DYNAMIC FILTERS
        filters = []
        params = []
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    filters.append("TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:start_date, 'YYYY-MM-DD') AND TO_DATE(:end_date, 'YYYY-MM-DD')")
                    params.extend([start_date, end_date])
                else:
                    filters.append("TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:start_date, 'YYYY-MM-DD')")
                    params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format. Use YYYY-MM-DD"
                )
        
        if user_email:
            filters.append("u.BL_ACTIVITY_USERID = :user_email")
            params.append(user_email)
        
        if client_name:
            filters.append("UPPER(i.BACKLINKSINPUT_CLIENTNAME) LIKE :client_name")
            params.append(f"%{client_name.upper()}%")
        
        if client_website:
            filters.append("UPPER(i.BACKLINKSINPUT_CLIENTWEBSITE) LIKE :client_website")
            params.append(f"%{client_website.upper()}%")
        
        where_clause = " AND ".join(filters) if filters else "1=1"
        
        # ✅ FETCH ALL MATCHING RECORDS
        query = f"""
            SELECT 
                u.USER_KID,
                u.BL_ACTIVITY_USERID,
                i.BACKLINKSINPUT_KID,
                o.BACKLINKSAUDITOUTPUT_KID,
                i.BACKLINKSINPUT_DATE,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                i.BACKLINKSINPUT_ANCHORTEXT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                o.BL_AUDIT_OUT_LINKTYPE,
                o.BL_AUDIT_OUT_COUNTRY,
                i.BACKLINKSINPUT_CLIENTNAME,
                i.BACKLINKSINPUT_CLIENTEMAIL,
                i.BACKLINKSINPUT_CLIENTWEBSITE,
                i.BACKLINKSINPUT_COSTPAID,
                i.BACKLINKSINPUT_VERIFIEDBY,
                u.BL_ACTIVITY_TIMESTAMP
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE {where_clause}
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, params)
        rows = db_manager.cursor.fetchall()
        
        # ✅ FORMAT RESULTS
        audit_records = []
        for idx, row in enumerate(rows, 1):
            audit_records.append({
                "serial_no": idx,
                "user_email": row[1],
                "record_ids": {
                    "user_kid": row[0],
                    "input_kid": row[2],
                    "output_kid": row[3]
                },
                "basic_info": {
                    "date": row[4],
                    "website_name": row[5],
                    "audit_timestamp": row[22].isoformat() if row[22] else None
                },
                "urls": {
                    "target_url": row[6],
                    "source_url": row[7]
                },
                "anchor_text": {
                    "expected": row[8],
                    "is_correct": row[13],
                    "actual": row[14]
                },
                "status": {
                    "source": row[9],
                    "target": row[10],
                    "backlink": row[11]
                },
                "details": {
                    "placement_type": row[12],
                    "link_type": row[15],
                    "country": row[16]
                },
                "client_info": {
                    "name": row[17],
                    "email": row[18],
                    "website": row[19],
                    "cost_paid": float(row[20]) if row[20] else None
                },
                "verification": {
                    "verified_by": row[21]
                }
            })
        
        return {
            "success": True,
            "admin_user": current_user['sub'],
            "filters_applied": {
                "date_range": f"{start_date} to {end_date}" if start_date else "All dates",
                "user_email": user_email or "All users",
                "client_name": client_name or "All clients",
                "client_website": client_website or "All websites"
            },
            "summary": {
                "total_records": len(audit_records),
                "filters_used": len([f for f in [start_date, user_email, client_name, client_website] if f])
            },
            "data": audit_records,
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Admin view data error: {str(e)}")
        logger.error(traceback.format_exc())
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to fetch data: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.get("/api/v1/admin/export-all/excel", tags=["6. Super Admin - View All Data"])
async def admin_export_all_excel(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    user_email: Optional[str] = None,
    client_name: Optional[str] = None,
    client_website: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Super Admin: Export ALL audit data as Excel with filters"""
    
    db_manager = None
    
    try:
        if current_user.get('role') != 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Super Admin access required"
            )
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # ✅ BUILD FILTERS (same as view-all/data)
        filters = []
        params = []
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    filters.append("TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:start_date, 'YYYY-MM-DD') AND TO_DATE(:end_date, 'YYYY-MM-DD')")
                    params.extend([start_date, end_date])
                else:
                    filters.append("TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:start_date, 'YYYY-MM-DD')")
                    params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format"
                )
        
        if user_email:
            filters.append("u.BL_ACTIVITY_USERID = :user_email")
            params.append(user_email)
        
        if client_name:
            filters.append("UPPER(i.BACKLINKSINPUT_CLIENTNAME) LIKE :client_name")
            params.append(f"%{client_name.upper()}%")
        
        if client_website:
            filters.append("UPPER(i.BACKLINKSINPUT_CLIENTWEBSITE) LIKE :client_website")
            params.append(f"%{client_website.upper()}%")
        
        where_clause = " AND ".join(filters) if filters else "1=1"
        
        query = f"""
            SELECT 
                u.BL_ACTIVITY_USERID,
                i.BACKLINKSINPUT_DATE,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                i.BACKLINKSINPUT_ANCHORTEXT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                o.BL_AUDIT_OUT_LINKTYPE,
                o.BL_AUDIT_OUT_COUNTRY,
                i.BACKLINKSINPUT_CLIENTNAME,
                i.BACKLINKSINPUT_CLIENTEMAIL,
                i.BACKLINKSINPUT_COSTPAID,
                u.BL_ACTIVITY_TIMESTAMP
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE {where_clause}
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, params)
        rows = db_manager.cursor.fetchall()
        
        if not rows:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No data found with applied filters"
            )
        
        # ✅ CONVERT TO RESULTS FORMAT
        results = []
        for row in rows:
            results.append({
                "audit_summary": {
                    "user_email": row[0],
                    "audit_timestamp": row[17].isoformat() if row[17] else "",
                    "website_name": row[2] or "",
                    "target_url": row[3] or "",
                    "source_url": row[4] or "",
                    "expected_anchor": row[5] or "",
                    "source_status": row[6] or "",
                    "target_status": row[7] or "",
                    "backlink_status": row[8] or "",
                    "placement_type": row[9] or "",
                    "anchor_text_correct": row[10] or "",
                    "actual_anchor": row[11] or "",
                    "link_type": row[12] or "",
                    "country": row[13] or "",
                    "client_name": row[14] or "",
                    "client_email": row[15] or "",
                    "cost_paid": row[16] or ""
                }
            })
        
        excel_bytes = create_excel_output(results)
        
        filename = f"admin_all_data"
        if user_email:
            filename += f"_user_{user_email.split('@')[0]}"
        if client_name:
            filename += f"_client_{client_name}"
        if start_date:
            filename += f"_{start_date}"
        filename += ".xlsx"
        
        return StreamingResponse(
            io.BytesIO(excel_bytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Admin export Excel error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to export: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

@app.get("/api/v1/admin/export-all/csv", tags=["6. Super Admin - View All Data"])
async def admin_export_all_csv(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    user_email: Optional[str] = None,
    client_name: Optional[str] = None,
    client_website: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Super Admin: Export ALL audit data as CSV with filters"""
    
    db_manager = None
    
    try:
        # ✅ CHECK SUPER ADMIN ACCESS
        if current_user.get('role') != 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Super Admin access required"
            )
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # ✅ BUILD FILTERS
        filters = []
        params = []
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    filters.append("TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:start_date, 'YYYY-MM-DD') AND TO_DATE(:end_date, 'YYYY-MM-DD')")
                    params.extend([start_date, end_date])
                else:
                    filters.append("TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:start_date, 'YYYY-MM-DD')")
                    params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format"
                )
        
        if user_email:
            filters.append("u.BL_ACTIVITY_USERID = :user_email")
            params.append(user_email)
        
        if client_name:
            filters.append("UPPER(i.BACKLINKSINPUT_CLIENTNAME) LIKE :client_name")
            params.append(f"%{client_name.upper()}%")
        
        if client_website:
            filters.append("UPPER(i.BACKLINKSINPUT_CLIENTWEBSITE) LIKE :client_website")
            params.append(f"%{client_website.upper()}%")
        
        where_clause = " AND ".join(filters) if filters else "1=1"
        
        # ✅ FETCH DATA
        query = f"""
            SELECT 
                u.BL_ACTIVITY_USERID,
                i.BACKLINKSINPUT_DATE,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                i.BACKLINKSINPUT_ANCHORTEXT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                o.BL_AUDIT_OUT_LINKTYPE,
                o.BL_AUDIT_OUT_COUNTRY,
                i.BACKLINKSINPUT_CLIENTNAME,
                i.BACKLINKSINPUT_CLIENTEMAIL,
                i.BACKLINKSINPUT_COSTPAID,
                u.BL_ACTIVITY_TIMESTAMP
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE {where_clause}
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, params)
        rows = db_manager.cursor.fetchall()
        
        if not rows:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No data found with applied filters"
            )
        
        # ✅ CONVERT TO RESULTS FORMAT
        results = []
        for row in rows:
            results.append({
                "audit_summary": {
                    "user_email": row[0],
                    "audit_timestamp": row[17].isoformat() if row[17] else "",
                    "website_name": row[2] or "",
                    "target_url": row[3] or "",
                    "source_url": row[4] or "",
                    "expected_anchor": row[5] or "",
                    "source_status": row[6] or "",
                    "target_status": row[7] or "",
                    "backlink_status": row[8] or "",
                    "placement_type": row[9] or "",
                    "anchor_text_correct": row[10] or "",
                    "actual_anchor": row[11] or "",
                    "link_type": row[12] or "",
                    "country": row[13] or "",
                    "client_name": row[14] or "",
                    "client_email": row[15] or "",
                    "cost_paid": row[16] or ""
                }
            })
        
        # ✅ CREATE CSV OUTPUT (YEH LINE EXCEL SE DIFFERENT HAI)
        csv_bytes = create_csv_output(results)
        
        # ✅ GENERATE FILENAME
        filename = f"admin_all_data"
        if user_email:
            filename += f"_user_{user_email.split('@')[0]}"
        if client_name:
            filename += f"_client_{client_name}"
        if start_date:
            filename += f"_{start_date}"
        filename += ".csv"  # ✅ CSV EXTENSION
        
        # ✅ RETURN CSV FILE
        return StreamingResponse(
            io.BytesIO(csv_bytes),
            media_type="text/csv",  # ✅ CSV MEDIA TYPE
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Admin export CSV error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to export CSV: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

@app.get("/api/v1/admin/export-all/pdf", tags=["6. Super Admin - View All Data"])
async def admin_export_all_pdf(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    user_email: Optional[str] = None,
    client_name: Optional[str] = None,
    client_website: Optional[str] = None,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Super Admin: Export ALL audit data as PDF with filters"""
    
    db_manager = None
    
    try:
        # ✅ CHECK SUPER ADMIN ACCESS
        if current_user.get('role') != 'SUPER_ADMIN':
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="Super Admin access required"
            )
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # ✅ BUILD FILTERS
        filters = []
        params = []
        
        if start_date:
            try:
                datetime.strptime(start_date, '%Y-%m-%d')
                if end_date:
                    datetime.strptime(end_date, '%Y-%m-%d')
                    filters.append("TRUNC(u.BL_ACTIVITY_TIMESTAMP) BETWEEN TO_DATE(:start_date, 'YYYY-MM-DD') AND TO_DATE(:end_date, 'YYYY-MM-DD')")
                    params.extend([start_date, end_date])
                else:
                    filters.append("TRUNC(u.BL_ACTIVITY_TIMESTAMP) = TO_DATE(:start_date, 'YYYY-MM-DD')")
                    params.append(start_date)
            except ValueError:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Invalid date format"
                )
        
        if user_email:
            filters.append("u.BL_ACTIVITY_USERID = :user_email")
            params.append(user_email)
        
        if client_name:
            filters.append("UPPER(i.BACKLINKSINPUT_CLIENTNAME) LIKE :client_name")
            params.append(f"%{client_name.upper()}%")
        
        if client_website:
            filters.append("UPPER(i.BACKLINKSINPUT_CLIENTWEBSITE) LIKE :client_website")
            params.append(f"%{client_website.upper()}%")
        
        where_clause = " AND ".join(filters) if filters else "1=1"
        
        # ✅ FETCH DATA
        query = f"""
            SELECT 
                u.BL_ACTIVITY_USERID,
                i.BACKLINKSINPUT_DATE,
                i.BACKLINKSINPUT_WEBSITENAME,
                i.BACKLINKSINPUT_TARGET_URL,
                i.BACKLINKSINPUT_SOURCEURL,
                i.BACKLINKSINPUT_ANCHORTEXT,
                o.BL_AUDIT_OUT_SOURCE_STATUS,
                o.BL_AUDIT_OUT_TARGET_STATUS,
                o.BL_AUDIT_OUT_LINK_STATUS,
                o.BL_AUDIT_OUT_PLACEMENT_TYPE,
                o.BL_AUDIT_OUT_ANCHOR_CORRECT,
                o.BL_AUDIT_OUT_ACTUAL_ANCHOR,
                o.BL_AUDIT_OUT_LINKTYPE,
                o.BL_AUDIT_OUT_COUNTRY,
                i.BACKLINKSINPUT_CLIENTNAME,
                i.BACKLINKSINPUT_CLIENTEMAIL,
                i.BACKLINKSINPUT_COSTPAID,
                u.BL_ACTIVITY_TIMESTAMP
            FROM T_USER u
            JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
            LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
            WHERE {where_clause}
            ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
        """
        
        db_manager.cursor.execute(query, params)
        rows = db_manager.cursor.fetchall()
        
        if not rows:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No data found with applied filters"
            )
        
        # ✅ CONVERT TO RESULTS FORMAT
        results = []
        for row in rows:
            results.append({
                "audit_summary": {
                    "user_email": row[0],
                    "audit_timestamp": row[17].isoformat() if row[17] else "",
                    "website_name": row[2] or "",
                    "target_url": row[3] or "",
                    "source_url": row[4] or "",
                    "expected_anchor": row[5] or "",
                    "source_status": row[6] or "",
                    "target_status": row[7] or "",
                    "backlink_status": row[8] or "",
                    "placement_type": row[9] or "",
                    "anchor_text_correct": row[10] or "",
                    "actual_anchor": row[11] or "",
                    "link_type": row[12] or "",
                    "country": row[13] or "",
                    "client_name": row[14] or "",
                    "client_email": row[15] or "",
                    "cost_paid": row[16] or ""
                }
            })
        
        # ✅ CREATE PDF OUTPUT (YEH LINE EXCEL SE DIFFERENT HAI)
        pdf_bytes = create_pdf_output(results)
        
        # ✅ GENERATE FILENAME
        filename = f"admin_all_data"
        if user_email:
            filename += f"_user_{user_email.split('@')[0]}"
        if client_name:
            filename += f"_client_{client_name}"
        if start_date:
            filename += f"_{start_date}"
        filename += ".pdf"  # ✅ PDF EXTENSION
        
        # ✅ RETURN PDF FILE
        return StreamingResponse(
            io.BytesIO(pdf_bytes),
            media_type="application/pdf",  # ✅ PDF MEDIA TYPE
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Admin export PDF error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to export PDF: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()

@app.get("/api/v1/health" , tags=["5. Statistics & Health"])
async def health_check():
    """Detailed health check with DB status"""
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_connected = db_manager.connect()
        db_manager.disconnect()
        
        return {
            "status": "healthy",
            "database": "connected" if db_connected else "disconnected",
            "timestamp": datetime.now().isoformat()
        }
    except Exception as e:
        return {
            "status": "unhealthy",
            "database": "error",
            "error": str(e),
            "timestamp": datetime.now().isoformat()
        }

# ROHIT 01

@app.get("/api/v1/user/profile", response_model=UserProfileResponse, tags=["1. Authentication & Users"])
async def get_user_profile_endpoint(
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Get user profile information"""
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        profile_data = db_manager.get_user_profile(current_user['sub'])
        
        if not profile_data:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="User profile not found"
            )
        
        return UserProfileResponse(
            success=True,
            user_info={
                "email": profile_data["email"],
                "full_name": profile_data["full_name"],
                "user_id": profile_data["user_kid"],
                "account_created": profile_data["created_date"],
                "is_active": profile_data["is_active"]
            },
            statistics={
                "total_audits": profile_data["total_audits"],
                "today_audits": profile_data["today_audits"]
            }
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Profile fetch error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to fetch profile: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.post("/api/v1/user/change-password" , tags=["1. Authentication & Users"])
@limiter.limit("5/hour")
async def change_password_endpoint(
    request: Request,
    password_data: ChangePasswordRequest,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Change user password (Super Admin doesn't need old password)"""
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # ✅ SUPER ADMIN CAN CHANGE PASSWORD WITHOUT OLD PASSWORD
        if current_user.get('role') == 'SUPER_ADMIN':
            logger.info(f"Super Admin {current_user['sub']} changing own password (no old password required)")
            
            new_password_hash = hash_password(password_data.new_password)
            
            success = db_manager.update_user_password(
                current_user['sub'],
                new_password_hash
            )
            
            if not success:
                raise HTTPException(
                    status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                    detail="Failed to update password"
                )
            
            return {
                "success": True,
                "message": "Super Admin password changed successfully (old password not required)",
                "timestamp": datetime.now().isoformat()
            }
        
        # ✅ REGULAR USERS MUST PROVIDE OLD PASSWORD
        user_data = db_manager.authenticate_user(
            current_user['sub'], 
            password_data.old_password
        )
        
        if not user_data:
            raise HTTPException(
                status_code=status.HTTP_401_UNAUTHORIZED,
                detail="Current password is incorrect"
            )
        
        new_password_hash = hash_password(password_data.new_password)
        
        success = db_manager.update_user_password(
            current_user['sub'],
            new_password_hash
        )
        
        if not success:
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail="Failed to update password"
            )
        
        return {
            "success": True,
            "message": "Password changed successfully",
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Password change error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to change password: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.post("/api/v1/auth/logout" , tags=["1. Authentication & Users"])
async def logout_user_endpoint(
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Logout user securely"""
    db_manager = None
    
    try:
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        db_manager.invalidate_user_token(current_user['sub'])
        
        return {
            "success": True,
            "message": "Logged out successfully",
            "instruction": "Please remove JWT token from client storage",
            "timestamp": datetime.now().isoformat()
        }
        
    except Exception as e:
        logger.error(f"Logout error: {str(e)}")
        return {
            "success": True,
            "message": "Logout processed (with warnings)",
            "timestamp": datetime.now().isoformat()
        }
    finally:
        if db_manager:
            db_manager.disconnect()


@app.delete("/api/v1/audit/delete/{session_id}" , tags=["3. Export (by Session ID)"])
async def delete_audit_session(
    session_id: str,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """
    Soft delete: Mark session as DELETED and remove related audit records
    
    - Deletes audit records (INPUT, OUTPUT, USER activity)
    - Marks session as DELETED in T_SESSION_METADATA
    - Maintains deletion history with SESSION_DELETED_DATE
    """
    db_manager = None
    
    try:
        if session_id not in _export_cache:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="Session not found in cache"
            )
        
        db_manager = OracleDBManager(**DB_CONFIG)
        db_manager.connect()
        
        # ✅ Step 1: Verify session exists and belongs to current user
        verify_query = """
            SELECT SESSION_KID, SESSION_CREATED_DATE, SESSION_STATUS
            FROM T_SESSION_METADATA 
            WHERE SESSION_ID = :1 AND SESSION_USER_EMAIL = :2
        """
        
        db_manager.cursor.execute(verify_query, [session_id, current_user['sub']])
        session_info = db_manager.cursor.fetchone()
        
        if not session_info:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="Session not found or does not belong to you"
            )
        
        session_kid, session_created_date, session_status = session_info
        
        # ✅ Check if already deleted
        if session_status == 'DELETED':
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail=f"Session {session_id} is already deleted"
            )
        
        # ✅ Step 2: Get ONLY records created during this session
        # Match by timestamp range (session creation time ± 10 minutes buffer)
        query = """
            SELECT 
                u.USER_KID,
                u.USER_BACKLINKSINPUTKID,
                u.USER_BACKLINKSAUDITOUTPUTKID
            FROM T_USER u
            WHERE u.BL_ACTIVITY_USERID = :1
            AND u.BL_ACTIVITY_TIMESTAMP >= :2 - INTERVAL '10' MINUTE
            AND u.BL_ACTIVITY_TIMESTAMP <= :2 + INTERVAL '10' MINUTE
        """
        
        db_manager.cursor.execute(query, [current_user['sub'], session_created_date])
        records = db_manager.cursor.fetchall()
        
        if not records:
            logger.warning(f"No audit records found for session {session_id}")
        
        deleted_counts = {
            "user_activity_records": 0,
            "audit_output_records": 0,
            "audit_input_records": 0
        }
        
        # ✅ Step 3: Delete ONLY these session records (HARD DELETE for data tables)
        for user_kid, input_kid, output_kid in records:
            # Delete from T_USER (activity log)
            db_manager.cursor.execute(
                "DELETE FROM T_USER WHERE USER_KID = :1",
                [user_kid]
            )
            deleted_counts["user_activity_records"] += 1
            
            # Delete from T_BACKLINKSAUDITOUTPUT (if exists)
            if output_kid:
                db_manager.cursor.execute(
                    "DELETE FROM T_BACKLINKSAUDITOUTPUT WHERE BACKLINKSAUDITOUTPUT_KID = :1",
                    [output_kid]
                )
                deleted_counts["audit_output_records"] += 1
            
            # Delete from T_BACKLINKSINPUT
            if input_kid:
                db_manager.cursor.execute(
                    "DELETE FROM T_BACKLINKSINPUT WHERE BACKLINKSINPUT_KID = :1",
                    [input_kid]
                )
                deleted_counts["audit_input_records"] += 1
        
        # ✅ Step 4: SOFT DELETE - Mark session as DELETED in T_SESSION_METADATA
        update_session_query = """
            UPDATE T_SESSION_METADATA 
            SET SESSION_STATUS = 'DELETED',
                SESSION_DELETED_DATE = :1
            WHERE SESSION_ID = :2 
            AND SESSION_USER_EMAIL = :3
        """
        
        db_manager.cursor.execute(update_session_query, [
            datetime.now(),
            session_id,
            current_user['sub']
        ])
        
        # Commit all changes
        db_manager.connection.commit()
        
        # ✅ Step 5: Remove from cache
        del _export_cache[session_id]
        
        logger.info(f"✓ Session {session_id} soft deleted: {deleted_counts}")
        
        return {
            "success": True,
            "message": f"Session {session_id} deleted successfully",
            "details": {
                "session_id": session_id,
                "session_status": "DELETED",
                "deleted_date": datetime.now().isoformat(),
                "records_deleted": deleted_counts,
                "total_records_deleted": sum(deleted_counts.values())
            },
            "note": "Session metadata is preserved in database with DELETED status",
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        if db_manager and db_manager.connection:
            db_manager.connection.rollback()
        logger.error(f"Delete session error: {str(e)}")
        logger.error(traceback.format_exc())
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to delete session: {str(e)}"
        )
    finally:
        if db_manager:
            db_manager.disconnect()


@app.post("/api/v1/audit/cancel/{task_id}" , tags=["2. Run Audit (Single & Batch)"])
async def cancel_audit_task(
    task_id: str,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Cancel running audit task"""
    try:
        if task_id not in task_storage:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="Task not found"
            )
        
        task = task_storage[task_id]
        
        if task["status"] == TaskStatus.COMPLETED:
            return {
                "success": False,
                "message": "Task already completed, cannot cancel",
                "task_id": task_id
            }
        
        if task["status"] == TaskStatus.CANCELLED:
            return {
                "success": False,
                "message": "Task already cancelled",
                "task_id": task_id
            }
        
        if task_id in active_tasks:
            active_tasks.remove(task_id)
        
        task_storage[task_id]["status"] = TaskStatus.CANCELLED
        task_storage[task_id]["message"] = "Task cancelled by user"
        
        return {
            "success": True,
            "message": f"Task {task_id} cancelled successfully",
            "task_id": task_id,
            "timestamp": datetime.now().isoformat()
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Cancel task error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to cancel task: {str(e)}"
        )


@app.get("/api/v1/audit/status/{task_id}", response_model=TaskStatusResponse, tags=["2. Run Audit (Single & Batch)"])
async def get_task_status(
    task_id: str,
    current_user: Dict[str, Any] = Depends(get_current_user)
):
    """Get real-time status of running audit task"""
    try:
        if task_id not in task_storage:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="Task not found"
            )
        
        task = task_storage[task_id]
        
        return TaskStatusResponse(
            success=True,
            task_id=task_id,
            status=task["status"],
            progress=task.get("progress"),
            message=task.get("message", ""),
            session_id=task.get("session_id"),
            results=task.get("results") if task["status"] == TaskStatus.COMPLETED else None,
            error=task.get("error")
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Get task status error: {str(e)}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to get task status: {str(e)}"
        )



# KHEMANI 01


# =============================================================================
# STARTUP AND SHUTDOWN EVENTS
# =============================================================================

@app.on_event("startup")
async def startup_event():
    """Actions to perform on API startup"""
    logger.info("=" * 70)
    logger.info("🚀 BACKLINK AUDIT API STARTING (ENHANCED VERSION)...")
    logger.info("=" * 70)
    logger.info(f"Database Host: {DB_CONFIG['hostname']}")
    logger.info(f"Database Port: {DB_CONFIG['port']}")
    logger.info(f"Service Name: {DB_CONFIG['service_name']}")
    logger.info(f"Max Excel Size: {MAX_FILE_SIZE_MB}MB")
    logger.info(f"JWT Expiry: {ACCESS_TOKEN_EXPIRE_MINUTES} minutes")
    logger.info("=" * 70)


@app.on_event("shutdown")
async def shutdown_event():
    """Actions to perform on API shutdown"""
    logger.info("=" * 70)
    logger.info("🛑 BACKLINK AUDIT API SHUTTING DOWN...")
    logger.info("=" * 70)


# =============================================================================
# MAIN ENTRY POINT
# =============================================================================

if __name__ == "__main__":
    import uvicorn
    
    print("=" * 70)
    print("🚀 STARTING BACKLINK AUDIT API SERVER (ENHANCED)")
    print("=" * 70)
    print("\n📝 API Documentation:")
    print("   - Swagger UI: http://localhost:8000/docs")
    print("   - ReDoc: http://localhost:8000/redoc")
    print("\n🔐 Authentication:")
    print("   - JWT Token-based authentication")
    print("   - Register: POST /api/v1/auth/register")
    print("   - Login: POST /api/v1/auth/login")
    print("\n📊 Main Endpoints:")
    print("   - Single Audit: POST /api/v1/audit/run")
    print("   - Excel Upload: POST /api/v1/audit/upload-excel")
    print("   - User History: GET /api/v1/user/history")
    print("   - Dashboard Stats: GET /api/v1/stats/dashboard")
    print("\n📥 Export Formats:")
    print("   - Excel (.xlsx)")
    print("   - CSV (.csv)")
    print("   - PDF (.pdf)")
    print("\n🛡️ Security Features:")
    print("   - Password Hashing (Bcrypt)")
    print("   - JWT Tokens")
    print("   - Rate Limiting")
    print("   - Input Validation")
    print("\n" + "=" * 70)
    print()
    
    # Run server
    uvicorn.run(
        "main:app",
        host="0.0.0.0",
        port=8000,
        reload=True,
        log_level="info"
    )