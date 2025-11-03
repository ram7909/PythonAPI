6 Nayi APIs chahiye:
Export APIs (3) - Date Range ke saath:

/api/v1/export-range/excel - Excel download with date range
/api/v1/export-range/csv - CSV download with date range
/api/v1/export-range/pdf - PDF download with date range

Logic: Agar date range empty hai to saara data download ho jayega, warna selected dates ka data.
View/Preview APIs (3) - Screen pe data dekhna:

/api/v1/view-range/data - JSON response with all audit details
/api/v1/view-range/summary - Summary count (kitne total, successful, failed)
/api/v1/view-range/preview - Limited preview (first 50 records with pagination)


🎯 COMPLETE WORKFLOW:
Step 1: User Forgot Password
bashPOST /api/v1/auth/forgot-password
{
    "email": "user@example.com"
}
Response:
json{
    "success": true,
    "message": "OTP sent successfully to Super Admins",
    "instruction": "Please contact your Super Admin to get the 6-digit OTP",
    "otp_validity": "24 hours",
    "next_step": "Use the OTP with your email and new password to reset"
}
```

### **Step 2: Super Admin Receives Email**
```
Subject: 🔐 Password Reset OTP - user@example.com

OTP: 847291
Valid for: 24 hours
User: John Doe (user@example.com)
Step 3: User Gets OTP from Admin
User contacts Super Admin → Admin shares OTP: 847291
Step 4: User Resets Password
bashPOST /api/v1/auth/reset-password
{
    "email": "user@example.com",
    "otp": "847291",
    "new_password": "NewSecurePass123"
}
Response:
json{
    "success": true,
    "message": "Password reset successfully!",
    "instruction": "You can now login with your new password"
}

✅ SUMMARY OF CHANGES:
FeatureLocationWhat ChangedOTP GenerationLine ~50Added generate_otp() functionOTP EmailLine ~60Updated email template with OTPSave OTPLine ~600Added generate_and_save_otp()Verify OTPLine ~630Added verify_otp()Reset PasswordLine ~660Added reset_password_with_otp()Pydantic ModelsLine ~150Added ForgotPasswordRequest, ResetPasswordRequestForgot Password APILine ~1850Updated with OTP generationReset Password APILine ~1900New endpoint for password resetVerify OTP APILine ~1950Optional testing endpoint

🔒 SECURITY FEATURES:
✅ OTP hashed in database
✅ 24-hour expiry
✅ Rate limiting (3 requests/hour)
✅ OTP cleared after successful reset
✅ Email doesn't reveal if user exists
✅ Super Admin verification required

Ab perfect hai bhai? 😊 Kya aur chahiye? 🚀

----------------------------------------------------------------------------------------
----------------------------------------------------------------------------------------
----------------------------------------------------------------------------------------
----------------------------------------------------------------------------------------
----------------------------------------------------------------------------------------

1. Code Mein Use Hue Saare Table Ke Naam
Aapke code mein yeh 5 Oracle database tables istemaal kiye gaye hain:

T_USERS_AUTH: Users ke login credentials (email, password hash), profile details (full name, role), aur password reset tokens store karta hai.

T_BACKLINKSINPUT: Har audit request ka input data store karta hai (jaise target URL, source URL, anchor text, client details).

T_BACKLINKSAUDITOUTPUT: Har audit ke results ko store karta hai (jaise source status, link status, anchor correct hai ya nahi).

T_USER: User ki activity ko log karta hai, T_BACKLINKSINPUT aur T_BACKLINKSAUDITOUTPUT ko user email se jodta hai.

T_SESSION_METADATA: Excel upload sessions ka metadata (jaise total rows, successful, failed) store karta hai, taaki results download kiye jaa sakein.

2. Saare Function Definitions (DEF)
Yahaan aapke code mein define kiye gaye sabhi Python functions ki list hai:

Helper Functions (Utilities)
send_email

generate_otp

send_forgot_password_otp_email

hash_password

verify_password

create_access_token

decode_access_token

get_current_user

OracleDBManager Class Ke Methods
__init__

connect

disconnect

generate_and_save_otp

verify_otp

reset_password_with_otp

get_users_registered_by_admin

register_user

authenticate_user

insert_backlink_input

insert_audit_output

log_user_activity

save_session_metadata

get_user_profile

update_user_password

delete_session_data

invalidate_user_token

Audit Logic Functions
check_url_status

check_if_backlink_exists

detect_placement_type

check_anchor_text

check_link_type

get_country_from_ip

process_single_backlink_audit

Export aur File Processing Functions
validate_excel_file

parse_excel_file

create_excel_output

create_csv_output

create_pdf_output

create_summary_pdf

create_dashboard_pdf

Background Task
background_audit_processor

API Endpoints (FastAPI)
root

register_user

login_user

run_backlink_audit

upload_excel_for_audit

export_excel

export_csv

export_pdf

get_user_history

download_user_history_excel

get_dashboard_stats

download_dashboard_pdf

get_registered_users

forgot_password

reset_password

verify_otp_endpoint

export_range_excel

export_range_csv

export_range_pdf

view_range_data

view_range_preview

health_check

get_user_profile_endpoint

change_password_endpoint

logout_user_endpoint

delete_audit_session

cancel_audit_task

get_task_status

Startup/Shutdown Events
startup_event

shutdown_event

3. API Endpoint Ki List
Yahaan aapke FastAPI application mein define kiye gaye sabhi API endpoints hain:

GET /

POST /api/v1/auth/register

POST /api/v1/auth/login

POST /api/v1/audit/run

POST /api/v1/audit/upload-excel

GET /api/v1/export/excel/{session_id}

GET /api/v1/export/csv/{session_id}

GET /api/v1/export/pdf/{session_id}

GET /api/v1/user/history

GET /api/v1/user/history/download-excel

GET /api/v1/stats/dashboard

GET /api/v1/stats/dashboard/download-pdf

GET /api/v1/admin/registered-users

POST /api/v1/auth/forgot-password

POST /api/v1/auth/reset-password

POST /api/v1/auth/verify-otp

GET /api/v1/export-range/excel

GET /api/v1/export-range/csv

GET /api/v1/export-range/pdf

GET /api/v1/view-range/data

GET /api/v1/view-range/preview

GET /api/v1/health

GET /api/v1/user/profile

POST /api/v1/user/change-password

POST /api/v1/auth/logout

DELETE /api/v1/audit/delete/{session_id}

POST /api/v1/audit/cancel/{task_id}

GET /api/v1/audit/status/{task_id}

4. Saari SQL Queries Ki List
Yahaan code mein istemaal hui sabhi SQL queries ki list hai, function ke hisaab se group ki hui:

OracleDBManager Class ke andar:
generate_and_save_otp (function mein)

SQL

UPDATE T_USERS_AUTH 
SET PASSWORD_RESET_TOKEN = :1,
    PASSWORD_RESET_EXPIRY = :2,
    USER_MODIFIED_DATE = :3
WHERE USER_EMAIL = :4
verify_otp (function mein)

SQL

SELECT PASSWORD_RESET_TOKEN, PASSWORD_RESET_EXPIRY 
FROM T_USERS_AUTH
WHERE USER_EMAIL = :1 AND USER_ACTIVE = 'Y'
reset_password_with_otp (function mein)

SQL

UPDATE T_USERS_AUTH 
SET USER_PASSWORD_HASH = :1,
    PASSWORD_RESET_TOKEN = NULL,
    PASSWORD_RESET_EXPIRY = NULL,
    USER_MODIFIED_DATE = :2
WHERE USER_EMAIL = :3
get_users_registered_by_admin (function mein)

SQL

SELECT 
    USER_AUTH_KID,
    USER_EMAIL,
    USER_FULLNAME,
    USER_CREATED_DATE,
    USER_ACTIVE
FROM T_USERS_AUTH
WHERE REGISTERED_BY = :1
ORDER BY USER_CREATED_DATE DESC
register_user (function mein)

SQL

SELECT COUNT(*) FROM T_USERS_AUTH WHERE USER_EMAIL = :1
SQL

INSERT INTO T_USERS_AUTH 
(USER_EMAIL, USER_PASSWORD_HASH, USER_FULLNAME, 
USER_ROLE, USER_ACTIVE, USER_CREATED_DATE, REGISTERED_BY)
VALUES (:1, :2, :3, :4, :5, :6, :7)
RETURNING USER_AUTH_KID INTO :8
authenticate_user (function mein)

SQL

SELECT USER_AUTH_KID, USER_EMAIL, USER_PASSWORD_HASH, 
       USER_FULLNAME, USER_ACTIVE, USER_ROLE
FROM T_USERS_AUTH
WHERE USER_EMAIL = :1
insert_backlink_input (function mein)

SQL

INSERT INTO T_BACKLINKSINPUT 
(BACKLINKSINPUT_DATE, BACKLINKSINPUT_TIME, BACKLINKSINPUT_WEBSITENAME, 
 BACKLINKSINPUT_TARGET_URL, BACKLINKSINPUT_ANCHORTEXT, 
 BACKLINKSINPUT_SOURCEURL, BACKLINKSINPUT_CREATEDBY,
 BACKLINKSINPUT_CREATEDDATE, BACKLINKSINPUT_CLIENTNAME,
 BACKLINKSINPUT_CLIENTEMAIL, BACKLINKSINPUT_CLIENTWEBSITE,
 BACKLINKSINPUT_COSTPAID, BACKLINKSINPUT_VERIFIEDBY)
VALUES (:1, :2, :3, :4, :5, :6, :7, :8, :9, :10, :11, :12, :13)
RETURNING BACKLINKSINPUT_KID INTO :14
insert_audit_output (function mein)

SQL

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
log_user_activity (function mein)

SQL

INSERT INTO T_USER (
    USER_BACKLINKSINPUTKID, USER_BACKLINKSAUDITOUTPUTKID,
    BL_ACTIVITY_USERID, BL_ACTIVITY_TYPE, BL_ACTIVITY_TIMESTAMP
) VALUES (:1, :2, :3, :4, :5)
RETURNING USER_KID INTO :6
save_session_metadata (function mein)

SQL

INSERT INTO T_SESSION_METADATA (
    SESSION_ID, SESSION_USER_EMAIL, SESSION_CREATED_DATE,
    SESSION_TOTAL_ROWS, SESSION_SUCCESSFUL, SESSION_FAILED,
    SESSION_STATUS
) VALUES (:1, :2, :3, :4, :5, :6, :7)
RETURNING SESSION_KID INTO :8
get_user_profile (function mein)

SQL

SELECT USER_AUTH_KID, USER_EMAIL, USER_FULLNAME, 
       USER_CREATED_DATE, USER_ACTIVE
FROM T_USERS_AUTH
WHERE USER_EMAIL = :1
SQL

SELECT COUNT(*) FROM T_USER 
WHERE BL_ACTIVITY_USERID = :1
SQL

SELECT COUNT(*) FROM T_USER 
WHERE BL_ACTIVITY_USERID = :1 
AND TRUNC(BL_ACTIVITY_TIMESTAMP) = TRUNC(SYSDATE)
update_user_password (function mein)

SQL

UPDATE T_USERS_AUTH 
SET USER_PASSWORD_HASH = :1,
    USER_MODIFIED_DATE = :2
WHERE USER_EMAIL = :3
delete_session_data (function mein)

SQL

UPDATE T_SESSION_METADATA 
SET SESSION_STATUS = 'DELETED',
    SESSION_DELETED_DATE = :1
WHERE SESSION_ID = :2 
AND SESSION_USER_EMAIL = :3
invalidate_user_token (function mein)

SQL

UPDATE T_USERS_AUTH 
SET USER_LAST_LOGOUT = :1
WHERE USER_EMAIL = :2
API Endpoints ke andar:
get_user_history (function mein)

SQL

-- (Jab limit NAHI di ho)
SELECT 
    u.USER_KID, u.USER_BACKLINKSINPUTKID, u.BL_ACTIVITY_TIMESTAMP,
    i.BACKLINKSINPUT_WEBSITENAME, i.BACKLINKSINPUT_TARGET_URL, i.BACKLINKSINPUT_SOURCEURL,
    o.BL_AUDIT_OUT_LINK_STATUS, o.BL_AUDIT_OUT_ANCHOR_CORRECT
FROM T_USER u
LEFT JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
WHERE u.BL_ACTIVITY_USERID = :1
ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
SQL

-- (Jab limit di ho)
SELECT * FROM (
    SELECT 
        u.USER_KID, u.USER_BACKLINKSINPUTKID, u.BL_ACTIVITY_TIMESTAMP,
        i.BACKLINKSINPUT_WEBSITENAME, i.BACKLINKSINPUT_TARGET_URL, i.BACKLINKSINPUT_SOURCEURL,
        o.BL_AUDIT_OUT_LINK_STATUS, o.BL_AUDIT_OUT_ANCHOR_CORRECT
    FROM T_USER u
    LEFT JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
    LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
    WHERE u.BL_ACTIVITY_USERID = :1
    ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
) WHERE ROWNUM <= :2
download_user_history_excel (function mein)

SQL

SELECT 
    u.BL_ACTIVITY_TIMESTAMP,
    i.BACKLINKSINPUT_WEBSITENAME, i.BACKLINKSINPUT_TARGET_URL, i.BACKLINKSINPUT_SOURCEURL,
    o.BL_AUDIT_OUT_LINK_STATUS, o.BL_AUDIT_OUT_ANCHOR_CORRECT,
    o.BL_AUDIT_OUT_SOURCE_STATUS, o.BL_AUDIT_OUT_TARGET_STATUS,
    o.BL_AUDIT_OUT_PLACEMENT_TYPE, o.BL_AUDIT_OUT_LINKTYPE
FROM T_USER u
LEFT JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
WHERE u.BL_ACTIVITY_USERID = :1
ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
get_dashboard_stats (aur download_dashboard_pdf) (function mein - 11 queries)

SQL

-- 1. Total Audits
SELECT COUNT(*) FROM T_USER u WHERE BL_ACTIVITY_USERID = :1 AND BL_ACTIVITY_TYPE = 'AUDIT_COMPLETE' {date_filter}
-- 2. Today Audits
SELECT COUNT(*) FROM T_USER WHERE BL_ACTIVITY_USERID = :1 AND TRUNC(BL_ACTIVITY_TIMESTAMP) = TRUNC(SYSDATE)
-- 3. Weekly Audits
SELECT COUNT(*) FROM T_USER WHERE BL_ACTIVITY_USERID = :1 AND BL_ACTIVITY_TIMESTAMP >= TRUNC(SYSDATE, 'IW')
-- 4. Target URL Stats
SELECT COUNT(*) as total_target, ... FROM T_USER u JOIN T_BACKLINKSAUDITOUTPUT o ... WHERE u.BL_ACTIVITY_USERID = :1 {date_filter}
-- 5. Source URL Stats
SELECT COUNT(*) as total_source, ... FROM T_USER u JOIN T_BACKLINKSAUDITOUTPUT o ... WHERE u.BL_ACTIVITY_USERID = :1 {date_filter}
-- 6. Anchor Text Stats
SELECT COUNT(CASE WHEN o.BL_AUDIT_OUT_ANCHOR_CORRECT = 'YES' ... FROM T_USER u JOIN T_BACKLINKSAUDITOUTPUT o ... WHERE u.BL_ACTIVITY_USERID = :1 {date_filter}
-- 7. Placement Stats
SELECT COUNT(CASE WHEN o.BL_AUDIT_OUT_PLACEMENT_TYPE NOT IN ... FROM T_USER u JOIN T_BACKLINKSAUDITOUTPUT o ... WHERE u.BL_ACTIVITY_USERID = :1 {date_filter}
-- 8. Link Type Stats
SELECT COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE IN ... FROM T_USER u JOIN T_BACKLINKSAUDITOUTPUT o ... WHERE u.BL_ACTIVITY_USERID = :1 {date_filter}
-- 9. Backlink Found Stats
SELECT COUNT(CASE WHEN o.BL_AUDIT_OUT_LINK_STATUS LIKE '%EXISTS%' ... FROM T_USER u JOIN T_BACKLINKSAUDITOUTPUT o ... WHERE u.BL_ACTIVITY_USERID = :1 {date_filter}
-- 10. DoFollow/NoFollow Stats
SELECT COUNT(CASE WHEN o.BL_AUDIT_OUT_LINKTYPE = 'DoFollow' ... FROM T_USER u JOIN T_BACKLINKSAUDITOUTPUT o ... WHERE u.BL_ACTIVITY_USERID = :1 {date_filter}
-- 11. Total Cost
SELECT SUM(CASE WHEN i.BACKLINKSINPUT_COSTPAID IS NOT NULL ... FROM T_USER u JOIN T_BACKLINKSINPUT i ... WHERE u.BL_ACTIVITY_USERID = :1 {date_filter}
forgot_password (function mein)

SQL

SELECT USER_FULLNAME, USER_ROLE, USER_ACTIVE
FROM T_USERS_AUTH 
WHERE USER_EMAIL = :1
export_range_excel, export_range_csv, export_range_pdf (functions mein)

SQL

SELECT 
    i.BACKLINKSINPUT_DATE, i.BACKLINKSINPUT_WEBSITENAME, i.BACKLINKSINPUT_TARGET_URL, ... (aur bohot se columns)
FROM T_USER u
JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
WHERE u.BL_ACTIVITY_USERID = :1
{date_filter}
ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
view_range_data (function mein)

SQL

SELECT 
    u.USER_KID, i.BACKLINKSINPUT_KID, o.BACKLINKSAUDITOUTPUT_KID, ... (sabhi columns)
FROM T_USER u
JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
WHERE u.BL_ACTIVITY_USERID = :1
{date_filter}
ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
view_range_preview (function mein)

SQL

-- (Total count ke liye)
SELECT COUNT(*) FROM T_USER u
WHERE u.BL_ACTIVITY_USERID = :1
{date_filter}
SQL

-- (Pagination ke liye data fetch karna)
SELECT * FROM (
    SELECT 
        ROWNUM as rn,
        i.BACKLINKSINPUT_WEBSITENAME, ... (aur columns)
    FROM (
        SELECT 
            u.USER_KID, u.USER_BACKLINKSINPUTKID, u.USER_BACKLINKSAUDITOUTPUTKID, u.BL_ACTIVITY_TIMESTAMP
        FROM T_USER u
        WHERE u.BL_ACTIVITY_USERID = :1
        {date_filter}
        ORDER BY u.BL_ACTIVITY_TIMESTAMP DESC
    ) u
    JOIN T_BACKLINKSINPUT i ON u.USER_BACKLINKSINPUTKID = i.BACKLINKSINPUT_KID
    LEFT JOIN T_BACKLINKSAUDITOUTPUT o ON u.USER_BACKLINKSAUDITOUTPUTKID = o.BACKLINKSAUDITOUTPUT_KID
) WHERE rn > :offset AND rn <= :limit
delete_audit_session (function mein)

SQL

-- 1. Session verify karna
SELECT SESSION_KID, SESSION_CREATED_DATE, SESSION_STATUS
FROM T_SESSION_METADATA 
WHERE SESSION_ID = :1 AND SESSION_USER_EMAIL = :2
SQL

-- 2. Session records dhoondna
SELECT 
    u.USER_KID,
    u.USER_BACKLINKSINPUTKID,
    u.USER_BACKLINKSAUDITOUTPUTKID
FROM T_USER u
WHERE u.BL_ACTIVITY_USERID = :1
AND u.BL_ACTIVITY_TIMESTAMP >= :2 - INTERVAL '10' MINUTE
AND u.BL_ACTIVITY_TIMESTAMP <= :2 + INTERVAL '10' MINUTE
SQL

-- 3. Records delete karna (yeh queries loop mein chalti hain)
DELETE FROM T_USER WHERE USER_KID = :1
DELETE FROM T_BACKLINKSAUDITOUTPUT WHERE BACKLINKSAUDITOUTPUT_KID = :1
DELETE FROM T_BACKLINKSINPUT WHERE BACKLINKSINPUT_KID = :1
SQL

-- 4. Session ko 'DELETED' mark karna
UPDATE T_SESSION_METADATA 
SET SESSION_STATUS = 'DELETED',
    SESSION_DELETED_DATE = :1
WHERE SESSION_ID = :2 
AND SESSION_USER_EMAIL = :3