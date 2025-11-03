from passlib.context import CryptContext

pwd_context = CryptContext(schemes=["bcrypt"], deprecated="auto")
password = "SecurePass123"
hash = pwd_context.hash(password)
print(f"Hash successful: {hash[:20]}...")
print(f"Verify: {pwd_context.verify(password, hash)}")