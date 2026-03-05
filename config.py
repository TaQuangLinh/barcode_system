import os
from dotenv import load_dotenv

load_dotenv()

# Lấy đường dẫn MongoDB từ file .env (chúng ta sẽ tạo sau)
MONGO_URI = os.getenv("MONGO_URI", "mongodb://localhost:27017/")
DB_NAME = "kho_hang_db"