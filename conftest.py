"""Pytest-configuratie.

Zet de database- en secret-omgevingsvariabelen voordat testmodules web_app
importeren, zodat tests altijd tegen een wegwerp-SQLite-database draaien en
nooit tegen een echte DATABASE_URL of app.db in de repository.
"""

import os
import tempfile

_TEST_DB_FD, _TEST_DB_PATH = tempfile.mkstemp(prefix="excel_sorteren_test_", suffix=".db")
os.close(_TEST_DB_FD)

os.environ["DATABASE_URL"] = "sqlite:///" + _TEST_DB_PATH.replace("\\", "/")
os.environ["ENCRYPTION_MASTER_KEY"] = "pytest-master-key-0123456789abcdef"
os.environ["JWT_SECRET"] = "pytest-jwt-secret-0123456789abcdef"
