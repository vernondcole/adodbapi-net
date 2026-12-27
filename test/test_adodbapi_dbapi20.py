"""This module depends on the dbapi20 compliance tests created by Stuart Bishop
(see db-sig mailing list history for info)"""

import os
import platform
import random
import sys
import threading
import unittest

import dbapi20
import setuptestframework

print(__doc__)

_alphabet = "PYFGCRLAOEUIDHTNSQJKXBMWVZ"  # why, yes, I (vernondcole) do happen to use a dvorak keyboard
tmp = "".join([random.choice(_alphabet) for x in range(9)])
mdb_name = "xx_" + tmp + ".mdb"  # generate a non-colliding name for the temporary .mdb
testfolder = setuptestframework.maketemp()
if "--package" in sys.argv:
    pth = setuptestframework.makeadopackage(testfolder)
    sys.argv.remove("--package")
else:
    pth = setuptestframework.find_ado_path()
if pth not in sys.path:
    sys.path.insert(1, pth)

import adodbapi
from adodbapi import is64bit

db = adodbapi

if "--verbose" in sys.argv:
    db.adodbapi.verbose = 3

print(adodbapi.version)
print("Tested with dbapi20", dbapi20.__version__)

node = platform.node()

conn_kws = {}
# if None, will use macro to fill in node name
host = os.environ.get("ADODBAPI_MSSQL_HOST", r"(localdb)\MSSQLLocalDB")
localdb = host.lower().startswith("(localdb)")
instance = r"%s\SQLEXPRESS"
conn_kws["name"] = os.environ.get("ADODBAPI_MSSQL_DATABASE", "adotest")

# blank implies Windows security
conn_kws["user"] = os.environ.get(
    "ADODBAPI_MSSQL_USER", "" if localdb else "adotestuser"
)
conn_kws["password"] = os.environ.get(
    "ADODBAPI_MSSQL_PASSWORD", "" if localdb else "Sq1234567"
)
if localdb:
    setuptestframework.makelocaldb(host, conn_kws["name"])
# macro definition for keyword "security" using macro "auto_security"
conn_kws["macro_auto_security"] = "security"

if host is None:
    conn_kws["macro_getnode"] = ["host", instance]
else:
    conn_kws["host"] = host

conn_kws["provider"] = (
    "Provider={};DataTypeCompatibility=80;MARS Connection=True;".format(
        os.environ.get("ADODBAPI_MSSQL_PROVIDER", "MSOLEDBSQL")
    )
)
connStr = "%(provider)s; %(security)s; Initial Catalog=%(name)s;Data Source=%(host)s"
if "--odbc" in sys.argv:  # an ODBC driver, as on Linux, which has no OLE DB
    sys.argv.remove("--odbc")  # unittest would reject it
    del conn_kws["provider"], conn_kws["macro_auto_security"]
    conn_kws["driver"] = os.environ.get(
        "ADODBAPI_MSSQL_ODBC_DRIVER", "ODBC Driver 17 for SQL Server"
    )
    connStr = "Driver={%(driver)s};Server=%(host)s;Database=%(name)s;TrustServerCertificate=yes;"
    if conn_kws["user"]:
        connStr += "Uid=%(user)s;Pwd=%(password)s;"
    else:
        connStr += "Trusted_Connection=yes;"
elif sys.platform == "win32" and node != "z-PC":
    pass  # default should make a local SQL Server connection
elif node == "xxx":  # try Postgres database
    connStr = "Driver={PostgreSQL Unicode};Server=25.223.161.222;Database=adotest;uid=adotestuser;pwd=12345678;"
elif node == "yyy":  # ACCESS data base is known to fail some tests.
    if is64bit.Python():
        driver = "Microsoft.ACE.OLEDB.12.0"
    else:
        driver = "Microsoft.Jet.OLEDB.4.0"
    testmdb = setuptestframework.makemdb(testfolder, mdb_name)
    connStr = rf"Provider={driver};Data Source={testmdb}"

print(f"Using Connection String like={connStr}")

# Work around pythonnet/pythonnet#2757: on free-threaded Python, threads that make pythonnet's
# first conversion of a Python error at the same moment crash the process, and connecting makes
# one (a failed overload match). pytest-run-parallel starts each test in several threads at once,
# so connect once here, in the main thread, before any of them.
# Remove this once pyproject.toml requires a pythonnet release with the fix (pythonnet PR #2758).
if not getattr(sys, "_is_gil_enabled", lambda: True)():
    try:
        db.connect(connStr, **conn_kws).close()
    except Exception as e:  # the tests will report the problem
        print(f"Warm-up connection failed: {e!r}")
print(f"Keywords={conn_kws!r}")


class test_adodbapi(dbapi20.DatabaseAPI20Test):
    driver = db
    connect_args = (connStr,)
    connect_kw_args = conn_kws

    def __init__(self, arg):
        dbapi20.DatabaseAPI20Test.__init__(self, arg)
        self._used_prefixes = set()

    # pytest-run-parallel runs the same test in several threads at once, between a single setUp and tearDown.
    # Each thread needs its own tables, so these can't be constants like in the base class.
    @property
    def table_prefix(self):  # type: ignore[override]
        prefix = f"dbapi20test_{threading.get_ident()}_"
        self._used_prefixes.add(prefix)
        return prefix

    @property
    def ddl1(self):  # type: ignore[override]
        return f"create table {self.table_prefix}booze (name varchar(20))"

    @property
    def ddl2(self):  # type: ignore[override]
        return f"create table {self.table_prefix}barflys (name varchar(20), drink varchar(30))"

    def getTestMethodName(self):
        return self.id().split(".")[-1]

    def setUp(self):
        # Call superclass setUp In case this does something in the
        # future
        dbapi20.DatabaseAPI20Test.setUp(self)
        if self.getTestMethodName() == "test_callproc":
            con = self._connect()
            engine = con.dbms_name
            # print(f"Using database Engine={engine}")
            if engine != "MS Jet":
                sql = """
                    create procedure templower
                        @theData varchar(50)
                    as
                        select lower(@theData)
                """
            else:  # Jet
                sql = """
                    create procedure templower
                        (theData varchar(50))
                    as
                        select lower(theData);
                """
            cur = con.cursor()
            try:
                cur.execute(sql)
                con.commit()
            except:
                pass
            cur.close()
            con.close()
            self.lower_func = "templower"

    def tearDown(self):
        if self.getTestMethodName() == "test_callproc":
            con = self._connect()
            cur = con.cursor()
            try:
                cur.execute("drop procedure templower")
            except:
                pass
            con.commit()
        for prefix in self._used_prefixes:
            self.xddl1 = f"drop table {prefix}booze"
            self.xddl2 = f"drop table {prefix}barflys"
            dbapi20.DatabaseAPI20Test.tearDown(self)

    def help_nextset_setUp(self, cur):
        """Should create a procedure called deleteme, after the table prefix,
        that returns two result sets, first the number of rows in booze then "name from booze"
        """
        sql = f"""
            create procedure {self.table_prefix}deleteme as
            begin
                select count(*) from {self.table_prefix}booze
                select name from {self.table_prefix}booze
            end
        """
        cur.execute(sql)

    def help_nextset_tearDown(self, cur):
        """If cleaning up is needed after nextSetTest"""
        try:
            cur.execute(f"drop procedure {self.table_prefix}deleteme")
        except:
            pass

    def test_nextset(self):
        con = self._connect()
        try:
            cur = con.cursor()

            stmts = [self.ddl1] + self._populate()
            for sql in stmts:
                cur.execute(sql)

            self.help_nextset_setUp(cur)

            cur.callproc(f"{self.table_prefix}deleteme")
            numberofrows = cur.fetchone()
            if not isinstance(numberofrows, adodbapi.apibase.SQLrow):
                self.fail("fetchone returned no row")
            self.assertEqual(numberofrows[0], 6)
            self.assertTrue(cur.nextset())
            names = cur.fetchall()
            self.assertEqual(len(names), len(self.samples))
            s = cur.nextset()
            self.assertIsNone(s, "No more return sets, should return None")
        finally:
            try:
                self.help_nextset_tearDown(cur)
            finally:
                con.close()

    def test_setoutputsize(self):
        pass


if __name__ == "__main__":
    unittest.main()
    setuptestframework.cleanup(testfolder, None)
