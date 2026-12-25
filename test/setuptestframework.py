"""Configure this in order to run the testcases."""

import os
import shutil
import tempfile

__version__ = "2.6.0.8"


def maketemp():
    temphome = tempfile.gettempdir()
    tempdir = os.path.join(temphome, "adodbapi_test")
    try:
        os.mkdir(tempdir)
    except:
        pass
    return tempdir


def cleanup(testfolder, mdb_name):
    try:
        os.unlink(os.path.join(testfolder, mdb_name))
    except:
        pass  # mdb database not present
    try:
        shutil.rmtree(testfolder)
        print("   cleaned up folder", testfolder)
    except:
        pass  # test package not present


def find_ado_path():
    return os.path.normpath(os.getcwd() + "/..")


# make a new package directory for the test copy of ado
def makeadopackage(testfolder):
    adoName = os.path.normpath(os.getcwd() + "/../adodbapi/adodbapi.py")
    adoPath = os.path.dirname(adoName)
    if os.path.exists(adoName):
        newpackage = os.path.join(testfolder, "adodbapi")
        try:
            os.makedirs(newpackage)
        except OSError:
            print(
                "*Note: temporary adodbapi package already exists: may be two versions running?"
            )
        for f in os.listdir(adoPath):
            if f.endswith(".py"):
                shutil.copy(os.path.join(adoPath, f), newpackage)
        return testfolder
    else:
        raise OSError("Cannot find source of adodbapi to test.")


def makelocaldb(server, database):
    """Create the database on a SQL Server LocalDB instance if it does not exist yet."""
    import adodbapi

    conn = adodbapi.connect(
        f"Provider=MSOLEDBSQL;Data Source={server};Integrated Security=SSPI;Initial Catalog=master",
        autocommit=True,  # CREATE DATABASE cannot run inside a transaction
    )
    try:
        crsr = conn.cursor()
        crsr.execute("SELECT DB_ID(?)", [database])
        row = crsr.fetchone()
        assert row is not None  # noqa: S101 # Not in a test class
        if row[0] is None:
            print(f"    ...Creating database {database} on {server}")
            crsr.execute("CREATE DATABASE [{}]".format(database.replace("]", "]]")))
    finally:
        conn.close()


def _com_call(obj, method, *args):
    """Call a method of a late-bound COM object (a System.__ComObject).

    IronPython binds COM methods by name; pythonnet does not, so call through .NET
    reflection, which goes through the object's IDispatch on both."""
    from System import Array, Object
    from System.Reflection import BindingFlags

    return obj.GetType().InvokeMember(
        method, BindingFlags.InvokeMethod, None, obj, Array[Object](list(args))
    )


def makemdb(testfolder, mdb_name):
    # following setup code borrowed from pywin32 odbc test suite
    # kindly contributed by Frank Millman.
    import os

    _accessdatasource = os.path.join(testfolder, mdb_name)
    if os.path.isfile(_accessdatasource):
        print("using JET database=", _accessdatasource)
    else:
        from System import Activator, Type  # DAO through .NET COM interop

        # Create a brand-new database - what is the story with these?
        dbe = None
        for suffix in (".36", ".35", ".30"):
            try:
                dbe = Activator.CreateInstance(
                    Type.GetTypeFromProgID("DAO.DBEngine" + suffix)
                )
                break
            except:
                pass
        if dbe:
            print("    ...Creating ACCESS db at " + _accessdatasource)
            newdb = _com_call(
                dbe,
                "CreateDatabase",
                _accessdatasource,
                ";LANGID=0x0409;CP=1252;COUNTRY=0",  # dbLangGeneral
            )
            _com_call(newdb, "Close")
        else:
            print("    ...copying test ACCESS db to " + _accessdatasource)
            mdbName = os.path.abspath(
                os.path.join(os.path.dirname(__file__), "..", "examples", "test.mdb")
            )
            import shutil

            shutil.copy(mdbName, _accessdatasource)

    return _accessdatasource
