# adodbapi-net

(Formerly `adodbapi-ironpython`.)

A Python DB-API 2.0 (PEP 249) module that makes it easy to use Microsoft ADO
for connecting with databases and other data sources, for **IronPython 3** and for
**CPython** (through pythonnet).

It uses ADO.NET and works with either kind of connection: an **OLE DB** provider, using the
same `Provider=...` connection strings as ADO, or an **ODBC** driver (`Driver=...` or
`DSN=...`). Code imports it as `adodbapi`, as before.

> **On CPython, pick one adodbapi.** pywin32 also includes an `adodbapi` (ADO through COM,
> Windows only). Both install the `adodbapi` folder, so use either pywin32's or this package
> in one Python environment, not both.

## Which adodbapi?

adodbapi now comes in three lines, with separate version numbers:

| Package | Versions | For |
| --- | --- | --- |
| `adodbapi` | 2.6.x | IronPython 3, using ADO through COM |
| pywin32 | 2.7 and up | CPython on Windows: adodbapi is included in pywin32, using ADO through COM |
| `adodbapi-net` (this page) | 3.x | IronPython 3, and CPython with pythonnet, using ADO.NET with OLE DB or ODBC |

## Installation

* **IronPython 3.4 or higher:**

  ```shell
  ipy -m pip install adodbapi-net
  ```

  Both this package and `adodbapi` 2.6.x install the `adodbapi` folder, so uninstall
  `adodbapi` first if you have it (`ipy -m pip uninstall adodbapi`).

  OLE DB support comes with the IronPython builds for .NET Framework (`ipy.exe` and
  `ipy32.exe` from the IronPython installer). On .NET 6 or later on Windows, also install the
  `System.Data.OleDb` NuGet package. On Linux there is no OLE DB: use ODBC, with
  `ADODBAPI_ODBC_ASSEMBLY` set as described for CPython below.

* **CPython 3.8 or higher, with pythonnet (installed with it):**

  ```shell
  pip install adodbapi-net
  ```

  If pywin32 is installed in the same environment, its `adodbapi` and this one share the
  `adodbapi` folder: use a separate virtual environment for this package.

  On Windows, pythonnet uses .NET Framework, which includes both OLE DB and ODBC.
  On .NET (Core), for example on Linux, there is no OLE DB; for ODBC, get
  `System.Data.Odbc.dll` from its NuGet package and set `ADODBAPI_ODBC_ASSEMBLY` to its path.

## Bug reports

* **adodbapi-net (IronPython or CPython):** <https://github.com/vernondcole/adodbapi-net/issues>
  (IronPython bug tracking has moved there from SourceForge.)
* **pywin32's adodbapi:** <https://github.com/mhammond/pywin32/issues>

## Features

* 100% DB-API 2.0 (PEP 249) compliant (including most extensions and recommendations).
* Includes pyunit test cases that describe how to use the module.
* Fully implemented in Python.
* Licensed under the LGPL license, which means that it can be used freely even in
  commercial programs subject to certain restrictions.
* The user can choose between paramstyles: 'qmark' 'named' 'format' 'pyformat' 'dynamic'
* Supports data retrieval by column name, e.g.:

  ```python
  for row in myCursor.execute("select name,age from students"):
      print("Student", row.name, "is", row.age, "years old.")
  ```

* Supports user-definable system-to-Python data conversion functions
  (selected by ADO data type, or by column)

## Numeric columns

If you do not like the default operation of returning Numeric columns as decimal.Decimal,
you can select other options by the user defined conversion feature. Try:

```python
adodbapi.apibase.variantConversions[adodbapi.ado_consts.adNumeric] = (
    adodbapi.apibase.cvtString
)
```

or:

```python
adodbapi.apibase.variantConversions[adodbapi.ado_consts.adNumeric] = (
    adodbapi.apibase.cvtFloat
)
```

or:

```python
adodbapi.apibase.variantConversions[adodbapi.ado_consts.adNumeric] = (
    write_your_own_conversion_function
)
```

## Release notes

### 3.1

The first release published on PyPI as `adodbapi-net`.

* Runs on CPython through pythonnet (3.0 or later), as well as on IronPython 3.
  On CPython, `setup.py` uses setuptools and installs pythonnet.
* Runs on .NET (Core) as well as .NET Framework. System.Data.OleDb and System.Data.Odbc are
  loaded only where this .NET runtime has them, and a connection string for a missing provider
  raises `NotSupportedError`. `ADODBAPI_ODBC_ASSEMBLY` can name the System.Data.Odbc.dll to load.
* MariaDB/MySQL over ODBC: Decimal parameters, and ints that would be sent as NUMERIC, are
  sent as text, because MariaDB Connector/ODBC rounded NUMERIC parameters through a double.
* On CPython, a cursor or connection dropped without `close()` no longer leaves its driver
  handle to the .NET finalizer thread, which crashed 64-bit MySQL Connector/ODBC. The handle
  is released at the next `connect()`, cursor command or `close()`, or at exit.
* SQL Server's newer date and time types
  ([pywin32 issue 1669](https://github.com/mhammond/pywin32/issues/1669)):
  * `time` columns are read as `datetime.time`, and `datetime.time` works as a parameter
    (before, it raised "Cannot convert ... to COMdate"). A time with microseconds is sent
    as text, because the OLE DB and ODBC time parameter types hold whole seconds only.
    Any other TIME column that .NET reads as a TimeSpan is read the same way, and a
    value outside 0 to 24 hours (MySQL's TIME is a duration) as `datetime.timedelta`.
  * `datetimeoffset` columns are read as aware `datetime` objects with their UTC offset.
    On SQL Server, an aware `datetime` parameter is sent as ISO 8601 text, so the offset
    is kept; before, it was dropped.
  * `datetime2` keeps its full precision, as in 3.0. `date` columns are read as a
    `datetime` at midnight, as ADO did.
  * Over OLE DB, `cursor.description` gives these columns the type codes 145 (`time`) and
    146 (`datetimeoffset`), which are the OLE DB type numbers and compare equal to
    `adodbapi.DATETIME`.
  * Over ODBC, System.Data.Odbc cannot read `time` or `datetimeoffset` columns ("Unknown
    SQL type"). adodbapi now raises `NotSupportedError` with a hint: use OLE DB
    (`Provider=MSOLEDBSQL`), or CAST the column in the query. Parameters of both types work.
* Tested by CI on Windows (IronPython and CPython 3.14 + pythonnet, 32- and 64-bit) and on
  Linux (.NET 8, through unixODBC).

### 3.0

Published on PyPI as `adodbapi-ironpython`, the earlier name of `adodbapi-net`.
Code still imports it as `adodbapi`.

* adodbapi now uses ADO.NET (System.Data) instead of ADO through COM.
* It works with either OLE DB providers or ODBC drivers, chosen by the connection string.
  Existing ADO connection strings (`Provider=...`) keep working through
  System.Data.OleDb. ODBC connection strings (`Driver=...`, `DSN=...`, or
  `Provider=MSDASQL;...`) go straight to System.Data.Odbc, with no ADO bridge in between;
  the `Provider=MSDASQL` part is removed, because ADO.NET does not support that provider.
* Result sets are read completely when a query executes, as ADO client-side cursors did:
  rowcount is exact, many cursors can be open on one connection, and nextset() works.
* Full date and time precision: datetime parameters and values keep their microseconds
  where the database and driver do (SQL Server over OLE DB keeps 100 ns; Access over OLE DB
  and SQL Server over ODBC keep milliseconds; the Access ODBC driver keeps whole seconds).
  This fixes SourceForge bug #21.
* The fixes of 2.6.4 (SourceForge bugs #15, #17, #23, #25 and #27) are included.
* If a connection taken from the ADO.NET connection pool turns out to be dead (dropped by the
  server while it waited in the pool), `connect()` closes it and connects once more (with a RuntimeWarning),
  and raises `OperationalError` with the real error if that fails too.
* Changed: `connection.connector` is the OleDbConnection or OdbcConnection,
  `cursor.rs` is the current result set (not an ADO Recordset), and `cursor.cmd` is
  the ADO.NET command.
* Changed: the `mode` connect keyword and `defaultCursorLocation` no longer do anything.
* Changed: description's display_size is None.
* uniqueidentifier (GUID) columns are returned as strings like `"{71A4F49E-...}"`, as with ADO.
* Test suite: `--odbc` runs the Access and MS-SQL tests through ODBC drivers.
* Driver statements are released as soon as a cursor runs its next command or is closed,
  and nothing calls the driver from the .NET finalizer thread: some ODBC drivers (MySQL
  Connector/ODBC among them) can crash the process otherwise.
* An error from a driver that gives no message (the Access ODBC driver does this) now names
  the exception, its HResult and the driver's SQLState and native error code.

### 2.6.4

Bug fixes from the old SourceForge tracker (<https://sourceforge.net/p/adodbapi/bugs/>):

* \#15: dates before 1899-12-30 were stored and read with the time of day subtracted
  (1810-12-25 13:15:22 came back as 1810-12-24 10:44:38).
* \#17: a datetime parameter with a sub-second part raised "Application uses a value of the
  wrong type". Milliseconds are now kept (SQL Server needs a datetime2 column for exact
  milliseconds; its datetime type rounds to 1/300 second).
* \#23: callproc on a missing procedure, or one the user may not execute, raised "You must
  supply -1 parameters" instead of the server's error.
* \#25: setting connection.autocommit = False did not begin a transaction, so commit() failed.
* \#27: an empty string parameter was stored as a single space.

Not fixed: #21, reading datetime2 values keeps only milliseconds. ADO's COM date type holds
no more; adodbapi-ironpython 3.0 (ADO.NET, now adodbapi-net) keeps full precision.

### 2.6.3

* Published on PyPI as `adodbapi` (IronPython only); the copy in pywin32 continues as 2.7 and later.
* IronPython bug tracking has moved to <https://github.com/vernondcole/adodbapi-net/issues>
* IronPython maintenance release, based on 2.6.2. IronPython support was removed from the
  copy of adodbapi in pywin32 (<https://github.com/mhammond/pywin32/tree/main/adodbapi>).
* IronPython only: the CPython (pywin32) code, the Remote/Server (PyRO) modules and mxDateTime
  support have been removed. Installing or importing on CPython stops with a message to
  install pywin32 instead.
* Fixed for IronPython 3: it reports sys.platform as 'win32', not 'cli', so IronPython was not detected.
* Fixed for IronPython 3: Command.Execute() needs Reference[object] for the rows-affected count.
* Fixed for IronPython 3: binary parameters are passed as a .NET byte array,
  and float subclasses as plain floats.
* Fixed: the 'getenv' connection string macro failed because 'os' was not imported.
* Fixed: setup.py could not read a double-quoted `__version__`.
* Integer parameters are now sent to ADO as numbers (Int32 or Int64), not as strings.
* Removed schema_table.py, which had not worked; use Connection.get_table_names().
* Test suite: the MS-SQL tests now use the "adotest" database on this computer's SQL Server LocalDB,
  `(localdb)\MSSQLLocalDB`, with Windows security, and create the database if needed.
  They run by default when LocalDB is installed; "--nomssql" turns them off.
  test_adodbapi_dbapi20.py uses it too.
* Tested with IronPython 3.4.2 against Access and SQL Server LocalDB:
  adodbapitest.py and test_adodbapi_dbapi20.py pass.

### 2.6.2

* The definitive source has been moved to <https://github.com/mhammond/pywin32/tree/master/adodbapi>.
* Remote has proven too hard to configure and test with Pyro4. I am moving it to unsupported status
  until I can change to a different connection method.

### 2.6

* A cursor.prepare() method and support for prepared SQL statements.
* Lots of refactoring, especially of the Remote and Server modules (still to be treated as Beta code).
* The quick start document 'quick_reference.odt' will export as a nice-looking pdf.
* Added paramstyles 'pyformat' and 'dynamic'. If your 'paramstyle' is 'named' you *must* pass a
  dictionary of parameters to your .execute() method. If your 'paramstyle' is 'format' 'pyformat'
  or 'dynamic', you *may* pass a dictionary of parameters -- provided your SQL operation string is
  formatted correctly.

### 2.5

* Remote module: (works on Linux!) allows a Windows computer to serve ADO databases via PyRO
* Server module: PyRO server for ADO. Run using a command like `C:>python -m adodbapi.server`
  (server has simple connection string macros: is64bit, getuser, sql_provider, auto_security)
* Brief documentation included. See adodbapi/examples folder adodbapi.rtf
* New connection method conn.get_table_names() --> list of names of tables in database
* Vastly refactored. Data conversion things have been moved to the new adodbapi.apibase module.
* Many former module-level attributes are now class attributes. (Should be more thread-safe)
* Connection objects are now context managers for transactions and will commit or rollback.
* Cursor objects are context managers and will automatically close themselves.
* Autocommit can be switched on and off.
* Keyword and positional arguments on the connect() method work as documented in PEP 249.
* Keyword arguments from the connect call can be formatted into the connection string.
* New keyword arguments defined, such as: autocommit, paramstyle, remote_proxy, remote_port.
* **Breaking change:** variantConversion lookups are simplified: the following will raise KeyError:

  ```python
  oldconverter = adodbapi.variantConversions[adodbapi.adoStringTypes]
  ```

  Refactor as:

  ```python
  oldconverter = adodbapi.variantConversions[adodbapi.adoStringTypes[0]]
  ```

## License

LGPL, see <http://www.opensource.org/licenses/lgpl-license.php>

## Documentation

* Home page (older releases): <http://sourceforge.net/projects/adodbapi>
* Look at quick_reference.md
* PEP 249: <https://peps.python.org/pep-0249/>
* Read the examples in the examples folder
* and look at the test cases in the test folder.

## Mailing lists

The adodbapi mailing lists have been deactivated. See "Bug reports" above.
