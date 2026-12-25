"""adodbapi - A python DB API 2.0 (PEP 249) interface to Microsoft data providers

Copyright (C) 2002 Henrik Ekelund, versions 2.1 and later by Vernon Cole
* http://sourceforge.net/projects/pywin32
* https://github.com/mhammond/pywin32
* http://sourceforge.net/projects/adodbapi

    This library is free software; you can redistribute it and/or
    modify it under the terms of the GNU Lesser General Public
    License as published by the Free Software Foundation; either
    version 2.1 of the License, or (at your option) any later version.

    This library is distributed in the hope that it will be useful,
    but WITHOUT ANY WARRANTY; without even the implied warranty of
    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
    Lesser General Public License for more details.

    You should have received a copy of the GNU Lesser General Public
    License along with this library; if not, write to the Free Software
    Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA

    django adaptations and refactoring by Adam Vandenberg

DB-API 2.0 specification: http://www.python.org/dev/peps/pep-0249/

This package runs only on IronPython 3.
On CPython, use the adodbapi that is included in pywin32.

Version 3 talks to databases through ADO.NET (System.Data) instead of ADO over COM:
  * OLE DB connection strings ("Provider=...") use System.Data.OleDb.
  * ODBC connection strings ("Driver=...", "DSN=...", or "Provider=MSDASQL") use System.Data.Odbc.
Result sets are read completely when a query executes, as ADO's client-side cursors did,
so rowcount is exact, several cursors can be open on one connection, and nextset() works.
"""

import atexit
import collections
import datetime
import decimal
import numbers
import os
import re
import sys
import warnings
import weakref
from typing import TYPE_CHECKING, Any, Callable

from . import ado_consts as adc, apibase as api, process_connect_string

if TYPE_CHECKING:
    from System.Data.Common import DbCommand, DbConnection, DbParameter
    from typing_extensions import Literal, Protocol

    class _CommandBuilder(Protocol):
        """OleDbCommandBuilder or OdbcCommandBuilder: DeriveParameters is static on each
        of them, not on their base class DbCommandBuilder."""

        def DeriveParameters(self, command: DbCommand) -> None: ...


def _installed_version():
    """The installed package's version, from its metadata ("0+unknown" if there is none to read)."""
    try:
        try:
            from importlib.metadata import version
        except ImportError:  # new in Python 3.8
            from importlib_metadata import version
        return version("adodbapi-net")
    # Not installed (a source checkout), or no backport. PackageNotFoundError is an ImportError, except
    # in importlib_metadata 1.1.3 (the last for Python 3.4), where it is a FileNotFoundError by mistake.
    except (ImportError, FileNotFoundError):
        return "0+unknown"


__version__ = _installed_version()
version = "adodbapi v" + __version__

try:
    verbose = int(os.environ["ADODBAPI_VERBOSE"])
except:
    verbose = False
if verbose:
    print(version)

# --- ADO.NET (System.Data) objects
import clr

clr.AddReference("System.Data")
try:  # .NET (Core): System.Data only forwards to System.Data.Common, which pythonnet needs by name
    clr.AddReference("System.Data.Common")
except Exception:
    pass  # .NET Framework: the types are in System.Data itself
from collections.abc import Mapping

from System import (
    Array,
    Byte,
    DateTime,
    DBNull,
    Decimal as SystemDecimal,
    Enum,
    IDisposable,
    Int32,
    Int64,
    Object,
    TimeSpan,
)
from System.Data import CommandType, ConnectionState, IsolationLevel, ParameterDirection
from System.Globalization import CultureInfo


# -----------------  data provider selection -----------------
class _DataProvider:
    """The ADO.NET classes used for one kind of connection string, and how its column
    type codes map to ADO type codes (which adodbapi uses for conversions and type objects)."""

    def __init__(
        self,
        name: str,
        connection: "Callable[[str], DbConnection]",
        command: "Callable[[str, DbConnection], DbCommand]",
        parameter: "Callable[[], DbParameter]",
        builder: "_CommandBuilder",
        type_enum: "type[Enum]",
        to_ado: "Mapping[int, int] | None",
    ) -> None:
        self.name = name
        self.Connection = connection
        self.Command = command
        self.Parameter = parameter
        self.CommandBuilder = builder
        self.type_enum = type_enum
        self._to_ado = to_ado
        """`{provider type code: ADO type code}`, or `None` for identity"""
        self._from_ado: "dict[int, int]" = {}
        if to_ado:
            for code, ado in to_ado.items():
                self._from_ado.setdefault(ado, code)

    def ado_type(self, provider_type):
        code = int(provider_type)
        if self._to_ado is None:
            return code
        return self._to_ado.get(code, adc.adVariant)

    def parameter_type(self, adotype):
        if self._to_ado is None:
            code = adotype
        else:
            code = self._from_ado.get(adotype, self._from_ado[adc.adVarWChar])
        return Enum.ToObject(self.type_enum, code)


def _import_provider(kind, env_var):
    """The classes of ADO.NET provider System.Data.<kind> (OleDb or Odbc), or None if
    this .NET runtime does not have it.

    .NET Framework has both in System.Data. .NET (Core) has neither built in: they are
    the NuGet packages System.Data.OleDb (Windows only) and System.Data.Odbc. Their
    assembly is found by name, where the runtime looks for assemblies, or at the path
    in environment variable env_var.
    """
    module_name = "System.Data." + kind
    suffixes = ("Connection", "Command", "Parameter", "CommandBuilder", "Type")
    names = [kind + suffix for suffix in suffixes]

    def try_import():
        try:
            module = __import__(module_name, fromlist=names)
            return [getattr(module, name) for name in names]
        except Exception:
            return None

    classes = try_import()
    if classes is None:
        try:
            clr.AddReference(module_name)
        except Exception:
            pass
        classes = try_import()
    path = os.environ.get(env_var)
    if classes is None and path:
        try:
            if hasattr(clr, "AddReferenceToFileAndPath"):  # IronPython
                clr.AddReferenceToFileAndPath(path)
            else:  # pythonnet: before 3.1, clr.AddReference takes a full path for an assembly name
                from System.Reflection import Assembly

                Assembly.LoadFrom(path)
        except Exception as e:
            warnings.warn(f"{env_var}: could not load {path}: {e}")
        classes = try_import()
    return classes


_oledb_classes = _import_provider("OleDb", "ADODBAPI_OLEDB_ASSEMBLY")
_odbc_classes = _import_provider("Odbc", "ADODBAPI_ODBC_ASSEMBLY")
if _oledb_classes is None and _odbc_classes is None:
    raise ImportError(
        "adodbapi: this .NET runtime has neither System.Data.OleDb nor System.Data.Odbc.\n"
        "On .NET (Core), get System.Data.Odbc.dll from its NuGet package (on Linux,\n"
        "runtimes/linux/lib/<framework>/; on macOS, runtimes/osx/...) and set ADODBAPI_ODBC_ASSEMBLY to its path."
    )

# OleDbType values are the ADO DataTypeEnum values, so no mapping is needed.
_OLEDB = (
    None
    if _oledb_classes is None
    else _DataProvider("OleDb", *(_oledb_classes + [None]))
)


def _odbc_type_map(OdbcType):
    names = [  # OdbcType name, ADO type -- the first ADO entry for each type is used for parameters
        ("NVarChar", adc.adVarWChar),
        ("NChar", adc.adWChar),
        ("NText", adc.adLongVarWChar),
        ("VarChar", adc.adVarChar),
        ("Char", adc.adChar),
        ("Text", adc.adLongVarChar),
        ("Int", adc.adInteger),
        ("SmallInt", adc.adSmallInt),
        ("TinyInt", adc.adUnsignedTinyInt),
        ("BigInt", adc.adBigInt),
        ("Bit", adc.adBoolean),
        ("Double", adc.adDouble),
        ("Real", adc.adSingle),
        ("Numeric", adc.adNumeric),
        ("Decimal", adc.adDecimal),
        ("DateTime", adc.adDBTimeStamp),
        ("SmallDateTime", adc.adDBTimeStamp),
        ("Date", adc.adDBDate),
        ("Time", adc.adDBTime),
        ("VarBinary", adc.adVarBinary),
        ("Binary", adc.adBinary),
        ("Image", adc.adLongVarBinary),
        ("Timestamp", adc.adBinary),
        ("UniqueIdentifier", adc.adGUID),
    ]
    result = {}
    for name, ado in names:
        member = getattr(OdbcType, name, None)
        if member is not None:
            result[int(member)] = ado
    return result


_ODBC = None
if _odbc_classes is not None:
    _ODBC = _DataProvider(
        "Odbc", *(_odbc_classes + [_odbc_type_map(_odbc_classes[-1])])
    )
    # ADO types that ODBC parameters spell differently from the column types above
    _ODBC._from_ado.update({
        adc.adBSTR: _ODBC._from_ado[adc.adVarWChar],
        adc.adDate: _ODBC._from_ado[adc.adDBTimeStamp],
        adc.adEmpty: _ODBC._from_ado[adc.adVarWChar],
        # SQL_NUMERIC is core ODBC; some drivers (Access) reject SQL_DECIMAL and SQL_BIGINT parameters
        adc.adDecimal: _ODBC._from_ado[adc.adNumeric],
    })

_PROVIDER_KEY = re.compile(r"(?i)(^|;)\s*provider\s*=\s*([^;]*);?")


def choose_data_provider(connection_string):
    """Decide which ADO.NET data provider handles this connection string.

    --> (provider, connection string to give it)
    OLE DB strings name a Provider. ADO used the OLE DB provider for ODBC (MSDASQL)
    for ODBC strings, which ADO.NET does not support, so those go to System.Data.Odbc
    with the "Provider=MSDASQL" part removed.
    """
    m = _PROVIDER_KEY.search(connection_string)
    if m is None:
        # ADO's default provider was MSDASQL (ODBC)
        provider, string = (_ODBC, connection_string)
    elif m.group(2).strip().upper().startswith("MSDASQL"):
        stripped = (
            connection_string[: m.start()] + m.group(1) + connection_string[m.end() :]
        )
        provider, string = _ODBC, stripped.strip("; ")
    else:
        if _OLEDB is None:
            raise api.NotSupportedError(
                "This .NET runtime has no OLE DB provider (System.Data.OleDb is Windows only):"
                " use an ODBC connection string (Driver=... or DSN=...)"
            )
        return _OLEDB, connection_string
    if provider is None:
        raise api.NotSupportedError(
            "This .NET runtime has no System.Data.Odbc: set ADODBAPI_ODBC_ASSEMBLY to the path"
            " of System.Data.Odbc.dll"
        )
    return provider, string


# ADO isolation level constants --> System.Data.IsolationLevel
_ISOLATION_LEVELS = {
    adc.adXactUnspecified: IsolationLevel.Unspecified,
    adc.adXactChaos: IsolationLevel.Chaos,
    adc.adXactReadUncommitted: IsolationLevel.ReadUncommitted,
    adc.adXactBrowse: IsolationLevel.ReadUncommitted,
    adc.adXactCursorStability: IsolationLevel.ReadCommitted,
    adc.adXactReadCommitted: IsolationLevel.ReadCommitted,
    adc.adXactRepeatableRead: IsolationLevel.RepeatableRead,
    adc.adXactSerializable: IsolationLevel.Serializable,
    adc.adXactIsolated: IsolationLevel.Serializable,
}

_DIRECTION_TO_ADO = {
    ParameterDirection.Input: adc.adParamInput,
    ParameterDirection.Output: adc.adParamOutput,
    ParameterDirection.InputOutput: adc.adParamInputOutput,
    ParameterDirection.ReturnValue: adc.adParamReturnValue,
}


def _net_exception(exc):
    """The .NET exception behind a Python exception caught from ADO.NET, if any."""
    return getattr(exc, "clsException", exc)


def _provider_errors(exc):
    """The OleDbError/OdbcError items of an ADO.NET exception (empty if it has none)."""
    errors = getattr(_net_exception(exc), "Errors", None)
    if errors is None:
        return []
    try:
        return list(errors)
    except TypeError:
        return []


def _error_text(exc):
    net = _net_exception(exc)
    text = str(getattr(net, "Message", exc) or "").strip()
    if text:
        return text
    # Some drivers (the Access ODBC driver, for one) raise with an empty message:
    # say what was raised, and the provider's error records.
    parts = [type(net).__name__]
    hresult = getattr(net, "HResult", None)
    if hresult is not None:
        parts.append("HResult 0x%08X" % (hresult & 0xFFFFFFFF))
    for e in _provider_errors(exc):
        parts.append(
            "SQLState {}, native error {}: {}".format(
                getattr(e, "SQLState", "?"),
                getattr(e, "NativeError", "?"),
                getattr(e, "Message", ""),
            )
        )
    return "; ".join(parts)


# -----------------  The .connect method -----------------
def connect(*args, **kwargs):  # --> a db-api connection object
    """Connect to a database.

    call using:
    :connection_string -- An OLE DB or ODBC formatted connection string, see:
         * http://www.connectionstrings.com
         * https://learn.microsoft.com/en-us/dotnet/framework/data/adonet/connection-strings
    :timeout -- A command timeout value, in seconds (default 30 seconds)
    """
    co = Connection()  # make an empty connection object

    kwargs = process_connect_string.process(args, kwargs, True)

    try:  # connect to the database, using the connection information in kwargs
        co.connect(kwargs)
        return co
    except Exception as e:
        message = f'Error opening connection to "{co.connection_string}"'
        raise api.OperationalError(_error_text(e), message)


# so you could use something like:
#   myConnection.paramstyle = 'named'
# The programmer may also change the default.
#   For example, if I were using django, I would say:
#     import adodbapi as Database
#     Database.adodbapi.paramstyle = 'format'

# ------- other module level defaults --------
defaultIsolationLevel = adc.adXactReadCommitted
#  Set defaultIsolationLevel on module level before creating the connection.
#   For example:
#   import adodbapi, ado_consts
#   adodbapi.adodbapi.defaultIsolationLevel=ado_consts.adXactBrowse"
#
# defaultCursorLocation is kept so old code that sets it still runs. Version 3 always
# reads result sets completely, which is how ADO's client-side cursors (adUseClient) worked.
defaultCursorLocation = adc.adUseClient

dateconverter: api.TimeConverter = api.pythonDateTimeConverter()  # default


def format_parameters(parameters, show_value=False):
    """Format a collection of ADO.NET command parameters.

    Used by error reporting in _execute_command.
    """
    try:
        desc = []
        for p in parameters:
            text = f"Name: {p.ParameterName}, Dir.: {p.Direction}, Type: {p.DbType}, Size: {p.Size}"
            if show_value:
                text += f', Value: "{p.Value}"'
            text += f", Precision: {p.Precision}, Scale: {p.Scale}"
            desc.append(text)
        return "[" + "\n".join(desc) + "]"
    except:
        return "[]"


def _to_dotnet(value, adotype):
    """Convert a Python parameter value for ADO.NET.

    --> (value, ADO type to declare, precision or None, scale or None)
    """
    if value is None:
        return DBNull.Value, adotype, None, None

    if adotype in api.adoBinaryTypes or isinstance(
        value, (bytes, bytearray, memoryview)
    ):
        return Array[Byte](list(bytes(value))), adc.adVarBinary, None, None

    if isinstance(value, str):
        return str(value), adotype, None, None

    if isinstance(value, bool):
        return bool(value), adc.adBoolean, None, None

    if isinstance(value, decimal.Decimal):
        _sign, digits, exponent = value.as_tuple()
        if isinstance(exponent, str):  # "F", "n" or "N"
            raise api.DataError(f"{value} cannot be sent as an exact number")
        digit_count = len(digits)
        if exponent >= 0:
            precision, scale = digit_count + exponent, 0
        else:
            scale = -exponent
            precision = max(digit_count, scale)
        try:
            net = SystemDecimal.Parse(format(value, "f"), CultureInfo.InvariantCulture)
        except Exception:
            # outside the range of a .NET Decimal: let the database convert the digits
            return format(value, "f"), adc.adVarWChar, None, None
        return net, adc.adDecimal, precision, scale

    if isinstance(value, datetime.time):
        # A TimeSpan as DBTime (OLE DB) or Time (ODBC), which hold whole seconds only:
        # with a fraction, send the text, which the server converts (SQL Server's time keeps 100 ns).
        if value.microsecond:
            return value.replace(tzinfo=None).isoformat(), adc.adVarWChar, None, None
        return (
            TimeSpan(value.hour, value.minute, value.second),
            adc.adDBTime,
            None,
            None,
        )

    if isinstance(value, datetime.datetime):
        # Build the .NET DateTime directly: a COM date keeps only milliseconds, and SQL
        # Server rounds a Date parameter to the whole second (SourceForge bugs #17, #21).
        net = DateTime(
            value.year, value.month, value.day, value.hour, value.minute, value.second
        ).AddTicks(value.microsecond * 10)
        if value.microsecond:
            # scale 7: 100 ns, DateTime's resolution
            return (net, adc.adDBTimeStamp, None, 7)
        return net, adc.adDate, None, None

    if type(value) in dateconverter.types:
        return DateTime.FromOADate(dateconverter.COMDate(value)), adc.adDate, None, None

    if isinstance(value, int):
        # IronPython holds some ints as .NET BigInteger (large values, results of **,
        # int subclasses), which ADO.NET will not accept. Pass an explicit size.
        if -(2**31) <= value < 2**31:
            return Int32(value), adc.adInteger, None, None
        if -(2**63) <= value < 2**63:
            return Int64(value), adc.adBigInt, None, None
        return _to_dotnet(decimal.Decimal(value), adc.adDecimal)

    if isinstance(value, float):
        return float(value), adc.adDouble, None, None  # also unwraps float subclasses

    return value, adotype, None, None


def _make_parameter(
    provider, name, value, jet=False, decimal_as_text=False, offset_as_text=False
):
    """Create an input parameter for the Python value.

    jet: the database is Jet/ACE (Access), which rejects fractional seconds in a
    DBTimeStamp parameter but keeps milliseconds in a Date parameter.
    decimal_as_text: send exact numbers (Decimal, and ints sent as NUMERIC) as text.
    MariaDB Connector/ODBC (3.1 and 3.2) converts a NUMERIC parameter to a double, so
    digits past the 15th or so are lost; the server converts text exactly.
    offset_as_text: send an aware datetime as ISO 8601 text with its UTC offset (SQL Server,
    for datetimeoffset). Neither OLE DB nor ODBC in ADO.NET has a parameter type that keeps
    the offset; otherwise it is dropped and the clock time is sent.
    """
    if (
        offset_as_text
        and isinstance(value, datetime.datetime)
        and value.utcoffset() is not None
    ):
        p = provider.Parameter()
        p.ParameterName = name
        p.Direction = ParameterDirection.Input
        _set_parameter_type(provider, p, adc.adVarWChar)
        p.Value = value.isoformat()
        return p
    adotype = api.pyTypeToADOType(value)
    net_value, adotype, precision, scale = _to_dotnet(value, adotype)
    if (
        # a datetime with a fraction
        adotype == adc.adDBTimeStamp
        and precision is None
        and jet
        and provider is _OLEDB
    ):
        adotype, scale = adc.adDate, None
    p = provider.Parameter()
    p.ParameterName = name
    p.Direction = ParameterDirection.Input
    if adotype == adc.adEmpty:  # a Null needs some type; ADO used Integer
        adotype = adc.adInteger
    elif adotype == adc.adBSTR:
        adotype = adc.adVarWChar
    elif adotype == adc.adBigInt and provider is _ODBC:
        # some ODBC drivers (Access) do not implement SQL_BIGINT parameters: send it as NUMERIC
        assert isinstance(value, numbers.Integral)  # the only values sent as adBigInt
        net_value = SystemDecimal(net_value)
        adotype, precision, scale = adc.adNumeric, len(str(abs(int(value)))), 0
    if decimal_as_text and adotype in (adc.adDecimal, adc.adNumeric):
        # the only values sent as exact numbers
        assert isinstance(value, (decimal.Decimal, numbers.Integral))
        exact = (
            value if isinstance(value, decimal.Decimal) else decimal.Decimal(int(value))
        )
        net_value, adotype, precision, scale = (
            format(exact, "f"),
            adc.adVarWChar,
            None,
            None,
        )
    _set_parameter_type(provider, p, adotype)
    if scale is not None:
        if precision is not None:  # None for the fractional seconds of a timestamp
            p.Precision = min(precision, 255)
        p.Scale = min(scale, 255)
    p.Value = net_value
    return p


_ODBC_UNKNOWN_TYPE_HINT = (
    "System.Data.Odbc cannot read this column type. For SQL Server's time (SQL type -154)"
    " and datetimeoffset (-155), connect through OLE DB (Provider=MSOLEDBSQL), or CAST the"
    " column in the query (AS datetime2, or AS varchar to keep the offset)."
)


def _set_parameter_type(provider: _DataProvider, p, adotype):
    if provider is _OLEDB:
        p.OleDbType = provider.parameter_type(adotype)
    else:
        p.OdbcType = provider.parameter_type(adotype)


def _parameter_ado_type(provider: _DataProvider, p):
    if provider is _OLEDB:
        return provider.ado_type(p.OleDbType)
    return provider.ado_type(p.OdbcType)


class _ColumnMajor:
    """Rows read from a data reader, indexed [column, row] like the array ADO's GetRows returned."""

    def __init__(self, rows) -> None:
        self.rows = rows

    def __getitem__(self, item):
        column, row = item
        return self.rows[row][column]

    def __len__(self) -> int:
        return len(self.rows)


class _ResultSet:
    """One result set read completely from an ADO.NET data reader."""

    def __init__(self, columns, rows) -> None:
        # list of (name, ADO type, size, precision, scale, null_ok)
        self.columns = columns
        self.rows = rows  # list of tuples of .NET values
        self.position = 0  # next row to fetch


def _oledb_variant_type(precision, scale):
    """The type of a column that System.Data.OleDb reads as VARIANT.

    It has no OleDbType for SQL Server's time (DBTYPE_DBTIME2) and datetimeoffset
    (DBTYPE_DBTIMESTAMPOFFSET), so it reads them as VARIANT, and the provider gives their
    text. Their precision is the length of that text, and their scale (0 to 7) the digits
    of the fraction: time is 8 to 16 characters, datetimeoffset 26 to 34. A sql_variant
    column has neither.
    """
    try:
        precision, scale = int(precision), int(scale)
    except (TypeError, ValueError):
        return adc.adVariant
    if 0 <= scale <= 7:
        if 8 <= precision <= 16:
            return adc.adDBTime2
        if 26 <= precision <= 34:
            return adc.adDBTimeStampOffset
    return adc.adVariant


def _describe_columns(reader, provider):
    columns = []
    schema = reader.GetSchemaTable()
    for i in range(reader.FieldCount):
        name = reader.GetName(i)
        ado_type = adc.adVariant
        size = precision = scale = None
        null_ok = True
        if schema is not None and i < schema.Rows.Count:
            row = schema.Rows[i]

            def get(column, row=row):
                try:
                    v = row[column]
                except Exception:
                    return None
                return None if v is DBNull.Value else v

            if get("ProviderType") is not None:
                ado_type = provider.ado_type(get("ProviderType"))
            size, precision, scale = (
                get("ColumnSize"),
                get("NumericPrecision"),
                get("NumericScale"),
            )
            if provider is _OLEDB and ado_type == adc.adVariant:
                ado_type = _oledb_variant_type(precision, scale)
            allow = get("AllowDBNull")
            null_ok = True if allow is None else bool(allow)
        columns.append((name, ado_type, size, precision, scale, null_ok))
    return columns


class _DeadConnection(Exception):
    """An ADO.NET connection that is no longer usable (for internal use in connect)."""


# Driver objects (commands, connections) whose Python owner was dropped without close().
# Left to the garbage collector, .NET frees their driver handles on its finalizer
# thread, possibly while the program is using the same connection on its own thread.
# On CPython (pythonnet), __del__ runs while the .NET objects are still alive, so it
# queues them here (no driver call), and they are released on a user thread: at the
# next connect(), cursor command or close(), and at exit.
# On IronPython, __del__ itself runs on the finalizer thread, in the same batch as the
# driver handles' own finalizers, which run anyway: queuing would only hand back
# objects whose handles are already freed (and those can spoil the connection pool).
_orphans: "collections.deque[IDisposable]" = collections.deque()
_queue_dropped = sys.implementation.name != "ironpython"


def _dispose_all(queue):
    """Dispose the driver objects in a deque, on the calling thread."""
    while True:
        try:
            obj = queue.popleft()
        except IndexError:
            return
        try:
            obj.Dispose()
        except Exception:
            pass


atexit.register(_dispose_all, _orphans)


# # # # # ----- the Class that defines a connection ----- # # # # #
class Connection:
    # include connection attributes as class attributes required by api definition.
    Warning = api.Warning
    Error = api.Error
    InterfaceError = api.InterfaceError
    DataError = api.DataError
    DatabaseError = api.DatabaseError
    OperationalError = api.OperationalError
    IntegrityError = api.IntegrityError
    InternalError = api.InternalError
    NotSupportedError = api.NotSupportedError
    ProgrammingError = api.ProgrammingError
    FetchFailedError = api.FetchFailedError  # (special for django)
    # ...class attributes... (can be overridden by instance attributes)
    verbose = api.verbose

    @property
    def dbapi(self):  # a proposed db-api version 3 extension.
        "Return a reference to the DBAPI module for this Connection."
        return api

    def __init__(self) -> None:  # now define the instance attributes
        # Let it error if a connection is used before calling connect or after calling close
        self.connector: DbConnection = None  # type: ignore[assignment]
        """The ADO.NET connection (OleDbConnection or OdbcConnection)"""
        # Let it error if a connection is used before calling connect
        self.data_provider: _DataProvider = None  # type: ignore[assignment]
        self.paramstyle = api.paramstyle
        self.supportsTransactions = False
        self.connection_string = ""
        self.cursors: weakref.WeakValueDictionary[int, Cursor] = (
            weakref.WeakValueDictionary()
        )
        self._orphan_cmds: collections.deque[DbCommand] = collections.deque()
        """Commands of cursors dropped unclosed"""
        self.dbms_name = ""
        self._jet = False
        """The database is Jet/ACE (Access)"""
        self._decimal_as_text = False
        """Send exact numbers as text (see _make_parameter)"""
        self._offset_as_text = False
        """Send aware datetimes as text (see _make_parameter)"""
        self.dbms_version = ""
        self.errorhandler: "Callable[[Connection, Cursor | None, type[api.Error], object], object] | None" = (
            # Use the standard error handler for this instance
            None
        )
        self.transaction_level = 0  # 0 == Not in a transaction, at the top level
        self.transaction = None
        """The open ADO.NET transaction, if any"""
        self.last_error: "Exception | None" = None
        """The last ADO.NET exception seen, for printADOerrors()"""
        self._autocommit = False
        self.messages: "list[tuple[type[api.Error], object]]" = []

    def connect(self, kwargs) -> None:
        if verbose > 9:
            print("kwargs=", repr(kwargs))
        try:
            # insert keyword arguments
            self.connection_string = kwargs["connection_string"] % kwargs
        except Exception:
            self._raiseConnectionError(
                KeyError, "Python string format error in connection string->"
            )
        self.timeout = kwargs.get("timeout", 30)
        self.kwargs = kwargs
        _dispose_all(_orphans)
        self.data_provider, provider_string = choose_data_provider(
            self.connection_string
        )
        if verbose:
            print(
                f'{version} attempting ({self.data_provider.name}): "{provider_string}"'
            )
        self._autocommit = bool(kwargs.get("autocommit", False))
        # A connection from the ADO.NET pool may already be dead (dropped by the server
        # while it waited in the pool); some ODBC drivers do not report that to the pool.
        # If so, clear the pool and connect once more.
        for attempt in (1, 2):
            self.connector = self.data_provider.Connection(provider_string)
            self.connector.Open()
            try:
                self._initialize_connection(provider_string, kwargs)
                break
            except _DeadConnection as e:
                # Close only this connection: clearing the whole pool
                # (ReleaseObjectPool) while other connections are open can crash
                # a native ODBC driver.
                try:
                    self.connector.Close()
                except Exception:
                    pass
                # Let it error if a connection is used before a successful connect
                self.connector = None  # type: ignore[assignment]
                if attempt == 1:
                    warnings.warn(
                        f"adodbapi: the connection was dead ({e.args[0]}); reconnecting",
                        RuntimeWarning,
                    )
                else:
                    self._raiseConnectionError(
                        api.OperationalError, "The connection failed: " + e.args[0]
                    )
        if "paramstyle" in kwargs:
            self.paramstyle = kwargs["paramstyle"]  # the setter checks it
        self.messages = []
        if verbose:
            print(f"adodbapi New connection at {id(self):X}")

    def _connection_is_dead(self, error):
        """Did this error leave the ADO.NET connection unusable?"""
        try:
            if self.connector.State != ConnectionState.Open:
                return True
        except Exception:
            return True
        net = getattr(error, "clsException", error)  # IronPython: the .NET exception
        try:
            for (
                record
            ) in net.Errors:  # OdbcException: SQLSTATE class 08 is a connection error
                if str(record.SQLState).startswith("08"):
                    return True
        except Exception:
            pass
        return "connection has been disabled" in str(error).lower()

    def _initialize_connection(self, provider_string, kwargs):
        """Read the server's details and find out whether it supports transactions.

        Raises _DeadConnection if the connection turns out to be unusable.
        """
        self.dbms_name = ""
        self.dbms_version = ""
        try:
            info = self.connector.GetSchema("DataSourceInformation").Rows[0]
            self.dbms_name = str(info["DataSourceProductName"])
            self.dbms_version = str(info["DataSourceProductVersion"])
        except Exception as e:
            if self._connection_is_dead(e):
                raise _DeadConnection(_error_text(e))
            if verbose:
                print("adodbapi: could not read DataSourceInformation:", _error_text(e))
            try:
                self.dbms_version = str(self.connector.ServerVersion)
            except Exception:
                pass
        dbms = (self.dbms_name + " " + provider_string).lower()
        self._jet = any(name in dbms for name in ("jet", "ace.oledb", "access"))
        self._decimal_as_text = self.data_provider is _ODBC and any(
            name in dbms for name in ("mariadb", "mysql")
        )
        self._offset_as_text = (
            "sql server" in dbms or "sqloledb" in dbms or "msoledbsql" in dbms
        )

        self._autocommit = bool(kwargs.get("autocommit", False))
        try:  # find out whether the data source supports transactions
            self._begin_transaction()
            self.supportsTransactions = True
            if self._autocommit:
                self._end_transaction(commit=False)
        except Exception as e:
            self.transaction = None
            if self._connection_is_dead(e):
                raise _DeadConnection(_error_text(e))
            if verbose:
                print("adodbapi: transactions not supported:", _error_text(e))
            self.supportsTransactions = False
            self._autocommit = True

    def _begin_transaction(self):
        level = _ISOLATION_LEVELS.get(
            defaultIsolationLevel, IsolationLevel.ReadCommitted
        )
        self.transaction = self.connector.BeginTransaction(level)
        self.transaction_level = 1

    def _end_transaction(self, commit):
        tx, self.transaction = self.transaction, None
        self.transaction_level = 0
        if tx is not None:
            if commit:
                tx.Commit()
            else:
                tx.Rollback()

    def _raiseConnectionError(self, errorclass, errorvalue):
        eh = self.errorhandler
        if eh is None:
            eh = api.standardErrorHandler
        eh(self, None, errorclass, errorvalue)

    def _closeAdoConnection(self):  # all v2.1 Rose
        """close the underlying ADO.NET connection,
        rolling it back first if a transaction is open."""
        if self.connector is None:
            return
        try:
            self._end_transaction(commit=False)
        except:
            pass
        self.connector.Close()
        if verbose:
            print(f"adodbapi Closed connection at {id(self):X}")

    def close(self) -> None:
        """Close the connection now (rather than whenever __del__ is called).

        The connection will be unusable from this point forward;
        an Error (or subclass) exception will be raised if any operation is attempted with the connection.
        The same applies to all cursor objects trying to use the connection.
        """
        # copy the list, then close each one
        for crsr in list(self.cursors.values()):
            crsr.close(dont_tell_me=True)  # close without back-link clearing
        self.messages = []
        _dispose_all(self._orphan_cmds)
        _dispose_all(_orphans)
        try:
            self._closeAdoConnection()  # v2.1 Rose
        except Exception as e:
            self._raiseConnectionError(api.InternalError, _error_text(e))

        # Let it error if a connection is used before after calling close
        self.connector = None  # type: ignore[assignment] # v2.4.2.2 fix subtle timeout bug

    def commit(self) -> None:
        """Commit any pending transaction to the database.

        Note that if the database supports an auto-commit feature,
        this must be initially off. An interface method may be provided to turn it back on.
        Database modules that do not support transactions should implement this method with void functionality.
        """
        self.messages = []
        if not self.supportsTransactions:
            return

        try:
            self._end_transaction(commit=True)
            if verbose > 1:
                print(f"commit done on connection at {id(self):X}")
            if not self._autocommit:
                self._begin_transaction()
        except Exception as e:
            self._raiseConnectionError(api.ProgrammingError, _error_text(e))

    def _rollback(self):
        """In case a database does provide transactions this method causes the the database to roll back to
        the start of any pending transaction. Closing a connection without committing the changes first will
        cause an implicit rollback to be performed.

        If the database does not support the functionality required by the method, the interface should
        throw an exception in case the method is used.
        The preferred approach is to not implement the method and thus have Python generate
        an AttributeError in case the method is requested. This allows the programmer to check for database
        capabilities using the standard hasattr() function.

        For some dynamically configured interfaces it may not be appropriate to require dynamically making
        the method available. These interfaces should then raise a NotSupportedError to indicate the
        non-ability to perform the roll back when the method is invoked.
        """
        self.messages = []
        if self.transaction is not None:
            try:
                self._end_transaction(commit=False)
                if verbose > 1:
                    print(f"rollback done on connection at {id(self):X}")
                if not self._autocommit:
                    self._begin_transaction()
            except Exception as e:
                self._raiseConnectionError(api.ProgrammingError, _error_text(e))

    @property
    def rollback(self) -> Callable[[], None]:
        """The rollback method, only when the database supports transactions.

        Otherwise there is no such attribute (AttributeError), so `hasattr(connection, "rollback")`
        tells whether the database supports transactions.
        """
        if not self.supportsTransactions:
            raise AttributeError("this data provider does not support Rollback")
        return self._rollback

    @property
    def autocommit(self) -> bool:
        """Whether each operation is committed as it runs (extension).

        Changing it rolls back any pending transaction.
        Setting it has no effect if the database does not support transactions.
        """
        return self._autocommit

    @autocommit.setter
    def autocommit(self, value: bool) -> None:
        if not self.supportsTransactions:
            return
        # Coercion redundant, kept for backwards compatibility
        self._autocommit = bool(value)
        try:
            self._rollback()  # must clear any outstanding transactions
            if not value and self.transaction is None:
                self._begin_transaction()
        except:
            pass

    @property
    def paramstyle(self) -> "api.ParamStyle":
        """The paramstyle of this connection's new cursors, one of `api.accepted_paramstyles`."""
        return self._paramstyle

    @paramstyle.setter
    def paramstyle(self, value: "api.ParamStyle"):
        if value not in api.accepted_paramstyles:
            self._raiseConnectionError(
                api.NotSupportedError,
                f'paramstyle="{value}" not in: {api.accepted_paramstyles!r}',
            )
        # An errorhandler that does not raise lets the value through
        self._paramstyle: "api.ParamStyle" = value

    @property
    def variantConversions(self) -> "api.MultiMap[Callable[[Any], object]]":
        """This connection's own conversion functions, used instead of `api.variantConversions`.

        AttributeError until it is set. Setting it stores a copy, so the mapping
        assigned is never changed. Delete it to go back to the module's conversions.
        """
        return self._variantConversions

    @variantConversions.setter
    def variantConversions(
        self, value: "Mapping[int, Callable[[Any], object]]"
    ) -> None:
        self._variantConversions = api.MultiMap(value)

    @variantConversions.deleter
    def variantConversions(self) -> None:
        del self._variantConversions

    def cursor(self):
        "Return a new Cursor Object using the connection."
        self.messages = []
        return Cursor(self)

    def _i_am_here(self, crsr):
        "message from a new cursor proclaiming its existence"
        oid = id(crsr)
        self.cursors[oid] = crsr

    def _i_am_closing(self, crsr):
        "message from a cursor giving connection a chance to clean up"
        try:
            del self.cursors[id(crsr)]
        except:
            pass

    def printADOerrors(self) -> None:
        """Print the details of the last data provider error."""
        if self.last_error is None:
            return
        errors = _provider_errors(self.last_error)
        print(f"Data provider errors: ({len(errors)}) {_error_text(self.last_error)}")
        for e in errors:
            print(f"Description: {e.Message}")
            print(f"Source: {e.Source}")
            print(f"NativeError: {e.NativeError}")
            print(f"SQL State: {e.SQLState}")

    def _suggest_error_class(self, exc=None):
        """Introspect a data provider error and determine an appropriate error class.

        Error.SQLState is a SQL-defined error condition, per the SQL specification:
        http://www.contrib.andrew.cmu.edu/~shadow/sql/sql1992.txt

        The 23000 class of errors are integrity errors.
        Error 40002 is a transactional integrity error.
        """
        for e in _provider_errors(exc if exc is not None else self.last_error):
            state = str(e.SQLState)
            if state.startswith("23") or state == "40002":
                return api.IntegrityError
        return api.DatabaseError

    def __del__(self) -> None:
        # IronPython runs this on the .NET finalizer thread, at the same time as the
        # program's own threads, and CPython may run it from any thread's garbage
        # collection: calling into the driver from here (rollback, Close) can corrupt a
        # driver that is busy on another connection.  On CPython, queue the connection
        # and its dropped commands, to be released by the next connect() or close() on a
        # user thread (closing an ADO.NET connection rolls back an open transaction);
        # on IronPython only drop the reference (see _orphans).
        if not _queue_dropped:
            # Only drop the reference: no driver call on the finalizer thread
            self.connector = None  # type: ignore[assignment]
            return
        orphans = getattr(self, "_orphan_cmds", None)
        if orphans:
            _orphans.extend(orphans)
            orphans.clear()
        # Only drop the reference: no driver call on the finalizer thread
        connector, self.connector = getattr(self, "connector", None), None  # type: ignore[assignment]
        if connector is not None:
            _orphans.append(connector)

    def __enter__(self):  # Connections are context managers
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if exc_type:
            self._rollback()  # automatic rollback on errors
        else:
            self.commit()

    def get_table_names(self):
        schema = self.connector.GetSchema("Tables")
        return [str(row["TABLE_NAME"]) for row in schema.Rows]


# # # # # ----- the Class that defines a cursor ----- # # # # #
class Cursor:
    ## ** api required attributes:
    ## description...
    ##    This read-only attribute is a sequence of 7-item sequences.
    ##    Each of these sequences contains information describing one result column:
    ##        (name, type_code, display_size, internal_size, precision, scale, null_ok).
    ##    This attribute will be None for operations that do not return rows or if the
    ##    cursor has not had an operation invoked via the executeXXX() method yet.
    ##    The type_code can be interpreted by comparing it to the Type Objects specified in the section below.
    ## rowcount...
    ##    This read-only attribute specifies the number of rows that the last executeXXX() produced
    ##    (for DQL statements like select) or affected (for DML statements like update or insert).
    ##    The attribute is -1 in case no executeXXX() has been performed on the cursor or
    ##    the rowcount of the last operation is not determinable by the interface.[7]
    ## arraysize...
    ##    This read/write attribute specifies the number of rows to fetch at a time with fetchmany().
    ##    It defaults to 1 meaning to fetch a single row at a time.
    ##    Implementations must observe this value with respect to the fetchmany() method,
    ##    but are free to interact with the database a single row at a time.
    ##    It may also be used in the implementation of executemany().
    ## ** extension attributes:
    ## paramstyle...
    ##   allows the programmer to override the connection's default paramstyle
    ## errorhandler...
    ##   allows the programmer to override the connection's default error handler

    def __init__(self, connection: Connection) -> None:
        self.command = None
        self._ado_prepared: 'bool | Literal["setup"]' = False
        self.messages: "list[tuple[type[api.Error], object]]" = []
        self.connection: Connection = connection
        self.paramstyle = connection.paramstyle
        """Used for overriding the paramstyle"""
        self._parameter_names: list[str] = []
        self.recordset_is_remote = False
        # None until _new_command, and after close. Let it error if used then
        self.cmd: "DbCommand" = None  # type: ignore[assignment]
        """The ADO.NET command last executed"""
        self.rs = None
        """The ADO recordset for this cursor"""
        self._results: list[_ResultSet] = []
        """All result sets of the last command"""
        self._result_index = 0
        self.recordset_format = api.RS_ARRAY
        self.converters: list[Callable[[object], object]] = []
        """Conversion function for each column"""
        self.columnNames: dict[str, int] = {}
        """Names of columns {lowercase name : number,...}"""
        self.numberOfColumns = 0
        self._description = None
        self.rowcount = -1
        self.errorhandler = connection.errorhandler
        self.arraysize = 1
        connection._i_am_here(self)
        if verbose:
            print(
                f"{version} New cursor at {id(self):X} on conn {id(self.connection):X}"
            )

    def __iter__(self):  # [2.1 Zamarev]
        return iter(self.fetchone, None)  # [2.1 Zamarev]

    def prepare(self, operation) -> None:
        self.command = operation
        self._description = None
        self._ado_prepared = "setup"

    def __next__(self):
        r = self.fetchone()
        if r:
            return r
        raise StopIteration

    def __enter__(self):
        "Allow database cursors to be used with context managers."
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        "Allow database cursors to be used with context managers."
        self.close()

    def _raiseCursorError(self, errorclass, errorvalue):
        eh = self.errorhandler
        if eh is None:
            eh = api.standardErrorHandler
        eh(self.connection, self, errorclass, errorvalue)

    def build_column_info(self, result_set) -> None:
        self.converters = []  # conversion function for each column
        self.columnNames = {}  # names of columns {lowercase name : number,...}
        self._description = None
        if result_set is None:
            self.rs = None
            self.numberOfColumns = 0
            return
        self.rs = result_set
        self.numberOfColumns = len(result_set.columns)
        try:
            varCon = self.connection.variantConversions
        except AttributeError:
            varCon = api.variantConversions
        for i, column in enumerate(result_set.columns):
            name, ado_type = column[0], column[1]
            try:
                # conversion function for this column
                self.converters.append(varCon[ado_type])
            except KeyError:
                self._raiseCursorError(
                    api.InternalError, f"Data column of Unknown ADO type={ado_type}"
                )
            self.columnNames[name.lower()] = i  # columnNames lookup

    def _makeDescriptionFromRS(self):
        if self.rs is None:
            self._description = None
            return
        self._description = [
            (name, ado_type, None, size, precision, scale, null_ok)
            for name, ado_type, size, precision, scale, null_ok in self.rs.columns
        ]

    def get_description(self):
        if not self._description:
            self._makeDescriptionFromRS()
        return self._description

    @property
    def description(self):
        return self.get_description()

    def format_description(self, d):
        """Format db_api description tuple for printing."""
        if self.description is None:
            self._makeDescriptionFromRS()
        if self.description is None:
            return "None"
        if isinstance(d, int):
            d = self.description[d]
        desc = "Name= {}, Type= {}, DispSize= {}, IntSize= {}, Precision= {}, Scale= {} NullOK={}".format(
            d[0],
            adc.adTypeNames.get(d[1], str(d[1]) + " (unknown type)"),
            d[2],
            d[3],
            d[4],
            d[5],
            d[6],
        )
        return desc

    def close(self, dont_tell_me=False) -> None:
        """Close the cursor now (rather than whenever __del__ is called).
        The cursor will be unusable from this point forward; an Error (or subclass)
        exception will be raised if any operation is attempted with the cursor.
        """
        if self.connection is None:
            return
        self.messages = []
        self.rs = None
        self._results = []
        self._dispose_command()
        if not dont_tell_me:
            # take me off the connection's cursors list
            self.connection._i_am_closing(self)
        self.connection = None  # type: ignore[assignment]  # this will make all future method calls on me throw an exception
        if verbose:
            print(f"adodbapi Closed cursor at {id(self):X}")

    def __del__(self) -> None:
        # Possibly on the .NET finalizer thread: queue the command for release on a user
        # thread, without calling the driver (see Connection.__del__), then do the
        # Python-side cleanup.
        cmd, self.cmd = getattr(self, "cmd", None), None  # type: ignore[assignment]
        if cmd is not None and _queue_dropped:
            conn = getattr(self, "connection", None)
            if conn is not None and conn.connector is not None:
                # released by this connection's next command
                conn._orphan_cmds.append(cmd)
            else:
                _orphans.append(cmd)
        try:
            self.close()
        except:
            pass

    def _dispose_command(self):
        """Release the last command's driver statement now, on this thread.

        Left to the garbage collector, the statement is freed on the finalizer thread,
        possibly while this connection is running another command, which some ODBC
        drivers (MySQL Connector/ODBC) do not survive."""
        cmd, self.cmd = self.cmd, None  # type: ignore[assignment]
        if cmd is not None:
            try:
                cmd.Dispose()
            except Exception:
                pass

    def _new_command(self, command_type=CommandType.Text):
        self._dispose_command()
        self.messages = []

        if self.connection is None:
            self._raiseCursorError(api.InterfaceError, None)
            return
        _dispose_all(self.connection._orphan_cmds)
        _dispose_all(_orphans)
        try:
            provider = self.connection.data_provider
            self.cmd = provider.Command(self.commandText, self.connection.connector)
            self.cmd.CommandTimeout = self.connection.timeout
            self.cmd.CommandType = command_type
            if self.connection.transaction is not None:
                self.cmd.Transaction = self.connection.transaction
        except Exception as e:
            self._raiseCursorError(
                api.DatabaseError,
                f'Error creating new command object for "{self.commandText!r}": {_error_text(e)}',
            )

    def _execute_command(self):
        # Stored procedures may have an integer return value
        self.return_value = None
        self._results = []
        self._result_index = 0
        provider = self.connection.data_provider
        if verbose:
            print(f'Executing command="{self.commandText}"')
        try:
            # ----- the actual SQL is executed here ---
            reader = self.cmd.ExecuteReader()
            try:
                while True:
                    if reader.FieldCount > 0:
                        columns = _describe_columns(reader, provider)
                        values = Array[Object]([None] * reader.FieldCount)
                        rows = []
                        while reader.Read():
                            reader.GetValues(values)
                            rows.append(tuple(values))
                        self._results.append(_ResultSet(columns, rows))
                    if not reader.NextResult():
                        break
            finally:
                reader.Close()
            affected = reader.RecordsAffected
            # ----- ------------------------------- ---
        except Exception as e:
            self.connection.last_error = e
            _message = _error_text(e) + "\n"
            _message += f"Command:\n{self.commandText}\nParameters:\n{format_parameters(self.cmd.Parameters, True)}"
            klass = self.connection._suggest_error_class(e)
            if provider is _ODBC and "Unknown SQL type" in _error_text(e):
                klass = api.NotSupportedError
                _message = _ODBC_UNKNOWN_TYPE_HINT + "\n" + _message
            self._raiseCursorError(klass, _message)
            return
        if self._results:
            self.rowcount = len(self._results[0].rows)
            self.build_column_info(self._results[0])
        else:
            self.rowcount = affected
            self.build_column_info(None)

    def get_rowcount(self):
        return self.rowcount

    def get_returned_parameters(self):
        """Return the values of the stored procedure's parameters after the call,
        and set .return_value if it has a return value."""

        retLst = []
        provider = self.connection.data_provider
        for p in self.cmd.Parameters:
            ado_type = _parameter_ado_type(provider, p)
            if verbose > 2:
                print(
                    'Returned=Name: {}, Dir.: {}, Type: {}, Value: "{}"'.format(
                        p.ParameterName,
                        p.Direction,
                        adc.adTypeNames.get(
                            ado_type, str(ado_type) + " (unknown type)"
                        ),
                        p.Value,
                    )
                )
            pyObject = api.convert_to_python(
                p.Value, api.variantConversions.get(ado_type, api.identity)
            )
            if p.Direction == ParameterDirection.ReturnValue:
                # also load the undocumented attribute (Vernon's Error!)
                self.returnValue = pyObject
                self.return_value = pyObject
            else:
                retLst.append(pyObject)
        return retLst  # return the parameter list to the caller

    def callproc(self, procname, parameters=None):
        """Call a stored database procedure with the given name.
        The sequence of parameters must contain one entry for each
        argument that the sproc expects. The result of the
        call is returned as modified copy of the input
        sequence.  Input parameters are left untouched, output and
        input/output parameters replaced with possibly new values.

        The sproc may also provide a result set as output,
        which is available through the standard .fetch*() methods.
        Extension: A "return_value" property may be set on the
        cursor if the sproc defines an integer return value.
        """
        if self.connection is None:
            self._raiseCursorError(
                api.InterfaceError, "callproc() on a closed cursor: create a new cursor"
            )
            return []
        if self.connection.connector is None:
            self._raiseCursorError(
                api.InterfaceError,
                "callproc() on a connection that is not open: it was closed, or connect() was never called",
            )
            return []
        provider = self.connection.data_provider

        self._parameter_names = []
        self.parameters = parameters
        if parameters is None:
            parameters = []
        self.commandText = procname
        self._new_command(command_type=CommandType.StoredProcedure)

        derived = False
        try:  # ask the database for the procedure's parameters, including OUTPUT ones
            provider.CommandBuilder.DeriveParameters(self.cmd)
            # Not even a return value: the procedure does not exist, or the user may not
            # execute it. Let the server report the real error (SourceForge bug #23).
            derived = self.cmd.Parameters.Count > 0
        except Exception:
            self.cmd.Parameters.Clear()
        if derived:
            inputs = [
                p
                for p in self.cmd.Parameters
                if p.Direction != ParameterDirection.ReturnValue
            ]
            if len(parameters) != len(inputs):
                raise api.ProgrammingError(
                    f"You must supply {len(inputs)} parameters for this stored procedure"
                )
            for p, value in zip(inputs, parameters):
                p.Value = _to_dotnet(value, _parameter_ado_type(provider, p))[0]
        else:
            rv = provider.Parameter()
            rv.ParameterName = "@RETURN_VALUE"
            _set_parameter_type(provider, rv, adc.adInteger)
            rv.Direction = ParameterDirection.ReturnValue
            self.cmd.Parameters.Add(rv)
            for i, value in enumerate(parameters):
                self.cmd.Parameters.Add(
                    _make_parameter(
                        provider,
                        f"p{i}",
                        value,
                        self.connection._jet,
                        self.connection._decimal_as_text,
                        self.connection._offset_as_text,
                    )
                )
        # ODBC calls a procedure with its escape syntax, one ? per parameter
        if provider is _ODBC:
            has_return = any(
                p.Direction == ParameterDirection.ReturnValue
                for p in self.cmd.Parameters
            )
            count = self.cmd.Parameters.Count - (1 if has_return else 0)
            call = (
                "{}({})".format(procname, ", ".join(["?"] * count))
                if count
                else procname
            )
            self.cmd.CommandText = (
                "{? = call %s}" if has_return else "{call %s}"
            ) % call
            self.commandText = self.cmd.CommandText
        if verbose > 2:
            print(
                "Calling Stored Proc with Params=",
                format_parameters(self.cmd.Parameters, True),
            )
        self._execute_command()
        return self.get_returned_parameters()

    def _reformat_operation(self, operation, parameters):
        if self.paramstyle in ("format", "pyformat"):  # convert %s to ?
            operation, self._parameter_names = api.changeFormatToQmark(operation)
        elif self.paramstyle == "named" or (
            self.paramstyle == "dynamic" and isinstance(parameters, Mapping)
        ):
            # convert :name to ?
            operation, self._parameter_names = api.changeNamedToQmark(operation)
        return operation

    def _buildADOparameterList(self, parameters, sproc=False):
        """Add the parameters to the command, in the order of the '?' marks."""
        self.parameters = parameters
        if parameters is None:
            return
        provider = self.connection.data_provider
        if self._parameter_names:  # named parameters: the list of expected names
            items = [(name, parameters[name]) for name in self._parameter_names]
        else:  # the usual sequence of parameters
            items = [(f"p{i}", value) for i, value in enumerate(parameters)]
        for name, value in items:
            try:
                p = _make_parameter(
                    provider,
                    name,
                    value,
                    self.connection._jet,
                    self.connection._decimal_as_text,
                    self.connection._offset_as_text,
                )
                self.cmd.Parameters.Add(p)
            except Exception as e:
                _message = f"Error Building Parameter {name} <- {value!r}\n"
                self._raiseCursorError(api.DataError, _message + "->" + _error_text(e))

    def execute(self, operation, parameters=None) -> None:
        """Prepare and execute a database operation (query or command).

        Parameters may be provided as sequence or mapping and will be bound to variables in the operation.
        Variables are specified in a database-specific notation
        (see the module's paramstyle attribute for details). [5]
        A reference to the operation will be retained by the cursor.
        If the same operation object is passed in again, then the cursor
        can optimize its behavior. This is most effective for algorithms
        where the same operation is used, but different parameters are bound to it (many times).

        For maximum efficiency when reusing an operation, it is best to use
        the setinputsizes() method to specify the parameter types and sizes ahead of time.
        It is legal for a parameter to not match the predefined information;
        the implementation should compensate, possibly with a loss of efficiency.

        The parameters may also be specified as list of tuples to e.g. insert multiple rows in
        a single operation, but this kind of usage is depreciated: executemany() should be used instead.

        Return value is not defined.

        [5] The module will use the __getitem__ method of the parameters object to map either positions
        (integers) or names (strings) to parameter values. This allows for both sequences and mappings
        to be used as input.
        The term "bound" refers to the process of binding an input value to a database execution buffer.
        In practical terms, this means that the input value is directly used as a value in the operation.
        The client should not be required to "escape" the value so that it can be used -- the value
        should be equal to the actual database value."""
        if (
            self.command is not operation
            or self._ado_prepared == "setup"
            or not hasattr(self, "commandText")
        ):
            if self.command is not operation:
                self._ado_prepared = False
                self.command = operation
            self._parameter_names = []
            self.commandText = (
                operation
                if (self.paramstyle == "qmark" or not parameters)
                else self._reformat_operation(operation, parameters)
            )
            if self._ado_prepared == "setup":
                self._ado_prepared = True
        self._new_command()
        self._buildADOparameterList(parameters)
        if verbose > 3:
            print("Params=", format_parameters(self.cmd.Parameters, True))
        self._execute_command()

    def executemany(self, operation, seq_of_parameters) -> None:
        """Prepare a database operation (query or command)
        and then execute it against all parameter sequences or mappings found in the sequence seq_of_parameters.

            Return values are not defined.
        """
        self.messages = []
        total_recordcount = 0

        self.prepare(operation)
        for params in seq_of_parameters:
            self.execute(self.command, params)
            if self.rowcount == -1:
                total_recordcount = -1
            if total_recordcount != -1:
                total_recordcount += self.rowcount
        self.rowcount = total_recordcount

    def _fetch(self, limit=None):
        """Fetch rows from the current result set.

        limit -- Number of rows to fetch, or None (default) to fetch all rows.
        """
        if self.connection is None or self.rs is None:
            self._raiseCursorError(
                api.FetchFailedError, "fetch() on closed connection or empty query set"
            )
            return []

        start = self.rs.position
        end = len(self.rs.rows) if not limit else min(start + limit, len(self.rs.rows))
        if start >= end:
            return []
        rows = self.rs.rows[start:end]
        self.rs.position = end
        return api.SQLrows(_ColumnMajor(rows), len(rows), self)

    def fetchone(self):
        """Fetch the next row of a query result set, returning a single sequence,
        or None when no more data is available.

        An Error (or subclass) exception is raised if the previous call to executeXXX()
        did not produce any result set or no call was issued yet.
        """
        self.messages = []
        result = self._fetch(1)
        if result:  # return record (not list of records)
            return result[0]
        return None

    def fetchmany(self, size=None):
        """Fetch the next set of rows of a query result, returning a list of tuples. An empty sequence is returned when no more rows are available.

        The number of rows to fetch per call is specified by the parameter.
        If it is not given, the cursor's arraysize determines the number of rows to be fetched.
        The method should try to fetch as many rows as indicated by the size parameter.
        If this is not possible due to the specified number of rows not being available,
        fewer rows may be returned.

        An Error (or subclass) exception is raised if the previous call to executeXXX()
        did not produce any result set or no call was issued yet.

        Note there are performance considerations involved with the size parameter.
        For optimal performance, it is usually best to use the arraysize attribute.
        If the size parameter is used, then it is best for it to retain the same value from
        one fetchmany() call to the next.
        """
        self.messages = []
        if size is None:
            size = self.arraysize
        return self._fetch(size)

    def fetchall(self):
        """Fetch all (remaining) rows of a query result, returning them as a sequence of sequences (e.g. a list of tuples).

        Note that the cursor's arraysize attribute
        can affect the performance of this operation.
        An Error (or subclass) exception is raised if the previous call to executeXXX()
        did not produce any result set or no call was issued yet.
        """
        self.messages = []
        return self._fetch()

    def nextset(self) -> "bool | None":
        """Skip to the next available recordset, discarding any remaining rows from the current recordset.

        If there are no more sets, the method returns None. Otherwise, it returns a true
        value and subsequent calls to the fetch methods will return rows from the next result set.

        An Error (or subclass) exception is raised if the previous call to executeXXX()
        did not produce any result set or no call was issued yet.
        """
        self.messages = []
        if self.connection is None or self.rs is None:
            self._raiseCursorError(
                api.OperationalError,
                ("nextset() on closed connection or empty query set"),
            )
            return None

        if self._result_index + 1 >= len(self._results):
            return None
        self._result_index += 1
        self.build_column_info(self._results[self._result_index])
        return True

    def setinputsizes(self, sizes) -> None:
        pass

    def setoutputsize(self, size, column=None) -> None:
        pass

    def _last_query(self):  # let the programmer see what query we actually used
        try:
            if self.parameters is None:
                ret = self.commandText
            else:
                ret = f"{self.commandText},parameters={self.parameters!r}"
        except:
            ret = None
        return ret

    query = property(_last_query, None, None, "returns the last query executed")


if __name__ == "__main__":
    raise api.ProgrammingError(version + " cannot be run as a main program.")
