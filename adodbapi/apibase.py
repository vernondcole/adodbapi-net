"""adodbapi.apibase - A python DB API 2.0 (PEP 249) interface to Microsoft ADO

Copyright (C) 2002 Henrik Ekelund, version 2.1 by Vernon Cole
* http://sourceforge.net/projects/pywin32
* http://sourceforge.net/projects/adodbapi
"""

import datetime
import decimal
import numbers
import re
import sys
import time
from collections.abc import Iterable, Mapping
from typing import (
    TYPE_CHECKING,
    Any,
    Callable,
    NoReturn,
    SupportsIndex,
    TypeVar,
    overload,
)

from System import DateTime, DateTimeOffset, DBNull, TimeSpan

from . import ado_consts as adc

if TYPE_CHECKING:
    from typing_extensions import Literal

    from adodbapi.adodbapi import Cursor

    ParamStyle = Literal["qmark", "named", "format", "pyformat", "dynamic"]
    _V = TypeVar("_V")

verbose = False  # debugging flag

NullTypes = (type(None), DBNull)


# ------- Error handlers ------
def standardErrorHandler(connection, cursor, errorclass, errorvalue) -> NoReturn:
    err = (errorclass, errorvalue)
    try:
        connection.messages.append(err)
    except:
        pass
    if cursor is not None:
        try:
            cursor.messages.append(err)
        except:
            pass
    raise errorclass(errorvalue)


class Error(Exception):
    """Exception that is the base class of all other error exceptions.

    You can use this to catch all errors with one single 'except' statement.
    Warnings are not considered errors and thus do not use this class as base.
    """


class Warning(Exception):
    pass


class InterfaceError(Error):
    pass


class DatabaseError(Error):
    pass


class InternalError(DatabaseError):
    pass


class OperationalError(DatabaseError):
    pass


class ProgrammingError(DatabaseError):
    pass


class IntegrityError(DatabaseError):
    pass


class DataError(DatabaseError):
    pass


class NotSupportedError(DatabaseError):
    pass


class FetchFailedError(OperationalError):
    """
    Error is used by RawStoredProcedureQuerySet to determine when a fetch
    failed due to a connection being closed or there is no record set
    returned. (Non-standard, added especially for django)
    """


# # # # # ----- Type Objects and Constructors ----- # # # # #
# Many databases need to have the input in a particular format for binding to an operation's input parameters.
# For example, if an input is destined for a DATE column, then it must be bound to the database in a particular
# string format. Similar problems exist for "Row ID" columns or large binary items (e.g. blobs or RAW columns).
# This presents problems for Python since the parameters to the executeXXX() method are untyped.
# When the database module sees a Python string object, it doesn't know if it should be bound as a simple CHAR
# column, as a raw BINARY item, or as a DATE.
#
# To overcome this problem, a module must provide the constructors defined below to create objects that can
# hold special values. When passed to the cursor methods, the module can then detect the proper type of
# the input parameter and bind it accordingly.

# A Cursor Object's description attribute returns information about each of the result columns of a query.
# The type_code must compare equal to one of Type Objects defined below. Type Objects may be equal to more than
# one type code (e.g. DATETIME could be equal to the type codes for date, time and timestamp columns;
# see the Implementation Hints below for details).

# SQL NULL values are represented by the Python None singleton on input and output.

# Note: Usage of Unix ticks for database interfacing can cause troubles because of the limited date range they cover.


# def Date(year,month,day):
#     "This function constructs an object holding a date value. "
#     return dateconverter.date(year,month,day)  #dateconverter.Date(year,month,day)
#
# def Time(hour,minute,second):
#     "This function constructs an object holding a time value. "
#     return dateconverter.time(hour, minute, second) # dateconverter.Time(hour,minute,second)
#
# def Timestamp(year,month,day,hour,minute,second):
#     "This function constructs an object holding a time stamp value. "
#     return dateconverter.datetime(year,month,day,hour,minute,second)
#
# def DateFromTicks(ticks):
#     """This function constructs an object holding a date value from the given ticks value
#     (number of seconds since the epoch; see the documentation of the standard Python time module for details). """
#     return Date(*time.gmtime(ticks)[:3])
#
# def TimeFromTicks(ticks):
#     """This function constructs an object holding a time value from the given ticks value
#     (number of seconds since the epoch; see the documentation of the standard Python time module for details). """
#     return Time(*time.gmtime(ticks)[3:6])
#
# def TimestampFromTicks(ticks):
#     """This function constructs an object holding a time stamp value from the given
#     ticks value (number of seconds since the epoch;
#     see the documentation of the standard Python time module for details). """
#     return Timestamp(*time.gmtime(ticks)[:6])
#
# def Binary(aString):
#     """This function constructs an object capable of holding a binary (long) string value. """
#     return bytes(aString)


# -----     Time converters ----------------------------------------------
class TimeConverter:  # this is a generic time converter skeleton
    def __init__(self) -> None:  # the details will be filled in by instances
        self._ordinal_1899_12_31 = datetime.date(1899, 12, 31).toordinal() - 1
        # Use cls.types to compare if an input parameter is a datetime
        self.types = {
            # Dynamically get the types as the methods may be overriden
            type(self.Date(2000, 1, 1)),
            type(self.Time(12, 1, 1)),
            type(self.Timestamp(2000, 1, 1, 12, 1, 1)),
            datetime.datetime,
            datetime.time,
            datetime.date,
        }

    def COMDate(self, obj):
        """Returns a ComDate from a date-time"""
        try:  # most likely a datetime
            tt = obj.timetuple()

            try:
                ms = obj.microsecond
            except:
                ms = 0
            return self.ComDateFromTuple(tt, ms)
        except:  # might be a tuple
            try:
                return self.ComDateFromTuple(obj)
            except:
                raise ValueError(f'Cannot convert "{obj!r}" to COMdate.')

    def ComDateFromTuple(self, t, microseconds=0):
        d = datetime.date(t[0], t[1], t[2])
        integerPart = d.toordinal() - self._ordinal_1899_12_31
        ms = (t[3] * 3600 + t[4] * 60 + t[5]) * 1000000 + microseconds
        fractPart = float(ms) / 86400000000.0
        if integerPart < 0:
            # COM dates before 1899-12-30 are negative, but the time of day is still
            # counted forward from midnight: 1899-12-29 06:00 is -1.25, not -0.75.
            return integerPart - fractPart
        return integerPart + fractPart

    def DateObjectFromCOMDate(self, comDate):
        "Returns an object of the wanted type from a ComDate"
        raise NotImplementedError  # "Abstract class"

    def Date(self, year, month, day):
        "This function constructs an object holding a date value."
        raise NotImplementedError  # "Abstract class"

    def Time(self, hour, minute, second):
        "This function constructs an object holding a time value."
        raise NotImplementedError  # "Abstract class"

    def Timestamp(self, year, month, day, hour, minute, second):
        "This function constructs an object holding a time stamp value."
        raise NotImplementedError  # "Abstract class"
        # all purpose date to ISO format converter

    def DateObjectToIsoFormatString(self, obj):
        "This function should return a string in the format 'YYYY-MM-dd HH:MM:SS.mmm' (.mmm optional)"
        try:  # most likely, a datetime.datetime
            s = obj.isoformat(" ")
            if isinstance(obj, datetime.datetime) and obj.microsecond:
                # providers reject six decimal places
                milliseconds = obj.microsecond // 1000
                s = obj.replace(microsecond=0).isoformat(" ") + f".{milliseconds:03d}"
        except (TypeError, AttributeError):
            if isinstance(obj, datetime.date):
                s = obj.isoformat() + " 00:00:00"  # return exact midnight
            else:
                try:  # datetime.time, whose isoformat takes no argument on IronPython 3.4
                    s = obj.strftime("%Y-%m-%d %H:%M:%S")
                except AttributeError:
                    try:  # but may be time.struct_time
                        s = time.strftime("%Y-%m-%d %H:%M:%S", obj)
                    except:
                        raise ValueError(f'Cannot convert "{obj!r}" to isoformat')
        return s


class pythonDateTimeConverter(TimeConverter):
    def __init__(self) -> None:
        TimeConverter.__init__(self)

    def DateObjectFromCOMDate(self, comDate):
        if isinstance(comDate, datetime.datetime):
            odn = comDate.toordinal()
            tim = comDate.time()
            new = datetime.datetime.combine(datetime.datetime.fromordinal(odn), tim)
            return new
            # return comDate.replace(tzinfo=None) # make non aware
        elif isinstance(comDate, DateTime):
            # .NET DateTime: convert directly, keeping its 100 ns ticks as microseconds
            # (a COM date keeps only milliseconds; SourceForge bug #21)
            return datetime.datetime(
                comDate.Year,
                comDate.Month,
                comDate.Day,
                comDate.Hour,
                comDate.Minute,
                comDate.Second,
                int(comDate.Ticks % 10000000) // 10,
            )
        else:
            fComDate = float(comDate)  # ComDate is number of days since 1899-12-31
        integerPart = int(fComDate)
        # Before 1899-12-30 the number is negative, but the time of day is still
        # counted forward from midnight, so use the size of the fraction.
        floatpart = abs(fComDate - integerPart)
        ##if floatpart == 0.0:
        ##    return datetime.date.fromordinal(integerPart + self._ordinal_1899_12_31)
        dte = datetime.datetime.fromordinal(
            integerPart + self._ordinal_1899_12_31
        ) + datetime.timedelta(milliseconds=floatpart * 86400000)
        # millisecondsperday=86400000 # 24*60*60*1000
        return dte

    def Date(self, year, month, day):
        return datetime.date(year, month, day)

    def Time(self, hour, minute, second):
        return datetime.time(hour, minute, second)

    def Timestamp(self, year, month, day, hour, minute, second):
        return datetime.datetime(year, month, day, hour, minute, second)


class pythonTimeConverter(TimeConverter):  # the old, ?nix type date and time
    def __init__(
        self,
    ) -> None:  # caution: this Class gets confised by timezones and DST
        TimeConverter.__init__(self)
        self.types.add(time.struct_time)

    def DateObjectFromCOMDate(self, comDate):
        "Returns ticks since 1970"
        if isinstance(comDate, datetime.datetime):
            return comDate.timetuple()
        elif isinstance(comDate, DateTime):  # ironPython clr date/time
            fcomDate = comDate.ToOADate()
        else:
            fcomDate = float(comDate)
        secondsperday = 86400  # 24*60*60
        # ComDate is number of days since 1899-12-31, gmtime epoch is 1970-1-1 = 25569 days
        t = time.gmtime(secondsperday * (fcomDate - 25569.0))
        return t  # year,month,day,hour,minute,second,weekday,julianday,daylightsaving=t

    def Date(self, year, month, day):
        return self.Timestamp(year, month, day, 0, 0, 0)

    def Time(self, hour, minute, second):
        return time.gmtime((hour * 60 + minute) * 60 + second)

    def Timestamp(self, year, month, day, hour, minute, second):
        return time.localtime(
            time.mktime((year, month, day, hour, minute, second, 0, 0, -1))
        )


base_dateconverter = pythonDateTimeConverter()

# ------ DB API required module attributes ---------------------
threadsafety = 1  # TODO -- find out whether this module is actually BETTER than 1.

apilevel = "2.0"  # String constant stating the supported DB API level.

paramstyle: "ParamStyle" = "qmark"  # the default parameter style

# ------ control for an extension which may become part of DB API 3.0 ---
accepted_paramstyles: "tuple[ParamStyle, ...]" = (
    "qmark",
    "named",
    "format",
    "pyformat",
    "dynamic",
)

# ------------------------------------------------------------------------------------------
# define similar types for generic conversion routines
adoIntegerTypes = (
    adc.adInteger,
    adc.adSmallInt,
    adc.adTinyInt,
    adc.adUnsignedInt,
    adc.adUnsignedSmallInt,
    adc.adUnsignedTinyInt,
    adc.adBoolean,
    adc.adError,
)  # max 32 bits
adoRowIdTypes = (adc.adChapter,)  # v2.1 Rose
adoLongTypes = (adc.adBigInt, adc.adFileTime, adc.adUnsignedBigInt)
adoExactNumericTypes = (
    adc.adDecimal,
    adc.adNumeric,
    adc.adVarNumeric,
    adc.adCurrency,
)  # v2.3 Cole
adoApproximateNumericTypes = (adc.adDouble, adc.adSingle)  # v2.1 Cole
adoStringTypes = (
    adc.adBSTR,
    adc.adChar,
    adc.adLongVarChar,
    adc.adLongVarWChar,
    adc.adVarChar,
    adc.adVarWChar,
    adc.adWChar,
)
adoBinaryTypes = (adc.adBinary, adc.adLongVarBinary, adc.adVarBinary)
adoDateTimeTypes = (
    adc.adDBTime,
    adc.adDBTimeStamp,
    adc.adDate,
    adc.adDBDate,
    adc.adDBTime2,
    adc.adDBTimeStampOffset,
)
adoRemainingTypes = (
    adc.adEmpty,
    adc.adIDispatch,
    adc.adIUnknown,
    adc.adPropVariant,
    adc.adArray,
    adc.adUserDefined,
    adc.adVariant,
    adc.adGUID,
)


# this class is a trick to determine whether a type is a member of a related group of types. see PEP notes
class DBAPITypeObject:
    def __init__(self, valuesTuple) -> None:
        self.values = frozenset(valuesTuple)

    def __eq__(self, other):
        return other in self.values


"""This type object is used to describe columns in a database that are string-based (e.g. CHAR). """
STRING = DBAPITypeObject(adoStringTypes)

"""This type object is used to describe (long) binary columns in a database (e.g. LONG, RAW, BLOBs). """
BINARY = DBAPITypeObject(adoBinaryTypes)

"""This type object is used to describe numeric columns in a database. """
NUMBER = DBAPITypeObject(
    adoIntegerTypes + adoLongTypes + adoExactNumericTypes + adoApproximateNumericTypes
)

"""This type object is used to describe date/time columns in a database. """

DATETIME = DBAPITypeObject(adoDateTimeTypes)
"""This type object is used to describe the "Row ID" column in a database. """
ROWID = DBAPITypeObject(adoRowIdTypes)

OTHER = DBAPITypeObject(adoRemainingTypes)

# ------- utilities for translating python data types to ADO data types ---------------------------------
typeMap = {
    memoryview: adc.adVarBinary,
    float: adc.adDouble,
    type(None): adc.adEmpty,
    str: adc.adBSTR,
    bool: adc.adBoolean,  # v2.1 Cole
    decimal.Decimal: adc.adDecimal,
    int: adc.adBigInt,
    bytes: adc.adVarBinary,
}


def pyTypeToADOType(d):
    tp = type(d)
    try:
        return typeMap[tp]
    except KeyError:  #   The type was not defined in the pre-computed Type table
        from . import dateconverter

        # maybe it is one of our supported Date/Time types
        if tp in dateconverter.types:
            return adc.adDate
        #  otherwise, attempt to discern the type by probing the data object itself -- to handle duck typing
        if isinstance(d, str):
            return adc.adBSTR
        if isinstance(d, numbers.Integral):
            return adc.adBigInt
        if isinstance(d, numbers.Real):
            return adc.adDouble
        raise DataError(f'cannot convert "{d!r}" (type={tp}) to ADO')


# # # # # # # # # # # # - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
# functions to convert database values to Python objects
# ------------------------------------------------------------------------
# variant type : function converting variant to Python value
_TICKS_PER_DAY = 864000000000  # .NET ticks (100 ns)
# SQL Server's time and datetimeoffset as the OLE DB provider gives them in a VARIANT (text)
_TIME_TEXT = re.compile(r"\s*(\d{1,2}):(\d{2}):(\d{2})(?:\.(\d{1,7}))?\s*$")
_OFFSET_TEXT = re.compile(
    r"\s*(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2}):(\d{2})(?:\.(\d{1,7}))?"
    r"\s*(?:([+-])(\d{2}):(\d{2})|Z)\s*$"
)


def _microseconds(fraction):
    """Microseconds from the digits after the decimal point (up to 7: 100 ns)."""
    return int((fraction or "").ljust(6, "0")[:6])


def _timespan_to_python(ts):
    """A .NET TimeSpan: datetime.time for a time of day (0 <= ts < 24 h), else datetime.timedelta
    (MySQL's TIME holds durations from -838 to 838 hours)."""
    ticks = int(ts.Ticks)
    if 0 <= ticks < _TICKS_PER_DAY:
        seconds, rest = divmod(ticks, 10000000)
        minutes, second = divmod(seconds, 60)
        hour, minute = divmod(minutes, 60)
        return datetime.time(hour, minute, second, rest // 10)
    sign = -1 if ticks < 0 else 1
    return datetime.timedelta(microseconds=sign * (abs(ticks) // 10))


def _datetimeoffset_to_python(dto):
    """A .NET DateTimeOffset: an aware datetime with the same clock time and offset."""
    d = dto.DateTime
    offset = datetime.timedelta(minutes=round(dto.Offset.TotalMinutes))
    return datetime.datetime(
        d.Year,
        d.Month,
        d.Day,
        d.Hour,
        d.Minute,
        d.Second,
        int(d.Ticks % 10000000) // 10,
        datetime.timezone(offset),
    )


def _text_to_python(text):
    """SQL Server time or datetimeoffset text: datetime.time or an aware datetime, else None."""
    m = _TIME_TEXT.match(text)
    if m:
        hour, minute, second = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if hour < 24:
            return datetime.time(hour, minute, second, _microseconds(m.group(4)))
        return None
    m = _OFFSET_TEXT.match(text)
    if m:
        offset = datetime.timedelta(0)
        if m.group(8):
            offset = datetime.timedelta(hours=int(m.group(9)), minutes=int(m.group(10)))
            if m.group(8) == "-":
                offset = -offset
        return datetime.datetime(
            int(m.group(1)),
            int(m.group(2)),
            int(m.group(3)),
            int(m.group(4)),
            int(m.group(5)),
            int(m.group(6)),
            _microseconds(m.group(7)),
            datetime.timezone(offset),
        )
    return None


def convertTimeValue(v):
    """Convert the date and time values that are not COM dates: a .NET TimeSpan
    (time columns) or DateTimeOffset, or SQL Server time or datetimeoffset text.
    Returns None for any other value."""
    if isinstance(v, TimeSpan):
        return _timespan_to_python(v)
    if isinstance(v, DateTimeOffset):
        return _datetimeoffset_to_python(v)
    if isinstance(v, str):
        return _text_to_python(v)
    return None


@overload
def variantConvertDate(v: TimeSpan) -> "datetime.time | datetime.timedelta": ...
@overload
def variantConvertDate(v: DateTimeOffset) -> datetime.datetime: ...
@overload
def variantConvertDate(v: str) -> "datetime.time | datetime.datetime | str": ...
# Returns object: a custom dateconverter can return any type
@overload
def variantConvertDate(v: object) -> object: ...
def variantConvertDate(v: object) -> object:
    """Convert a date or time value from the database.

    Text gives a `time`, an aware `datetime`, or the same text if it is neither.
    A .NET DateTime or a COM date goes through `dateconverter`: a `datetime` by default,
    a `struct_time` with `pythonTimeConverter`.
    """
    converted = convertTimeValue(v)
    if converted is not None:
        return converted
    if isinstance(v, str):  # text that is not a time: return it unchanged
        return v
    from . import dateconverter  # this function only called when adodbapi is running

    return dateconverter.DateObjectFromCOMDate(v)


def cvtString(variant):  # use to get old action of adodbapi v1 if desired
    try:
        return variant.ToString()
    except:
        pass
    return str(variant)


def cvtDecimal(variant):  # better name
    return _convertNumberWithCulture(variant, decimal.Decimal)


def cvtFloat(variant):
    return _convertNumberWithCulture(variant, float)


def _convertNumberWithCulture(variant, f):
    try:
        return f(variant)
    except (ValueError, TypeError, decimal.InvalidOperation):
        try:
            europeVsUS = str(variant).replace(",", ".")
            return f(europeVsUS)
        except (ValueError, TypeError, decimal.InvalidOperation):
            pass


def identity(x):
    return x


def cvtUnusual(variant):
    if verbose > 1:
        sys.stderr.write(f"Conversion called for Unusual data={variant!r}\n")
    if isinstance(variant, (TimeSpan, DateTimeOffset)):
        return convertTimeValue(variant)
    if isinstance(variant, DateTime):  # COMdate or System.Date
        from .adodbapi import (  # this will only be called when adodbapi is in use, and very rarely
            dateconverter,
        )

        return dateconverter.DateObjectFromCOMDate(variant)
    return variant  # cannot find conversion function -- just give the data to the user


def cvtGuid(variant):
    """A GUID as ADO returned it: a string like '{71A4F49E-39F3-42B1-A41E-48FF154996E6}'."""
    try:
        return variant.ToString("B").upper()  # a .NET System.Guid
    except (AttributeError, TypeError):
        return str(variant)


def convert_to_python(variant, func):  # convert DB value into Python value
    if isinstance(variant, NullTypes):  # IronPython Null or None
        return None
    return func(variant)  # call the appropriate conversion function


if TYPE_CHECKING:

    class MultiMap(dict[int, _V]):  # pyright: ignore[reportIndexIssue] # False-positive under TYPE_CHECKING
        """A dictionary of `{ado.type : value}`,
        but you can set multiple items by passing an iterable of keys.

        Built from a `{(iterable, of, keys): value}` mapping.
        Useful for defining conversion functions for groups of similar data types.
        """

        # Mapping is invariant in its key type, so Mapping[int, _V] is not a case of the other
        @overload
        def __init__(self, aDict: "Mapping[int, _V]") -> None: ...
        @overload
        def __init__(self, aDict: "Mapping[Iterable[int] | int, _V]") -> None: ...
        def __init__(self, aDict: "Mapping[Any, _V]") -> None: ...

        def __setitem__(self, key_or_keys: "Iterable[int] | int", value: _V) -> None:
            """Set a single item, or a whole iterable of items."""

else:

    class MultiMap(dict):
        """A dictionary of `{ado.type : value}`,
        but you can set multiple items by passing an iterable of keys.

        Built from a `{(iterable, of, keys): value}` mapping.
        Useful for defining conversion functions for groups of similar data types.
        """

        def __init__(self, aDict) -> None:
            for k, v in aDict.items():
                self[k] = v  # we must call __setitem__

        def __setitem__(self, key_or_keys, value) -> None:
            """Set a single item, or a whole iterable of items."""
            if isinstance(key_or_keys, Iterable):
                # user passed us an iterable, set them individually
                for key in key_or_keys:
                    dict.__setitem__(self, key, value)
            else:
                dict.__setitem__(self, key_or_keys, value)


# initialize variantConversions dictionary used to convert SQL to Python
# this is the dictionary of default conversion functions, built by the class above.
# this becomes a class attribute for the Connection, and that attribute is used
# to build the list of column conversion functions for the Cursor
variantConversions: "MultiMap[Callable[[Any], object]]" = MultiMap({
    adoDateTimeTypes: variantConvertDate,
    adoApproximateNumericTypes: cvtFloat,
    adoExactNumericTypes: cvtDecimal,  # use to force decimal rather than str
    adoLongTypes: int,
    adoIntegerTypes: int,
    adoRowIdTypes: int,
    adoStringTypes: identity,
    adoBinaryTypes: bytes,
    adoRemainingTypes: cvtUnusual,
})
# adoRemainingTypes also lists adGUID; set it separately, since dict order is not guaranteed in IronPython
variantConversions[adc.adGUID] = cvtGuid

# # # # # classes to emulate the result of cursor.fetchxxx() as a sequence of sequences # # # # #
# how my low level records are laid out: IronPython returns a two-dimensional array
RS_ARRAY = 2


class SQLrow:  # a single database row
    # class to emulate a sequence, so that a column may be retrieved by either number or name
    def __init__(self, rows: "SQLrows", index: SupportsIndex) -> None:
        self.rows = rows  # parent 'fetch' container object
        self.index = index  # my row number within parent

    def __getattr__(self, name):  # used for row.columnName type of value access
        try:
            return self._getValue(self.rows.columnNames[name.lower()])
        except KeyError:
            raise AttributeError(f'Unknown column name "{name}"')

    def _getValue(self, key):  # key must be an integer
        # retrieve from two-dimensional array
        v = self.rows.ado_results[key, self.index]
        if self.rows.converters is NotImplemented:
            return v
        return convert_to_python(v, self.rows.converters[key])

    def __len__(self) -> int:
        return self.rows.numberOfColumns

    @overload
    def __getitem__(self, key: "int | str") -> Any: ...
    @overload
    def __getitem__(self, key: slice) -> "tuple[Any, ...]": ...
    def __getitem__(self, key: "int | str | slice") -> Any:
        """Used for row[key] type of value access"""
        if isinstance(key, int):  # normal row[1] designation
            return self._getValue(key)
        if isinstance(key, slice):
            indices = key.indices(self.rows.numberOfColumns)
            vl = [self._getValue(i) for i in range(*indices)]
            return tuple(vl)
        try:
            # extension row[columnName] designation
            return self._getValue(self.rows.columnNames[key.lower()])
        except (KeyError, TypeError) as er:
            note = f'No such key as "{key!r}" in {self!r}'
            if sys.version_info >= (3, 11):
                er.add_note(note)
                raise
            else:
                raise type(er)(note) from er

    def __iter__(self):
        return iter(self.__next__())

    def __next__(self):
        for n in range(self.rows.numberOfColumns):
            yield self._getValue(n)

    def __repr__(self) -> str:  # create a human readable representation
        taglist = sorted(self.rows.columnNames.items(), key=lambda x: x[1])
        s = "<SQLrow={"
        for name, i in taglist:
            s += name + ":" + repr(self._getValue(i)) + ", "
        return s[:-2] + "}>"

    def __str__(self) -> str:  # create a pretty human readable representation
        return str(
            tuple(str(self._getValue(i)) for i in range(self.rows.numberOfColumns))
        )

    # TO-DO implement pickling an SQLrow directly
    # def __getstate__(self): return self.__dict__
    # def __setstate__(self, d): self.__dict__.update(d)
    # which basically tell pickle to treat your class just like a normal one,
    # taking self.__dict__ as representing the whole of the instance state,
    #  despite the existence of the __getattr__.
    # # # #


class SQLrows:
    # class to emulate a sequence for multiple rows using a container object
    def __init__(self, ado_results, numberOfRows: int, cursor: "Cursor") -> None:
        self.ado_results = ado_results  # raw result of SQL get
        try:
            self.recordset_format = cursor.recordset_format
            self.numberOfColumns = cursor.numberOfColumns
            self.converters = cursor.converters
            self.columnNames = cursor.columnNames
        except AttributeError:
            self.recordset_format = RS_ARRAY
            self.numberOfColumns = 0
            self.converters = []
            self.columnNames = {}
        self.numberOfRows = numberOfRows

    def __len__(self) -> int:
        return self.numberOfRows

    @overload
    def __getitem__(self, item: int) -> SQLrow: ...
    @overload
    def __getitem__(self, item: slice) -> "list[SQLrow]": ...
    @overload
    def __getitem__(self, item: "tuple[int, int | str]") -> Any: ...
    def __getitem__(self, item: "int | slice | tuple[int, int | str]") -> object:
        """Used for row or row,column access"""
        if not self.ado_results:
            return []
        if isinstance(item, slice):  # will return a list of row objects
            indices = item.indices(self.numberOfRows)
            return [SQLrow(self, k) for k in range(*indices)]
        elif isinstance(item, tuple) and len(item) == 2:
            # d = some_rowsObject[i,j] will return a datum from a two-dimension address
            i, j = item
            if not isinstance(j, int):
                try:
                    j = self.columnNames[j.lower()]  # convert named column to numeric
                except KeyError:
                    raise KeyError(f'adodbapi: no such column name as "{j!r}"')
            v = self.ado_results[j, i]  # retrieve from two-dimensional array
            if self.converters is NotImplemented:
                return v
            return convert_to_python(v, self.converters[j])
        else:
            row = SQLrow(self, item)  # new row descriptor
            return row

    def __iter__(self):
        return iter(self.__next__())

    def __next__(self):
        for n in range(self.numberOfRows):
            row = SQLrow(self, n)
            yield row
            # # # # #

    # # # # # functions to re-format SQL requests to other paramstyle requirements # # # # # # # # # #


def changeNamedToQmark(
    op,
):  # convert from 'named' paramstyle to ADO required '?'mark parameters
    outOp = ""
    outparms = []
    # quote all literals -- odd numbered list results are literals.
    chunks = op.split("'")
    inQuotes = False
    for chunk in chunks:
        if inQuotes:  # this is inside a quote
            if chunk == "":  # double apostrophe to quote one apostrophe
                outOp = outOp[:-1]  # so take one away
            else:
                outOp += "'" + chunk + "'"  # else pass the quoted string as is.
        else:  # is SQL code -- look for a :namedParameter
            while chunk:  # some SQL string remains
                sp = chunk.split(":", 1)
                outOp += sp[0]  # concat the part up to the :
                s = ""
                try:
                    chunk = sp[1]
                except IndexError:
                    chunk = None
                if chunk:  # there was a parameter - parse it out
                    i = 0
                    c = chunk[0]
                    while c.isalnum() or c == "_":
                        i += 1
                        try:
                            c = chunk[i]
                        except IndexError:
                            break
                    s = chunk[:i]
                    chunk = chunk[i:]
                if s:
                    outparms.append(s)  # list the parameters in order
                    outOp += "?"  # put in the Qmark
        inQuotes = not inQuotes
    return outOp, outparms


def changeFormatToQmark(
    op,
):  # convert from 'format' paramstyle to ADO required '?'mark parameters
    outOp = ""
    outparams = []
    # quote all literals -- odd numbered list results are literals.
    chunks = op.split("'")
    inQuotes = False
    for chunk in chunks:
        if inQuotes:
            if outOp != "" and chunk == "":
                # he used a double apostrophe to quote one apostrophe
                outOp = outOp[:-1]  # so take one away
            else:
                outOp += "'" + chunk + "'"  # else pass the quoted string as is.
        else:  # is SQL code -- look for a %s parameter
            if "%(" in chunk:  # ugh! pyformat!
                while chunk:  # some SQL string remains
                    sp = chunk.split("%(", 1)
                    outOp += sp[0]  # concat the part up to the %
                    if len(sp) > 1:
                        try:
                            s, chunk = sp[1].split(")s", 1)  # find the ')s'
                        except ValueError:
                            raise ProgrammingError(
                                f'Pyformat SQL has incorrect format near "{chunk}"'
                            )
                        outparams.append(s)
                        outOp += "?"  # put in the Qmark
                    else:
                        chunk = None
            else:  # proper '%s' format
                sp = chunk.split("%s")  # make each %s
                outOp += "?".join(sp)  # into ?
        inQuotes = not inQuotes  # every other chunk is a quoted string
    return outOp, outparams
