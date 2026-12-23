' Texts read as dates and times (German region, asked in December 2026), and the functions of dates.
'== Questions
Option Explicit

Public Function Date_Text1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CDate("1.2.2003"): P r
    r = Empty: r = CDate("01.02.2003"): P r
    r = Empty: r = CDate("1.2.03"): P r
    r = Empty: r = CDate("1.2.30"): P r
    r = Empty: r = CDate("1.2.29"): P r
    r = Empty: r = CDate("1.2.99"): P r
    r = Empty: r = CDate("1.2.00"): P r
    r = Empty: r = CDate("1.2.0"): P r
    r = Empty: r = CDate("1.2.100"): P r
    r = Empty: r = CDate("1.2.1899"): P r
    r = Empty: r = CDate("1.2.99999"): P r
    r = Empty: r = CDate("31.12.9999"): P r
    r = Empty: r = CDate("1.1.100"): P r
    r = Empty: r = CDate("1.1.99"): P r
    r = Empty: r = CDate("13.2.2003"): P r
    r = Empty: r = CDate("2.13.2003"): P r
    r = Empty: r = CDate("32.1.2003"): P r
    r = Empty: r = CDate("1.32.2003"): P r
    r = Empty: r = CDate("29.2.2003"): P r
    r = Empty: r = CDate("29.2.2004"): P r
    r = Empty: r = CDate("30.2.2004"): P r
    r = Empty: r = CDate("31.4.2003"): P r
    r = Empty: r = CDate("0.1.2003"): P r
    r = Empty: r = CDate("1.0.2003"): P r
    r = Empty: r = CDate("1/2/2003"): P r
    r = Empty: r = CDate("2/13/2003"): P r
    r = Empty: r = CDate("13/2/2003"): P r
    r = Empty: r = CDate("1/2/03"): P r
    r = Empty: r = CDate("2003/1/2"): P r
    r = Empty: r = CDate("2003/13/2"): P r
    r = Empty: r = CDate("2003/2/13"): P r
    r = Empty: r = CDate("03/1/2"): P r
    r = Empty: r = CDate("1-2-2003"): P r
    r = Empty: r = CDate("2003-1-2"): P r
    r = Empty: r = CDate("2003-02-13"): P r
    r = Empty: r = CDate("2003-13-02"): P r
    r = Empty: r = CDate("99-1-2"): P r
    r = Empty: r = CDate("1-2-99"): P r
    r = Empty: r = CDate("30-1-2"): P r
    r = Empty: r = CDate("12-11-10"): P r
    r = Empty: r = CDate("32-1-2"): P r
    r = Empty: r = CDate("1-32-2"): P r
    r = Empty: r = CDate("1-2-32"): P r
    r = Empty: r = CDate("45/2/3"): P r
    r = Empty: r = CDate("2/45/3"): P r
    r = Empty: r = CDate("2/3/45"): P r
    r = Empty: r = CDate("1 2 2003"): P r
    r = Empty: r = CDate("2003 1 2"): P r
    r = Empty: r = CDate("1,2,2003"): P r
    r = Empty: r = CDate("1. 2. 2003"): P r
    r = Empty: r = CDate("1 . 2 . 2003"): P r
    r = Empty: r = CDate("1.2 .2003"): P r
    r = Empty: r = CDate(" 1.2.2003 "): P r
    r = Empty: r = CDate("1.2.2003 ."): P r
    r = Empty: r = CDate("1..2.2003"): P r
    r = Empty: r = CDate("1.2.2003."): P r
    r = Empty: r = CDate("1-2/2003"): P r
    r = Empty: r = CDate("1/2.2003"): P r
    r = Empty: r = CDate("1.2"): P r
    r = Empty: r = CDate("1.13"): P r
    Date_Text1 = Done()
End Function

Public Function Date_Text2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CDate("13.1"): P r
    r = Empty: r = CDate("13.13"): P r
    r = Empty: r = CDate("31.2"): P r
    r = Empty: r = CDate("30.2"): P r
    r = Empty: r = CDate("1/2"): P r
    r = Empty: r = CDate("2/13"): P r
    r = Empty: r = CDate("13/2"): P r
    r = Empty: r = CDate("1-2"): P r
    r = Empty: r = CDate("12-31"): P r
    r = Empty: r = CDate("31-12"): P r
    r = Empty: r = CDate("32-12"): P r
    r = Empty: r = CDate("12-32"): P r
    r = Empty: r = CDate("1/2003"): P r
    r = Empty: r = CDate("2003/1"): P r
    r = Empty: r = CDate("13/2003"): P r
    r = Empty: r = CDate("2.2003"): P r
    r = Empty: r = CDate("2003.2"): P r
    r = Empty: r = CDate("2003-2"): P r
    r = Empty: r = CDate("2/29"): P r
    r = Empty: r = CDate("2/30"): P r
    r = Empty: r = CDate("2/0"): P r
    r = Empty: r = CDate("0/2"): P r
    r = Empty: r = CDate("1/100"): P r
    r = Empty: r = CDate("1 Jan 2003"): P r
    r = Empty: r = CDate("Jan 1 2003"): P r
    r = Empty: r = CDate("Jan 1, 2003"): P r
    r = Empty: r = CDate("1. Jan. 2003"): P r
    r = Empty: r = CDate("1 Januar 2003"): P r
    r = Empty: r = CDate("Januar 1, 2003"): P r
    r = Empty: r = CDate("2003 Jan 1"): P r
    r = Empty: r = CDate("2003 1 Jan"): P r
    r = Empty: r = CDate("Jan 2003"): P r
    r = Empty: r = CDate("Jan 03"): P r
    r = Empty: r = CDate("Jan 32"): P r
    r = Empty: r = CDate("Jan 1"): P r
    r = Empty: r = CDate("1 Jan"): P r
    r = Empty: r = CDate("1. Januar"): P r
    r = Empty: r = CDate("Januar"): P r
    r = Empty: r = CDate("Jan"): P r
    r = Empty: r = CDate("1 Jan 03"): P r
    r = Empty: r = CDate("1-Jan-2003"): P r
    r = Empty: r = CDate("1-Jan-03"): P r
    r = Empty: r = CDate("1/Jan/2003"): P r
    r = Empty: r = CDate("1.Jan.2003"): P r
    r = Empty: r = CDate("1Jan2003"): P r
    r = Empty: r = CDate("01Jan03"): P r
    r = Empty: r = CDate("Jan-03"): P r
    r = Empty: r = CDate("Jan-2003"): P r
    r = Empty: r = CDate("Jan/1/2003"): P r
    r = Empty: r = CDate("Jänner 2003"): P r
    r = Empty: r = CDate("1 Mrz 2003"): P r
    r = Empty: r = CDate("1 Mär 2003"): P r
    r = Empty: r = CDate("1 März 2003"): P r
    r = Empty: r = CDate("1 Maerz 2003"): P r
    r = Empty: r = CDate("1 March 2003"): P r
    r = Empty: r = CDate("1 Mar 2003"): P r
    r = Empty: r = CDate("1 May 2003"): P r
    r = Empty: r = CDate("1 Mai 2003"): P r
    r = Empty: r = CDate("1 Oct 2003"): P r
    r = Empty: r = CDate("1 Okt 2003"): P r
    Date_Text2 = Done()
End Function

Public Function Date_Text3() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CDate("1 October 2003"): P r
    r = Empty: r = CDate("1 December 2003"): P r
    r = Empty: r = CDate("1 Dec 2003"): P r
    r = Empty: r = CDate("1 Dez 2003"): P r
    r = Empty: r = CDate("1 dezember 2003"): P r
    r = Empty: r = CDate("1 DEZ 2003"): P r
    r = Empty: r = CDate("1 Dezem 2003"): P r
    r = Empty: r = CDate("1 De 2003"): P r
    r = Empty: r = CDate("1 Sept 2003"): P r
    r = Empty: r = CDate("1 Sep 2003"): P r
    r = Empty: r = CDate("1 Juni 2003"): P r
    r = Empty: r = CDate("1 Jun 2003"): P r
    r = Empty: r = CDate("1 June 2003"): P r
    r = Empty: r = CDate("1 Juli 2003"): P r
    r = Empty: r = CDate("1 July 2003"): P r
    r = Empty: r = CDate("Montag 1.2.2003"): P r
    r = Empty: r = CDate("Samstag, 1. Februar 2003"): P r
    r = Empty: r = CDate("Sa 1.2.2003"): P r
    r = Empty: r = CDate("Sa, 1.2.2003"): P r
    r = Empty: r = CDate("Sonntag, 1. Februar 2003"): P r
    r = Empty: r = CDate("1.2.2003 Samstag"): P r
    r = Empty: r = CDate("Saturday 1.2.2003"): P r
    r = Empty: r = CDate("Sat 1 Feb 2003"): P r
    r = Empty: r = CDate("12:00"): P r
    r = Empty: r = CDate("0:00"): P r
    r = Empty: r = CDate("00:00:00"): P r
    r = Empty: r = CDate("1:2"): P r
    r = Empty: r = CDate("1:2:3"): P r
    r = Empty: r = CDate("01:02:03"): P r
    r = Empty: r = CDate("24:00"): P r
    r = Empty: r = CDate("23:60"): P r
    r = Empty: r = CDate("23:59:60"): P r
    r = Empty: r = CDate("1:2:3:4"): P r
    r = Empty: r = CDate("12:00:00.5"): P r
    r = Empty: r = CDate("12:00:00,5"): P r
    r = Empty: r = CDate("12.00"): P r
    r = Empty: r = CDate("12.30.15"): P r
    r = Empty: r = CDate("1:"): P r
    r = Empty: r = CDate(":1"): P r
    r = Empty: r = CDate("1::2"): P r
    r = Empty: r = CDate("1 : 2"): P r
    r = Empty: r = CDate("1: 2"): P r
    r = Empty: r = CDate("12 Uhr"): P r
    r = Empty: r = CDate("12:30 Uhr"): P r
    r = Empty: r = CDate("12h30"): P r
    r = Empty: r = CDate("0:00:01"): P r
    r = Empty: r = CDate("23:59:59"): P r
    r = Empty: r = CDate("9:5"): P r
    r = Empty: r = CDate("009:05"): P r
    r = Empty: r = CDate("1:002"): P r
    r = Empty: r = CDate("1:100"): P r
    r = Empty: r = CDate("12 AM"): P r
    r = Empty: r = CDate("12 PM"): P r
    r = Empty: r = CDate("12:30 AM"): P r
    r = Empty: r = CDate("12:30PM"): P r
    r = Empty: r = CDate("12:30 pm"): P r
    r = Empty: r = CDate("12:30 p"): P r
    r = Empty: r = CDate("12:30p"): P r
    r = Empty: r = CDate("12:30 a"): P r
    r = Empty: r = CDate("13:00 PM"): P r
    Date_Text3 = Done()
End Function

Public Function Date_Text4() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CDate("13:00 AM"): P r
    r = Empty: r = CDate("0:30 PM"): P r
    r = Empty: r = CDate("1 PM"): P r
    r = Empty: r = CDate("1PM"): P r
    r = Empty: r = CDate("1 p.m."): P r
    r = Empty: r = CDate("1:00 P.M."): P r
    r = Empty: r = CDate("AM 1:00"): P r
    r = Empty: r = CDate("PM 1:00"): P r
    r = Empty: r = CDate("AM"): P r
    r = Empty: r = CDate("1 AM PM"): P r
    r = Empty: r = CDate("12:30:15 AM"): P r
    r = Empty: r = CDate("1 am"): P r
    r = Empty: r = CDate("1.2.2003 12:30"): P r
    r = Empty: r = CDate("1.2.2003 12:30:15"): P r
    r = Empty: r = CDate("1.2.2003 1 PM"): P r
    r = Empty: r = CDate("1.2.2003 1:30 PM"): P r
    r = Empty: r = CDate("12:30 1.2.2003"): P r
    r = Empty: r = CDate("12:30:15 1.2.2003"): P r
    r = Empty: r = CDate("1 PM 1.2.2003"): P r
    r = Empty: r = CDate("1.2.2003, 12:30"): P r
    r = Empty: r = CDate("1.2.2003 - 12:30"): P r
    r = Empty: r = CDate("1.2.2003T12:30"): P r
    r = Empty: r = CDate("2003-02-01T12:30:00"): P r
    r = Empty: r = CDate("2003-02-01 12:30:00"): P r
    r = Empty: r = CDate("2003-02-01 12:30:00Z"): P r
    r = Empty: r = CDate("2003-02-01T12:30:00Z"): P r
    r = Empty: r = CDate("1.2.2003 24:00"): P r
    r = Empty: r = CDate("1.2.2003 25:00"): P r
    r = Empty: r = CDate("1.2.2003 12"): P r
    r = Empty: r = CDate("1.2.2003 12.30"): P r
    r = Empty: r = CDate("1.2 12:30"): P r
    r = Empty: r = CDate("12:30 1.2"): P r
    r = Empty: r = CDate("1 Feb 12:30"): P r
    r = Empty: r = CDate("Feb 2003 12:30"): P r
    r = Empty: r = CDate("1.2.1899 6:00"): P r
    r = Empty: r = CDate("30.12.1899"): P r
    r = Empty: r = CDate("30.12.1899 6:00"): P r
    r = Empty: r = CDate("29.12.1899 6:00"): P r
    r = Empty: r = CDate("1.2.200312:30"): P r
    r = Empty: r = CDate("20030201"): P r
    r = Empty: r = CDate("20030201 12:30"): P r
    r = Empty: r = CDate("030201"): P r
    r = Empty: r = CDate("1.2.2003 12:30 PM"): P r
    r = Empty: r = CDate("1.2.2003 PM"): P r
    r = Empty: r = CDate("5"): P r
    r = Empty: r = CDate("5,5"): P r
    r = Empty: r = CDate("5.5"): P r
    r = Empty: r = CDate("-5"): P r
    r = Empty: r = CDate("1000"): P r
    r = Empty: r = CDate("100000"): P r
    r = Empty: r = CDate("1E5"): P r
    r = Empty: r = CDate("36526"): P r
    r = Empty: r = CDate("36526,5"): P r
    r = Empty: r = CDate("0"): P r
    r = Empty: r = CDate("0,5"): P r
    r = Empty: r = CDate("-0,5"): P r
    r = Empty: r = CDate("2958465"): P r
    r = Empty: r = CDate("2958466"): P r
    r = Empty: r = CDate("-657434"): P r
    r = Empty: r = CDate("-657435"): P r
    Date_Text4 = Done()
End Function

Public Function Date_Text5() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CDate("2958465,9999999"): P r
    r = Empty: r = CDate("1.234.567"): P r
    r = Empty: r = CDate("1,2"): P r
    r = Empty: r = CDate("12,31"): P r
    r = Empty: r = CDate("31,12"): P r
    r = Empty: r = CDate("32,12"): P r
    r = Empty: r = CDate("1,2,3"): P r
    r = Empty: r = CDate("5 " & ChrW(8364)): P r
    r = Empty: r = CDate(""): P r
    r = Empty: r = CDate("   "): P r
    r = Empty: r = CDate("a"): P r
    r = Empty: r = CDate("1.a"): P r
    r = Empty: r = CDate("1.2.a"): P r
    r = Empty: r = CDate("#1.2.2003#"): P r
    r = Empty: r = CDate("1.2.2003a"): P r
    r = Empty: r = CDate("x1.2.2003"): P r
    r = Empty: r = CDate("'1.2.2003"): P r
    r = Empty: r = CDate("1.2.2003 x"): P r
    Date_Text5 = Done()
End Function

Public Function Date_Value() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = DateValue("1.2.2003"): P r
    r = Empty: r = DateValue("1.2"): P r
    r = Empty: r = DateValue("12:30"): P r
    r = Empty: r = DateValue("1.2.2003 12:30"): P r
    r = Empty: r = DateValue("5"): P r
    r = Empty: r = DateValue("5,5"): P r
    r = Empty: r = DateValue("1000"): P r
    r = Empty: r = DateValue(""): P r
    r = Empty: r = DateValue("1 PM"): P r
    r = Empty: r = DateValue("Jan 2003"): P r
    r = Empty: r = DateValue("30.2.2003"): P r
    r = Empty: r = DateValue("12:30 1.2.2003"): P r
    r = Empty: r = DateValue("2003-02-01"): P r
    r = Empty: r = DateValue("1E5"): P r
    r = Empty: r = DateValue("25:00"): P r
    r = Empty: r = DateValue("-5"): P r
    r = Empty: r = TimeValue("1.2.2003"): P r
    r = Empty: r = TimeValue("1.2"): P r
    r = Empty: r = TimeValue("12:30"): P r
    r = Empty: r = TimeValue("1.2.2003 12:30"): P r
    r = Empty: r = TimeValue("5"): P r
    r = Empty: r = TimeValue("5,5"): P r
    r = Empty: r = TimeValue("1000"): P r
    r = Empty: r = TimeValue(""): P r
    r = Empty: r = TimeValue("1 PM"): P r
    r = Empty: r = TimeValue("Jan 2003"): P r
    r = Empty: r = TimeValue("30.2.2003"): P r
    r = Empty: r = TimeValue("12:30 1.2.2003"): P r
    r = Empty: r = TimeValue("2003-02-01"): P r
    r = Empty: r = TimeValue("1E5"): P r
    r = Empty: r = TimeValue("25:00"): P r
    r = Empty: r = TimeValue("-5"): P r
    r = Empty: r = IsDate("1.2.2003"): P r
    r = Empty: r = IsDate("1.2"): P r
    r = Empty: r = IsDate("12:30"): P r
    r = Empty: r = IsDate("1.2.2003 12:30"): P r
    r = Empty: r = IsDate("5"): P r
    r = Empty: r = IsDate("5,5"): P r
    r = Empty: r = IsDate("1000"): P r
    r = Empty: r = IsDate(""): P r
    r = Empty: r = IsDate("1 PM"): P r
    r = Empty: r = IsDate("Jan 2003"): P r
    r = Empty: r = IsDate("30.2.2003"): P r
    r = Empty: r = IsDate("12:30 1.2.2003"): P r
    r = Empty: r = IsDate("2003-02-01"): P r
    r = Empty: r = IsDate("1E5"): P r
    r = Empty: r = IsDate("25:00"): P r
    r = Empty: r = IsDate("-5"): P r
    r = Empty: r = DateValue(#1/2/2000 6:00:00 AM#): P r
    r = Empty: r = TimeValue(#1/2/2000 6:00:00 AM#): P r
    r = Empty: r = DateValue(36527.5): P r
    r = Empty: r = TimeValue(36527.5): P r
    r = Empty: r = DateValue(Null): P r
    r = Empty: r = TimeValue(Null): P r
    r = Empty: r = DateValue(Empty): P r
    r = Empty: r = TimeValue(Empty): P r
    r = Empty: r = IsDate(5): P r
    r = Empty: r = IsDate(#1/2/2000#): P r
    r = Empty: r = IsDate(Null): P r
    r = Empty: r = IsDate(Empty): P r
    r = Empty: r = IsDate(5.5@): P r
    r = Empty: r = IsDate(True): P r
    r = Empty: r = IsDate("5"): P r
    Date_Value = Done()
End Function

Public Function Date_Serial1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = DateSerial(2003, 2, 1): P r
    r = Empty: r = DateSerial(2003, 13, 1): P r
    r = Empty: r = DateSerial(2003, 0, 1): P r
    r = Empty: r = DateSerial(2003, -1, 1): P r
    r = Empty: r = DateSerial(2003, 2, 0): P r
    r = Empty: r = DateSerial(2003, 2, -30): P r
    r = Empty: r = DateSerial(2003, 2, 30): P r
    r = Empty: r = DateSerial(2003, 14, 40): P r
    r = Empty: r = DateSerial(30, 1, 1): P r
    r = Empty: r = DateSerial(29, 1, 1): P r
    r = Empty: r = DateSerial(99, 1, 1): P r
    r = Empty: r = DateSerial(100, 1, 1): P r
    r = Empty: r = DateSerial(0, 1, 1): P r
    r = Empty: r = DateSerial(-1, 1, 1): P r
    r = Empty: r = DateSerial(99, 12, 31): P r
    r = Empty: r = DateSerial(9999, 12, 31): P r
    r = Empty: r = DateSerial(9999, 12, 32): P r
    r = Empty: r = DateSerial(10000, 1, 1): P r
    r = Empty: r = DateSerial(100, 1, 0): P r
    r = Empty: r = DateSerial(1900, 2, 29): P r
    r = Empty: r = DateSerial(2000, 2, 30): P r
    r = Empty: r = DateSerial(2003, 1, 32767): P r
    r = Empty: r = DateSerial(2003, 32767, 1): P r
    r = Empty: r = DateSerial(2003, 2.5, 1.5): P r
    r = Empty: r = DateSerial(1, 1, 1): P r
    r = Empty: r = DateSerial(-99, 1, 1): P r
    r = Empty: r = DateSerial(-100, 1, 1): P r
    r = Empty: r = DateSerial(-1800, 1, 1): P r
    r = Empty: r = DateSerial("2003", "2", "1"): P r
    r = Empty: r = DateSerial(2003, 40000, 1): P r
    r = Empty: r = DateSerial(Null, 1, 1): P r
    r = Empty: r = DateSerial(Empty, 1, 1): P r
    r = Empty: r = TimeSerial(1, 2, 3): P r
    r = Empty: r = TimeSerial(0, 0, 0): P r
    r = Empty: r = TimeSerial(23, 59, 59): P r
    r = Empty: r = TimeSerial(24, 0, 0): P r
    r = Empty: r = TimeSerial(25, 0, 0): P r
    r = Empty: r = TimeSerial(12, 60, 0): P r
    r = Empty: r = TimeSerial(12, -60, 0): P r
    r = Empty: r = TimeSerial(12, 0, -1): P r
    Date_Serial1 = Done()
End Function

Public Function Date_Serial2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = TimeSerial(0, 0, -1): P r
    r = Empty: r = TimeSerial(0, -1, 0): P r
    r = Empty: r = TimeSerial(-1, 0, 0): P r
    r = Empty: r = TimeSerial(-1, -30, 0): P r
    r = Empty: r = TimeSerial(0, 0, 86400): P r
    r = Empty: r = TimeSerial(0, 0, 32767): P r
    r = Empty: r = TimeSerial(0, 1440, 0): P r
    r = Empty: r = TimeSerial(1.5, 1.5, 1.5): P r
    r = Empty: r = TimeSerial(100, 0, 0): P r
    r = Empty: r = TimeSerial(32767, 0, 0): P r
    r = Empty: r = TimeSerial(-25, 0, 0): P r
    r = Empty: r = TimeSerial(0, 0, 40000): P r
    Date_Serial2 = Done()
End Function

Public Function Date_Parts() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Year(#1/2/2000#): P r
    r = Empty: r = Month(#1/2/2000#): P r
    r = Empty: r = Day(#1/2/2000#): P r
    r = Empty: r = Hour(#1/2/2000#): P r
    r = Empty: r = Minute(#1/2/2000#): P r
    r = Empty: r = Second(#1/2/2000#): P r
    r = Empty: r = Weekday(#1/2/2000#): P r
    r = Empty: r = Year(#2/29/2000 1:02:03 PM#): P r
    r = Empty: r = Month(#2/29/2000 1:02:03 PM#): P r
    r = Empty: r = Day(#2/29/2000 1:02:03 PM#): P r
    r = Empty: r = Hour(#2/29/2000 1:02:03 PM#): P r
    r = Empty: r = Minute(#2/29/2000 1:02:03 PM#): P r
    r = Empty: r = Second(#2/29/2000 1:02:03 PM#): P r
    r = Empty: r = Weekday(#2/29/2000 1:02:03 PM#): P r
    r = Empty: r = Year(#12/31/1999 11:59:59 PM#): P r
    r = Empty: r = Month(#12/31/1999 11:59:59 PM#): P r
    r = Empty: r = Day(#12/31/1999 11:59:59 PM#): P r
    r = Empty: r = Hour(#12/31/1999 11:59:59 PM#): P r
    r = Empty: r = Minute(#12/31/1999 11:59:59 PM#): P r
    r = Empty: r = Second(#12/31/1999 11:59:59 PM#): P r
    r = Empty: r = Weekday(#12/31/1999 11:59:59 PM#): P r
    r = Empty: r = Year(-1.25): P r
    r = Empty: r = Month(-1.25): P r
    r = Empty: r = Day(-1.25): P r
    r = Empty: r = Hour(-1.25): P r
    r = Empty: r = Minute(-1.25): P r
    r = Empty: r = Second(-1.25): P r
    r = Empty: r = Weekday(-1.25): P r
    r = Empty: r = Year(#1/1/100#): P r
    r = Empty: r = Month(#1/1/100#): P r
    r = Empty: r = Day(#1/1/100#): P r
    r = Empty: r = Hour(#1/1/100#): P r
    r = Empty: r = Minute(#1/1/100#): P r
    r = Empty: r = Second(#1/1/100#): P r
    r = Empty: r = Weekday(#1/1/100#): P r
    r = Empty: r = Year(#12/31/9999#): P r
    r = Empty: r = Month(#12/31/9999#): P r
    r = Empty: r = Day(#12/31/9999#): P r
    r = Empty: r = Hour(#12/31/9999#): P r
    r = Empty: r = Minute(#12/31/9999#): P r
    r = Empty: r = Second(#12/31/9999#): P r
    r = Empty: r = Weekday(#12/31/9999#): P r
    r = Empty: r = Year(0.75): P r
    r = Empty: r = Month(0.75): P r
    r = Empty: r = Day(0.75): P r
    r = Empty: r = Hour(0.75): P r
    r = Empty: r = Minute(0.75): P r
    r = Empty: r = Second(0.75): P r
    r = Empty: r = Weekday(0.75): P r
    r = Empty: r = Year("1.2.2003"): P r
    r = Empty: r = Month("1.2.2003"): P r
    r = Empty: r = Day("1.2.2003"): P r
    r = Empty: r = Hour("1.2.2003"): P r
    r = Empty: r = Minute("1.2.2003"): P r
    r = Empty: r = Second("1.2.2003"): P r
    r = Empty: r = Weekday("1.2.2003"): P r
    r = Empty: r = Year(Null): P r
    r = Empty: r = Month(Null): P r
    r = Empty: r = Day(Null): P r
    r = Empty: r = Hour(Null): P r
    r = Empty: r = Minute(Null): P r
    r = Empty: r = Second(Null): P r
    r = Empty: r = Weekday(Null): P r
    r = Empty: r = Year(Empty): P r
    r = Empty: r = Month(Empty): P r
    r = Empty: r = Day(Empty): P r
    r = Empty: r = Hour(Empty): P r
    r = Empty: r = Minute(Empty): P r
    r = Empty: r = Second(Empty): P r
    r = Empty: r = Weekday(Empty): P r
    r = Empty: r = Year(2958466): P r
    r = Empty: r = Month(2958466): P r
    r = Empty: r = Day(2958466): P r
    r = Empty: r = Hour(2958466): P r
    r = Empty: r = Minute(2958466): P r
    r = Empty: r = Second(2958466): P r
    r = Empty: r = Weekday(2958466): P r
    r = Empty: r = Year("abc"): P r
    r = Empty: r = Month("abc"): P r
    r = Empty: r = Day("abc"): P r
    r = Empty: r = Hour("abc"): P r
    r = Empty: r = Minute("abc"): P r
    r = Empty: r = Second("abc"): P r
    r = Empty: r = Weekday("abc"): P r
    r = Empty: r = Year(36526.9999999): P r
    r = Empty: r = Month(36526.9999999): P r
    r = Empty: r = Day(36526.9999999): P r
    r = Empty: r = Hour(36526.9999999): P r
    r = Empty: r = Minute(36526.9999999): P r
    r = Empty: r = Second(36526.9999999): P r
    r = Empty: r = Weekday(36526.9999999): P r
    Date_Parts = Done()
End Function

Public Function Date_Weekday() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Weekday(#1/2/2000#, -1): P r
    r = Empty: r = Weekday(#1/2/2000#, 0): P r
    r = Empty: r = Weekday(#1/2/2000#, 1): P r
    r = Empty: r = Weekday(#1/2/2000#, 2): P r
    r = Empty: r = Weekday(#1/2/2000#, 3): P r
    r = Empty: r = Weekday(#1/2/2000#, 4): P r
    r = Empty: r = Weekday(#1/2/2000#, 5): P r
    r = Empty: r = Weekday(#1/2/2000#, 6): P r
    r = Empty: r = Weekday(#1/2/2000#, 7): P r
    r = Empty: r = Weekday(#1/2/2000#, 8): P r
    r = Empty: r = WeekdayName(0): P r
    r = Empty: r = WeekdayName(1): P r
    r = Empty: r = WeekdayName(2): P r
    r = Empty: r = WeekdayName(3): P r
    r = Empty: r = WeekdayName(4): P r
    r = Empty: r = WeekdayName(5): P r
    r = Empty: r = WeekdayName(6): P r
    r = Empty: r = WeekdayName(7): P r
    r = Empty: r = WeekdayName(8): P r
    r = Empty: r = WeekdayName(1, True): P r
    r = Empty: r = WeekdayName(2, True): P r
    r = Empty: r = WeekdayName(3, True): P r
    r = Empty: r = WeekdayName(4, True): P r
    r = Empty: r = WeekdayName(5, True): P r
    r = Empty: r = WeekdayName(6, True): P r
    r = Empty: r = WeekdayName(7, True): P r
    r = Empty: r = WeekdayName(1, False, 0): P r
    r = Empty: r = WeekdayName(1, False, 1): P r
    r = Empty: r = WeekdayName(1, False, 2): P r
    r = Empty: r = WeekdayName(1, False, 3): P r
    r = Empty: r = WeekdayName(1, False, 4): P r
    r = Empty: r = WeekdayName(1, False, 5): P r
    r = Empty: r = WeekdayName(1, False, 6): P r
    r = Empty: r = WeekdayName(1, False, 7): P r
    r = Empty: r = WeekdayName(1, False, 8): P r
    r = Empty: r = MonthName(0): P r
    r = Empty: r = MonthName(1): P r
    r = Empty: r = MonthName(2): P r
    r = Empty: r = MonthName(3): P r
    r = Empty: r = MonthName(4): P r
    r = Empty: r = MonthName(5): P r
    r = Empty: r = MonthName(6): P r
    r = Empty: r = MonthName(7): P r
    r = Empty: r = MonthName(8): P r
    r = Empty: r = MonthName(9): P r
    r = Empty: r = MonthName(10): P r
    r = Empty: r = MonthName(11): P r
    r = Empty: r = MonthName(12): P r
    r = Empty: r = MonthName(13): P r
    r = Empty: r = MonthName(1, True): P r
    r = Empty: r = MonthName(2, True): P r
    r = Empty: r = MonthName(3, True): P r
    r = Empty: r = MonthName(4, True): P r
    r = Empty: r = MonthName(5, True): P r
    r = Empty: r = MonthName(6, True): P r
    r = Empty: r = MonthName(7, True): P r
    r = Empty: r = MonthName(8, True): P r
    r = Empty: r = MonthName(9, True): P r
    r = Empty: r = MonthName(10, True): P r
    r = Empty: r = MonthName(11, True): P r
    r = Empty: r = MonthName(12, True): P r
    Date_Weekday = Done()
End Function

Public Function Date_Add() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = DateAdd("yyyy", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("yyyy", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("yyyy", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("yyyy", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("yyyy", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("yyyy", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("q", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("q", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("q", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("q", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("q", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("q", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("m", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("m", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("m", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("m", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("m", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("m", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("y", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("y", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("y", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("y", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("y", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("y", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("d", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("d", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("d", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("d", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("d", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("d", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("w", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("w", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("w", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("w", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("w", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("w", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("ww", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("ww", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("ww", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("ww", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("ww", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("ww", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("h", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("h", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("h", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("h", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("h", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("h", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("n", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("n", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("n", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("n", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("n", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("n", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("s", 1, #1/31/2000#): P r
    r = Empty: r = DateAdd("s", -1, #1/31/2000#): P r
    r = Empty: r = DateAdd("s", 1.5, #2/29/2000 1:02:03 PM#): P r
    r = Empty: r = DateAdd("s", 2.5, #2/29/2000#): P r
    r = Empty: r = DateAdd("s", 13, #8/31/1999 6:00:00 AM#): P r
    r = Empty: r = DateAdd("s", -5, #1/1/1900#): P r
    r = Empty: r = DateAdd("x", 1, #1/1/2000#): P r
    r = Empty: r = DateAdd("YYYY", 1, #1/1/2000#): P r
    r = Empty: r = DateAdd("yyyy", 8000, #1/1/2000#): P r
    r = Empty: r = DateAdd("yyyy", -1901, #1/1/2000#): P r
    r = Empty: r = DateAdd("d", 1, "31.1.2000"): P r
    r = Empty: r = DateAdd("d", 1, 5): P r
    r = Empty: r = DateAdd("d", 1, Null): P r
    r = Empty: r = DateAdd("d", "2", #1/1/2000#): P r
    r = Empty: r = DateAdd("s", 1E+10, #1/1/2000#): P r
    r = Empty: r = DateAdd("s", 2147483647, #1/1/2000#): P r
    r = Empty: r = DateAdd("s", 2147483648#, #1/1/2000#): P r
    r = Empty: r = DateAdd("m", 1, #12/30/1899 6:00:00 AM#): P r
    r = Empty: r = DateAdd("h", -1, #12/30/1899#): P r
    r = Empty: r = DateAdd("h", -1, #12/29/1899#): P r
    r = Empty: r = DateAdd("n", 30, -1.25): P r
    r = Empty: r = DateAdd("d", 0.5, #1/1/2000#): P r
    r = Empty: r = DateAdd("d", 1.9, #1/1/2000#): P r
    r = Empty: r = DateAdd("", 1, #1/1/2000#): P r
    r = Empty: r = DateAdd("m ", 1, #1/1/2000#): P r
    Date_Add = Done()
End Function

Public Function Date_Diff1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = DateDiff("yyyy", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("yyyy", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("yyyy", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("yyyy", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("yyyy", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("yyyy", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("yyyy", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("yyyy", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("yyyy", -1.25, 1.25): P r
    r = Empty: r = DateDiff("yyyy", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("q", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("q", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("q", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("q", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("q", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("q", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("q", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("q", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("q", -1.25, 1.25): P r
    r = Empty: r = DateDiff("q", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("m", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("m", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("m", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("m", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("m", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("m", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("m", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("m", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("m", -1.25, 1.25): P r
    r = Empty: r = DateDiff("m", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("y", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("y", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("y", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("y", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("y", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("y", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("y", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("y", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("y", -1.25, 1.25): P r
    r = Empty: r = DateDiff("y", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("d", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("d", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("d", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("d", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("d", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("d", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("d", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("d", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("d", -1.25, 1.25): P r
    r = Empty: r = DateDiff("d", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("w", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("w", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("w", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("w", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("w", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("w", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("w", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("w", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("w", -1.25, 1.25): P r
    r = Empty: r = DateDiff("w", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("ww", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("ww", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("ww", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("ww", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("ww", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("ww", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("ww", -1.25, 1.25): P r
    r = Empty: r = DateDiff("ww", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("h", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("h", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("h", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("h", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("h", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("h", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("h", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("h", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("h", -1.25, 1.25): P r
    r = Empty: r = DateDiff("h", #1/1/1900#, #1/1/2100#): P r
    Date_Diff1 = Done()
End Function

Public Function Date_Diff2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = DateDiff("n", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("n", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("n", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("n", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("n", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("n", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("n", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("n", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("n", -1.25, 1.25): P r
    r = Empty: r = DateDiff("n", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("s", #1/1/2000#, #12/31/2000#): P r
    r = Empty: r = DateDiff("s", #12/31/1999#, #1/1/2000#): P r
    r = Empty: r = DateDiff("s", #1/31/2000#, #2/1/2000#): P r
    r = Empty: r = DateDiff("s", #2/1/2000#, #1/31/2000#): P r
    r = Empty: r = DateDiff("s", #1/1/2000 11:59:59 PM#, #1/2/2000#): P r
    r = Empty: r = DateDiff("s", #1/1/2000 1:30:30 PM#, #1/1/2000 2:29:29 PM#): P r
    r = Empty: r = DateDiff("s", #1/2/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("s", #1/1/2000#, #1/9/2000#): P r
    r = Empty: r = DateDiff("s", -1.25, 1.25): P r
    r = Empty: r = DateDiff("s", #1/1/1900#, #1/1/2100#): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 0): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 1): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 2): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 3): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 4): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 5): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 6): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 7): P r
    r = Empty: r = DateDiff("ww", #1/1/2000#, #1/31/2000#, 8): P r
    r = Empty: r = DateDiff("w", #1/1/2000#, #1/31/2000#, 3): P r
    r = Empty: r = DateDiff("d", "1.1.2000", "1.2.2000"): P r
    r = Empty: r = DateDiff("d", Null, 5): P r
    r = Empty: r = DateDiff("x", 1, 2): P r
    r = Empty: r = DateDiff("d", 5.9, 6.1): P r
    r = Empty: r = DateDiff("d", -1.5, 0): P r
    r = Empty: r = DateDiff("s", #1/1/1900#, #1/1/2000#): P r
    r = Empty: r = DateDiff("yyyy", #1/1/2000#, Empty): P r
    Date_Diff2 = Done()
End Function

Public Function Date_Part1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = DatePart("yyyy", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("yyyy", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("yyyy", -1.25): P r
    r = Empty: r = DatePart("q", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("q", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("q", -1.25): P r
    r = Empty: r = DatePart("m", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("m", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("m", -1.25): P r
    r = Empty: r = DatePart("y", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("y", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("y", -1.25): P r
    r = Empty: r = DatePart("d", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("d", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("d", -1.25): P r
    r = Empty: r = DatePart("w", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("w", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("w", -1.25): P r
    r = Empty: r = DatePart("ww", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("ww", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("ww", -1.25): P r
    r = Empty: r = DatePart("h", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("h", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("h", -1.25): P r
    r = Empty: r = DatePart("n", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("n", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("n", -1.25): P r
    r = Empty: r = DatePart("s", #1/2/2000 1:02:03 PM#): P r
    r = Empty: r = DatePart("s", #12/31/2001 11:59:59 PM#): P r
    r = Empty: r = DatePart("s", -1.25): P r
    r = Empty: r = DatePart("ww", #1/1/2000#, 1, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2000#, 2, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2000#, 2, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2000#, 2, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2000#, 1, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2000#, 4, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2000#, 0, 0): P r
    r = Empty: r = DatePart("ww", #1/1/2001#, 1, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2001#, 2, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2001#, 2, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2001#, 2, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2001#, 1, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2001#, 4, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2001#, 0, 0): P r
    r = Empty: r = DatePart("ww", #1/1/2003#, 1, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2003#, 2, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2003#, 2, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2003#, 2, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2003#, 1, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2003#, 4, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2003#, 0, 0): P r
    r = Empty: r = DatePart("ww", #12/29/2003#, 1, 1): P r
    r = Empty: r = DatePart("ww", #12/29/2003#, 2, 1): P r
    r = Empty: r = DatePart("ww", #12/29/2003#, 2, 2): P r
    r = Empty: r = DatePart("ww", #12/29/2003#, 2, 3): P r
    r = Empty: r = DatePart("ww", #12/29/2003#, 1, 2): P r
    r = Empty: r = DatePart("ww", #12/29/2003#, 4, 3): P r
    r = Empty: r = DatePart("ww", #12/29/2003#, 0, 0): P r
    r = Empty: r = DatePart("ww", #12/31/2003#, 1, 1): P r
    r = Empty: r = DatePart("ww", #12/31/2003#, 2, 1): P r
    r = Empty: r = DatePart("ww", #12/31/2003#, 2, 2): P r
    r = Empty: r = DatePart("ww", #12/31/2003#, 2, 3): P r
    r = Empty: r = DatePart("ww", #12/31/2003#, 1, 2): P r
    r = Empty: r = DatePart("ww", #12/31/2003#, 4, 3): P r
    r = Empty: r = DatePart("ww", #12/31/2003#, 0, 0): P r
    r = Empty: r = DatePart("ww", #1/3/2004#, 1, 1): P r
    r = Empty: r = DatePart("ww", #1/3/2004#, 2, 1): P r
    r = Empty: r = DatePart("ww", #1/3/2004#, 2, 2): P r
    r = Empty: r = DatePart("ww", #1/3/2004#, 2, 3): P r
    r = Empty: r = DatePart("ww", #1/3/2004#, 1, 2): P r
    r = Empty: r = DatePart("ww", #1/3/2004#, 4, 3): P r
    r = Empty: r = DatePart("ww", #1/3/2004#, 0, 0): P r
    r = Empty: r = DatePart("ww", #1/1/2005#, 1, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2005#, 2, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2005#, 2, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2005#, 2, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2005#, 1, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2005#, 4, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2005#, 0, 0): P r
    r = Empty: r = DatePart("ww", #12/31/2007#, 1, 1): P r
    Date_Part1 = Done()
End Function

Public Function Date_Part2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = DatePart("ww", #12/31/2007#, 2, 1): P r
    r = Empty: r = DatePart("ww", #12/31/2007#, 2, 2): P r
    r = Empty: r = DatePart("ww", #12/31/2007#, 2, 3): P r
    r = Empty: r = DatePart("ww", #12/31/2007#, 1, 2): P r
    r = Empty: r = DatePart("ww", #12/31/2007#, 4, 3): P r
    r = Empty: r = DatePart("ww", #12/31/2007#, 0, 0): P r
    r = Empty: r = DatePart("ww", #1/1/2010#, 1, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2010#, 2, 1): P r
    r = Empty: r = DatePart("ww", #1/1/2010#, 2, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2010#, 2, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2010#, 1, 2): P r
    r = Empty: r = DatePart("ww", #1/1/2010#, 4, 3): P r
    r = Empty: r = DatePart("ww", #1/1/2010#, 0, 0): P r
    r = Empty: r = DatePart("ww", #12/28/2009#, 1, 1): P r
    r = Empty: r = DatePart("ww", #12/28/2009#, 2, 1): P r
    r = Empty: r = DatePart("ww", #12/28/2009#, 2, 2): P r
    r = Empty: r = DatePart("ww", #12/28/2009#, 2, 3): P r
    r = Empty: r = DatePart("ww", #12/28/2009#, 1, 2): P r
    r = Empty: r = DatePart("ww", #12/28/2009#, 4, 3): P r
    r = Empty: r = DatePart("ww", #12/28/2009#, 0, 0): P r
    r = Empty: r = DatePart("ww", #12/30/2019#, 1, 1): P r
    r = Empty: r = DatePart("ww", #12/30/2019#, 2, 1): P r
    r = Empty: r = DatePart("ww", #12/30/2019#, 2, 2): P r
    r = Empty: r = DatePart("ww", #12/30/2019#, 2, 3): P r
    r = Empty: r = DatePart("ww", #12/30/2019#, 1, 2): P r
    r = Empty: r = DatePart("ww", #12/30/2019#, 4, 3): P r
    r = Empty: r = DatePart("ww", #12/30/2019#, 0, 0): P r
    r = Empty: r = DatePart("ww", #12/31/2018#, 1, 1): P r
    r = Empty: r = DatePart("ww", #12/31/2018#, 2, 1): P r
    r = Empty: r = DatePart("ww", #12/31/2018#, 2, 2): P r
    r = Empty: r = DatePart("ww", #12/31/2018#, 2, 3): P r
    r = Empty: r = DatePart("ww", #12/31/2018#, 1, 2): P r
    r = Empty: r = DatePart("ww", #12/31/2018#, 4, 3): P r
    r = Empty: r = DatePart("ww", #12/31/2018#, 0, 0): P r
    r = Empty: r = DatePart("w", #1/2/2000#, 2): P r
    r = Empty: r = DatePart("w", #1/2/2000#, 0): P r
    r = Empty: r = DatePart("w", #1/2/2000#, 8): P r
    r = Empty: r = DatePart("ww", #1/2/2000#, 1, 4): P r
    r = Empty: r = DatePart("d", Null): P r
    r = Empty: r = DatePart("d", "1.2.2003"): P r
    r = Empty: r = DatePart("x", 5): P r
    r = Empty: r = Format(#1/1/2000#, "ww", 2, 2): P r
    r = Empty: r = Format(#1/1/2000#, "w", 2): P r
    Date_Part2 = Done()
End Function

Public Function Date_Texts() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CStr(#1/2/2000#): P r
    r = Empty: r = CStr(#1/2/2000 3:04:05 PM#): P r
    r = Empty: r = CStr(#3:04:05 PM#): P r
    r = Empty: r = CStr(#12:00:00 AM#): P r
    r = Empty: r = CStr(#12/30/1899#): P r
    r = Empty: r = CStr(#12/31/1899#): P r
    r = Empty: r = CStr(#12/29/1899 6:00:00 PM#): P r
    r = Empty: r = CStr(#1/1/100#): P r
    r = Empty: r = CStr(#12/31/9999 11:59:59 PM#): P r
    r = Empty: r = CStr(CDate(0.5)): P r
    r = Empty: r = CStr(CDate(0.9999999)): P r
    r = Empty: r = CStr(CDate(1.9999999)): P r
    r = Empty: r = CStr(CDate(0.99999)): P r
    r = Empty: r = CStr(CDate(36526.9999999)): P r
    r = Empty: r = CStr(CDate(36526.00001)): P r
    r = Empty: r = CStr(CDate(36526.000001)): P r
    r = Empty: r = CStr(CDate(36526.0000001)): P r
    r = Empty: r = CStr(CDate(-0.5)): P r
    r = Empty: r = CStr(CDate(0.0000001)): P r
    r = Empty: r = CStr(CDate(2958465.99999999)): P r
    r = Empty: r = CStr(#1/2/2030#): P r
    r = Empty: r = CStr(#1/2/1930#): P r
    r = Empty: r = CStr(CDate(-657434)): P r
    r = Empty: r = Str$(#1/2/2000 3:04:05 PM#): P r
    r = Empty: r = #1/2/2000# & "": P r
    r = Empty: r = CDate("1.2.2003") & " " & CDate("12:30"): P r
    r = Empty: r = CDbl(#1/2/2000 3:04:05 PM#): P r
    r = Empty: r = CDate(36526.5000001) = #1/1/2000 12:00:00 PM#: P r
    r = Empty: r = Second(CDate(36526.9999999)): P r
    r = Empty: r = Day(CDate(36526.9999999)): P r
    r = Empty: r = Second(0.9999999): P r
    r = Empty: r = Hour(0.9999999): P r
    r = Empty: r = Second(0.99999): P r
    r = Empty: r = Minute(1 / 24 - 0.0000001): P r
    r = Empty: r = Hour(1 / 24 - 0.0000001): P r
    r = Empty: r = Second(0.5 + 0.5 / 86400): P r
    r = Empty: r = Second(0.5 + 0.49 / 86400): P r
    r = Empty: r = Second(0.5 + 1.5 / 86400): P r
    r = Empty: r = Second(0.5 + 2.5 / 86400): P r
    Date_Texts = Done()
End Function
