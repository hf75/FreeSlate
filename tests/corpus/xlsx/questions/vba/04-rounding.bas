' How numbers are rounded where they change their type, compared across types, and written as texts.
'== Questions
Option Explicit

Public Function Round_Currency() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CCur(0.00005): P r
    r = Empty: r = CCur(0.00015): P r
    r = Empty: r = CCur(0.00025): P r
    r = Empty: r = CCur(0.00035): P r
    r = Empty: r = CCur(0.00045): P r
    r = Empty: r = CCur(0.00055): P r
    r = Empty: r = CCur(1.00025): P r
    r = Empty: r = CCur(2.00035): P r
    r = Empty: r = CCur(0.12365): P r
    r = Empty: r = CCur(0.12375): P r
    r = Empty: r = CCur(0.03125): P r
    r = Empty: r = CCur(0.09375): P r
    r = Empty: r = CCur(0.15625): P r
    r = Empty: r = CCur(0.21875): P r
    r = Empty: r = CCur(-0.03125): P r
    r = Empty: r = CCur(-0.09375): P r
    r = Empty: r = CCur(-0.00005): P r
    r = Empty: r = CCur(-0.00015): P r
    r = Empty: r = CCur(123456789.00005): P r
    r = Empty: r = CCur(99999999999.99995): P r
    r = Empty: r = CCur(922337203685477.4): P r
    r = Empty: r = CCur(922337203685477.56): P r
    r = Empty: r = CCur(0.00004999999999999999): P r
    r = Empty: r = CCur(0.0000500000000000001): P r
    r = Empty: r = CCur(1234567.00005): P r
    r = Empty: r = CCur(1234567.00015): P r
    Round_Currency = Done()
End Function

Public Function Round_CurrencySingle() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CCur(0.00005!): P r
    r = Empty: r = CCur(0.00015!): P r
    r = Empty: r = CCur(0.03125!): P r
    r = Empty: r = CCur(0.09375!): P r
    r = Empty: r = CCur(0.1!): P r
    r = Empty: r = CCur(1.2345678!): P r
    r = Empty: r = CCur(16777216!): P r
    r = Empty: r = CCur(1234.5678!): P r
    r = Empty: r = CCur(-0.03125!): P r
    Round_CurrencySingle = Done()
End Function

Public Function Round_CurrencyText() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CCur("0,00005"): P r
    r = Empty: r = CCur("0,00015"): P r
    r = Empty: r = CCur("0,00025"): P r
    r = Empty: r = CCur("-0,00005"): P r
    r = Empty: r = CCur("-0,00015"): P r
    r = Empty: r = CCur("0,000049999"): P r
    r = Empty: r = CCur("0,00005000001"): P r
    r = Empty: r = CCur("1,99995"): P r
    r = Empty: r = CCur("922337203685477,58074"): P r
    r = Empty: r = CCur(CDec("0,00005")): P r
    r = Empty: r = CCur(CDec("0,00015")): P r
    r = Empty: r = CCur(CDec("0,00025")): P r
    r = Empty: r = CCur(CDec("-0,00005")): P r
    r = Empty: r = CCur(CDec("-0,00015")): P r
    r = Empty: r = CCur(CDec("0,000049999")): P r
    r = Empty: r = CCur(CDec("0,00005000001")): P r
    r = Empty: r = CCur(CDec("1,99995")): P r
    r = Empty: r = CCur(CDec("922337203685477,58074")): P r
    Round_CurrencyText = Done()
End Function

Public Function Round_CurrencyProduct() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = 0.0001@ * 0.5@: P r
    r = Empty: r = 0.0001@ * 1.5@: P r
    r = Empty: r = 0.0003@ * 0.5@: P r
    r = Empty: r = 0.0005@ * 0.5@: P r
    r = Empty: r = -0.0001@ * 0.5@: P r
    r = Empty: r = -0.0003@ * 0.5@: P r
    r = Empty: r = 1.0001@ * 1.0001@: P r
    r = Empty: r = 0.0050@ * 0.0100@: P r
    r = Empty: r = 0.0150@ * 0.0100@: P r
    r = Empty: r = 0.0250@ * 0.0100@: P r
    r = Empty: r = 12345678.1234@ * 1000@: P r
    r = Empty: r = 0.0001@ * 0.0001@: P r
    r = Empty: r = CVar(0.0001@) * CVar(0.5@): P r
    r = Empty: r = CVar(0.0003@) * CVar(0.5@): P r
    r = Empty: r = CVar(-0.0003@) * CVar(0.5@): P r
    r = Empty: r = 1@ / 3: P r
    r = Empty: r = 2@ / 3@: P r
    r = Empty: r = 0.0001@ * 0.5: P r
    r = Empty: r = 0.0003@ * 0.5!: P r
    r = Empty: r = 3@ * CDec("0,33333"): P r
    r = Empty: r = 3 * 0.0001@: P r
    r = Empty: r = 90000000000000@ * 11@: P r
    r = Empty: r = 0.1@ + 0.2@ = 0.3@: P r
    Round_CurrencyProduct = Done()
End Function

Public Function Round_CurrencySum() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CVar(1.2345@) + 0.00005: P r
    r = Empty: r = CVar(1.2345@) + 0.00015: P r
    r = Empty: r = CVar(1.2345@) - 0.00005: P r
    r = Empty: r = CVar(1.2345@) - 0.00015: P r
    r = Empty: r = 1.2345@ + 0.00005: P r
    r = Empty: r = 1.2345@ + 0.00015: P r
    r = Empty: r = 1.2345@ - 0.00005: P r
    r = Empty: r = 1.2345@ + 0.00005!: P r
    r = Empty: r = CVar(1.2345@) + 0.00015!: P r
    r = Empty: r = CVar(1.2345@) + "0,00015": P r
    r = Empty: r = 1.2345@ + CDec("0,00005"): P r
    r = Empty: r = CVar(1.2345@) + #1/2/2000#: P r
    r = Empty: r = 1.2345@ + 5^: P r
    r = Empty: r = CVar(1.2345@) + CVar(5^): P r
    r = Empty: r = CVar(1.2345@) + True: P r
    r = Empty: r = 0.00003 + 1.2345@: P r
    r = Empty: r = CVar(0.00003) + CVar(1.2345@): P r
    Round_CurrencySum = Done()
End Function

Public Function Round_Compare1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CVar(1.2345@) = CVar(1.23451): P r
    r = Empty: r = 1.2345@ = 1.23451: P r
    r = Empty: r = 1.2345@ < 1.23451: P r
    r = Empty: r = CVar(1.2345@) < CVar(1.23451): P r
    r = Empty: r = CVar(1.23451) > CVar(1.2345@): P r
    r = Empty: r = 1.23451 > 1.2345@: P r
    r = Empty: r = 1.2345@ = 1.2345: P r
    r = Empty: r = CVar(1.2345@) = CVar(1.2345): P r
    r = Empty: r = 1.2345@ = 1.2345!: P r
    r = Empty: r = CVar(1.2345@) = CVar(1.2345!): P r
    r = Empty: r = 0.1! = 0.1: P r
    r = Empty: r = CVar(0.1!) = CVar(0.1): P r
    r = Empty: r = 0.1! < 0.1: P r
    r = Empty: r = CVar(0.1!) > CVar(0.1): P r
    r = Empty: r = 0.5! = 0.5: P r
    r = Empty: r = CDec("0,1") = 0.1: P r
    r = Empty: r = CVar(CDec("0,1")) = CVar(0.1): P r
    r = Empty: r = CDec("0,1") = 0.1!: P r
    r = Empty: r = CDec("0,1") = 0.1@: P r
    r = Empty: r = CDec("0,1000") = CDec("0,1"): P r
    r = Empty: r = 9007199254740993^ = 9007199254740992#: P r
    r = Empty: r = CVar(9007199254740993^) = CVar(9007199254740992#): P r
    r = Empty: r = 9007199254740993^ > 9007199254740992#: P r
    r = Empty: r = CVar(9007199254740993^) > CVar(9007199254740992#): P r
    r = Empty: r = 9007199254740993^ = CDec("9007199254740993"): P r
    r = Empty: r = #1/2/2000# = 36527: P r
    r = Empty: r = CVar(#1/2/2000#) = CVar(36527): P r
    r = Empty: r = CVar(#1/2/2000#) = 36527.0000000001: P r
    r = Empty: r = #1/2/2000# = 36527.0000000001: P r
    r = Empty: r = CVar(True) = CVar(-1): P r
    r = Empty: r = True = -1: P r
    r = Empty: r = CVar(True) = CVar(1): P r
    r = Empty: r = CVar(5^) = CVar(5.00001@): P r
    r = Empty: r = 5^ = 5.0001@: P r
    r = Empty: r = CVar(1E+300) > CVar(CDec(1)): P r
    r = Empty: r = CVar(CDec(1)) < CVar(1E+300): P r
    r = Empty: r = CDec(1) < 1E+300: P r
    r = Empty: r = CVar(1@) < CVar(1E+300): P r
    r = Empty: r = 1@ < 1E+300: P r
    r = Empty: r = 1E+300 > 1@: P r
    Round_Compare1 = Done()
End Function

Public Function Round_Compare2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = -0# = 0: P r
    r = Empty: r = CVar(1) = CVar("1"): P r
    r = Empty: r = 1 = "1": P r
    r = Empty: r = "1" = 1: P r
    r = Empty: r = "01" = 1: P r
    r = Empty: r = CVar(1) < CVar("0"): P r
    r = Empty: r = CVar(True) = CVar("True"): P r
    r = Empty: r = True = "True": P r
    r = Empty: r = True = "Wahr": P r
    r = Empty: r = True = "5": P r
    r = Empty: r = #1/2/2000# = "02.01.2000": P r
    r = Empty: r = CVar(#1/2/2000#) = CVar("02.01.2000"): P r
    r = Empty: r = CVar(Empty) = CVar(""): P r
    r = Empty: r = Empty = "": P r
    r = Empty: r = Empty = 0: P r
    r = Empty: r = Null = Null: P r
    r = Empty: r = 1.5@ = "1,5": P r
    r = Empty: r = CVar(1.5) = "1,5": P r
    r = Empty: r = "1,5" = CVar(1.5): P r
    r = Empty: r = 1.5 = CVar("1,5"): P r
    r = Empty: r = "abc" = 1: P r
    r = Empty: r = 1 = "abc": P r
    r = Empty: r = "abc" = CVar(1): P r
    r = Empty: r = "" = 0: P r
    r = Empty: r = CVar("") = 0: P r
    Round_Compare2 = Done()
End Function

Public Function Round_Round1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Round(2.5): P r
    r = Empty: r = Round(3.5): P r
    r = Empty: r = Round(-2.5): P r
    r = Empty: r = Round(2.4999999999): P r
    r = Empty: r = Round(2.5, 0): P r
    r = Empty: r = Round(0.125, 2): P r
    r = Empty: r = Round(0.375, 2): P r
    r = Empty: r = Round(2.675, 2): P r
    r = Empty: r = Round(1.005, 2): P r
    r = Empty: r = Round(1.015, 2): P r
    r = Empty: r = Round(1.115, 2): P r
    r = Empty: r = Round(1.125, 2): P r
    r = Empty: r = Round(1.135, 2): P r
    r = Empty: r = Round(2.345, 2): P r
    r = Empty: r = Round(-2.345, 2): P r
    r = Empty: r = Round(1234.5678, 3): P r
    r = Empty: r = Round(1234.5678, 0): P r
    r = Empty: r = Round(1234.5678, -1): P r
    r = Empty: r = Round(1E+300, 2): P r
    r = Empty: r = Round(123.456, 22): P r
    r = Empty: r = Round(123.456, 23): P r
    r = Empty: r = Round(0.05, 1): P r
    r = Empty: r = Round(0.15, 1): P r
    r = Empty: r = Round(0.25, 1): P r
    r = Empty: r = Round(0.35, 1): P r
    r = Empty: r = Round(0.45, 1): P r
    r = Empty: r = Round(5.5E-10, 10): P r
    r = Empty: r = Round(1.5!, 0): P r
    r = Empty: r = Round(2.675!, 2): P r
    r = Empty: r = Round(2.345@, 2): P r
    r = Empty: r = Round(2.355@, 2): P r
    r = Empty: r = Round(2.355@): P r
    r = Empty: r = Round(2.35555@, 4): P r
    r = Empty: r = Round(CDec("2,345"), 2): P r
    r = Empty: r = Round(CDec("2,355"), 2): P r
    r = Empty: r = Round(CDec("2,3450000000001"), 2): P r
    r = Empty: r = Round("2,5"): P r
    r = Empty: r = Round("2,345", 2): P r
    r = Empty: r = Round(Null, 2): P r
    r = Empty: r = Round(Empty, 2): P r
    Round_Round1 = Done()
End Function

Public Function Round_Round2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Round(True, 1): P r
    r = Empty: r = Round(200, 1): P r
    r = Empty: r = Round(70000, 1): P r
    r = Empty: r = Round(5000000000^, 1): P r
    r = Empty: r = Round(#1/2/2000 12:00:00 PM#): P r
    r = Empty: r = Round(#1/2/2000 12:30:00 PM#, 2): P r
    r = Empty: r = Round("abc"): P r
    r = Empty: r = Round(CByte(5), 1): P r
    r = Empty: r = Round(123456789012345.678, 2): P r
    r = Empty: r = Round(0.1 + 0.2, 16): P r
    r = Empty: r = Round(4.35 * 100, 0): P r
    r = Empty: r = Round(1.45, 1): P r
    r = Empty: r = Round(1.55, 1): P r
    r = Empty: r = Round(1.65, 1): P r
    r = Empty: r = Round(0.285, 2): P r
    r = Empty: r = Round(10.235, 2): P r
    r = Empty: r = Round(1.0000000000000002, 15): P r
    Round_Round2 = Done()
End Function

Public Function Round_Texts1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CStr(1E-15): P r
    r = Empty: r = CStr(1.5E-15): P r
    r = Empty: r = CStr(1E-16): P r
    r = Empty: r = CStr(123456789012345): P r
    r = Empty: r = CStr(1234567890123456#): P r
    r = Empty: r = CStr(100000000000000#): P r
    r = Empty: r = CStr(1E+14): P r
    r = Empty: r = CStr(1E+15): P r
    r = Empty: r = CStr(1.5E+15): P r
    r = Empty: r = CStr(123456789012345.6): P r
    r = Empty: r = CStr(12345678901234.5): P r
    r = Empty: r = CStr(0.00001234): P r
    r = Empty: r = CStr(0.0000123456789): P r
    r = Empty: r = CStr(0.000012345678901234): P r
    r = Empty: r = CStr(1.7976931348623157E+308): P r
    r = Empty: r = CStr(4.94065645841247E-324): P r
    r = Empty: r = CStr(2.2250738585072014E-308): P r
    r = Empty: r = CStr(4.35): P r
    r = Empty: r = CStr(0.07): P r
    r = Empty: r = CStr(1.1): P r
    r = Empty: r = CStr(100000): P r
    r = Empty: r = CStr(1000000): P r
    r = Empty: r = CStr(1E+20): P r
    r = Empty: r = CStr(1E+21): P r
    r = Empty: r = CStr(1E+22): P r
    r = Empty: r = CStr(1.2345E+20): P r
    r = Empty: r = CStr(0.000000000000001234): P r
    r = Empty: r = CStr(0.00000000000001): P r
    r = Empty: r = CStr(9.99999999999999E+14): P r
    r = Empty: r = CStr(999999999999999.4): P r
    r = Empty: r = CStr(0.1234567890123456): P r
    r = Empty: r = CStr(12345.6789012345678): P r
    r = Empty: r = CStr(0.30000000000000004): P r
    r = Empty: r = CStr(1E+100): P r
    r = Empty: r = CStr(1E-100): P r
    r = Empty: r = CStr(-1E-15): P r
    r = Empty: r = CStr(-0#): P r
    r = Empty: r = CStr(5E-15): P r
    r = Empty: r = CStr(0.000000000123456): P r
    r = Empty: r = CStr(1 / 3 * 100): P r
    Round_Texts1 = Done()
End Function

Public Function Round_Texts2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CStr(200 / 3): P r
    r = Empty: r = CStr(2 / 3 / 10): P r
    r = Empty: r = CStr(2 / 3 / 100): P r
    r = Empty: r = CStr(1 / 7 / 1000): P r
    r = Empty: r = CStr(0.1 + 0.2): P r
    r = Empty: r = CStr(1 / 1024): P r
    r = Empty: r = CStr(1 / 65536): P r
    r = Empty: r = CStr(1 / 1048576): P r
    Round_Texts2 = Done()
End Function

Public Function Round_SingleTexts() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CStr(0.3333333!): P r
    r = Empty: r = CStr(16777216!): P r
    r = Empty: r = CStr(1234567!): P r
    r = Empty: r = CStr(12345678!): P r
    r = Empty: r = CStr(0.0001!): P r
    r = Empty: r = CStr(0.00001!): P r
    r = Empty: r = CStr(0.0000001!): P r
    r = Empty: r = CStr(1E-8!): P r
    r = Empty: r = CStr(3.14159274!): P r
    r = Empty: r = CStr(0.1!): P r
    r = Empty: r = CStr(1E+10!): P r
    r = Empty: r = CStr(1E+7!): P r
    r = Empty: r = CStr(1E+6!): P r
    r = Empty: r = CStr(9999999!): P r
    r = Empty: r = CStr(99999999!): P r
    r = Empty: r = CStr(1.5E-5!): P r
    r = Empty: r = CStr(123456.7!): P r
    r = Empty: r = CStr(1234567.8!): P r
    r = Empty: r = CStr(0.01234567!): P r
    r = Empty: r = CStr(0.001234567!): P r
    r = Empty: r = CStr(3.402823E+38!): P r
    r = Empty: r = CStr(1.17549435E-38!): P r
    r = Empty: r = CStr(1E-45!): P r
    r = Empty: r = CStr(-0.5!): P r
    r = Empty: r = CStr(100000!): P r
    r = Empty: r = CStr(1.1!): P r
    r = Empty: r = CStr(33.33333!): P r
    r = Empty: r = CStr(0.012345!): P r
    r = Empty: r = CStr(CSng(1 / 3)): P r
    r = Empty: r = CStr(CSng(2 / 3)): P r
    r = Empty: r = CStr(CSng(1 / 3)) & "": P r
    r = Empty: r = CDbl(0.1!): P r
    r = Empty: r = CDbl(CSng(1 / 3)): P r
    Round_SingleTexts = Done()
End Function

Public Function Round_DecimalTexts1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CStr(CDec("1,10")): P r
    r = Empty: r = CStr(CDec("1,1000") * 1): P r
    r = Empty: r = CStr(CDec("1,10") + CDec("1,90")): P r
    r = Empty: r = CStr(CDec("0,50") * CDec("2,0")): P r
    r = Empty: r = CStr(CDec(1) / 3): P r
    r = Empty: r = CStr(CDec(2) / 3): P r
    r = Empty: r = CStr(CDec(1) / 8): P r
    r = Empty: r = CStr(CDec(100) / 4): P r
    r = Empty: r = CStr(CDec(10) / 3 * 3): P r
    r = Empty: r = CStr(CDec("0,0000000000000000000000000001")): P r
    r = Empty: r = CStr(CDec("0,0000000000000000000000000001") / 2): P r
    r = Empty: r = CStr(CDec("0,0000000000000000000000000003") / 2): P r
    r = Empty: r = CStr(CDec(0.1)): P r
    r = Empty: r = CStr(CDec(0.1!)): P r
    r = Empty: r = CStr(CDec(1 / 3)): P r
    r = Empty: r = CStr(CDec(2 / 3)): P r
    r = Empty: r = CStr(CDec(1E+20)): P r
    r = Empty: r = CStr(CDec(1.5E+28)): P r
    r = Empty: r = CStr(CDec(1E+29)): P r
    r = Empty: r = CStr(CDec(1E-28)): P r
    r = Empty: r = CStr(CDec(1E-29)): P r
    r = Empty: r = CStr(CDec(123456789.123456789)): P r
    r = Empty: r = CStr(-CDec("0,0")): P r
    r = Empty: r = CDec("7") Mod 4: P r
    r = Empty: r = CDec(7) \ 2: P r
    r = Empty: r = CDec("7,9") \ 2: P r
    r = Empty: r = CDec("79228162514264337593543950335") + 1: P r
    r = Empty: r = CDec("79228162514264337593543950335") * 10: P r
    r = Empty: r = CDec("1,5") ^ 2: P r
    r = Empty: r = CDec(0.12345678901234567): P r
    r = Empty: r = CDec(12345678901234567#): P r
    r = Empty: r = CDec(3.14159265358979): P r
    r = Empty: r = CDbl(CDec("3,1415926535897932384626433832")): P r
    r = Empty: r = CSng(CDec("0,1")): P r
    r = Empty: r = CDbl(CDec("79228162514264337593543950335")): P r
    r = Empty: r = CDbl(CDec("0,1")): P r
    r = Empty: r = CDbl(CDec("1234567890,123456789")): P r
    r = Empty: r = Int(CDec(-1.5)): P r
    r = Empty: r = Fix(CDec(-1.5)): P r
    r = Empty: r = Abs(CDec(-1.5)): P r
    Round_DecimalTexts1 = Done()
End Function

Public Function Round_DecimalTexts2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Sgn(CDec(-1.5)): P r
    Round_DecimalTexts2 = Done()
End Function

Public Function Round_ToLong1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CLng(0.5): P r
    r = Empty: r = CLng(1.5): P r
    r = Empty: r = CLng(-0.5): P r
    r = Empty: r = CLng(2147483647.4): P r
    r = Empty: r = CLng(2147483647.5): P r
    r = Empty: r = CLng(-2147483648.5): P r
    r = Empty: r = CLng(-2147483648.6): P r
    r = Empty: r = CInt(32767.5): P r
    r = Empty: r = CInt(-32768.5): P r
    r = Empty: r = CInt(-32768.51): P r
    r = Empty: r = CByte(-0.5): P r
    r = Empty: r = CByte(-0.51): P r
    r = Empty: r = CByte(255.49): P r
    r = Empty: r = CByte(255.5): P r
    r = Empty: r = CLngLng(9.2233720368547748E+18): P r
    r = Empty: r = CLngLng(9.2233720368547758E+18): P r
    r = Empty: r = CLngLng(-9.2233720368547758E+18): P r
    r = Empty: r = CLngLng(0.5): P r
    r = Empty: r = CLngLng(1.5): P r
    r = Empty: r = CLngLng(4503599627370497.5): P r
    r = Empty: r = CLng(2.5@): P r
    r = Empty: r = CLng(3.5@): P r
    r = Empty: r = CLng(CDec("2,5")): P r
    r = Empty: r = CLng(CDec("3,5")): P r
    r = Empty: r = CLng("2,5"): P r
    r = Empty: r = CLng("3,5"): P r
    r = Empty: r = CLng(2.5!): P r
    r = Empty: r = CLngLng("9223372036854775807"): P r
    r = Empty: r = CLngLng("9223372036854775808"): P r
    r = Empty: r = CLngLng(CDec("9223372036854775807")): P r
    r = Empty: r = CLngLng(922337203685477.5807@): P r
    r = Empty: r = CInt("&H8000"): P r
    r = Empty: r = CInt("&H7FFF"): P r
    r = Empty: r = CInt("&H10000"): P r
    r = Empty: r = CLng("&H80000000"): P r
    r = Empty: r = CLng("&H100000000"): P r
    r = Empty: r = CLngLng("&H100000000"): P r
    r = Empty: r = CLngLng("&HFFFFFFFFFFFFFFFF"): P r
    r = Empty: r = CLngLng("&H10000000000000000"): P r
    r = Empty: r = CDbl("&H100000000"): P r
    Round_ToLong1 = Done()
End Function

Public Function Round_ToLong2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CByte("&HFF"): P r
    r = Empty: r = CByte("&H100"): P r
    r = Empty: r = CDec("&HFF"): P r
    r = Empty: r = CCur("&HFFFFFFFF"): P r
    r = Empty: r = CDbl("-&H10"): P r
    r = Empty: r = CDbl("&O777777"): P r
    r = Empty: r = CDbl("&H FF"): P r
    r = Empty: r = CDbl("&HFF "): P r
    r = Empty: r = CDbl("+&HFF"): P r
    r = Empty: r = CInt("&O177777"): P r
    r = Empty: r = CDbl("(12"): P r
    r = Empty: r = CDbl("12)"): P r
    r = Empty: r = CDbl("( 12 )"): P r
    r = Empty: r = CDbl("5 -"): P r
    r = Empty: r = CDbl("-(5)"): P r
    r = Empty: r = CDbl("5€-"): P r
    r = Empty: r = CDbl("-5€"): P r
    r = Empty: r = CDbl("-€5"): P r
    r = Empty: r = CDbl("€-5"): P r
    r = Empty: r = CDbl("EUR 5"): P r
    r = Empty: r = CDbl("5 EUR"): P r
    r = Empty: r = CDbl(",5"): P r
    r = Empty: r = CDbl(","): P r
    r = Empty: r = CDbl("-,"): P r
    r = Empty: r = CDbl("1,2,3"): P r
    r = Empty: r = CDbl("1.,5"): P r
    r = Empty: r = CDbl(",5.5"): P r
    r = Empty: r = CDbl("1e5€"): P r
    r = Empty: r = CDbl("1" & vbCrLf): P r
    r = Empty: r = CDbl(vbLf & "1"): P r
    r = Empty: r = CDbl("1" & vbTab & "2"): P r
    r = Empty: r = CDbl("1" & Chr$(0)): P r
    r = Empty: r = CDbl(Chr$(0) & "1"): P r
    r = Empty: r = CDbl(Chr$(160) & "1"): P r
    r = Empty: r = CDbl("1" & Chr$(160)): P r
    r = Empty: r = CDbl("1e-5000"): P r
    r = Empty: r = CDbl("1e99999999999"): P r
    r = Empty: r = CDbl("0e99999999999"): P r
    r = Empty: r = CDbl("1d400"): P r
    r = Empty: r = CDbl(ChrW$(8722) & "5"): P r
    Round_ToLong2 = Done()
End Function

Public Function Round_ToLong3() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = CDbl("0x1F"): P r
    r = Empty: r = CDbl("1.7976931348623157E+308"): P r
    r = Empty: r = CDbl("1,7976931348623157E+308"): P r
    r = Empty: r = CDbl("1,7976931348623159E+308"): P r
    r = Empty: r = CDbl("2,2250738585072014E-308"): P r
    r = Empty: r = CDbl("4,94065645841247E-324"): P r
    r = Empty: r = CDbl("1E-324"): P r
    Round_ToLong3 = Done()
End Function
