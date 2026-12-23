' What a tab in a text of the program is: blanks up to the next multiple of eight, by the place where it stands in the line.
'== Tabs
Function Tab_Column0()
Tab_Column0 = "	"
End Function
Function Tab_Moved()
	Tab_Moved = "a	b"
End Function
Function Tab_Behind()
Dim x:	x = "a	b":	Tab_Behind = x
End Function
Function Tab_Several()
Tab_Several = "		|	|1234567	|12345678	|"
End Function
Function Tab_Continued()
Tab_Continued = "a	b" & _
	"c	d" & _
"	e"
End Function
Function Tab_Letters()
Tab_Letters = "ä	ß	€	" & "	"
End Function
Function Tab_Quotes()
Tab_Quotes = """	""	"
End Function
Function Tab_Constant()
Const C = "	x	"
Tab_Constant = C & "|" & Len(C)
End Function
Function Tab_Case()
Select Case "a       b"
	Case "a	b":	Tab_Case = "same"
	Case Else: Tab_Case = "other"
End Select
End Function
