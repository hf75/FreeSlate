' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TOrderTextName
Option Explicit
Public Function OrderTextName() As String
    OrderTextName = "ok"
    Dim n As Long
    x =
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderTextNext
Option Explicit
Public Function OrderTextNext() As String
    OrderTextNext = "ok"
    Dim n As Long
    x =
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderTextOpen
Option Explicit
Public Function OrderTextOpen() As String
    OrderTextOpen = "ok"
    Dim n As Long
    x =
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderTextJump
Option Explicit
Public Function OrderTextJump() As String
    OrderTextJump = "ok"
    Dim n As Long
    x =
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderTextTwice
Option Explicit
Public Function OrderTextTwice() As String
    OrderTextTwice = "ok"
    Dim n As Long
    x =
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderTextType
Option Explicit
Public Function OrderTextType() As String
    OrderTextType = "ok"
    Dim n As Long
    x =
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderTextCall
Option Explicit
Public Function OrderTextCall() As String
    OrderTextCall = "ok"
    Dim n As Long
    x =
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderTextArgs
Option Explicit
Public Function OrderTextArgs() As String
    OrderTextArgs = "ok"
    Dim n As Long
    x =
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderTextConst
Option Explicit
Public Function OrderTextConst() As String
    OrderTextConst = "ok"
    Dim n As Long
    x =
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderTextRange
Option Explicit
Public Function OrderTextRange() As String
    OrderTextRange = "ok"
    Dim n As Long
    x =
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderTextSet
Option Explicit
Public Function OrderTextSet() As String
    OrderTextSet = "ok"
    Dim n As Long
    x =
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderTextExit
Option Explicit
Public Function OrderTextExit() As String
    OrderTextExit = "ok"
    Dim n As Long
    x =
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderNameText
Option Explicit
Public Function OrderNameText() As String
    OrderNameText = "ok"
    Dim n As Long
    y = 1
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderNameNext
Option Explicit
Public Function OrderNameNext() As String
    OrderNameNext = "ok"
    Dim n As Long
    y = 1
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderNameOpen
Option Explicit
Public Function OrderNameOpen() As String
    OrderNameOpen = "ok"
    Dim n As Long
    y = 1
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderNameJump
Option Explicit
Public Function OrderNameJump() As String
    OrderNameJump = "ok"
    Dim n As Long
    y = 1
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderNameTwice
Option Explicit
Public Function OrderNameTwice() As String
    OrderNameTwice = "ok"
    Dim n As Long
    y = 1
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderNameType
Option Explicit
Public Function OrderNameType() As String
    OrderNameType = "ok"
    Dim n As Long
    y = 1
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderNameCall
Option Explicit
Public Function OrderNameCall() As String
    OrderNameCall = "ok"
    Dim n As Long
    y = 1
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderNameArgs
Option Explicit
Public Function OrderNameArgs() As String
    OrderNameArgs = "ok"
    Dim n As Long
    y = 1
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderNameConst
Option Explicit
Public Function OrderNameConst() As String
    OrderNameConst = "ok"
    Dim n As Long
    y = 1
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderNameRange
Option Explicit
Public Function OrderNameRange() As String
    OrderNameRange = "ok"
    Dim n As Long
    y = 1
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderNameSet
Option Explicit
Public Function OrderNameSet() As String
    OrderNameSet = "ok"
    Dim n As Long
    y = 1
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderNameExit
Option Explicit
Public Function OrderNameExit() As String
    OrderNameExit = "ok"
    Dim n As Long
    y = 1
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderNextText
Option Explicit
Public Function OrderNextText() As String
    OrderNextText = "ok"
    Dim n As Long
    Next
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderNextName
Option Explicit
Public Function OrderNextName() As String
    OrderNextName = "ok"
    Dim n As Long
    Next
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderNextOpen
Option Explicit
Public Function OrderNextOpen() As String
    OrderNextOpen = "ok"
    Dim n As Long
    Next
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderNextJump
Option Explicit
Public Function OrderNextJump() As String
    OrderNextJump = "ok"
    Dim n As Long
    Next
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderNextTwice
Option Explicit
Public Function OrderNextTwice() As String
    OrderNextTwice = "ok"
    Dim n As Long
    Next
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderNextType
Option Explicit
Public Function OrderNextType() As String
    OrderNextType = "ok"
    Dim n As Long
    Next
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderNextCall
Option Explicit
Public Function OrderNextCall() As String
    OrderNextCall = "ok"
    Dim n As Long
    Next
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderNextArgs
Option Explicit
Public Function OrderNextArgs() As String
    OrderNextArgs = "ok"
    Dim n As Long
    Next
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderNextConst
Option Explicit
Public Function OrderNextConst() As String
    OrderNextConst = "ok"
    Dim n As Long
    Next
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderNextRange
Option Explicit
Public Function OrderNextRange() As String
    OrderNextRange = "ok"
    Dim n As Long
    Next
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderNextSet
Option Explicit
Public Function OrderNextSet() As String
    OrderNextSet = "ok"
    Dim n As Long
    Next
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderNextExit
Option Explicit
Public Function OrderNextExit() As String
    OrderNextExit = "ok"
    Dim n As Long
    Next
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderOpenText
Option Explicit
Public Function OrderOpenText() As String
    OrderOpenText = "ok"
    Dim n As Long
    Do
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderOpenName
Option Explicit
Public Function OrderOpenName() As String
    OrderOpenName = "ok"
    Dim n As Long
    Do
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderOpenNext
Option Explicit
Public Function OrderOpenNext() As String
    OrderOpenNext = "ok"
    Dim n As Long
    Do
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderOpenJump
Option Explicit
Public Function OrderOpenJump() As String
    OrderOpenJump = "ok"
    Dim n As Long
    Do
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderOpenTwice
Option Explicit
Public Function OrderOpenTwice() As String
    OrderOpenTwice = "ok"
    Dim n As Long
    Do
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderOpenType
Option Explicit
Public Function OrderOpenType() As String
    OrderOpenType = "ok"
    Dim n As Long
    Do
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderOpenCall
Option Explicit
Public Function OrderOpenCall() As String
    OrderOpenCall = "ok"
    Dim n As Long
    Do
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderOpenArgs
Option Explicit
Public Function OrderOpenArgs() As String
    OrderOpenArgs = "ok"
    Dim n As Long
    Do
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderOpenConst
Option Explicit
Public Function OrderOpenConst() As String
    OrderOpenConst = "ok"
    Dim n As Long
    Do
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderOpenRange
Option Explicit
Public Function OrderOpenRange() As String
    OrderOpenRange = "ok"
    Dim n As Long
    Do
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderOpenSet
Option Explicit
Public Function OrderOpenSet() As String
    OrderOpenSet = "ok"
    Dim n As Long
    Do
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderOpenExit
Option Explicit
Public Function OrderOpenExit() As String
    OrderOpenExit = "ok"
    Dim n As Long
    Do
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderJumpText
Option Explicit
Public Function OrderJumpText() As String
    OrderJumpText = "ok"
    Dim n As Long
    GoTo Nope
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderJumpName
Option Explicit
Public Function OrderJumpName() As String
    OrderJumpName = "ok"
    Dim n As Long
    GoTo Nope
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderJumpNext
Option Explicit
Public Function OrderJumpNext() As String
    OrderJumpNext = "ok"
    Dim n As Long
    GoTo Nope
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderJumpOpen
Option Explicit
Public Function OrderJumpOpen() As String
    OrderJumpOpen = "ok"
    Dim n As Long
    GoTo Nope
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderJumpTwice
Option Explicit
Public Function OrderJumpTwice() As String
    OrderJumpTwice = "ok"
    Dim n As Long
    GoTo Nope
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderJumpType
Option Explicit
Public Function OrderJumpType() As String
    OrderJumpType = "ok"
    Dim n As Long
    GoTo Nope
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderJumpCall
Option Explicit
Public Function OrderJumpCall() As String
    OrderJumpCall = "ok"
    Dim n As Long
    GoTo Nope
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderJumpArgs
Option Explicit
Public Function OrderJumpArgs() As String
    OrderJumpArgs = "ok"
    Dim n As Long
    GoTo Nope
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderJumpConst
Option Explicit
Public Function OrderJumpConst() As String
    OrderJumpConst = "ok"
    Dim n As Long
    GoTo Nope
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderJumpRange
Option Explicit
Public Function OrderJumpRange() As String
    OrderJumpRange = "ok"
    Dim n As Long
    GoTo Nope
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderJumpSet
Option Explicit
Public Function OrderJumpSet() As String
    OrderJumpSet = "ok"
    Dim n As Long
    GoTo Nope
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderJumpExit
Option Explicit
Public Function OrderJumpExit() As String
    OrderJumpExit = "ok"
    Dim n As Long
    GoTo Nope
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceText
Option Explicit
Public Function OrderTwiceText() As String
    OrderTwiceText = "ok"
    Dim n As Long
    Dim n
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceName
Option Explicit
Public Function OrderTwiceName() As String
    OrderTwiceName = "ok"
    Dim n As Long
    Dim n
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceNext
Option Explicit
Public Function OrderTwiceNext() As String
    OrderTwiceNext = "ok"
    Dim n As Long
    Dim n
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceOpen
Option Explicit
Public Function OrderTwiceOpen() As String
    OrderTwiceOpen = "ok"
    Dim n As Long
    Dim n
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceJump
Option Explicit
Public Function OrderTwiceJump() As String
    OrderTwiceJump = "ok"
    Dim n As Long
    Dim n
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceType
Option Explicit
Public Function OrderTwiceType() As String
    OrderTwiceType = "ok"
    Dim n As Long
    Dim n
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceCall
Option Explicit
Public Function OrderTwiceCall() As String
    OrderTwiceCall = "ok"
    Dim n As Long
    Dim n
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceArgs
Option Explicit
Public Function OrderTwiceArgs() As String
    OrderTwiceArgs = "ok"
    Dim n As Long
    Dim n
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceConst
Option Explicit
Public Function OrderTwiceConst() As String
    OrderTwiceConst = "ok"
    Dim n As Long
    Dim n
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceRange
Option Explicit
Public Function OrderTwiceRange() As String
    OrderTwiceRange = "ok"
    Dim n As Long
    Dim n
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceSet
Option Explicit
Public Function OrderTwiceSet() As String
    OrderTwiceSet = "ok"
    Dim n As Long
    Dim n
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderTwiceExit
Option Explicit
Public Function OrderTwiceExit() As String
    OrderTwiceExit = "ok"
    Dim n As Long
    Dim n
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderTypeText
Option Explicit
Public Function OrderTypeText() As String
    OrderTypeText = "ok"
    Dim n As Long
    Dim q As Nope
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderTypeName
Option Explicit
Public Function OrderTypeName() As String
    OrderTypeName = "ok"
    Dim n As Long
    Dim q As Nope
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderTypeNext
Option Explicit
Public Function OrderTypeNext() As String
    OrderTypeNext = "ok"
    Dim n As Long
    Dim q As Nope
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderTypeOpen
Option Explicit
Public Function OrderTypeOpen() As String
    OrderTypeOpen = "ok"
    Dim n As Long
    Dim q As Nope
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderTypeJump
Option Explicit
Public Function OrderTypeJump() As String
    OrderTypeJump = "ok"
    Dim n As Long
    Dim q As Nope
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderTypeTwice
Option Explicit
Public Function OrderTypeTwice() As String
    OrderTypeTwice = "ok"
    Dim n As Long
    Dim q As Nope
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderTypeCall
Option Explicit
Public Function OrderTypeCall() As String
    OrderTypeCall = "ok"
    Dim n As Long
    Dim q As Nope
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderTypeArgs
Option Explicit
Public Function OrderTypeArgs() As String
    OrderTypeArgs = "ok"
    Dim n As Long
    Dim q As Nope
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderTypeConst
Option Explicit
Public Function OrderTypeConst() As String
    OrderTypeConst = "ok"
    Dim n As Long
    Dim q As Nope
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderTypeRange
Option Explicit
Public Function OrderTypeRange() As String
    OrderTypeRange = "ok"
    Dim n As Long
    Dim q As Nope
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderTypeSet
Option Explicit
Public Function OrderTypeSet() As String
    OrderTypeSet = "ok"
    Dim n As Long
    Dim q As Nope
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderTypeExit
Option Explicit
Public Function OrderTypeExit() As String
    OrderTypeExit = "ok"
    Dim n As Long
    Dim q As Nope
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderCallText
Option Explicit
Public Function OrderCallText() As String
    OrderCallText = "ok"
    Dim n As Long
    Nope2
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderCallName
Option Explicit
Public Function OrderCallName() As String
    OrderCallName = "ok"
    Dim n As Long
    Nope2
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderCallNext
Option Explicit
Public Function OrderCallNext() As String
    OrderCallNext = "ok"
    Dim n As Long
    Nope2
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderCallOpen
Option Explicit
Public Function OrderCallOpen() As String
    OrderCallOpen = "ok"
    Dim n As Long
    Nope2
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderCallJump
Option Explicit
Public Function OrderCallJump() As String
    OrderCallJump = "ok"
    Dim n As Long
    Nope2
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderCallTwice
Option Explicit
Public Function OrderCallTwice() As String
    OrderCallTwice = "ok"
    Dim n As Long
    Nope2
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderCallType
Option Explicit
Public Function OrderCallType() As String
    OrderCallType = "ok"
    Dim n As Long
    Nope2
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderCallArgs
Option Explicit
Public Function OrderCallArgs() As String
    OrderCallArgs = "ok"
    Dim n As Long
    Nope2
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderCallConst
Option Explicit
Public Function OrderCallConst() As String
    OrderCallConst = "ok"
    Dim n As Long
    Nope2
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderCallRange
Option Explicit
Public Function OrderCallRange() As String
    OrderCallRange = "ok"
    Dim n As Long
    Nope2
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderCallSet
Option Explicit
Public Function OrderCallSet() As String
    OrderCallSet = "ok"
    Dim n As Long
    Nope2
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderCallExit
Option Explicit
Public Function OrderCallExit() As String
    OrderCallExit = "ok"
    Dim n As Long
    Nope2
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderArgsText
Option Explicit
Public Function OrderArgsText() As String
    OrderArgsText = "ok"
    Dim n As Long
    Two 1
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderArgsName
Option Explicit
Public Function OrderArgsName() As String
    OrderArgsName = "ok"
    Dim n As Long
    Two 1
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderArgsNext
Option Explicit
Public Function OrderArgsNext() As String
    OrderArgsNext = "ok"
    Dim n As Long
    Two 1
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderArgsOpen
Option Explicit
Public Function OrderArgsOpen() As String
    OrderArgsOpen = "ok"
    Dim n As Long
    Two 1
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderArgsJump
Option Explicit
Public Function OrderArgsJump() As String
    OrderArgsJump = "ok"
    Dim n As Long
    Two 1
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderArgsTwice
Option Explicit
Public Function OrderArgsTwice() As String
    OrderArgsTwice = "ok"
    Dim n As Long
    Two 1
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderArgsType
Option Explicit
Public Function OrderArgsType() As String
    OrderArgsType = "ok"
    Dim n As Long
    Two 1
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderArgsCall
Option Explicit
Public Function OrderArgsCall() As String
    OrderArgsCall = "ok"
    Dim n As Long
    Two 1
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderArgsConst
Option Explicit
Public Function OrderArgsConst() As String
    OrderArgsConst = "ok"
    Dim n As Long
    Two 1
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderArgsRange
Option Explicit
Public Function OrderArgsRange() As String
    OrderArgsRange = "ok"
    Dim n As Long
    Two 1
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderArgsSet
Option Explicit
Public Function OrderArgsSet() As String
    OrderArgsSet = "ok"
    Dim n As Long
    Two 1
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderArgsExit
Option Explicit
Public Function OrderArgsExit() As String
    OrderArgsExit = "ok"
    Dim n As Long
    Two 1
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderConstText
Option Explicit
Public Function OrderConstText() As String
    OrderConstText = "ok"
    Dim n As Long
    Dim z(n)
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderConstName
Option Explicit
Public Function OrderConstName() As String
    OrderConstName = "ok"
    Dim n As Long
    Dim z(n)
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderConstNext
Option Explicit
Public Function OrderConstNext() As String
    OrderConstNext = "ok"
    Dim n As Long
    Dim z(n)
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderConstOpen
Option Explicit
Public Function OrderConstOpen() As String
    OrderConstOpen = "ok"
    Dim n As Long
    Dim z(n)
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderConstJump
Option Explicit
Public Function OrderConstJump() As String
    OrderConstJump = "ok"
    Dim n As Long
    Dim z(n)
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderConstTwice
Option Explicit
Public Function OrderConstTwice() As String
    OrderConstTwice = "ok"
    Dim n As Long
    Dim z(n)
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderConstType
Option Explicit
Public Function OrderConstType() As String
    OrderConstType = "ok"
    Dim n As Long
    Dim z(n)
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderConstCall
Option Explicit
Public Function OrderConstCall() As String
    OrderConstCall = "ok"
    Dim n As Long
    Dim z(n)
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderConstArgs
Option Explicit
Public Function OrderConstArgs() As String
    OrderConstArgs = "ok"
    Dim n As Long
    Dim z(n)
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderConstRange
Option Explicit
Public Function OrderConstRange() As String
    OrderConstRange = "ok"
    Dim n As Long
    Dim z(n)
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderConstSet
Option Explicit
Public Function OrderConstSet() As String
    OrderConstSet = "ok"
    Dim n As Long
    Dim z(n)
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderConstExit
Option Explicit
Public Function OrderConstExit() As String
    OrderConstExit = "ok"
    Dim n As Long
    Dim z(n)
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderRangeText
Option Explicit
Public Function OrderRangeText() As String
    OrderRangeText = "ok"
    Dim n As Long
    Dim w(3 To 1)
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderRangeName
Option Explicit
Public Function OrderRangeName() As String
    OrderRangeName = "ok"
    Dim n As Long
    Dim w(3 To 1)
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderRangeNext
Option Explicit
Public Function OrderRangeNext() As String
    OrderRangeNext = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderRangeOpen
Option Explicit
Public Function OrderRangeOpen() As String
    OrderRangeOpen = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderRangeJump
Option Explicit
Public Function OrderRangeJump() As String
    OrderRangeJump = "ok"
    Dim n As Long
    Dim w(3 To 1)
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderRangeTwice
Option Explicit
Public Function OrderRangeTwice() As String
    OrderRangeTwice = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderRangeType
Option Explicit
Public Function OrderRangeType() As String
    OrderRangeType = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderRangeCall
Option Explicit
Public Function OrderRangeCall() As String
    OrderRangeCall = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderRangeArgs
Option Explicit
Public Function OrderRangeArgs() As String
    OrderRangeArgs = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderRangeConst
Option Explicit
Public Function OrderRangeConst() As String
    OrderRangeConst = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderRangeSet
Option Explicit
Public Function OrderRangeSet() As String
    OrderRangeSet = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
'== TOrderRangeExit
Option Explicit
Public Function OrderRangeExit() As String
    OrderRangeExit = "ok"
    Dim n As Long
    Dim w(3 To 1)
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderSetText
Option Explicit
Public Function OrderSetText() As String
    OrderSetText = "ok"
    Dim n As Long
    Set n = Nothing
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderSetName
Option Explicit
Public Function OrderSetName() As String
    OrderSetName = "ok"
    Dim n As Long
    Set n = Nothing
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderSetNext
Option Explicit
Public Function OrderSetNext() As String
    OrderSetNext = "ok"
    Dim n As Long
    Set n = Nothing
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderSetOpen
Option Explicit
Public Function OrderSetOpen() As String
    OrderSetOpen = "ok"
    Dim n As Long
    Set n = Nothing
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderSetJump
Option Explicit
Public Function OrderSetJump() As String
    OrderSetJump = "ok"
    Dim n As Long
    Set n = Nothing
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderSetTwice
Option Explicit
Public Function OrderSetTwice() As String
    OrderSetTwice = "ok"
    Dim n As Long
    Set n = Nothing
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderSetType
Option Explicit
Public Function OrderSetType() As String
    OrderSetType = "ok"
    Dim n As Long
    Set n = Nothing
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderSetCall
Option Explicit
Public Function OrderSetCall() As String
    OrderSetCall = "ok"
    Dim n As Long
    Set n = Nothing
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderSetArgs
Option Explicit
Public Function OrderSetArgs() As String
    OrderSetArgs = "ok"
    Dim n As Long
    Set n = Nothing
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderSetConst
Option Explicit
Public Function OrderSetConst() As String
    OrderSetConst = "ok"
    Dim n As Long
    Set n = Nothing
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderSetRange
Option Explicit
Public Function OrderSetRange() As String
    OrderSetRange = "ok"
    Dim n As Long
    Set n = Nothing
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderSetExit
Option Explicit
Public Function OrderSetExit() As String
    OrderSetExit = "ok"
    Dim n As Long
    Set n = Nothing
    Exit Do
End Function
Sub Two(a, b): End Sub
'== TOrderExitText
Option Explicit
Public Function OrderExitText() As String
    OrderExitText = "ok"
    Dim n As Long
    Exit Do
    x =
End Function
Sub Two(a, b): End Sub
'== TOrderExitName
Option Explicit
Public Function OrderExitName() As String
    OrderExitName = "ok"
    Dim n As Long
    Exit Do
    y = 1
End Function
Sub Two(a, b): End Sub
'== TOrderExitNext
Option Explicit
Public Function OrderExitNext() As String
    OrderExitNext = "ok"
    Dim n As Long
    Exit Do
    Next
End Function
Sub Two(a, b): End Sub
'== TOrderExitOpen
Option Explicit
Public Function OrderExitOpen() As String
    OrderExitOpen = "ok"
    Dim n As Long
    Exit Do
    Do
End Function
Sub Two(a, b): End Sub
'== TOrderExitJump
Option Explicit
Public Function OrderExitJump() As String
    OrderExitJump = "ok"
    Dim n As Long
    Exit Do
    GoTo Nope
End Function
Sub Two(a, b): End Sub
'== TOrderExitTwice
Option Explicit
Public Function OrderExitTwice() As String
    OrderExitTwice = "ok"
    Dim n As Long
    Exit Do
    Dim n
End Function
Sub Two(a, b): End Sub
'== TOrderExitType
Option Explicit
Public Function OrderExitType() As String
    OrderExitType = "ok"
    Dim n As Long
    Exit Do
    Dim q As Nope
End Function
Sub Two(a, b): End Sub
'== TOrderExitCall
Option Explicit
Public Function OrderExitCall() As String
    OrderExitCall = "ok"
    Dim n As Long
    Exit Do
    Nope2
End Function
Sub Two(a, b): End Sub
'== TOrderExitArgs
Option Explicit
Public Function OrderExitArgs() As String
    OrderExitArgs = "ok"
    Dim n As Long
    Exit Do
    Two 1
End Function
Sub Two(a, b): End Sub
'== TOrderExitConst
Option Explicit
Public Function OrderExitConst() As String
    OrderExitConst = "ok"
    Dim n As Long
    Exit Do
    Dim z(n)
End Function
Sub Two(a, b): End Sub
'== TOrderExitRange
Option Explicit
Public Function OrderExitRange() As String
    OrderExitRange = "ok"
    Dim n As Long
    Exit Do
    Dim w(3 To 1)
End Function
Sub Two(a, b): End Sub
'== TOrderExitSet
Option Explicit
Public Function OrderExitSet() As String
    OrderExitSet = "ok"
    Dim n As Long
    Exit Do
    Set n = Nothing
End Function
Sub Two(a, b): End Sub
