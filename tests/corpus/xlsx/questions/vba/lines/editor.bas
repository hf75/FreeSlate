'== Statements
option explicit
option base 1
OPTION COMPARE text
defint a-c , e
defobj  Z
PUBLIC CONST one=1,two%=2,three as string="x"
private const four = one+two*3
global gg as long
dim  mm as new collection , nn( 1 to 5,3 ) as string*5,oo()as long
private withevents pp as collection
public qq%,rr&,ss$,tt!,uu#,vv@,ww^
dim xx as string * four
type pt
aa as long
bb(1 to 2)as string * 5
end type
public enum colors
red=1
green
[light blue]=5
end enum
private declare ptrsafe function beep1 lib"kernel32"alias"Beep"(byval f as long,byval d as long)as long
declare ptrsafe sub sleep1 lib "kernel32" ( byval ms as long )
declare ptrsafe sub any1 lib "x" (p as any , optional byval q as long )

sub s1( )
end sub
private  sub s2(byval  a%,byref b as long,optional c=5,optional d as string="x",optional byval e as variant)
end sub
public static function f1(paramarray p())as long()
exit function
end function
friend property get p1()as long
end property
property let p1(byval  v as long)
exit property
end property
property set p2(x as object)
end property
function f2%(a() as long,b$)
end function
function f3$ ( )
end function

sub branches()
if a=1then b=2
if a=1 then b=2 else b=3
if a=1 then b=2:c=3 else:b=4:c=5
if a=1 then else b=2
if a then goto lab
if a then 10
if a then 10 else 20
IF (a)THEN
elseif(b)then
elseif b then c=1
else
c=2
endif
if a then
else c=1
end if
if a then : b=1
end if
if a goto 10
10 b=1
20:b=2
30 : b=2
40
lab:
lab2 : b=1
lab3:b=1
    lab4:    b=1
select   case a
case 1,2 , 3 to 5,is<6, is =7,>=8
case else:b=1
case is<>1:b=2
end select
SELECT CASE true:case a:end select
end sub

sub loops()
for i=1to 5
next
for i=5 to 1step-1:next i
for each v in c
next v
for i=1 to 2:for j=1 to 2:next j,i
do
loop
do while a<b
loop
do until a>b
loop
do:loop while a
do:loop until(a)
while a<5
wend
while(a):wend
exit sub
for i=1 to 2:exit for:next
do:exit do:loop
end sub

sub jumps()
on error goto lab
on error goto 0
on error goto -1
on error resume next
on a goto 10,20 , lab
on a gosub 10,20
gosub lab
go to lab
go sub lab
goto   lab
return
resume
resume next
resume lab
resume 0
10
20
lab:
stop
end
error 5
debug.print
debug.print a;b;
debug.print a,b,
debug.print a b
debug.print"x"a
debug . print a
debug.assert a>b
? a
print a
end sub

sub calls()
s1
call s1
call s1()
s2 1,2
s2 a:=1,b:=2
s2 a := 1 , b:=2
call s2(1,2,,4)
s2 1,2,,4
s2(1),2
s2 (1),2
s2 -1,2
s2 +1,- 2
s2 not a,2
x=f1(1,2,3)
x=f1 (1,2,3)
x=f1( )
x=f1()(1)
x=a.b.c(1).d
x=a . b . c (1) . d
a.b
a.b 1,2
a.b(1)
a.b (1)
a.b(1)=2
a.b(1).c=2
let a=1
set a=b
set a=new collection
set a = nothing
x=a!b
x=a ! b
x=a![b c]
a!b=1
x=a(1)!b
x=[a1]
x=[a1:b2].value
[a1]=5
[a1].value=5
x=[ a1 ]
with a
.b=1
.b.c=1
.b .c
.b.c .d,.e
x=.b+.c
!d=1
x=!d
end with
raiseevent xy
raiseevent xy(1,2)
raiseevent xy( )
x=addressof s1
s2 addressof s1,2
x=typeof a is collection
x=not typeof a is collection
x=(typeof a is collection)
x = a is nothing
x=a is b
end sub
'== Values
sub operators()
x=1+2-3*4/5\6^7
x=a mod b
x=a and b or c xor d eqv e imp f
x=not a
x=- a
x=+a
x=-(a)
x=a- -b
x=a--b
x=a+-b
x=a*-b
x=a^-b
x=-a^-b
x=a-b
x=a - b
x=a -b
x=(a)-b
x=(-a)
x=f(-a,-b)
x=a&b
x=a & b
x=a &b
x="a"&"b"
x="a"&b&"c"
x=a &"b"
x=a&"b"
x=1&"b"
x=1 & 2
x=1&2
x="a"&1
x="a"&hff
x=a%&b%
x=a$&b$
x=a>b
x=a<b
x=a>=b
x=a<=b
x=a<>b
x=a=>b
x=a=<b
x=a><b
x=a> =b
x=a< >b
x=a< =b
x=a=b
x=a = b=c
x=a like b
x=a like"*"
x=(((a)))
x=( a + b )*c
x=nota
x=not(a)
x=not not a
x=a and not b
x=a=not b
x=a<-1
x=a>-1
x=a=-1
end sub
sub numbers()
x=1
x=01
x=007
x=1%
x=1&
x=1^
x=1!
x=1#
x=1@
x=32767
x=32768
x=32767%
x=32768&
x=100000
x=100000&
x=2147483647
x=2147483648
x=2147483648^
x=9999999999
x=12345678901234567890
x=1.
x=1.0
x=1.5
x=1.5!
x=1.5#
x=1.5@
x=1.50000
x=.5
x=0.5
x=.5!
x=0.1
x=0.01
x=0.001
x=0.0001
x=0.00001
x=0.000001
x=0.0000001
x=0.123456789012345
x=0.1234567890123456789
x=1e0
x=1e1
x=1e2
x=1e5
x=1e10
x=1e14
x=1e15
x=1e16
x=1e20
x=1e100
x=1e300
x=1e+5
x=1e-1
x=1e-5
x=1e-10
x=1e-15
x=1e-300
x=1d5
x=1.5e5
x=1.5e-5
x=1.5E+15
x=1.23456789e20
x=1e5!
x=1e10!
x=1e38!
x=1e-5!
x=1.5e10!
x=0.1!
x=1.234567!
x=1.23456789!
x=12345678!
x=123456789!
x=1e5#
x=1e5@
x=1.23456@
x=123456789.1234@
x=922337203685477.5807@
x=100000000000000
x=123456789012345
x=1234567890123456
x=12345678901234567
x=999999999999999
x=1000000000000000
x=9999999999999999
x=0
x=0!
x=0#
x=0@
x=0.0
x=00.10
x=3.14159265358979
x=3.141592653589793238
x=1.7976931348623157e308
x=4.94065645841247e-324
x=2.2250738585072014e-308
x=&h0
x=&hff
x=&HFFFF
x=&h10000
x=&hffffffff
x=&hff&
x=&hffff&
x=&h1%
x=&hff^
x=&h00ff
x=&hffffffffffffffff^
x=&o17
x=&O17
x=&017
x=&17
x=&o777777
x=&o17&
x=&o37777777777
end sub
sub texts()
x="a"
x="a""b"
x=""
x=""""
x="a
x="a"" 
x="ä€"
x=#1/2/2003#
x=#1-2-2003#
x=#2003-01-02#
x=#01/02/2003#
x=#1/2/03#
x=#1/2#
x=#13/2/2003#
x=#jan 2, 2003#
x=#2 jan 2003#
x=#january 2 2003#
x=#5:06#
x=#5:06:07#
x=#5:06 pm#
x=#5 pm#
x=#17:06#
x=#1/2/2003 5:06#
x=#1/2/2003 17:06:07#
x=#1/2/2003 0:00#
x=#12:00 am#
x=#0:00#
x=#1/2/1899#
x=#12/30/1899#
x=#12/31/9999 23:59:59#
x=# 1/2/2003 #
x=#1/2/2003 12:00#
x=TRUE
x=false
x=EMPTY
x=null
x=nothing
x=ME
end sub
sub functions()
x=msgbox("a")
MSGBOX "a"
x=left$("abc",2)
x=LEFT("abc",2)
x=mid$(a,1,2)
mid(a,1,2)="x"
mid$(a,1,2)="x"
midb(a,1)="x"
x=date
x=date$
x=time
date="1/1/2000"
time=0
x=len(a)
x=LENB(a)
x=int(a)+fix(b)+abs(c)+sgn(d)
x=cstr(a)&cint(b)&clng(c)
x=array(1,2,3)
x=string(5,"x")
x=string$(5,"x")
x=input(5,#1)
x=input$(5,1)
x=inputb(5,#1)
x=ubound(a)
x=ubound(a,2)-lbound(a,1)
x=vba.left(a,1)
x=VBA.STRINGS.left(a,1)
x=err.number
x=err
err.raise 5
err.clear
x=error$(5)
x=error(5)
x=application.name
x=ACTIVESHEET.range("a1").VALUE
range("A1").value=5
x=vbcrlf&VBTAB
x=doevents
doevents
beep
randomize
x=rnd
x=rnd(1)
x=sheet1.name
x=THISWORKBOOK.name
x=currency
x=name
x=seek(1)
x=object
x=text
x=access
x=line
x=step
x=module
x=cdec(5)
x=isnull(a)
end sub
'== Files
sub files()
open"a"for input as#1
open "a" for output as 1
open "a" for append as #f
open "a" for random access read write lock read as #1 len=5
open "a" for binary access read shared as #1
open "a" for binary access write lock read write as #1
open a as 1
open a for input lock write as #1 len = 10
close
close 1
close #1
close #1,#2
close#1 , 2
reset
print#1,a
print #1,
print #1
print #1,a;b;
print #1,a,b,
print #1,tab(5);a;spc(3);b
print #1,tab;a
write #1,a,b
write #1,
write#1
input #1,a,b
input 1,a
line input #1,a
line input 1,a
get #1,,a
get #1,5,a
get 1, , a(1)
put #1,,a
put #1,1,a
seek #1,5
seek 1,5
lock #1
lock #1,5
lock #1,1 to 5
lock #1,to 5
unlock #1,1 to 5
width #1,80
name a as b
kill a
mkdir a
chdir"x"
filecopy a,b
setattr a,vbhidden+vbreadonly
x=freefile
x=eof(1)
x=lof(1)
x=loc(1)
end sub
sub arrays()
dim a(5),b(1 to 5,2),c()
dim d(-1 to 1)
dim e(1to 2)
redim a(5)
redim preserve a(1 to 5)
redim a(5)as long,b(6)
redim preserve a.b(5)
erase a
erase a,b
lset a=b
rset a = b
static s as long,t%
const k=5,l as long=6
a(1)=2
a(1,2)=3
a (1)=2
x=a(1)(2)
x=a( 1 , 2 )
x=a(1,,2)
end sub
sub wrongs()
x = = 1
  if   a b
this is no statement at all
x=1 +
for i
"text"
)
next   i   j
dim as long
x  =  (1
call
@
x = 5 $ 6
end  sub
'== Lines
    sub spaces()
		x=1
	x=1
 	x=1
    	x=1
x=1   
x=1	
   
	
x	=	1
:x=1
:
x=1:
x=1::y=2
x=1 :y=2
x=1  :  y=2
   x=1:y=2:
x=1'c
x=1 'c
x=1  'c
x=1   'c
x=1      'c
x = 1'c
x   =   1'c
x   =   1    'c
x=1+2+3+4 'c
x=1+2+3+4  'c
x=1+2+3+4         'c
x=1+2+3+4                    'c
x=1	'c
'c
 ' c
	'c
'  c   
x=1:'c
x=1: 'c
x=1 rem c
x=1:rem c
x=1: rem c
rem
rem c
REM   c  
remark=1
if a then 'c
end if'c
else'c
x="a"'c
x="a"   'c
sub1 'c
x=1 'c _
continued
x=1 _
+2
x=1+ _
2
x=1+2 _
 +3 _
    +4
x=1	_
+2
call sub1(1, _
2,3 , _
	4)
x=a _
.b
x=a. _
b
if a _
then
end if
x=1+2 _
    'c
x="a" & _
"b" & _
'c
dim a _
, b as _
long
x=1 _

y=2
x _
=1
end sub 'c
sub other():end sub
sub other2( ) : x=1 : end sub
function other3()as long:other3=1:end function

   
	
'last
'== Directives
#const a=1
#CONST  b = a+1
#if a=1then
#elseif  b then
#else
#end if
#if a and not b then
dim x as long
#endif
#if vba7 then
dim ptr as longptr
#else
dim ptr as long
#end if
sub directives()
#if a then
x=1
#else
y  =  1
#end if
    #if b then
    y  =  1
    #end if
#if   win64   then 'c
#end if 'c
end sub
'== Spelling
dim Declared1
dim DECLARED2 as long
public sub Procedure1(Param1,param2)
declared1=1
declared2=2
PROCEDURE1 1,2
procedure2 1,2
undeclared=1
UNDECLARED=2
Undeclared=3
param1=1:PARAM2=2
x.method=1
x.METHOD=2
x.Method=3
local1=1
dim Local1
LOCAL1=2
label1:
goto LABEL1
x=y.LEFT
x=LEFT(a,1)
x=y.count
x=red1
x=Colors1.RED1
x=pt1
end sub
private sub Procedure2(a,b)
param1=5
dim Param1
end sub
enum Colors1
Red1
end enum
type Pt1
Field1 as long
end type
sub Fields()
dim P as pt1
p.field1=5
P.FIELD1=6
end sub
'== Twice
sub Twice1()
dim Same1
same1=1
end sub
sub Twice2()
dim SAME1
same1=1
end sub
sub Twice3()
Same1=1
Same2=1
same2=2
end sub
sub twice4(same2)
end sub
sub twice5()
x=SAME2
dim LEFT
left=1
dim Msgbox1
end sub
'== Twice_2
sub twice6()
sAME1=1
other1=1
dim OTHER1
end sub
