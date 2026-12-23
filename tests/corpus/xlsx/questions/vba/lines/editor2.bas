'== Finer
option explicit
const small=0.00000001, n1=1
#const a = 1 'c
#const b=2:c=3
sub s5
end sub
function f5 as long
end function
property get p5 as long
end property
sub s6 'no parentheses
end sub
private function f6$
end function
declare ptrsafe sub d5 lib "x"
sub calls()
call s5 ( )
call s5( ):b=1
call  s5
call s6 (1),2
call a.b ( )
call a.b (1)
s5 ( )
s5( )
a.b ( )
a.b( )
a.b
a.b (1),2
a.b(1).c 2
a.b(1).c (2)
a.b(1).c(2)
a.b (1).c
s2 -1
s2 - 1
s2 +1
s2 + 1
s2 not a
s2 (1)+2
s2 (1) + (2)
s2 (1)(2)
s2 "a"
s2"a"
s2 ,1
s2 1,
s2 a:=1,b:=2
s2 a : = 1
s2 byval a
s2 byval  a,b
s2 .a
s2 .a,.b
s2 !a
s2 a!b
s2 [a1]
s2 [a1],[b1]
[a1]=5
[a1].value=5
[a 1]  = 5
end sub
sub colons()
x=1    :    y=2
x = 1    :y=2
x=1: : y=2
x=1:  : y=2
x=1 ::: y=2
: : x=1
 :x=1
   :   x=1
x=1:y=2:z=3
x=1:'c
x=1 :'c
x=1:    'c
x=1   :    'c
x=1: rem c
x=1:rem c
x=1:    rem    c
if a then   b=2
if a then b=2   :   c=3
if a then b=2    else    c=3
if a then b=2:else c=3
if a then b=2:c=4 else c=3:d=4
if a then    'c
b=1
else    'c
b=1
end if   'c
if a then:b=1
else:b=1
end if
if a then    :    b=1
elseif   b    then    :    b=1
else    :    b=1
end if:b=1
if a then
else if b then
end if
if a then
else if b then c=1
end if
if a then
b=1
else   if b then c=1 else c=2
end if
if a then b=1 else
if a then else b=1
if a then
elseif b then c=1
end if
if a then b=1:'c
if a then 'c
end if
do:x=1:loop
do   :   x=1   :   loop
do until a:loop while b
while a:wend
for i=1 to 2:next
for i=1 to 2:next i:x=1
for i=1 to 2:for j=1 to 2:next j,i
with a:.b=1:end with
select case a:case 1:b=1:case else:b=2:end select
select case a
case 1:b=1
case 1   :   b=1
case 1,2 , 3,  is>5,"a"to"b"
case-1
case - 1
case else:b=1
case else   'c
end select
end sub
sub labels2()
10     b=1
    10 b=1
  20:   b=1
010 x=1
goto 010
00 x=1
30:x=1
40 :x=1
50: x=1
60    :    x=1
lab:x=1
lab2 :x=1
lab3:    'c
lab4:   lab5: x=1
70 lab6: x=1
80 'c
90
   100
if a then lab7: b=1
on a goto 10,020 , lab
on  a  gosub  10
on error goto 0
on error goto -1
on error goto - 1
on error resume next:x=1
resume 0
resume  next
resume lab
gosub 10
goto lab
go to lab
go sub lab
goto 10:x=1
return:x=1
end sub
'== Numbers
sub numbers2()
x=1.5e-10
x=1.23456789012345e-5
x=1.5e-5
x=1e-5
x=1e-14
x=1.5e-14
x=1.5e-15
x=1.23e-15
x=1e-16
x=1.5e-16
x=1e-20
x=1.23456789012345e-14
x=0.000001
x=0.00001234
x=1e-7!
x=1.5e-6!
x=1.234567e-5!
x=1.5e-7!
x=1e-8!
x=1.234567e-10!
x=0.1!
x=0.000123!
x=1234567!
x=12345678!
x=123456789!
x=1e7!
x=1e8!
x=16777216!
x=1.5e15
x=123456789012345678
x=999999999999999
x=9999999999999999
x=1e14
x=1e15
x=1.23456789012346e15
x=0.1
x=.1
x=1.
x=1.0
x=1.50
x=00012
x=0
x=0.0
x=0#
x=0!
x=0&
x=0@
x=0^
x=00000
x=32767
x=32768
x=65536
x=2147483647
x=2147483648
x=2147483647#
x=-2147483648
x=-32768
x=1e0
x=1e1
x=1d2
x=1d
x=1e+5
x=1e05
x=1.7976931348623157e308
x=4.94065645841247e-324
x=2.2250738585072014e-308
x=3.402823e38!
x=1.401298e-45!
x=922337203685477.5807@
x=1.2345@
x=1.23456@
x=100000@
x=0.5@
x=9223372036854775807^
x=5^
x=5%
x=32767%
x=&h0
x=&hff
x=&hffff
x=&hffff&
x=&h10000
x=&h10000&
x=&hffffffff
x=&hffffffff&
x=&h7fffffff
x=&h00ff
x=&hff%
x=&hff^
x=&hffffffffffffffff^
x=&o17
x=&17
x=&o17&
x=&o177777
x=&o200000
x=#1/1/99#
x=#1/1/1900#
x=#1/1/0100#
x=#12/31/9999#
x=#2/29/2000#
x=#1:00#
x=#1:00:00 am#
x=#13:00#
x=#12:00 pm#
x=#0:00:01#
x=#1/2/2003 0:00#
x=#1/2/2003 23:59:59#
x=#jan 5 2003#
x=#5 january 2003#
x=#2003-01-05#
x=#13/1/2003#
x=#1-2-2003#
x=#1/2/2003 5pm#
x=#5pm#
x=#12/30/1899 5:00#
x=#12/29/1899#
end sub
'== Signs
sub signs2()
print a; ; b
print 1,, 2;; 3
print
print a,
print a;
print;
print,
print ;a
print spc(3)a
print spc(3);a
print tab(3)a
print tab;a
print tab,a
print a;tab(3);b
print a tab(3) b
print "a"b"c"
print a(1)b
print(a)
print (a),(b)
print (a)b
debug.print(a)
debug.print
debug.print a;:b=1
print #1,
print #1,;
print #1,a,
print #1,a;b
print #1 , a
print #f,a
print#f,a
print #f+1,a
write #1,
write #1,a,b
write #1,a;b
a.print 5
a.print
a.print 5;6
a.line (1,2)-(3,4)
a.line (1,2)-(3,4),5,bf
a.line -(3,4)
a.pset (1,2)
a.pset (1,2),5
a.circle (1,2),3
a.scale (1,2)-(3,4)
.print 5
x=a^b
x=a^-b
x=a^ -b
x=a ^ - b
x=a^(-b)
x=2^3
x=2 ^3
x=a*-b
x=a/-b
x=a+-b
x=a- -b
x=a--b
x=a - - b
x=a++b
x=a+ +b
x=-a
x=- a
x= -a
x=-(a)
x=not a
x=not-a
x=-not a
x=f(-1)
x=f(- 1)
x=f(+1)
x=f(a,-1)
x=f(a, - 1)
x=f(,-1)
x=f(a:=-1)
x=(-1)
x=( - 1 )
x=a=-1
x=a<-1
x=a and-1
x=a mod-1
x=a\-1
x=a&-1
x=a & -1
x=a& -1
x=1& -1
x="a"& -1
for i=1 to - 5 step - 1
for i=-1 to -5 step -1
next
s2 a,-1
a.b -1
a.b=-1
call s2(-1)
if-a then
end if
if a=-1then
end if
return
x=a<b
x=a < =b
x=a< >b
x=a> <b
x=a= <b
x=a =>b
x=a is b
x=a is nothing
x=a like"b"
x=a like b
x=a xor b eqv c imp d
x=a or b and c
x=a&b&c
x=a & b&c
x=a &b
x=a!b!c
x=a!b.c
x=a!b(1)
x=a![b c]
x=a.[b]
x=a.b!c
x=a!
x=a!+1
x=a.b%
x=a.b$(1)
x=a(1)(2)
x=a(1).b(2)
x=a (1) (2)
x=(a)(1)
x=(a).b
x=(a) .b
x="a".b
x="a""b"
x=""
x="    a    "
x="a	b"
x="a
x=
x=1 2
x=a b
x==a
x=a,b
x=a;b
x+1
x
x:
x y
x y,z
x.y z
end sub
'== Words
sub words2()
dim a,b as long,c$
dim a(5),b(1 to 5),c(-1 to 5),d(1to5)
dim a() as long
dim a ( ) as long
dim a as new b
dim a as b.c
dim a as string*5
dim a as string * n1
dim a as string  *  5,b
static a
static a as long,b
const c=1,d as long=5,e$="a"
redim a(5)
redim a(5),b(1 to 5)
redim a(5) as long
redim preserve a(5)
redim a.b(5)
redim preserve a.b(1,1 to 5)
erase a,b
erase a
set a=b
set a=new b
set a=new b.c
set a=nothing
set a.b=c
let a=b
lset a=b
rset a=b
mid(a,1)=b
mid(a,1,2)=b
mid$(a,1)=b
midb(a,1)=b
midb$(a,1,2)=b
mid (a,1)=b
x=mid(a,1)
x=mid$(a,1)
x=midb(a,1)
name a as b
name"a"as"b"
open a for input as #1
open a for input as 1
open a for input as#1
open a for input as # 1
open a for output as #f
open a for binary access read as #1
open a for binary access read write lock read write as #1 len=5
open a for random shared as #1 len = 5
open a for append lock write as #1
open a as #1
open a as #1 len=5
close
close 1
close #1
close #1,#2
close 1 , 2
get #1,,a
get #1,5,a
get #1, ,a
get 1,,a
put #1,,a
put#1,5,a
seek #1,5
seek 1,5
x=seek(1)
lock #1
lock #1,5
lock #1,1 to 5
lock 1,1 to 5
unlock #1,1to 5
input #1,a,b
input#1,a
input # 1,a
line input #1,a
line  input#1,a
x=input(5,#1)
x=input(5,1)
x=input$(5,#1)
x=inputb(5,#1)
width #1,5
reset
beep
stop
end
exit sub
randomize
randomize 5
date=a
time=a
date$=a
x=date
x=date$
x=time$
x=string(5,"a")
x=string$(5,"a")
x=left$(a,1)
x=chr$(5)
error 5
error  5
x=error
x=error(5)
x=error$
x=len(a)
x=lenb(a)
x=lbound(a)
x=ubound(a,1)
x=abs(a)
x=int(a)
x=cint(a)
x=cstr (a)
x=clnglng(a)
x=clngptr(a)
x=cvar(a)
x=cverr(a)
x=cdec(a)
x=array(1,2)
x=typeof a is b
x=typeof a is b.c
if typeof a is b then
end if
x=addressof
x=me
x=me.a
me.a=5
x=true
x=false
x=null
x=empty
x=nothing
x=isnull(a)
doevents
x=doevents
x=doevents()
x=lof(1)
x=eof(1)
x=freefile
x=a.date
x=a.string
x=a.print
x=a.next
x=a.end
x=a.type
x=a.name
x=a.text
x=a.line
x=a.mid
x=a.object
x=a.error
x=a.len
x=a.select
a.select
a.close
a.open
a.end
a.next
a.delete
a.type=5
a.print=5
a.loop 5
object=5
x=text
text=5
line=5
name=5
mid=5
base=5
binary=5
compare=5
random=5
read=5
write=5
output=5
append=5
access=5
step=5
lib=5
alias=5
property=5
explicit=5
module=5
ptrsafe=5
text 5
line 5
name 5
width 5
access 5
step 5
binary 5
end sub
'== Tabs
sub tabs2()
	x=1
		x=1
  	x=1
        	x=1
   x=1
	x=1	:	y=2
	x=1	'c
	x=1  'c
 x=1 'c
     x   =   1    'c
     x   =   1    :'c
x="a	b"
x=1	
	'c	a	
'c   
'  c
	
  	  
   

x=a+ _
b
x=a+ _
    b
x=a _
    +b
x=f( _
    a, _
    b _
    )
x=f(a,   _
	b)
x=a    _
+b
s2 _
a,b
s2 a, _
   b 'c
if a and _
   b then _
   c=1
if a then _
   b=1 _
else _
   b=2
x _
=1
x = _

'c _
  d
'c _
d   
x=1 'c _
     d
rem c _
d
    lab:
    lab:   x=1
  lab:  'c
     lab: 'c
	lab:	x=1
lab: _
x=1
end sub
sub tabs3(a, _
b as long, _
   c)
end sub
   sub tabs4()
   end sub
private _
sub tabs5()
end sub
'== Class1
option explicit
event xy(a as long,byval b as string)
public event  zz ( )
private withevents aa as class1,bb as long
public withevents  cc as collection
implements  collection
implements class1
friend sub f1()
raiseevent xy(1,"a")
raiseevent xy( )
raiseevent zz
raiseevent zz( )
raiseevent  zz ( )
end sub
friend property get f2() as long
end property
public function f3() as iunknown
set f3=me
me.f1
call me.f1
end function
private sub class_initialize()
end sub
sub aa_xy( )
end sub
property get newenum() as iunknown
set newenum = a.[_newenum]
end property
