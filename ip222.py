import sqlite3
import xlsxwriter
from collections import namedtuple
c= sqlite3.connect('ip.db')

ip1=input()
#ip1=int(ip1)
#ip1_var=StringVar(ww)
ip2=input()
#ip2=int(ip2)
#ip2_var=StringVar(ww)
ip3=input()
#ip3=str(ip3)
#ip3_var=StringVar(ww)
ip4=input()
#ip4=int(ip4)
#ip4_var=StringVar(ww)
mask=input ("mask را وارد کنيد ")
mask=int(mask)




ip=ip1+","+ip2+","+ip3+","+ip4


d=255
d=str(d)
dd=254
dd=str(dd)
a=0
a=str(a)

if 24<=mask<=32 :
    n1=32-mask
    n2=2**n1
    for i in range(255,-1,-1):
        ip4=int(ip4)
        if ip4>=n2*i :
           ipn=n2*i
           ipnet=str(ipn)
           ip4=str(ip4)
           network_id=ip1+","+ip2+","+ip3+","+ipnet
           network_id=str (network_id)
           ipnet= int(ipnet)
           aip=ipnet+1
           aip=str(aip)
           a_ip=ip1+'.'+ip2+'.'+ip3+'.'+aip
           broodcast=ipnet+n2-1
           b_ip=broodcast-1
           broodcast=str(broodcast)
           brood_cast=ip1+'.'+ip2+'.'+ip3+'.'+broodcast
           b_ip=str(b_ip)
           n_ip=ip1+'.'+ip2+'.'+ip3+'.'+b_ip
           break 
elif 16<mask<=24 :
    z=24-mask
    z2=2**z
    for i in range(255,-1,-1):
        z3=z2*i
        ip3=int(ip3)
        if ip3>=z3 :
            
            broodcast=z3+z2
            z3=str(z3)
            broodcast=str(broodcast)
            x=str(1)
            network_id=ip1+'.'+ip2+'.'+z3+'.'+'0'
            a_ip=ip1+'.'+ip2+'.'+z3+'.'+x
            n_ip=ip1+'.'+ip2+'.'+broodcast+'.'+dd
            broodcast=ip1+'.'+ip2+'.'+broodcast+'.'+d
            ip3= str(ip3)
            break

elif 8<mask<=16:
    z=16-mask
    z2=2**z
    for i in range(255,-1,-1):
        z3=z2*i
        ip2=int(ip2)
        if ip2>=z3 :
            broodcast=z2+z3
            z3=str(z3)
            broodcast=str(broodcast)
            x=str(1)
            network_id=ip1+'.'+z3+'.'+'0'+'.'+'0'
            a_ip=ip1+'.'+z3+'.'+'0'+'.'+x
            n_ip=ip1+'.'+broodcast+'.'+d+'.'+dd
            broodcast=ip1+'.'+broodcast+'.'+d+'.'+d
            ip2= str(ip2)
            break

elif 0<mask<=8:
    z=8-mask
    z2=2**z
    for i in range(255,-1,-1):
        z3=z2*i
        ip1=int(ip1)
        if ip1>=z3 :
            broodcast=z2+z3
            x=str(1)
            network_id=str(z3)+'.'+'0'+'.'+'0'+'.'+'0'
            a_ip=str(z3)+'.'+'0'+'.'+'0'+'.'+x
            n_ip=str(broodcast)+'.'+d+'.'+d+'.'+dd
            broodcast=str(broodcast)+'.'+d+'.'+d+'.'+d
            
            ip1= str(ip1)
            break


            
c.execute("""create table if not exists ip (
ip ,
mask integer,
host integer,
bit_host integer,
subnet integer,
bit_subnet integer,
network_id,
a_ip,
n_ip,
broodcast
)""")

Name_ip=namedtuple("Name_ip","ip mask host bit_host subnet bit_subnet network_id a_ip n_ip broodcast")

bithost=(32-mask)
host=(2**bithost)-2

if mask<8 :
    bit_sub=mask-0
elif mask<16 :
    bit_sub=mask-8
elif mask<24 :
    bit_sub=mask-16
else :
    bit_sub=mask-24
sub=(2**bit_sub)
#name_ip=Name_ip
a=f"""INSERT INTO ip(ip,mask,host,bit_host,subnet,bit_subnet,network_id,a_ip,n_ip,
broodcast)
values('{ip}',{mask},{host},{bithost},{sub},{bit_sub},'{network_id}','{a_ip}',
'{n_ip}',
'{broodcast}')"""
c.execute(a)
#c.execute(rr,
        #  {'ip':'ipP',
         # 'mask':'mask',
          #'host':'host',
        #  'bit_host':'bithost',
       #   'subnet':'sub',
        #  'bit_subnet':'bit_sub',
         # 'network_id':'net'})

workbook=xlsxwriter.Workbook("iip.xlsx")
worksheet=workbook.add_worksheet()
cur=c.cursor()
cur.execute("""select * from ip """)
w=2
worksheet.write("A1","IP")
worksheet.write("B1","mask")
worksheet.write("C1","host")
worksheet.write("D1","bit_host")
worksheet.write("E1","subnet")
worksheet.write("F1","bit_subnet")
worksheet.write("G1","network_id")
worksheet.write("H1","a_ip")
worksheet.write("I1","آخرين ip")
worksheet.write("J1","broodcast")
for i in cur:
    worksheet.write("A"+str(w),i[0])
    worksheet.write("B"+str(w),i[1])
    worksheet.write("C"+str(w),i[2])
    worksheet.write("D"+str(w),i[3])
    worksheet.write("E"+str(w),i[4])
    worksheet.write("F"+str(w),i[5])
    worksheet.write("G"+str(w),i[6])
    worksheet.write("H"+str(w),i[7])
    worksheet.write("I"+str(w),i[8])
    worksheet.write("J"+str(w),i[9])
    w+=1

c.commit()
workbook.close()
