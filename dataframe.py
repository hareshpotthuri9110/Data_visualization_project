
#mysql
import faker
fake = faker.Faker()
import pymysql
import datetime as dt
import random
import pandas as pd
connection = pymysql.connect(host='localhost',user='root',password='root',database='employeedb')
c=connection.cursor()
c.execute("SELECT * FROM empdata")
result=c.fetchall()
first_name=[]
last_name=[]
email_id=[]
salary=[]
bonus=[]
dob=[]
exp=[]
skill=[] 
company_name=[]
emi=[]
height=[]
gender=[]
doj=[]
monthly_expenses=[]
maritalStatus=[] 
company_location=[]
hometown=[]
qualification=[]
percentage=[] 
passedoutyear=[]
ownHouse=[]
ownCar=[]
age=[]
for i in result:
    first_name.append(i[0])
    last_name.append(i[1])
    email_id.append(i[2])
    salary.append(i[3])
    bonus.append(i[4])
    dob.append(i[5])
    exp.append(i[6])
    skill.append(i[7])
    company_name.append(i[8])
    emi.append(i[9])
    height.append(i[10])
    gender.append(i[11])
    doj.append(i[12])
    monthly_expenses.append(i[13])
    maritalStatus.append(i[14]) 
    company_location.append(i[15])
    hometown.append(i[16])
    qualification.append(i[17])
    percentage.append(i[18]) 
    passedoutyear.append(i[19])
    ownHouse.append(i[20])
    ownCar.append(i[21])
    age.append(i[22])
emp={'first_name':first_name,'last_name':last_name, 'email_id':email_id, 'salary':salary, 'bonus':bonus, 'dob':dob,
     'exp':exp, 'skill':skill, 'company_name':company_name, 'emi':emi, 'height':height, 'gender':gender, 'doj':doj,
     'monthly_expenses':monthly_expenses, 'maritalStatus':maritalStatus, 'company_location':company_location,
     'hometown':hometown, 'qualification':qualification, 'percentage':percentage, 'passedoutyear':passedoutyear,
     'ownHouse':ownHouse, 'ownCar':ownCar, 'age':age}
df1=pd.DataFrame(emp)
#print(df1)

#sqlserver
import pandas as pd
import numpy as np
import pypyodbc as odbc
import faker
fake = faker.Faker()
import pymysql
import datetime as dt
import random
import pandas as pd
connection=odbc.connect('DRIVER={SQL SERVER}; SERVER=HARISH\SQLEXPRESS01; DATABASE=dataanalysis')
c=connection.cursor()
c.execute("SELECT * FROM empdata")
results=c.fetchall()
first_name=[]
last_name=[]
email_id=[]
salary=[]
bonus=[]
dob=[]
exp=[]
skill=[] 
company_name=[]
emi=[]
height=[]
gender=[]
doj=[]
monthly_expenses=[]
maritalStatus=[] 
company_location=[]
hometown=[]
qualification=[]
percentage=[] 
passedoutyear=[]
ownHouse=[]
ownCar=[]
age=[]
for i in results:
    first_name.append(i[0])
    last_name.append(i[1])
    email_id.append(i[2])
    salary.append(i[3])
    bonus.append(i[4])
    dob.append(i[5])
    exp.append(i[6])
    skill.append(i[7])
    company_name.append(i[8])
    emi.append(i[9])
    height.append(i[10])
    gender.append(i[11])
    doj.append(i[12])
    monthly_expenses.append(i[13])
    maritalStatus.append(i[14]) 
    company_location.append(i[15])
    hometown.append(i[16])
    qualification.append(i[17])
    percentage.append(i[18]) 
    passedoutyear.append(i[19])
    ownHouse.append(i[20])
    ownCar.append(i[21])
    age.append(i[22])
emp={'first_name':first_name,'last_name':last_name, 'email_id':email_id, 'salary':salary, 'bonus':bonus, 'dob':dob,
     'exp':exp, 'skill':skill, 'company_name':company_name, 'emi':emi, 'height':height, 'gender':gender, 'doj':doj,
     'monthly_expenses':monthly_expenses, 'maritalStatus':maritalStatus, 'company_location':company_location,
     'hometown':hometown, 'qualification':qualification, 'percentage':percentage, 'passedoutyear':passedoutyear,
     'ownHouse':ownHouse, 'ownCar':ownCar, 'age':age}
df2=pd.DataFrame(emp)
 

#textfile
import pandas as pd
results=open('details.txt','r').readlines()
first_name=[]
last_name=[]
email_id=[]
salary=[]
bonus=[]
dob=[]
exp=[]
skill=[] 
company_name=[]
emi=[]
height=[]
gender=[]
doj=[]
monthly_expenses=[]
maritalStatus=[] 
company_location=[]
hometown=[]
qualification=[]
percentage=[] 
passedoutyear=[]
ownHouse=[]
ownCar=[]
age=[]
for i in results[1:]:
    i=i.split(',')
    first_name.append(i[0])
    last_name.append(i[1])
    email_id.append(i[2])
    salary.append(i[3])
    bonus.append(i[4])
    dob.append(i[5])
    exp.append(i[6])
    skill.append(i[7])
    company_name.append(i[8])
    emi.append(i[9])
    height.append(i[10])
    gender.append(i[11])
    doj.append(i[12])
    monthly_expenses.append(i[13])
    maritalStatus.append(i[14]) 
    company_location.append(i[15])
    hometown.append(i[16])
    qualification.append(i[17])
    percentage.append(i[18]) 
    passedoutyear.append(i[19])
    ownHouse.append(i[20])
    ownCar.append(i[21])
    age.append(i[22].replace('\n', ' '))
emp={'first_name':first_name,'last_name':last_name, 'email_id':email_id, 'salary':salary, 'bonus':bonus, 'dob':dob,
     'exp':exp, 'skill':skill, 'company_name':company_name, 'emi':emi, 'height':height, 'gender':gender, 'doj':doj,
     'monthly_expenses':monthly_expenses, 'maritalStatus':maritalStatus, 'company_location':company_location,
     'hometown':hometown, 'qualification':qualification, 'percentage':percentage, 'passedoutyear':passedoutyear,
     'ownHouse':ownHouse, 'ownCar':ownCar, 'age':age}

df3=pd.DataFrame(emp)


import pandas as pd
df4= pd.read_excel('emp_data.xlsx')
first_name = df4['first_name']
last_name = df4['last_name']
email_id = df4['email_id']
salary = df4['salary']
bonus = df4['bonus']
dob = df4['dob']
exp = df4['exp']
skill = df4['skill']
company_name = df4['company_name']
emi = df4['emi']
height = df4['height']
gender = df4['gender']
doj = df4['doj']
monthly_expenses = df4['monthly_expenses']
maritalStatus = df4['maritalStatus']
company_location = df4['company_location']
hometown = df4['hometown']
qualification = df4['qualification']
percentage = df4['percentage']
passedoutyear = df4['passedoutyear']
ownHouse = df4['ownHouse']
ownCar = df4['ownCar']
age = df4['age']

maindf=pd.concat([df1,df2,df3,df4])
#print(maindf)

 

import numpy as np
import pymysql
import pandas as pd
import faker

fake=faker.Faker()
connection = pymysql.connect(host='localhost',user='root',password='root',db='employeedb')
c=connection.cursor()
for i,j in maindf.iterrows():
    c.execute("insert into dataanalysis values(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
               (j['first_name'], j['last_name'], j['email_id'], j['salary'], j['bonus'], j['dob'], j['exp'], j['skill'], j['company_name'],
                j['emi'],j['height'], j['gender'], j['doj'], j['monthly_expenses'], j['maritalStatus'], j['company_location'], j['hometown'],
                j['qualification'],j['percentage'], j['passedoutyear'], j['ownHouse'], j['ownCar'], j['age']))
connection.commit()
