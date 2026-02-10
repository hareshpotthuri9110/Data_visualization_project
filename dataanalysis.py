#mysql
import faker
fake = faker.Faker()
import pymysql
import datetime as dt
import random
connection = pymysql.connect(host='localhost',user='root',password='root',database='employeedb')
c=connection.cursor()
for i in range(1,2001):
    first_name=fake.first_name()
    last_name=fake.last_name()
    email_id= fake.email()
    salary =fake.random_int(min=10000, max=150000)
    bonus = fake.random_int(min=500, max=5000)
    dob = fake.date_of_birth(minimum_age=20, maximum_age=44)
    exp = fake.random_int(min=0, max=40)
    skill=fake.random_element(elements=('C', 'C++', 'Java', 'Python', 'PHP', 'devops', 'aws', 'powerbi', 'mysql', 'sql server'))
    company_name=fake.random_element(elements=('TCS', 'Wipro', 'CTS', 'Infosys', 'PTG', 'NTH', 'microsoft', 'accenture', 'dell', 'hp', 'capgemini'))
    emi = fake.random_int(min=500, max=40000)
    height=round(random.uniform(4.7, 6.5), 2)
    gender = fake.random_element(elements=('Male', 'Female', 'Other'))
    doj = fake.date_between(start_date='-10y', end_date='today')
    monthly_expenses = fake.random_int(min=10000, max=50000)
    maritalStatus=fake.random_element(elements=('yes','no'))
    company_location=fake.random_element(elements=('Hyderabad', 'bangalore', 'chennai', 'mumbai', 'pune', 'kolkata', 'delhi', 'guntur'))
    hometown=fake.random_element(elements=('Hyderabad', 'bangalore', 'chennai', 'mumbai', 'pune', 'kolkata', 'delhi', 'guntur'))
    qualification =fake.random_element(elements=('btech', 'mtech', 'mca', 'degree', 'diploma','bca'))    
    percentage = round(fake.random.uniform(50, 100), 2)
    passedoutyear = fake.random_int(min=2000, max=2023)
    ownHouse=fake.random_element(elements=('yes','no'))
    ownCar = fake.random_element(elements=('yes','no'))
    age = (dt.datetime.now().year)- fake.random_int(min=1980, max=2024)
    c.execute(""" insert into empdata values(%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
    """,(first_name, last_name, email_id, salary, bonus, dob, exp, skill, 
            company_name, emi, height, gender, doj, monthly_expenses, maritalStatus, 
            company_location, hometown, qualification, percentage, 
            passedoutyear, ownHouse, ownCar, age
        ))
    connection.commit()

#sqlserver
import pandas as pd
import numpy as np
import pypyodbc as odbc
import faker
fake = faker.Faker()
import pymysql
import datetime as dt
import random
connection=odbc.connect('DRIVER={SQL SERVER}; SERVER=HARISH\SQLEXPRESS01; DATABASE=dataanalysis')
c=connection.cursor()
c=connection.cursor()
for i in range(1,2001):
    first_name=fake.first_name()
    last_name=fake.last_name()
    email_id= fake.email()
    salary =fake.random_int(min=10000, max=150000)
    bonus = fake.random_int(min=500, max=5000)
    dob = fake.date_of_birth(minimum_age=20, maximum_age=44)
    exp = fake.random_int(min=0, max=40)
    skill=fake.random_element(elements=('C', 'C++', 'Java', 'Python', 'PHP', 'devops', 'aws', 'powerbi', 'mysql', 'sql server'))
    company_name=fake.random_element(elements=('TCS', 'Wipro', 'CTS', 'Infosys', 'PTG', 'NTH', 'microsoft', 'accenture', 'dell', 'hp', 'capgemini'))
    emi = fake.random_int(min=500, max=40000)
    height=round(random.uniform(4.7, 6.5), 2)
    gender = fake.random_element(elements=('Male', 'Female', 'Other'))
    doj = fake.date_between(start_date='-10y', end_date='today')
    monthly_expenses = fake.random_int(min=10000, max=50000)
    maritalStatus=fake.random_element(elements=('yes','no'))
    company_location=fake.random_element(elements=('Hyderabad', 'bangalore', 'chennai', 'mumbai', 'pune', 'kolkata', 'delhi', 'guntur'))
    hometown=fake.random_element(elements=('Hyderabad', 'bangalore', 'chennai', 'mumbai', 'pune', 'kolkata', 'delhi', 'guntur'))
    qualification =fake.random_element(elements=('btech', 'mtech', 'mca', 'degree', 'diploma','bca'))    
    percentage = round(fake.random.uniform(50, 100), 2)
    passedoutyear = fake.random_int(min=2000, max=2023)
    ownHouse=fake.random_element(elements=('yes','no'))
    ownCar = fake.random_element(elements=('yes','no'))
    age = (dt.datetime.now().year)- fake.random_int(min=1980, max=2024)
    c.execute(""" insert into empdata values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
    """,(first_name, last_name, email_id, salary, bonus, dob, exp, skill, 
            company_name, emi, height, gender, doj, monthly_expenses, maritalStatus, 
            company_location, hometown, qualification, percentage, 
            passedoutyear, ownHouse, ownCar, age
        ))
    connection.commit()

#excel
from openpyxl import Workbook
from faker import Faker
import random
import datetime as dt
fake = Faker()
wb = Workbook()
ws = wb.active
headers = [
    'first_name', 'last_name', 'email_id', 'salary', 'bonus', 'dob',
    'exp', 'skill', 'company_name', 'emi', 'height', 'gender', 'doj',
    'monthly_expenses', 'maritalStatus', 'company_location',
    'hometown', 'qualification', 'percentage', 'passedoutyear',
    'ownHouse', 'ownCar', 'age'
]
ws.append(headers) 
for i in range(1,2001):
    dob1 = fake.date_of_birth(minimum_age=20, maximum_age=44)
    doj1= fake.date_between(start_date='-10y', end_date='today')
    
    first_name=fake.first_name()
    last_name=fake.last_name()
    email_id= fake.email()
    salary =fake.random_int(min=10000, max=150000)
    bonus = fake.random_int(min=500, max=5000)
    dob = dob1.strftime('%Y-%m-%d')
    exp = fake.random_int(min=0, max=40)
    skill=fake.random_element(elements=('C', 'C++', 'Java', 'Python', 'PHP', 'devops', 'aws', 'powerbi', 'mysql', 'sql server'))
    company_name=fake.random_element(elements=('TCS', 'Wipro', 'CTS', 'Infosys', 'PTG', 'NTH', 'microsoft', 'accenture', 'dell', 'hp', 'capgemini'))
    emi = fake.random_int(min=500, max=40000)
    height=round(random.uniform(4.7, 6.5), 2)
    gender = fake.random_element(elements=('Male', 'Female', 'Other'))
    doj = doj1.strftime('%Y-%m-%d')
    monthly_expenses = fake.random_int(min=10000, max=50000)
    maritalStatus=fake.random_element(elements=('yes','no'))
    company_location=fake.random_element(elements=('Hyderabad', 'bangalore', 'chennai', 'mumbai', 'pune', 'kolkata', 'delhi', 'guntur'))
    hometown=fake.random_element(elements=('Hyderabad', 'bangalore', 'chennai', 'mumbai', 'pune', 'kolkata', 'delhi', 'guntur'))
    qualification =fake.random_element(elements=('btech', 'mtech', 'mca', 'degree', 'diploma','bca'))    
    percentage = round(fake.random.uniform(50, 100), 2)
    passedoutyear = fake.random_int(min=2000, max=2023)
    ownHouse=fake.random_element(elements=('yes','no'))
    ownCar = fake.random_element(elements=('yes','no'))
    age = (dt.datetime.now().year)- fake.random_int(min=1980, max=2024)
    ws.append([
        first_name, last_name, email_id, salary, bonus, dob, exp, skill,
        company_name, emi, height, gender, doj, monthly_expenses,
        maritalStatus, company_location, hometown, qualification,
        percentage, passedoutyear, ownHouse, ownCar, age
    ])
wb.save('emp_data.xlsx')

#textfile
from faker import Faker
import random
import datetime as dt
fake = Faker()
num_rows = 2000
output_file = "employee_profile.txt"
with open(output_file, "w") as file: 
    file.write("First Name, Last Name, Email, Salary, Bonus, Date of Birth, Experience, Skill, Company Name, EMI, Height, Gender, Date of Joining, Monthly Expenses, Marital Status, Company Location, Hometown, Qualification, Percentage, Passed Out Year, Own House, Own Car, Age\n")
    for _ in range(num_rows):
        first_name = fake.first_name()
        last_name = fake.last_name()
        email_id = fake.email()
        salary = fake.random_int(min=10000, max=150000)
        bonus = fake.random_int(min=500, max=5000)
        dob = fake.date_of_birth(minimum_age=20, maximum_age=44)
        exp = fake.random_int(min=0, max=40)
        skill = fake.random_element(elements=('C', 'C++', 'Java', 'Python', 'PHP', 'DevOps', 'AWS', 'PowerBI', 'MySQL', 'SQL Server'))
        company_name = fake.random_element(elements=('TCS', 'Wipro', 'CTS', 'Infosys', 'PTG', 'NTH', 'Microsoft', 'Accenture', 'Dell', 'HP', 'Capgemini'))
        emi = fake.random_int(min=500, max=40000)
        height = round(random.uniform(4.7, 6.5), 2)
        gender = fake.random_element(elements=('Male', 'Female', 'Other'))
        doj = fake.date_between(start_date='-10y', end_date='today')
        monthly_expenses = fake.random_int(min=10000, max=50000)
        marital_status = fake.random_element(elements=('Yes', 'No'))
        company_location = fake.random_element(elements=('Hyderabad', 'Bangalore', 'Chennai', 'Mumbai', 'Pune', 'Kolkata', 'Delhi', 'Guntur'))
        hometown = fake.random_element(elements=('Hyderabad', 'Bangalore', 'Chennai', 'Mumbai', 'Pune', 'Kolkata', 'Delhi', 'Guntur'))
        qualification = fake.random_element(elements=('BTech', 'MTech', 'MCA', 'Degree', 'Diploma', 'BCA'))    
        percentage = round(fake.random.uniform(50, 100), 2)
        passed_out_year = fake.random_int(min=2000, max=2023)
        own_house = fake.random_element(elements=('yes', 'no'))
        own_car = fake.random_element(elements=('yes', 'no'))
        age = dt.datetime.now().year - fake.random_int(min=1980, max=2024)
        line = f"{first_name}, {last_name}, {email_id}, {salary}, {bonus}, {dob}, {exp}, {skill}, {company_name}, {emi}, {height}, {gender}, {doj}, {monthly_expenses}, {marital_status}, {company_location}, {hometown}, {qualification}, {percentage}, {passed_out_year}, {own_house}, {own_car}, {age}\n"
        file.write(line)
        #file.write("\n") 
print(f"{num_rows} employee profiles generated and saved to {output_file}.")
