from faker import Faker
from openpyxl import Workbook

fake = Faker()

# Create a new Excel workbook and select the active sheet
wb = Workbook()
ws = wb.active
ws.title = "Fake Users"

# Add header row
headers = ["Serial No", "Roll Number", "Name", "Email ID", "Phone Number"]
ws.append(headers)

# Generate 10 fake users
for i in range(1, 11):
    roll_number = fake.unique.random_number(digits=6)
    name = fake.name()
    email = fake.email()
    phone = fake.phone_number()
    ws.append([i, roll_number, name, email, phone])

# Save the workbook
wb.save("fake_users.xlsx")
print(" Generated 10 fake users and saved to fake_users.xlsx")