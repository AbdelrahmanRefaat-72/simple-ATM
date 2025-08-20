import os
import pandas as pd
from datetime import datetime

EXCEL_FILE = "data.xlsx"

if not os.path.exists(EXCEL_FILE):
    df = pd.DataFrame(columns=["ID", "Name", "PIN", "Gender", "Age", "Phone", "Balance", "Created At"])
    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="customers", index=False)

def clear():
    os.system("cls" if os.name == "nt" else "clear")

class Customer():
    id_counter = 0

    def __init__(self, id=None, name="", pin="", gender = "", age=0, phone="", balance=0, created_at=None):
        self.id = id or Customer.id_counter + 1
        self.name = name
        self.pin = pin
        self.gender = gender
        self.age = age
        self.phone = phone
        self.balance = balance
        self.created_at = created_at or datetime.now()
        Customer.id_counter = max(Customer.id_counter, self.id)

    def choose_gender(self):
        while True:
            gender = input("Enter your gender (male / female) : ").strip().lower()
            if gender in ["male", "female"]:
                self.gender = gender
                break
            else:
                print("Invalid input! Please enter male or female.")

    def choose_age(self):
        while True:
            try:
                self.age = int(input("Enter your age: "))
                if self.age > 0:
                    break
                else:
                    print("Age must be a positive number.")
            except ValueError:
                print("Invalid input! Please enter a number.")

    def choose_name(self):
        while True:
            self.name = input("Enter your name (letters only): ").strip().lower()
            if self.name.isalpha():
                break
            else:
                print("Invalid name!")

    def create_pin(self):
        while True:
            self.pin = input("Enter your PIN (4 digits): ").strip()
            if len(self.pin) == 4 and self.pin.isdigit():
                break
            else:
                print("Invalid PIN!")

    def enter_phone(self):
        while True:
            self.phone = input("Enter your phone number: ").strip()
            if self.phone.isdigit() and len(self.phone) == 11 and self.phone.startswith("01"):
                break
            else:
                print("Invalid phone number!")

class Menu():
    def login_display(self):
        print("--------------------------")
        print("Welcome to my ATM program!")
        print("--------------------------")
        print("1. Create a new account")
        print("2. Login")
        print("3. Quit")
        print("--------------------------")
        while True:
            try:
                choice = int(input("Enter your choice (1 to 3): "))
                if choice in range(1, 4):
                    break
                else:
                    print("Invalid choice!")
            except ValueError:
                print("Please enter a valid number.")
        clear()
        return choice

    def main_display(self):
        print("1. Deposit money")
        print("2. Withdraw money")
        print("3. Check balance")
        print("4. Quit")
        print("-----------------------") 
        while True:
            try:
                choice = int(input("Enter your choice (1 to 4): "))
                if choice in range(1, 5):
                    break
                else:
                    print("Invalid choice!")
            except ValueError:
                print("Please enter a valid number.")
        clear()
        return choice

    def end_display(self):
        print("-----------------------")
        print("1. Another process")
        print("2. Quit") 
        while True:
            try:
                choice = int(input("Enter your choice (1 or 2): "))
                if choice in [1, 2]:
                    return choice
                else:
                    print("Invalid choice!")
            except ValueError:
                print("Please enter a valid number.")

class ATM():
    def __init__(self):
        self.customers = self.load_customers()
        self.menu = Menu()

    def load_customers(self):
        df = pd.read_excel(EXCEL_FILE, sheet_name="customers", dtype={"Phone": str})
        customers = []
        for _, row in df.iterrows():
            customer = Customer(
                id=row["ID"],
                name=row["Name"],
                pin=str(row["PIN"]),
                gender=row["Gender"],
                age=row["Age"],
                phone=str(row["Phone"]),
                balance=row["Balance"],
                created_at=row["Created At"] if "Created At" in row else datetime.now()
            )
            customers.append(customer)
        return customers

    def save_customers(self):
        df = pd.DataFrame([{
            "ID": customer.id,
            "Name": customer.name,
            "PIN": customer.pin,
            "Gender": customer.gender,
            "Age": customer.age,
            "Phone": customer.phone,
            "Balance": customer.balance,
            "Created At": customer.created_at
        } for customer in self.customers])
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="customers", index=False)

    def generate_id(self):
        used_ids = {customer.id for customer in self.customers}
        new_id = 1
        while new_id in used_ids:
            new_id += 1
        return new_id

    def quit(self):
        clear()
        print("Thank you for using our ATM!")

    def restart(self, customer):
        clear()
        self.welcome_message(customer)
        choice = self.menu.main_display()
        if choice == 1:
            self.deposit(customer)
        elif choice == 2:
            self.withdraw(customer)
        elif choice == 3:
            self.check_balance(customer)
        elif choice == 4:
            self.quit()
            return
        choice = self.menu.end_display()
        if choice == 1:
            self.restart(customer)
        else:
            self.quit()

    def add_customer(self):
        print("Creating a new account")
        print("----------------------")
        customer = Customer()
        
        while True:
            customer.choose_name()
            if any(c.name == customer.name for c in self.customers):
                print("This name is already taken! Try a different one.")
            else:
                break
        
        while True:
            customer.enter_phone()
            entered_phone = customer.phone.strip()
            if any(str(c.phone).strip() == entered_phone for c in self.customers):
                print("This phone number is already registered! Try a different one.")
            else:
                break
            
        customer.choose_age()
        customer.choose_gender()
        customer.create_pin()
        customer.id = self.generate_id()
        customer.balance = 0
        customer.created_at = datetime.now()
        self.customers.append(customer)
        self.save_customers()
        clear()
        print("Customer added successfully!")

    def welcome_message(self, customer):
        print("-----------------------")
        print(f"Welcome {customer.name}!")
        print(f"Account ID: {customer.id}")
        print(f"Phone: {customer.phone}")
        print("-----------------------")

    def login(self):
        while True:
            name = input("Enter your name: ").strip()
            pin = input("Enter your PIN: ").strip()
            for customer in self.customers:
                if customer.name == name and customer.pin == pin:
                    clear()
                    return customer
            print("Invalid name or PIN! Try again.\n")

    def deposit(self, customer):
        try:
            amount = float(input("Enter the amount to deposit: "))
            if amount > 0:
                customer.balance += amount
                print("Deposit successful!")
                self.save_customers()
            else:
                print("Amount must be positive.")
        except ValueError:
            print("Invalid input! Please enter a number.")

    def withdraw(self, customer):
        try:
            amount = float(input("Enter the amount to withdraw: "))
            if amount <= 0:
                print("Amount must be positive.")
            elif amount <= customer.balance:
                customer.balance -= amount
                print("Withdrawal successful!")
                self.save_customers()
            else:
                print("Insufficient balance!")
        except ValueError:
            print("Invalid input! Please enter a number.")

    def check_balance(self, customer):
        print(f"Your balance is: {customer.balance:.2f} EGP")

    def run(self):
        choice = self.menu.login_display()
        if choice == 1:
            self.add_customer()
            self.run()
        elif choice == 2:
            customer = self.login()
            self.welcome_message(customer)
            choice = self.menu.main_display()
            if choice == 1:
                self.deposit(customer)
            elif choice == 2:
                self.withdraw(customer)
            elif choice == 3:
                self.check_balance(customer)
            elif choice == 4:
                self.quit()
                return
            choice = self.menu.end_display()
            if choice == 1:
                self.restart(customer)
            else:
                self.quit()
        elif choice == 3:
            self.quit()

# main program
ob = ATM()
ob.run()
