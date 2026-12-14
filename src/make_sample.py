"""Generates a deliberately MESSY customer CSV (fake data) for the demo."""
import random
random.seed(5)
first = ["arun", "PRIYA", "Karthik ", " meena", "Suresh", "divya", "RAJESH", "kavitha"]
last = ["kumar", "S", "Raj", "Devi", "babu", "R"]
cities = ["chennai", "Chennai ", "CHENNAI", "Madras", "coimbatore", "Kovai", "Madurai", "madurai "]
dates = ["2026-01-05", "05/02/2026", "10-03-2026", "2026/04/12", "15 Mar 2026", "2026-02-20", "", "N/A"]
lines = ["Customer ID,Name,Phone,Email,City,Join Date,Purchase Amount"]
for i in range(1, 61):
    name = f"{random.choice(first)} {random.choice(last)}"
    phone = random.choice([f"98{random.randint(10000000,99999999)}", f"+91 98{random.randint(10000000,99999999)}",
                           f"098-{random.randint(10000000,99999999)}", f"98{random.randint(10000000,99999999)}", "", "12345"])
    email = random.choice([f"{name.strip().split()[0].lower()}{i}@gmail.com", f"{name.strip().split()[0].upper()}{i}@GMAIL.COM ",
                           f"{name.strip().split()[0].lower()}{i}@yahoo.com", "not an email", ""])
    amt = random.choice([f"{random.randint(500,20000)}", f"Rs. {random.randint(500,20000):,}", f"₹{random.randint(500,20000)}",
                         f"{random.randint(500,20000)}", "", "-100"])
    lines.append(f'C{i:03d},"{name}",{phone},{email},{random.choice(cities)},{random.choice(dates)},"{amt}"')
lines += lines[3:9]  # duplicate rows
with open("sample_input/customers_messy.csv", "w", encoding="utf-8") as f:
    f.write("\n".join(lines) + "\n")
print("Messy sample created: sample_input/customers_messy.csv")
