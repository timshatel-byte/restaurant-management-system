import openpyxl
from datetime import datetime

# === Restaurant Menus ===
restaurants = {
    "Spice Hub": {
        1: ("Paneer Tikka", 150),
        2: ("Butter Naan", 30),
        3: ("Chole Bhature", 100),
        4: ("Samosa", 20)
    },
    "Royal Cafe": {
        1: ("Veg Momos", 120),
        2: ("Chicken Momos", 150),
        3: ("Veg Hakka Noodles", 130),
        4: ("Paneer Chilli", 160),
        5: ("Fried Rice", 110)
    },
    "Idli Point": {
        1: ("Idli with Sambar", 60),
        2: ("Masala Dosa", 100),
        3: ("Vada", 50),
        4: ("Uttapam", 90),
        5: ("Filter Coffee", 40)
    },
    "Grill Station": {
        1: ("Cheeseburger", 180),
        2: ("BBQ Chicken Wings", 220),
        3: ("French Fries", 80),
        4: ("Mac & Cheese", 150),
        5: ("Milkshake", 90)
    },
    "El Sabor Mexicano": {
        1: ("Tacos", 120),
        2: ("Chicken Burrito", 200),
        3: ("Quesadilla", 180),
        4: ("Nachos with Salsa", 100),
        5: ("Churros", 90)
    },
    "Tokyo Express": {
        1: ("Sushi Platter", 300),
        2: ("Ramen Bowl", 250),
        3: ("Tempura", 200),
        4: ("Miso Soup", 100),
        5: ("Green Tea Ice Cream", 120)
    },
    "Mediterraneo": {
        1: ("Falafel Wrap", 150),
        2: ("Chicken Shawarma", 180),
        3: ("Greek Salad", 130),
        4: ("Spaghetti Alfredo", 220),
        5: ("Pita with Hummus", 100)
    }
}

# === Select a Restaurant ===
def select_restaurant():
    print("\nAvailable Restaurants:")
    for idx, name in enumerate(restaurants.keys(), 1):
        print(f"{idx}. {name}")
    
    while True:
        try:
            choice = int(input("Select a restaurant by number: "))
            selected = list(restaurants.keys())[choice - 1]
            return selected
        except (IndexError, ValueError):
            print("Invalid choice. Try again.")

# === Take Order from Chosen Restaurant ===
def take_order(restaurant_name):
    menu = restaurants[restaurant_name]
    order_items = []
    total_price = 0

    print(f"\nMenu - {restaurant_name}")
    for num, (item, price) in menu.items():
        print(f"{num}. {item} - ₹{price}")
    
    while True:
        try:
            choice = int(input("\nEnter item number (0 to finish): "))
            if choice == 0:
                break
            if choice in menu:
                item_name, item_price = menu[choice]
                quantity = int(input(f"How many {item_name}s? "))
                order_items.append((item_name, quantity, item_price))
                total_price += item_price * quantity
                print(f"Added {quantity} x {item_name} - ₹{item_price * quantity}")
            else:
                print("Invalid item number.")
        except ValueError:
            print("Please enter a valid number.")
    
    return order_items, total_price

# === Log Order to Excel ===
def log_order_to_excel(customer_name, order_date, restaurant, order_items, total_price):
    try:
        workbook = openpyxl.load_workbook("sales_record.xlsx")
    except FileNotFoundError:
        workbook = openpyxl.Workbook()
        workbook.active.append(["Customer", "Date", "Restaurant", "Order", "Total Price"])
        workbook.save("sales_record.xlsx")
    
    sheet = workbook.active
    order_summary = ', '.join([f"{item[0]} x {item[1]}" for item in order_items])
    sheet.append([customer_name, order_date, restaurant, order_summary, total_price])
    workbook.save("sales_record.xlsx")

# === Log Daily Profit Summary ===
def log_daily_summary():
    workbook = openpyxl.load_workbook("sales_record.xlsx")
    sheet = workbook.active
    today = datetime.today().strftime('%d.%m.%Y')
    total_profit = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[1] == today:
            total_profit += row[4]
    
    sheet.append(["", today, "Daily Profit Summary", "", total_profit])
    workbook.save("sales_record.xlsx")

# === Main Program ===
def main():
    print("\n🍽️ Welcome to the Multi-Restaurant Order System!")
    customer_name = input("Enter the customer's name: ")
    order_date = input("Enter the date (DD.MM.YYYY): ")
    
    restaurant = select_restaurant()
    order_items, total_price = take_order(restaurant)

    log_order_to_excel(customer_name, order_date, restaurant, order_items, total_price)

    print(f"\n✅ Order placed! Total amount: ₹{total_price}")
    continue_order = input("Take another order? (y/n): ")
    if continue_order.lower() == 'y':
        main()
    else:
        log_daily_summary()
        print("\n📊 Daily summary logged. Goodbye!")

# === Run Program ===
if __name__ == "__main__":
    main()
