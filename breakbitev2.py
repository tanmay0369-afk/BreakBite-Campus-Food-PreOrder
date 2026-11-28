import csv
import os
import re
from datetime import date, datetime, timedelta

import pytesseract
from PIL import Image

# ==========================================================
# SETTINGS
# ==========================================================
MENU_FILE = "menu.csv"
SPOTS_FILE = "spots.csv"
ORDERS_FILE = "orders.csv"

SLOT_MINS = 10        # Length of one pickup slot in minutes
SLOT_CAPACITY = 10    # Max items one food spot can cook in one slot
MAX_SLOTS_AHEAD = 6   # Number of slots to search ahead if full

TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
if os.path.exists(TESSERACT_PATH):
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH

# Tuple (immutable) storing the exact CSV column names for orders.csv
ORDER_COLUMNS = (
    "order_id", "student_id", "spot", "items", "item_count",
    "total", "pickup", "cook_start", "created", "status", "txn_id", "proof"
)


# ==========================================================
# SECTION 1: OBJECT MODELING (EL Activity 6 - OOP)
# Encapsulation, Inheritance, and Domain Objects
# ==========================================================
class User:
    """Base class for users (demonstrates Encapsulation)."""
    def __init__(self, user_id):
        self._user_id = user_id

    def get_id(self):
        return self._user_id

    def role(self):
        return "User"


class Student(User):
    """Student inherits from User (demonstrates Inheritance)."""
    def role(self):
        return "Student"


class Order:
    """Represents one verified campus food order."""
    def __init__(self, order_id, student_id, spot, items, item_count,
                 total, pickup, cook_start, created, status, txn_id="", proof=""):
        self.order_id = order_id
        self.student_id = student_id
        self.spot = spot
        self.items = items
        self.item_count = item_count
        self.total = total
        self.pickup = pickup
        self.cook_start = cook_start
        self.created = created
        self.status = status
        self.txn_id = txn_id
        self.proof = proof

    def to_dict(self):
        """Convert this Order object into a dictionary for saving to orders.csv."""
        return {
            "order_id": self.order_id,
            "student_id": self.student_id,
            "spot": self.spot,
            "items": self.items,
            "item_count": self.item_count,
            "total": self.total,
            "pickup": self.pickup,
            "cook_start": self.cook_start,
            "created": self.created,
            "status": self.status,
            "txn_id": self.txn_id,
            "proof": self.proof
        }


# ==========================================================
# SECTION 2: CSV DATA STORAGE (Opens directly in Excel)
# ==========================================================
def load_menu():
    """Load menu.csv into a dictionary: {item_id: {spot, name, price, prep_mins}}."""
    menu = {}
    with open(MENU_FILE, mode="r", newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            item_id = row["item_id"].strip()
            if item_id != "":
                menu[item_id] = {
                    "spot": row["spot"].strip(),
                    "name": row["name"].strip(),
                    "price": int(row["price"].strip()),
                    "prep_mins": int(row["prep_mins"].strip())
                }
    return menu


def load_spots():
    """Load spots.csv into a dictionary: {spot_name: {upi_id, payee_name}}."""
    spots = {}
    with open(SPOTS_FILE, mode="r", newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            spot_name = row["spot"].strip()
            if spot_name != "":
                spots[spot_name] = {
                    "upi_id": row["upi_id"].strip(),
                    "payee_name": row["payee_name"].strip()
                }
    return spots


def load_orders():
    """Load saved orders from orders.csv into a list of Order objects."""
    orders = []
    if not os.path.exists(ORDERS_FILE):
        return orders

    with open(ORDERS_FILE, mode="r", newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            if row["order_id"].strip() != "":
                orders.append(Order(
                    order_id=int(row["order_id"].strip()),
                    student_id=row["student_id"].strip(),
                    spot=row["spot"].strip(),
                    items=row["items"].strip(),
                    item_count=int(row["item_count"].strip()),
                    total=int(row["total"].strip()),
                    pickup=row["pickup"].strip(),
                    cook_start=row["cook_start"].strip(),
                    created=row["created"].strip(),
                    status=row["status"].strip(),
                    txn_id=row.get("txn_id", "").strip(),
                    proof=row.get("proof", "").strip()
                ))
    return orders


def save_orders(orders):
    """Save all orders to orders.csv so canteen staff can view them in Excel."""
    with open(ORDERS_FILE, mode="w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=ORDER_COLUMNS)
        writer.writeheader()
        for o in orders:
            writer.writerow(o.to_dict())


def get_used_txns(orders):
    """Return a Python set of all 12-digit UPI transaction IDs already used."""
    used = set()
    for o in orders:
        if o.txn_id != "":
            used.add(o.txn_id)
    return used


# ==========================================================
# SECTION 3: SLOT SCHEDULER & COOK TIME
# ==========================================================
def to_minutes(time_text):
    """Convert 'HH:MM' into total minutes since midnight."""
    t = datetime.strptime(time_text, "%H:%M")
    return t.hour * 60 + t.minute


def is_valid_time(time_text):
    """Return True if time_text is a valid 24-hour time like '13:00'."""
    try:
        datetime.strptime(time_text, "%H:%M")
        return True
    except ValueError:
        return False


def slot_load(orders, spot, slot):
    """Count total items already booked at this spot in this pickup slot."""
    total_booked = 0
    for o in orders:
        if o.spot == spot and o.pickup == slot and o.status != "Cancelled":
            total_booked += o.item_count
    return total_booked


def assign_slot(orders, spot, wanted_time, item_count):
    """Book the requested slot if free; otherwise shift forward by +10 mins."""
    if item_count > SLOT_CAPACITY:
        return None

    start = datetime.strptime(wanted_time, "%H:%M")
    for k in range(MAX_SLOTS_AHEAD):
        slot = (start + timedelta(minutes=SLOT_MINS * k)).strftime("%H:%M")
        if slot_load(orders, spot, slot) + item_count <= SLOT_CAPACITY:
            return slot
    return None


def calculate_cook_start(pickup_time, longest_prep):
    """Cook start time = pickup time minus longest prep time in cart."""
    pickup_dt = datetime.strptime(pickup_time, "%H:%M")
    cook_dt = pickup_dt - timedelta(minutes=longest_prep)
    return cook_dt.strftime("%H:%M")


# ==========================================================
# SECTION 4: UPI PAYMENT & OCR SCREENSHOT VERIFICATION
# ==========================================================
def parse_payment_text(text):
    """Extract 12-digit UTR ID, amount, and date/time from OCR text using regex."""
    txn_match = re.search(r"\b(\d{12})\b", text)
    amount_match = re.search(r"(?:₹|Rs\.?|INR)\s*([\d,]+(?:\.\d{1,2})?)", text, re.IGNORECASE)

    pay_time = None
    # Format 1 (GPay / Paytm): "28 Nov 2026, 12:34 pm"
    m1 = re.search(
        r"(\d{1,2})\s+([A-Za-z]{3})[a-z]*\s+(\d{4}),?\s*(?:at\s+)?(\d{1,2}):(\d{2})\s*([ap]m)",
        text, re.IGNORECASE
    )
    # Format 2 (PhonePe): "12:34 pm on 28 Nov 2026"
    m2 = re.search(
        r"(\d{1,2}):(\d{2})\s*([ap]m)\s+on\s+(\d{1,2})\s+([A-Za-z]{3})[a-z]*\s+(\d{4})",
        text, re.IGNORECASE
    )

    try:
        if m1:
            d, mon, y, h, mi, ap = m1.groups()
            pay_time = datetime.strptime(f"{d} {mon} {y} {h}:{mi} {ap}", "%d %b %Y %I:%M %p")
        elif m2:
            h, mi, ap, d, mon, y = m2.groups()
            pay_time = datetime.strptime(f"{d} {mon} {y} {h}:{mi} {ap}", "%d %b %Y %I:%M %p")
    except ValueError:
        pay_time = None

    return {
        "txn": txn_match.group(1) if txn_match else None,
        "amount": float(amount_match.group(1).replace(",", "")) if amount_match else None,
        "time": pay_time,
        "text": text
    }


def verify_screenshot(order, orders, payee_name, filepath):
    """Read payment screenshot with OCR and verify ID, amount, date/time, and payee."""
    if not os.path.exists(filepath):
        return False, "Error: screenshot file not found."

    try:
        raw_text = pytesseract.image_to_string(Image.open(filepath))
    except Exception as e:
        return False, f"Error reading screenshot: {e}"

    parsed = parse_payment_text(raw_text)
    used_txns = get_used_txns(orders)
    problems = []

    # Check 1: 12-digit transaction ID found and not reused
    if parsed["txn"] is None:
        problems.append("12-digit transaction ID not found")
    elif parsed["txn"] in used_txns:
        problems.append("transaction ID was already used")

    # Check 2: Exact amount matches order total
    if parsed["amount"] is None:
        problems.append("amount not found")
    elif abs(parsed["amount"] - order.total) > 0.01:
        problems.append(f"amount Rs {parsed['amount']:.2f} does not match Rs {order.total}")

    # Check 3: Date is today and time falls inside the order window (+/- 2 min buffer)
    t = parsed["time"]
    now_mins = to_minutes(datetime.now().strftime("%H:%M"))
    created_mins = to_minutes(order.created)
    if t is None:
        problems.append("date and time not found")
    elif t.date() != date.today() or not (created_mins - 2 <= t.hour * 60 + t.minute <= now_mins + 2):
        problems.append("payment time is outside the order window")

    # Check 4: Payee name or food spot name appears on the receipt
    lower_text = parsed["text"].lower()
    if payee_name.lower() not in lower_text and order.spot.lower() not in lower_text:
        problems.append(f"payee name does not match '{payee_name}'")

    if len(problems) > 0:
        return False, "Screenshot rejected: " + "; ".join(problems) + "."

    order.txn_id = parsed["txn"]
    order.proof = "OCR Screenshot"
    order.status = "Confirmed"
    return True, f"Payment VERIFIED! (UTR: {order.txn_id}, Amount: Rs {parsed['amount']:.2f})"


def collect_payment(order, orders, spots):
    """Display canteen UPI ID and verify the payment screenshot (or manual UTR fallback)."""
    upi_id = spots[order.spot]["upi_id"]
    payee_name = spots[order.spot]["payee_name"]

    print("\n" + "=" * 46)
    print(f"  PAYMENT FOR ORDER #{order.order_id}")
    print("=" * 46)
    print(f"Food Spot  : {order.spot}")
    print(f"Payee Name : {payee_name}")
    print(f"UPI ID     : {upi_id}")
    print(f"Amount Due : Rs {order.total}")
    print("=" * 46)
    print("Pay the exact amount from your UPI app to the UPI ID above.")

    while True:
        print("\n1. Upload payment screenshot (OCR verification)")
        print("2. Enter 12-digit Transaction ID manually (fallback)")
        print("3. Cancel order")
        choice = input("Choose (1-3): ").strip()

        if choice == "1":
            print("Tip: Put the screenshot in this folder (e.g., pay.png) or drag-and-drop it here.")
            filepath = input("Screenshot path: ").strip().lstrip("&").strip().strip('"').strip("'")
            ok, msg = verify_screenshot(order, orders, payee_name, filepath)
            print("\n" + msg)
            if ok:
                return True

        elif choice == "2":
            txn_id = input("Enter 12-digit UPI Transaction ID: ").strip()
            used_txns = get_used_txns(orders)
            if not (txn_id.isdigit() and len(txn_id) == 12):
                print("Error: transaction ID must be exactly 12 digits.")
            elif txn_id in used_txns:
                print("Error: this transaction ID was already used.")
            else:
                order.txn_id = txn_id
                order.proof = "Manual UTR"
                order.status = "Confirmed"
                print(f"Transaction ID {txn_id} accepted.")
                return True

        elif choice == "3":
            print("Order cancelled. Slot was not booked.")
            return False
        else:
            print("Error: please choose 1, 2, or 3.")


# ==========================================================
# SECTION 5: ORDER FLOW FOR CHOSEN FOOD SPOT
# ==========================================================
def order_from_spot(student, spot, menu, spots, orders):
    """Show chosen canteen's menu, build cart, assign pickup slot, and verify payment."""
    print(f"\n================ {spot.upper()} MENU ================")
    print(f"{'ID':<6} {'Item Name':<40} {'Price':>7}  {'Prep':>6}")
    print("-" * 63)
    for item_id, info in menu.items():
        if info["spot"] == spot:
            print(f"{item_id:<6} {info['name']:<40} {'Rs ' + str(info['price']):>7}  {info['prep_mins']:>3} min")

    cart = {}
    while True:
        action = input("\nEnter ONE Item ID to add (D = Done, R = Remove, C = Cancel): ").strip().upper()

        if action == "C":
            print("Order cancelled.")
            return
        elif action == "D":
            if len(cart) == 0:
                print("Error: cart is empty. Add at least one item first.")
                continue
            break
        elif action == "R":
            rem = input("Enter Item ID to remove: ").strip().upper()
            if rem in cart:
                del cart[rem]
                print(f"Removed {rem}.")
            else:
                print("Item not in cart.")
        elif action not in menu:
            print(f"Error: '{action}' is not a valid Item ID.")
        elif menu[action]["spot"] != spot:
            print(f"Error: '{menu[action]['name']}' is sold at {menu[action]['spot']}, not {spot}.")
        else:
            qty_text = input(f"Quantity for {menu[action]['name']}: ").strip()
            if not qty_text.isdigit() or int(qty_text) <= 0:
                print("Error: quantity must be a positive whole number.")
            else:
                qty = int(qty_text)
                cart[action] = cart.get(action, 0) + qty
                print(f"Added {qty} x {menu[action]['name']}.")

    # Calculate bill total, item count, and longest prep time
    total_price = 0
    total_items = 0
    longest_prep = 0
    item_parts = []

    for item_id, qty in cart.items():
        total_price += menu[item_id]["price"] * qty
        total_items += qty
        if menu[item_id]["prep_mins"] > longest_prep:
            longest_prep = menu[item_id]["prep_mins"]
        item_parts.append(f"{item_id}:{qty}")

    print(f"\nCart Summary -> Items: {total_items} | Total: Rs {total_price} | Max Prep: {longest_prep} mins")

    # Ask pickup time and assign slot
    while True:
        wanted = input("Enter desired pickup time in 24-hr HH:MM (e.g., 13:00): ").strip()
        if is_valid_time(wanted):
            wanted = datetime.strptime(wanted, "%H:%M").strftime("%H:%M")
            break
        print("Error: invalid time format. Use HH:MM (e.g., 11:30 or 14:10).")

    slot = assign_slot(orders, spot, wanted, total_items)
    if slot is None:
        print(f"Error: no free slot found (max {SLOT_CAPACITY} items per slot). Try another time or smaller cart.")
        return

    order_id = 1
    for o in orders:
        if o.order_id >= order_id:
            order_id = o.order_id + 1

    cook_start = calculate_cook_start(slot, longest_prep)
    new_order = Order(
        order_id=order_id,
        student_id=student.get_id(),
        spot=spot,
        items=";".join(item_parts),
        item_count=total_items,
        total=total_price,
        pickup=slot,
        cook_start=cook_start,
        created=datetime.now().strftime("%H:%M"),
        status="Awaiting payment"
    )

    if slot != wanted:
        print(f"\nNote: {wanted} was full, so your order was moved to {slot}.")
    print(f"Assigned Pickup: {slot} | Kitchen Cook Start: {cook_start}")

    # Verify payment before saving to orders.csv
    if collect_payment(new_order, orders, spots):
        orders.append(new_order)
        save_orders(orders)
        print(f"\nOrder #{order_id} confirmed and saved to {ORDERS_FILE}!")
        print(f"Show Order #{order_id} at {spot} at {slot} to collect your food.")


# ==========================================================
# SECTION 6: DECISION TREE RECOMMENDER (EL Activity 5)
# ==========================================================
def recommend_food(menu):
    """Nested decision tree recommending food by break time and budget."""
    print("\n--- BREAK & BUDGET FOOD RECOMMENDER ---")
    budget_str = input("Enter your budget in Rs (e.g., 80): ").strip()
    break_str = input("Enter your free break time in minutes (e.g., 10): ").strip()

    if not budget_str.isdigit() or not break_str.isdigit():
        print("Error: please enter whole numbers for budget and minutes.")
        return

    budget = int(budget_str)
    break_mins = int(break_str)

    if break_mins < 5:
        print("\nDecision -> Break too short (< 5 mins). Grab a ready-made item at the counter.")
        return
    elif budget < 20:
        print("\nDecision -> Budget too low (< Rs 20). Minimum menu price is Rs 20.")
        return
    else:
        max_prep = break_mins - 2  # Keep 2 mins buffer to walk and collect
        if break_mins <= 8:
            category = "Quick Bite / Beverage (Fast Prep)"
            min_price = 0
        else:
            if budget >= 80:
                category = "Full Meal / Filling Snack"
                min_price = 60
            else:
                category = "Value Budget Snack"
                min_price = 0

    matches = []
    for item_id, info in menu.items():
        if info["prep_mins"] <= max_prep and min_price <= info["price"] <= budget:
            matches.append((item_id, info))

    print(f"\nDecision -> {category} (Prep <= {max_prep} mins, Budget <= Rs {budget})")
    if len(matches) == 0:
        print("No exact matches found. Try increasing your budget or break time slightly.")
        return

    print(f"\nTop suggestions ({len(matches)} items fit your break):")
    print(f"{'ID':<6} {'Spot':<17} {'Item Name':<32} {'Price':>6}  {'Prep':>6}")
    print("-" * 72)
    for item_id, info in matches[:10]:
        print(f"{item_id:<6} {info['spot']:<17} {info['name']:<32} Rs {info['price']:<3}  {info['prep_mins']:>2} min")


# ==========================================================
# SECTION 7: SALES SUMMARY & CHART (EL Activity 7)
# ==========================================================
def show_report_and_chart(orders, menu):
    """Summarize confirmed orders (revenue, busiest slot, top items) and draw bar chart."""
    revenue_by_spot = {}
    orders_by_slot = {}
    item_counts = {}
    valid_statuses = ("Confirmed", "Paid")

    for o in orders:
        if o.status in valid_statuses:
            revenue_by_spot[o.spot] = revenue_by_spot.get(o.spot, 0) + o.total
            orders_by_slot[o.pickup] = orders_by_slot.get(o.pickup, 0) + 1
            for pair in o.items.split(";"):
                if ":" in pair:
                    item_id, qty = pair.split(":")
                    item_counts[item_id] = item_counts.get(item_id, 0) + int(qty)

    print("\n================ BREAKBITE SALES SUMMARY ================")
    if len(revenue_by_spot) == 0:
        print("No confirmed orders yet. Place and verify at least one order first.")
        return

    print(f"\n{'Food Spot':<22} {'Total Revenue':>14}")
    print("-" * 38)
    for spot, rev in revenue_by_spot.items():
        print(f"{spot:<22} {'Rs ' + str(rev):>14}")

    busiest_slot = ""
    max_count = 0
    for slot, count in orders_by_slot.items():
        if count > max_count:
            max_count = count
            busiest_slot = slot
    print(f"\nBusiest Pickup Slot: {busiest_slot} ({max_count} orders)")

    print("\nTop Ordered Items:")
    for item_id, qty in item_counts.items():
        name = menu[item_id]["name"] if item_id in menu else item_id
        print(f"  - {name} ({item_id}): {qty} sold")

    # Generate Bar Chart for EL Activity 7
    try:
        import matplotlib.pyplot as plt

        plt.figure(figsize=(8, 4))
        plt.bar(list(revenue_by_spot.keys()), list(revenue_by_spot.values()))
        plt.title("BreakBite - Revenue by Campus Food Spot")
        plt.xlabel("Food Spot")
        plt.ylabel("Revenue (Rs)")
        plt.tight_layout()
        plt.savefig("revenue_chart.png")
        print("\nChart saved as 'revenue_chart.png' and opening on screen...")
        plt.show()
    except ImportError:
        print("\nNote: Run 'pip install matplotlib' to generate the bar chart.")


# ==========================================================
# SECTION 8: STARTUP BANNER & MAIN LOOP
# ==========================================================
def main():
    menu = load_menu()
    spots = load_spots()
    orders = load_orders()
    spot_names = list(spots.keys())

    print("\n" + "=" * 44)
    print("              B R E A K B I T E")
    print("     Order in class. Eat in your break.")
    print("=" * 44)
    print(f"Loaded {len(spots)} food spots and {len(menu)} menu items.")

    # Step 1: Student enters College Roll Number directly
    while True:
        roll_no = input("\nEnter your Roll Number (e.g., S26CSEU3103): ").strip().upper()
        if re.fullmatch(r"[SE]\d{2}[A-Z]{3,4}\d{4}", roll_no):
            break
        print("Error: invalid Roll Number format. Example: S26CSEU3103")

    student = Student(roll_no)
    print(f"Welcome, {student.get_id()} ({student.role()})!")

    # Step 2: Immediately show food spots (+ Recommender & Summary Chart)
    rec_option = len(spot_names) + 1
    rep_option = len(spot_names) + 2

    while True:
        print("\n--- CHOOSE A FOOD SPOT ---")
        for i in range(len(spot_names)):
            print(f"{i + 1}. {spot_names[i]}")
        print("-" * 34)
        print(f"{rec_option}. Break & Budget Food Recommender")
        print(f"{rep_option}. View Sales Summary & Chart")
        print("0. Exit")

        choice = input("Enter your choice: ").strip()

        if choice == "0":
            save_orders(orders)
            print("Thank you for using BreakBite!")
            break
        elif choice.isdigit() and 1 <= int(choice) <= len(spot_names):
            chosen_spot = spot_names[int(choice) - 1]
            order_from_spot(student, chosen_spot, menu, spots, orders)
        elif choice == str(rec_option):
            recommend_food(menu)
        elif choice == str(rep_option):
            show_report_and_chart(orders, menu)
        else:
            print(f"Error: please choose a number between 0 and {rep_option}.")


if __name__ == "__main__":
    main()