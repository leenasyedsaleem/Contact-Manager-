import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import random
import names
import datetime
import os

# File to store contacts
CONTACTS_FILE = "contacts.xlsx"

# Create file if it doesn't exist
if not os.path.exists(CONTACTS_FILE):
    names_list = [names.get_full_name() for _ in range(100)]
    phones = [f"9{random.randint(100000000, 999999999)}" for _ in range(100)]
    addresses = [f"{random.randint(1, 999)} {random.choice(['Maple', 'Oak', 'Cedar', 'Elm'])} St, {random.choice(['New York', 'Los Angeles', 'Chicago', 'Houston'])}" for _ in range(100)]
    emails = [name.lower().replace(" ", ".") + "@example.com" for name in names_list]
    categories = [random.choice(["Friends", "Work", "Family", "Other"]) for _ in range(100)]
    dates = [datetime.date(random.randint(2020, 2024), random.randint(1, 12), random.randint(1, 28)) for _ in range(100)]
    df = pd.DataFrame({
        "Name": names_list,
        "Phone": phones,
        "Address": addresses,
        "Email": emails,
        "Category": categories,
        "Added Date": dates
    })
    df.to_excel(CONTACTS_FILE, index=False, engine='openpyxl')

def load_contacts():
    try:
        return pd.read_excel(CONTACTS_FILE, engine='openpyxl')
    except Exception:
        return pd.DataFrame(columns=["Name", "Phone", "Address", "Email", "Category", "Added Date"])

def save_contacts(df):
    df.to_excel(CONTACTS_FILE, index=False, engine='openpyxl')

class ContactManagerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Simple Contact Manager")
        self.root.geometry("900x600")
        self.root.configure(bg="#FDF6F0")

        style = ttk.Style()
        style.configure("TButton", padding=6, relief="flat", background="#A0D2DB", font=("Helvetica", 10))
        style.configure("TLabel", background="#FDF6F0", font=("Helvetica", 11))
        style.configure("Treeview", background="#CDA2CA", fieldbackground="#FFFFFF", foreground="#000000")
        style.configure("Treeview.Heading", font=("Helvetica", 10, "bold"))

        self.df = load_contacts()
        print("Loaded contacts:", self.df)  # Debug print to check if contacts are loaded correctly
        self.setup_ui()

    def setup_ui(self):
        title = ttk.Label(self.root, text="📇 Contact Manager", font=("Helvetica", 24, "bold"))
        title.pack(pady=10)

        frame = ttk.Frame(self.root)
        frame.pack(pady=5)

        ttk.Label(frame, text="Name:").grid(row=0, column=0, padx=5)
        self.name_entry = ttk.Entry(frame)
        self.name_entry.grid(row=0, column=1, padx=5)

        ttk.Label(frame, text="Phone:").grid(row=0, column=2, padx=5)
        self.phone_entry = ttk.Entry(frame)
        self.phone_entry.grid(row=0, column=3, padx=5)

        ttk.Label(frame, text="Address:").grid(row=1, column=0, padx=5)
        self.address_entry = ttk.Entry(frame, width=40)
        self.address_entry.grid(row=1, column=1, columnspan=3, padx=5)

        ttk.Label(frame, text="Email:").grid(row=2, column=0, padx=5)
        self.email_entry = ttk.Entry(frame)
        self.email_entry.grid(row=2, column=1, padx=5)

        ttk.Label(frame, text="Category:").grid(row=2, column=2, padx=5)
        self.category_entry = ttk.Entry(frame)
        self.category_entry.grid(row=2, column=3, padx=5)

        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(pady=5)

        ttk.Button(btn_frame, text="Add Contact", command=self.add_contact).grid(row=0, column=0, padx=5)
        ttk.Button(btn_frame, text="Show Contacts", command=self.display_contacts).grid(row=0, column=1, padx=5)
        ttk.Button(btn_frame, text="Search Contact", command=self.search_contact).grid(row=0, column=2, padx=5)
        ttk.Button(btn_frame, text="Delete Selected", command=self.delete_selected).grid(row=0, column=3, padx=5)
        ttk.Button(btn_frame, text="Category Visualization", command=self.open_category_chart).grid(row=0, column=4, padx=5)

        columns = ("Name", "Phone", "Address", "Email", "Category", "Added Date")
        self.tree = ttk.Treeview(self.root, columns=columns, show="headings")
        for col in columns:
            self.tree.heading(col, text=col)
        self.tree.pack(pady=10, fill="both", expand=True)

        self.display_contacts()

    def add_contact(self):
        name = self.name_entry.get().strip()
        phone = self.phone_entry.get().strip()
        address = self.address_entry.get().strip()
        email = self.email_entry.get().strip()
        category = self.category_entry.get().strip()
        added_date = datetime.date.today()

        if name and phone:
            new_entry = pd.DataFrame([[name, phone, address, email, category, added_date]], columns=["Name", "Phone", "Address", "Email", "Category", "Added Date"])
            self.df = pd.concat([self.df, new_entry], ignore_index=True)
            save_contacts(self.df)
            self.clear_fields()
            messagebox.showinfo("Success", "Contact added successfully!")
            self.display_contacts()
        else:
            messagebox.showerror("Error", "Name and Phone are required.")

    def clear_fields(self):
        self.name_entry.delete(0, tk.END)
        self.phone_entry.delete(0, tk.END)
        self.address_entry.delete(0, tk.END)
        self.email_entry.delete(0, tk.END)
        self.category_entry.delete(0, tk.END)

    def display_contacts(self):
        print("Displaying contacts...")  # Debug print to ensure display_contacts is called
        for i in self.tree.get_children():
            self.tree.delete(i)
        for _, row in self.df.iterrows():
            print(row)  # Debug print to check data being inserted
            self.tree.insert("", tk.END, values=(row["Name"], row["Phone"], row["Address"], row.get("Email", ""), row.get("Category", ""), row.get("Added Date", "")))

    def search_contact(self):
        search_term = simpledialog.askstring("Search", "Enter name to search:")
        if not search_term:
            return
        matches = self.df[self.df['Name'].str.contains(search_term, case=False)]
        for i in self.tree.get_children():
            self.tree.delete(i)
        for _, row in matches.iterrows():
            self.tree.insert("", tk.END, values=(row["Name"], row["Phone"], row["Address"], row.get("Email", ""), row.get("Category", ""), row.get("Added Date", "")))

    def delete_selected(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Warning", "No contact selected.")
            return
        for item in selected:
            values = self.tree.item(item, 'values')
            condition = (
                (self.df["Name"] == values[0]) &
                (self.df["Phone"] == values[1]) &
                (self.df["Address"] == values[2])
            )
            self.df = self.df[~condition]
            self.tree.delete(item)
        save_contacts(self.df)
        messagebox.showinfo("Deleted", "Selected contact(s) deleted.")

    def open_category_chart(self):
        # Create a new window for the chart
        chart_window = tk.Toplevel(self.root)
        chart_window.title("Category Visualization")
        chart_window.geometry("400x400")

        # Generate the category chart
        category_counts = self.df['Category'].value_counts()

        # Make the figure 20% smaller
        plt.figure(figsize=(4, 3))  # Adjusted size to be smaller by 20%
        category_counts.plot(kind='bar', color=['#A0D2DB', '#F8A5A5', '#6B8E23', '#FADADD'])
        plt.title('Category Distribution')
        plt.xlabel('Category')
        plt.ylabel('Number of Contacts')

        # Embed the chart in the Tkinter window
        canvas = FigureCanvasTkAgg(plt.gcf(), chart_window)
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        canvas.draw()

if __name__ == "__main__":
    root = tk.Tk()
    app = ContactManagerApp(root)
    root.mainloop()
