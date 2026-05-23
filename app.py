import streamlit as st
import pandas as pd
import os

# =========================
# PAGE CONFIG
# =========================
st.set_page_config(
    page_title="Library Dashboard",
    page_icon="📚",
    layout="wide"
)

# =========================
# LOGIN SYSTEM
# =========================
USERS = {
    "admin": {"password": "admin123", "role": "admin"},
    "user": {"password": "user123", "role": "user"}
}

if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.user = None


def login():
    st.title("🔐 Library Login")

    username = st.text_input("Username")
    password = st.text_input("Password", type="password")

    if st.button("Login"):
        if username in USERS and USERS[username]["password"] == password:
            st.session_state.logged_in = True
            st.session_state.user = {
                "name": username,
                "role": USERS[username]["role"]
            }
            st.rerun()
        else:
            st.error("Invalid credentials")


if not st.session_state.logged_in:
    login()
    st.stop()


# =========================
# HEADER
# =========================
st.title("📚 Library Management Dashboard")

st.sidebar.success(
    f"Logged in as: {st.session_state.user['name']} "
    f"({st.session_state.user['role']})"
)

if st.sidebar.button("Logout"):
    st.session_state.logged_in = False
    st.rerun()

is_admin = st.session_state.user["role"] == "admin"

FILE = "library_data.xlsx"


# =========================
# CLASSES
# =========================
class Book:
    def __init__(self, book_id, title, author, quantity):
        self.book_id = book_id
        self.title = title
        self.author = author
        self.quantity = quantity

    def check_availability(self):
        return self.quantity > 0

    def update_quantity(self, q):
        self.quantity += q


class User:
    def __init__(self, user_id, name):
        self.user_id = user_id
        self.name = name
        self.borrowed_books = []

    def borrow_book(self, book):
        if book.check_availability() and book not in self.borrowed_books:
            self.borrowed_books.append(book)
            book.update_quantity(-1)
            return "Book borrowed successfully"
        return "Not available or already borrowed"

    def return_book(self, book):
        if book in self.borrowed_books:
            self.borrowed_books.remove(book)
            book.update_quantity(1)
            return "Book returned successfully"
        return "Book not borrowed"


class Library:
    def __init__(self):
        self.books = []
        self.users = []

    # ---------- BOOK ----------
    def add_book(self, book):
        self.books.append(book)

    def search_book(self, title):
        return [b for b in self.books if title.lower() in b.title.lower()]

    # ---------- USER ----------
    def add_user(self, user):
        self.users.append(user)

    # ---------- SAVE ----------
    def save(self):
        books = [{
            "Book ID": b.book_id,
            "Title": b.title,
            "Author": b.author,
            "Quantity": b.quantity
        } for b in self.books]

        users = [{
            "User ID": u.user_id,
            "Name": u.name
        } for u in self.users]

        borrowed = []
        for u in self.users:
            for b in u.borrowed_books:
                borrowed.append({
                    "User ID": u.user_id,
                    "Book ID": b.book_id
                })

        with pd.ExcelWriter(FILE, engine="openpyxl") as writer:
            pd.DataFrame(books).to_excel(writer, sheet_name="Books", index=False)
            pd.DataFrame(users).to_excel(writer, sheet_name="Users", index=False)
            pd.DataFrame(borrowed).to_excel(writer, sheet_name="Borrowed", index=False)

    # ---------- LOAD ----------
    def load(self):
        if not os.path.exists(FILE):
            return

        xl = pd.ExcelFile(FILE)

        if "Books" in xl.sheet_names:
            df = pd.read_excel(xl, "Books")
            for _, r in df.iterrows():
                self.books.append(Book(r["Book ID"], r["Title"], r["Author"], r["Quantity"]))

        if "Users" in xl.sheet_names:
            df = pd.read_excel(xl, "Users")
            for _, r in df.iterrows():
                self.users.append(User(r["User ID"], r["Name"]))

        if "Borrowed" in xl.sheet_names:
            df = pd.read_excel(xl, "Borrowed")

            for _, r in df.iterrows():
                user = next((u for u in self.users if u.user_id == r["User ID"]), None)
                book = next((b for b in self.books if b.book_id == r["Book ID"]), None)
                if user and book:
                    user.borrowed_books.append(book)


# =========================
# INIT
# =========================
library = Library()
library.load()


# =========================
# SIDEBAR MENU
# =========================
menu = st.sidebar.selectbox(
    "Menu",
    [
        "Dashboard",
        "Books",
        "Search Book",
        "Borrow Book",
        "Return Book",
        "Borrowed Books",
        "Add Book",
        "Add User",
        "Delete Book",
        "Delete User"
    ]
)


# =========================
# DASHBOARD
# =========================
if menu == "Dashboard":
    col1, col2, col3 = st.columns(3)

    col1.metric("Total Books", len(library.books))
    col2.metric("Total Users", len(library.users))

    borrowed_count = sum(len(u.borrowed_books) for u in library.users)
    col3.metric("Borrowed Books", borrowed_count)


# =========================
# BOOKS TABLE
# =========================
elif menu == "Books":
    st.subheader("📚 Books")

    df = pd.DataFrame([{
        "ID": b.book_id,
        "Title": b.title,
        "Author": b.author,
        "Quantity": b.quantity
    } for b in library.books])

    st.dataframe(df, use_container_width=True)


# =========================
# SEARCH
# =========================
elif menu == "Search Book":
    st.subheader("🔍 Search Book")

    title = st.text_input("Enter title")

    if st.button("Search"):
        res = library.search_book(title)

        if res:
            st.dataframe(pd.DataFrame([{
                "Title": b.title,
                "Author": b.author,
                "Qty": b.quantity
            } for b in res]))
        else:
            st.warning("No books found")


# =========================
# ADD BOOK
# =========================
elif menu == "Add Book" and is_admin:
    st.subheader("➕ Add Book")

    book_id = st.number_input("Book ID", min_value=1)
    title = st.text_input("Title")
    author = st.text_input("Author")
    qty = st.number_input("Quantity", min_value=1)

    if st.button("Add Book"):
        if any(b.book_id == book_id for b in library.books):
            st.error("Book already exists")
        else:
            library.add_book(Book(book_id, title, author, qty))
            library.save()
            st.success("Book added")
            st.rerun()


# =========================
# ADD USER
# =========================
elif menu == "Add User" and is_admin:
    st.subheader("➕ Add User")

    user_id = st.number_input("User ID", min_value=1)
    name = st.text_input("Name")

    if st.button("Add User"):
        if any(u.user_id == user_id for u in library.users):
            st.error("User already exists")
        else:
            library.add_user(User(user_id, name))
            library.save()
            st.success("User added")
            st.rerun()


# =========================
# BORROW
# =========================
elif menu == "Borrow Book":
    st.subheader("📥 Borrow Book")

    user_id = st.number_input("User ID", min_value=1)
    book_id = st.number_input("Book ID", min_value=1)

    if st.button("Borrow"):
        user = next((u for u in library.users if u.user_id == user_id), None)
        book = next((b for b in library.books if b.book_id == book_id), None)

        if user and book:
            msg = user.borrow_book(book)
            library.save()
            st.success(msg)
            st.rerun()
        else:
            st.error("Invalid data")


# =========================
# RETURN
# =========================
elif menu == "Return Book":
    st.subheader("📤 Return Book")

    user_id = st.number_input("User ID", min_value=1)
    book_id = st.number_input("Book ID", min_value=1)

    if st.button("Return"):
        user = next((u for u in library.users if u.user_id == user_id), None)
        book = next((b for b in library.books if b.book_id == book_id), None)

        if user and book:
            msg = user.return_book(book)
            library.save()
            st.success(msg)
            st.rerun()
        else:
            st.error("Invalid data")


# =========================
# BORROWED
# =========================
elif menu == "Borrowed Books":
    st.subheader("📖 Borrowed Books")

    data = []
    for u in library.users:
        for b in u.borrowed_books:
            data.append({
                "User": u.name,
                "Book": b.title
            })

    st.dataframe(pd.DataFrame(data), use_container_width=True)


# =========================
# DELETE BOOK
# =========================
elif menu == "Delete Book" and is_admin:
    st.subheader("🗑️ Delete Book")

    book_id = st.number_input("Book ID", min_value=1)

    if st.button("Delete"):
        library.books = [b for b in library.books if b.book_id != book_id]
        library.save()
        st.success("Book deleted")
        st.rerun()


# =========================
# DELETE USER
# =========================
elif menu == "Delete User" and is_admin:
    st.subheader("🗑️ Delete User")

    user_id = st.number_input("User ID", min_value=1)

    if st.button("Delete"):
        library.users = [u for u in library.users if u.user_id != user_id]
        library.save()
        st.success("User deleted")
        st.rerun()