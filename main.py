import pandas as pd
import os

class Book():
    def __init__(self, book_id, title, author, quantity):
        self.book_id = book_id
        self.title = title
        self.author = author
        self.quantity = quantity


    def display_book_info(self):
        print(f"ID: {self.book_id}, Title: {self.title}, Author: {self.author}, Available Quantity: {self.quantity}")


    def check_availability(self):
        return self.quantity > 0


    def update_quantity(self, quantity):
        self.quantity += quantity


class User:
    def __init__(self,user_id, name):
        self.user_id = user_id
        self.name = name
        self.borrowed_books = []


    def borrow_book(self,book):
        if book.check_availability():
            self.borrowed_books.append(book)
            book.update_quantity(-1)
            print(f"{self.name} has borrowed '{book.title}'")
        else:
            print(f"Sorry, '{book.title}' is not available for borrowing.") 


    def return_book(self, book):
        if book in self.borrowed_books:
            self.borrowed_books.remove(book)
            book.update_quantity(1)  # Increase the quantity of the returned book
            print(f"{self.name} has returned '{book.title}'")
        else:
            print(f"{self.name} does not have '{book.title}' borrowed.")


    def view_borrowed_books(self):
        if self.borrowed_books:
            print(f"{self.name}'s Borrowed Books:")
            for book in self.borrowed_books:
                print(f" - {book.title}")
        else:
            print(f"{self.name} has not borrowed any books.")


class Library:
    def __init__(self):
        self.books = []
        self.user = []


    def add_book(self, book):
        self.books.append(book)


    def register_user(self, user):
        if any(curr_user.user_id == user.user_id for curr_user in self.user):
            print("User with the same ID already exists! Try another ID.")
            return
        self.user.append(user)
        print(f"New user {user.name} added successfully!")
    
    
    def search_book_by_title(self,title):
        found_books = [book for book in self.books if title.lower() in book.title.lower()]
        return found_books


    def list_books(self):
        if self.books:
            print("Books in the Library: ")
            for book in self.books:
                book.display_book_info()
        else:
            print("No books available in the library.")


    def add_new_book(self):
        book_id = int(input("Enter book ID: "))
        if any(book.book_id == book_id for book in self.books):
            print("Book with the same ID already exists, please try another ID.")
            return

        title = input("Enter book title: ")
        author = input("Enter author name: ")
        quantity = int(input("Enter the quantity of books: "))

        new_book = Book(book_id, title, author, quantity)
        self.add_book(new_book)
        print("Book added successfully!")
        new_book.display_book_info()


    def save_to_excel(self):
        books_data = []
        users_data = []
        borrowed_data = []

        # Books sheet
        for book in self.books:
            books_data.append({
                "Book ID": book.book_id,
                "Title": book.title,
                "Author": book.author,
                "Quantity": book.quantity
            })

        # Users sheet
        for user in self.user:
            users_data.append({
                "User ID": user.user_id,
                "Name": user.name
            })

        # Borrowed Books sheet
        for user in self.user:
            for book in user.borrowed_books:
                borrowed_data.append({
                    "User ID": user.user_id,
                    "User Name": user.name,
                    "Book ID": book.book_id,
                    "Book Title": book.title
                })

        with pd.ExcelWriter("library_data.xlsx", engine="openpyxl") as writer:
            pd.DataFrame(books_data).to_excel(
                writer,
                sheet_name="Books",
                index=False
            )

            pd.DataFrame(users_data).to_excel(
                writer,
                sheet_name="Users",
                index=False
            )

            pd.DataFrame(borrowed_data).to_excel(
                writer,
                sheet_name="BorrowedBooks",
                index=False
            )

        print("Data saved successfully to library_data.xlsx")


    def load_from_excel(self):
        if not os.path.exists("library_data.xlsx"):
            return

        excel_file = pd.ExcelFile("library_data.xlsx")

        # Load Books
        if "Books" in excel_file.sheet_names:
            books_df = pd.read_excel(excel_file, sheet_name="Books")

            for _, row in books_df.iterrows():
                book = Book(
                    int(row["Book ID"]),
                    row["Title"],
                    row["Author"],
                    int(row["Quantity"])
                )

                self.books.append(book)

        # Load Users
        if "Users" in excel_file.sheet_names:
            users_df = pd.read_excel(excel_file, sheet_name="Users")

            for _, row in users_df.iterrows():
                user = User(
                    int(row["User ID"]),
                    row["Name"]
                )

                self.user.append(user)

        # Load Borrowed Books
        if "BorrowedBooks" in excel_file.sheet_names:
            borrowed_df = pd.read_excel(
                excel_file,
                sheet_name="BorrowedBooks"
            )

            for _, row in borrowed_df.iterrows():

                user = next(
                    (u for u in self.user if u.user_id == row["User ID"]),
                    None
                )

                book = next(
                    (b for b in self.books if b.book_id == row["Book ID"]),
                    None
                )

                if user and book:
                    user.borrowed_books.append(book)


library = Library()
library.load_from_excel()
print("Welcome to Library Management System")

while True:
    print("1. View all books")
    print("2. Add books")
    print("3. Search for a book by title")
    print("4. Borrow a book")
    print("5. Return a book")
    print("6. View borrowed books")
    print("7. Add new User")
    print("8. Exit")

    choice = int(input("Enter your choice: "))

    if choice == 1:
        library.list_books()

    elif choice == 2:
        library.add_new_book()
        library.save_to_excel()

    elif choice == 3:
        title = input("Enter the book title to search: ")
        found_books = library.search_book_by_title(title)
        if found_books:
            for book in found_books:
                book.display_book_info()
        else:
            print(f"No books found with the title {title}.")

    elif choice == 4:
        user_id = int(input("Enter your user ID: "))
        book_id = int(input("Enter the book ID to borrow: "))
        user = next((u for u in library.user if u.user_id == user_id), None)
        book = next((b for b in library.books if b.book_id == book_id), None)
        if user and book:
            user.borrow_book(book)
            library.save_to_excel()
        else: 
            print("Invalid user or book ID.")

    elif choice == 5:
        user_id = int(input("Enter your ID: "))
        book_id = int(input("Enter the book ID to return: "))
        user = next((u for u in library.user if u.user_id == user_id), None)
        book = next((b for b in library.books if b.book_id == book_id), None)
        if user and book:
            user.return_book(book)
            library.save_to_excel()
        else:
            print("Invalid user or book ID.")


    elif choice == 6:
            user_id = int(input("Enter your user ID: "))
            user = next((u for u in library.user if u.user_id == user_id), None)
            if user:
                user.view_borrowed_books()
            else:
                print("Invalid user ID.")


    elif choice == 7:
        id = int(input("Enter User ID: "))
        name = input("Enter user's name: ")
        user = User(id, name)
        library.register_user(user)
        library.save_to_excel()
    
    elif choice == 8:
        print("Exiting the system. Goodbye!")
        break

    else:
        print("Invalid choice, please try again.")

    
