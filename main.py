from tkinter import *
from tkinter import messagebox

# ====== LOGIN WINDOW ======
window = Tk()
window.title("Login System")

# Safe fullscreen
try:
    window.state("zoomed")
except:
    window.geometry("1200x700")

window.config(bg="#0f3460")

# Title
title = Label(window, text="STUDENT MANAGEMENT LOGIN",
              font=("Segoe UI", 32, "bold"),
              bg="#0f3460", fg="white")
title.place(relx=0.5, y=80, anchor="center")

# Login Frame
loginFrame = Frame(window, bg="white")
loginFrame.place(relx=0.5, rely=0.5, anchor=CENTER, width=400, height=350)

heading = Label(loginFrame, text="Welcome Back",
                font=("Segoe UI", 20, "bold"),
                bg="white", fg="#0f3460")
heading.place(x=110, y=20)

# Username
Label(loginFrame, text="Username",
      font=("Segoe UI", 11, "bold"),
      bg="white").place(x=50, y=90)

usernameEntry = Entry(loginFrame, font=("Segoe UI", 11), bg="#ecf0f1", bd=0)
usernameEntry.place(x=50, y=120, width=300, height=30)

# Password
Label(loginFrame, text="Password",
      font=("Segoe UI", 11, "bold"),
      bg="white").place(x=50, y=160)

passwordEntry = Entry(loginFrame, show="*", font=("Segoe UI", 11), bg="#ecf0f1", bd=0)
passwordEntry.place(x=50, y=190, width=300, height=30)

# Show password
def toggle_password():
    if passwordEntry.cget('show') == '*':
        passwordEntry.config(show="")
        showBtn.config(text="Hide")
    else:
        passwordEntry.config(show="*")
        showBtn.config(text="Show")

showBtn = Button(loginFrame, text="Show", bd=0, bg="white",
                 cursor="hand2", command=toggle_password)
showBtn.place(x=310, y=190)

# ===== OPEN DASHBOARD =====
def open_dashboard():
    window.withdraw()
    try:
        from dashboard import StudentManagementSystem
        app = StudentManagementSystem()
        app.run()
    except Exception as e:
        messagebox.showerror("Error", f"Dashboard failed:\n{e}")
    finally:
        window.deiconify()

# Login Function
def login():
    user = usernameEntry.get().strip()
    pwd = passwordEntry.get()

    if not user or not pwd:
        resultLabel.config(text="⚠ Enter username & password", fg="orange")
        return

    if user == "Abdur" and pwd == "1234":
        resultLabel.config(text="✅ Login Successful", fg="green")
        window.after(300, open_dashboard)
    else:
        resultLabel.config(text="❌ Incorrect Username or Password", fg="red")

# Hover effect
def on_enter(e):
    loginButton['bg'] = "#16213e"

def on_leave(e):
    loginButton['bg'] = "#1a1a2e"

loginButton = Button(loginFrame, text="LOGIN",
                     font=("Segoe UI", 12, "bold"),
                     bg="#1a1a2e", fg="white",
                     bd=0, cursor="hand2",
                     command=login)

loginButton.place(x=140, y=250, width=120, height=40)
loginButton.bind("<Enter>", on_enter)
loginButton.bind("<Leave>", on_leave)

resultLabel = Label(loginFrame, text="", bg="white", font=("Segoe UI", 11))
resultLabel.place(x=90, y=300)

# Enter key support
window.bind("<Return>", lambda e: login())

window.mainloop()