import tkinter as tk
from tkinter import messagebox, filedialog
import smtplib
import mimetypes
from email.message import EmailMessage

# Global variable to store the path of the selected file
attachment_path = ""

def select_file():
    global attachment_path
    attachment_path = filedialog.askopenfilename()
    if attachment_path:
        file_label.config(text=f"Selected: {attachment_path.split('/')[-1]}")

def send_email():
    SENDER_EMAIL = "your.email@gmail.com" 
    APP_PASSWORD = "app_password" # Generated in Google Account

    recipient = rec_entry.get()
    subject = sub_entry.get()
    body = body_text.get("1.0", tk.END)

    msg = EmailMessage()
    msg.set_content(body)
    msg['Subject'] = subject
    msg['From'] = SENDER_EMAIL
    msg['To'] = recipient

    # Process Attachment if it exists
    if attachment_path:
        try:
            with open(attachment_path, 'rb') as f:
                file_data = f.read()
                # Guess file type (e.g., application/pdf)
                ctype, encoding = mimetypes.guess_type(attachment_path)
                if ctype is None or encoding is not None:
                    ctype = 'application/octet-stream'
                maintype, subtype = ctype.split('/', 1)
                
                msg.add_attachment(
                    file_data,
                    maintype=maintype,
                    subtype=subtype,
                    filename=attachment_path.split('/')[-1]
                )
        except Exception as e:
            messagebox.showerror("File Error", f"Could not read file: {e}")
            return

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(SENDER_EMAIL, APP_PASSWORD)
            server.send_message(msg)
            messagebox.showinfo("Success", "Email and Attachment sent!")
            root.destroy()
    except Exception as e:
        messagebox.showerror("Error", f"Failed: {e}")

def Gui():
    # GUI Layout
    root = tk.Tk()
    root.title("Python Emailer with Attachments")

    tk.Label(root, text="To:").pack()
    rec_entry = tk.Entry(root, width=45)
    rec_entry.pack()

    tk.Label(root, text="Subject:").pack()
    sub_entry = tk.Entry(root, width=45)
    sub_entry.pack()

    tk.Label(root, text="Message:").pack()
    body_text = tk.Text(root, height=8, width=45)
    body_text.pack()

    # Attachment UI
    tk.Button(root, text="📎 Atteched File", command=select_file).pack(pady=5)
    file_label = tk.Label(root, text="No file selected", fg="blue")
    file_label.pack()

    tk.Button(root, text="🚀 Send Email", command=send_email, bg="green", fg="white", height=2).pack(pady=10)


