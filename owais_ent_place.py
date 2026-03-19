import tkinter as tk
import HR_Function
from PIL import Image, ImageTk

window = tk.Tk()
window.title("Owais Enterprise - Simple Frames")
window.geometry("600x500")

left_frame = tk.Frame(window, bg="lightblue", width=1000)
left_frame.place(relx=0, rely=0, relwidth=0.3, relheight=1.0)
right_frame = tk.Frame(window, bg="white")
right_frame.place(relx=0.3, rely=0, relwidth=0.7, relheight=1.0)

bg_img = Image.open("owais_ent.JPEG")
bg_img = bg_img.resize((500, 300), Image.Resampling.LANCZOS)
bg_photo = ImageTk.PhotoImage(bg_img)

title_lbl = tk.Label(left_frame, text="MENU", font=("Arial", 16, "bold"), bg="lightblue")
title_lbl.pack(pady=30)

admin_btn = tk.Button(left_frame, text="Admin Login", font=("Arial", 12), width=15, bg="lightblue", command=lambda :HR_Function.admin_login(left_frame,right_frame))
admin_btn.pack(pady=10)

worker_btn = tk.Button(left_frame, text="Worker App", font=("Arial", 12), width=15, bg="lightblue", command=lambda :HR_Function.work_app(right_frame))
worker_btn.pack(pady=10)

exit_btn = tk.Button(left_frame, text="Exit", font=("Arial", 12), width=15, bg="lightblue", command=window.destroy)
exit_btn.pack(pady=10)

#logo
bg_logo = Image.open("owais_logo.png")
bg_logo = bg_logo.resize((250, 250), Image.Resampling.LANCZOS)
bg_logo = ImageTk.PhotoImage(bg_logo)

logo_label = tk.Label(left_frame, image=bg_logo, bg="lightblue")
logo_label.image = bg_logo  
logo_label.pack(pady=30)

welcome_lbl = tk.Label(right_frame, image=bg_photo, bg="white")
welcome_lbl.place(relx=0.5, rely=0.5, anchor="center")

window.mainloop()
