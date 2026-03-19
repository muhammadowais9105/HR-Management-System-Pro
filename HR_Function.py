import os
import tkinter as tk
from tkinter import ttk
from openpyxl import Workbook
from openpyxl import load_workbook
from tkinter import messagebox , filedialog
from tkinter import scrolledtext
from docx import Document
import smtplib
import mimetypes
from email.message import EmailMessage

def Email_Gui(R_frame, report):
    
    def send_email():
            SENDER_EMAIL = "owaisenterprise9105@gmail.com" 
            APP_PASSWORD = "chjk repr qafp ckuq" 

            recipient = rec_entry.get()
            subject = sub_entry.get()
            body = body_text.get("1.0",tk.END) 
            
            msg = EmailMessage()
            msg.set_content(body)
            msg['Subject'] = subject
            msg['From'] = SENDER_EMAIL
            msg['To'] = recipient

            try:
                with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
                    server.login(SENDER_EMAIL, APP_PASSWORD)
                    server.send_message(msg)
                    messagebox.showinfo("Success", "Email and Attachment sent!")
                    email_frame.destroy()
            except Exception as e:
                messagebox.showerror("Error", f"Failed: {e}")
#frame
    for widget in R_frame.winfo_children():
            widget.destroy()

    email_frame = tk.Frame(R_frame, bg="white")
    email_frame.pack(expand=True, fill="both")
    email_frame.tkraise()

    tk.Label(email_frame, text="To:").pack(pady=(20, 5))
    rec_entry = tk.Entry(email_frame, width=45)
    rec_entry.pack(pady=5)

    tk.Label(email_frame, text="Subject:").pack(pady=5)
    sub_entry = tk.Entry(email_frame, width=45)
    sub_entry.pack(pady=5)

    tk.Label(email_frame, text="Message:").pack(pady=5)
    body_text = tk.Text(email_frame, height=8, width=45)
    body_text.pack(pady=5)
    body_text.insert("1.0", report)
    
    tk.Button(email_frame, text=" Send Email", command=send_email, bg="green", fg="white", height=2).pack(pady=10)

#Report set frames:
def Gen(R_frame):
    for widget in R_frame.winfo_children():
            widget.destroy()
    Rep_frame = tk.Frame(R_frame,bg="white")
    Rep_frame.pack(expand=True)
    Rep_frame.tkraise()
#Additing
    lbln = tk.Label(Rep_frame, text="Owais Enterprize", font=("Arial", 18, "bold"), bg="white")
    lbln.pack(padx=3, pady=3)
    tk.Label(Rep_frame, text="Employee ID", font=("Arial", 18,"bold")).pack(pady=20)
    tk.Label(Rep_frame,text="Enter Employee ID").pack(pady=20)
    srch_id=tk.Entry(Rep_frame)
    srch_id.pack()
    
    def generate_report(Rpt_frame):
        if not os.path.exists("HR_job.xlsx"):
            messagebox.showinfo("No Data Found", "No Data Found")
            return

        wb = load_workbook('HR_job.xlsx')

        sheet = "Performance"
        sheet2 = "Decision"

        if sheet not in wb.sheetnames or sheet2 not in wb.sheetnames:
            messagebox.showinfo("No Data Found", "No Data Found")
            return

        ws = wb[sheet]
        ws1 = wb[sheet2]

        data = list(ws.iter_rows(values_only=True))
        headers = data[0]
        rows = data[1:]
        emp = srch_id.get()

        if not emp.isdigit():
                messagebox.showerror("Error", "Please enter a numeric ID.")
                return
            
        emp_id = int(emp)         
        doc = Document()

        for row in rows:
            if row[0] == emp_id:
                employ_id    = row[0]  
                name        = row[1]
                contact     = row[2]
                education   = row[3]
                py      = row[4]   
                cp      = row[5]   
                fin      = row[6]  
                aud      = row[7]   
                PS      = row[8]   
                ILL      = row[9]   
                TL      = row[10]  
                DM      = row[11]  
                experience  = row[12]  

                dec_data = list(ws1.iter_rows(values_only=True))
                for dec_row in dec_data[1:]:
                    if str(dec_row[0]) == str(emp):
                        final_decision = dec_row[6]
                        break       

                if py == 1:
                    skl_1 = "You have knowledge of Python"
                    skill = skl_1
                elif cp == 1:
                    skl_2 = "You have knowledge of C++"
                    skill = skl_2
                elif fin == 1:
                    skl_3 = "You have knowledge of Finance"
                    skill = skl_3
                elif aud == 1:
                    skl_4 = "You have knowledge of Auditing"
                    skill = skl_4
                elif PS == 1:
                    skl_5 = "You have knowledge of Photoshop"
                    skill = skl_5
                elif ILL == 1:
                    skl_6 = "You have knowledge of Illustrator"
                    skill = skl_6
                elif TL == 1:
                    skl_7 = "You have knowledge of Team Leadership"
                    skill = skl_7
                elif DM == 1:
                    skl_8 = "You have knowledge of Decision Making"
                    skill = skl_8
               
                rep= (f"\t\t HR MANAGEMENT SYSTEM — EMPLOYEE REPORT \n\n "  
                  f"\t\t Individual Performance & Decision Report \n" 
                  f"\t\tGENERATED BY    : HR Management System v1.0 \n \n"   
                  f"\t\t\tPERSONAL INFORMATION \n "   
                  f"Employee ID     : {employ_id}\n"
                  f"Full Name       : {name}\n"
                  f"Education       : {education}\n"
                  f"Experience      : {experience} Year \n\n"

                  f"\t\t\tSKILLS & TECHNICAL EXPERTISE \n"     
                  f" {skill}\n"
                  

                  f"PERFORMANCE SUMMARY\n"
                  f"An in-depth review of {name}'s professional profile indicates a strong \n"
                  f"academic background with a {education} degree. Over the course of \n"
                  f"{experience} year(s) in the industry, the candidate has demonstrated \n"
                  f"commendable technical proficiency and adaptability. \n\n"
                
                  f"Based on current operational standards and peer feedback, their \n"
                  f"overall contribution to the organization is marked by consistent \n"
                  f"reliability and professional growth.\n\n"

                  f"FINAL DECISION\n"
                  f"Their performance evaluation indicates: ( decision).")

                doc.add_paragraph(rep)
                doc.add_paragraph("-" * 30)
                doc.save('HR_job.docx')

                for widget in Rpt_frame.winfo_children():
                            widget.destroy()

                GRep_frame = tk.Frame(Rpt_frame, bg="white")
                GRep_frame.pack(expand=True, fill="both")
                GRep_frame.tkraise()

                view = scrolledtext.ScrolledText(GRep_frame, width=70, height=15, wrap=tk.WORD)
                view.pack(expand=True, fill="both", padx=5, pady=5)
                view.delete("1.0", tk.END)
                view.insert("end", rep + "\n")

                btn = tk.Button(GRep_frame, text="Send By Email", command = lambda :Email_Gui(Rpt_frame, rep))
                btn.pack(pady=5)

                messagebox.showinfo("Success", "Report Generated Successfully!")
                Rep_frame.destroy()
                return   
        else:
            messagebox.showinfo("Sorry", "Record not Found")

    tk.Button(Rep_frame,text="Generate",command= lambda :generate_report(R_frame)).pack(pady=5)

def perf_dec(R_frame): 
    for widget in R_frame.winfo_children():
            widget.destroy()

    Dec_frame = tk.Frame(R_frame)
    Dec_frame.pack()
    Dec_frame.tkraise()

    lbln = tk.Label(Dec_frame, text="Owais Enterprize", font=("Arial", 12, "bold"))
    lbln.grid(columnspan=2, padx=3, pady=3)
    
    lblempid = tk.Label(Dec_frame, text="Employee ID:", anchor="w")
    lblempid.grid(column=0, row=1, padx=20, pady=18,sticky="w")
    EntID = tk.Entry(Dec_frame)
    EntID.grid(column=1, row=1, padx=20, pady=18,sticky="w")

    lblname = tk.Label(Dec_frame, text="Name:", anchor="w")
    lblname.grid(column=0, row=2, padx=20, pady=18,sticky="w")
    EntName = tk.Entry(Dec_frame)
    EntName.grid(column=1, row=2, padx=20, pady=18,sticky="w")

    lblatt = tk.Label(Dec_frame, text="Attendance Marks: \n show mark in percentage \n (1 to 100):", justify="left", anchor="w")
    lblatt.grid(column=0, row=3, padx=20, pady=18,sticky="w")
    EntAtt = tk.Entry(Dec_frame)
    EntAtt.grid(column=1, row=3, padx=20, pady=18,sticky="w")

    lblgiven = tk.Label(Dec_frame, text="Tasks Given:", anchor="w")
    lblgiven.grid(column=0, row=4, padx=20, pady=18,sticky="w")
    EntGiven = tk.Entry(Dec_frame)
    EntGiven.grid(column=1, row=4, padx=20, pady=18,sticky="w")

    lbldone = tk.Label(Dec_frame, text="Task Done:", anchor="w")
    lbldone.grid(column=0, row=5, padx=20, pady=18,sticky="w")
    EntDone = tk.Entry(Dec_frame)
    EntDone.grid(column=1, row=5, padx=20, pady=18,sticky="w")

    lblbeh=tk.Label(Dec_frame,text="Behavior Marks \n mark between 1 to 10", justify="left", anchor="w")
    lblbeh.grid(column=0, row=6, padx=20, pady=18,sticky="w")
    EntBeh=tk.Entry(Dec_frame)
    EntBeh.grid(column=1, row=6, padx=20, pady=18,sticky="w")

    def calculate():
        if not EntAtt.get().isdigit():
            messagebox.showinfo("Error","You have not entered digit number")
            return
        if not EntGiven.get().isdigit():
            messagebox.showinfo("Error","You have not entered digit number")
            return
        if not EntDone.get().isdigit():
            messagebox.showinfo("Error","You have not entered digit number")
            return
        if not EntBeh.get().isdigit():
            messagebox.showinfo("Error","You have not entered digit number")
            return
        
        emp_id = EntID.get()
        name = EntName.get()
        attendance = int(EntAtt.get())
        given = int(EntGiven.get())
        done = int(EntDone.get())
        behavior = int(EntBeh.get())

        if attendance >100:
            messagebox.showinfo("Error","please show attendance under hundrade %")
            return         
        if done > given :
            messagebox.showinfo("Error","you enter invalid done")
            return
        if behavior > 10:
            messagebox.showinfo("Error","mark behaviour from 0 to 10")
            return       
        if given == 0:
            messagebox.showinfo("Error", "Tasks Given cannot be zero")
            return

        task = done * 100 / given
        behav = behavior * 100 / 10
        avg = (attendance + task + behav) / 3
        if avg >= 85:
            decision="Promotion Recommended"
        elif avg >= 60:
            decision="Continue Working"
        elif avg >= 40:
            decision="Warning Needed"
        else:
            decision="Removal Recommended"

        if os.path.exists("HR_job.xlsx"):
            wb = load_workbook("HR_job.xlsx")
        else:
            wb = Workbook()

        if "Decision" not in wb.sheetnames:
            ws = wb.create_sheet("Decision")
            ws.append(["Emp_ID","Name", "Attendance", "Tasks Given", "Tasks Done", "Behavior", "Decision"])
        else:
            ws = wb["Decision"]
                        
        ws.append([emp_id, name, attendance, given, done, behavior, decision])

        wb.save("HR_job.xlsx")
        messagebox.showinfo("Decision", decision)
        Dec_frame.destroy()

    tk.Button(Dec_frame,text="Submitted",command=calculate).grid(column=1,row=7,padx=20,pady=10)
    tk.Button(Dec_frame,text="Back",command=Dec_frame.destroy).grid(column=0,row=7,padx=20,pady=10)

def view_all_worker(R_frame):
    if not os.path.exists("HR_job.xlsx"):
        messagebox.showinfo("No Data Found", "No Data Found")
        return
    wb = load_workbook('HR_job.xlsx')
    if "Performance" not in wb.sheetnames:
        messagebox.showinfo("No Data Found", "No Data Found")
        return
    ws = wb["Performance"]
    data = list(ws.iter_rows(values_only=True))
    if not data or len(data) < 2:
        messagebox.showinfo("No Data Found", "No Data Found")
        return
    
    for widget in R_frame.winfo_children():
            widget.destroy()

    viewall_frame = tk.Frame(R_frame, bg="white")
    viewall_frame.pack(expand=True, fill="both")
    viewall_frame.tkraise()
    headers = data[0]
    view = ttk.Treeview(viewall_frame, show="headings")

    view["columns"] = headers
    view.pack(expand=True, fill="both")

    for col in headers:
        view.heading(col, text=col)
        view.column(col, width=100, anchor="center")
    for row in data[1:]:
        view.insert("", "end", values=row)

def job_creation(frame): 
    for widget in frame.winfo_children():
            widget.destroy()

    job_crtFrm = tk.Frame(frame)
    job_crtFrm.pack()
    job_crtFrm.tkraise()
             
    def Sub1():
        if not EntEXP.get().isdigit():  
            messagebox.showinfo("Error", "You have not entered digit number")
            return
        
        if chek1.get() == 1 and not Entvac1.get().isdigit():  
            messagebox.showinfo("Error", "Please Enter number of vacancies for python")
            return
        if chek2.get() == 1 and not Entvac2.get().isdigit():  
            messagebox.showinfo("Error", "Please Enter number of vacancies for C++")
            return
        if chek3.get() == 1 and not Entvac3.get().isdigit():  
            messagebox.showinfo("Error", "Please Enter number of vacancies for Finance")
            return
        if chek4.get() == 1 and not Entvac4.get().isdigit():  
            messagebox.showinfo("Error", "Please Enter number of vacancies for Auditing")
            return
        if chek5.get() == 1 and not Entvac5.get().isdigit():  
            messagebox.showinfo("Error", "Please Enter number of vacancies for Photoshop")
            return
        if chek6.get() == 1 and not Entvac6.get().isdigit():  
            messagebox.showinfo("Error", "Please Enter number of vacancies for Illustrator")
            return
        if chek7.get() == 1 and not Entvac7.get().isdigit():  
            messagebox.showinfo("Error", "Please Enter number of vacancies for Team Leadership")
            return
        if chek8.get() == 1 and not Entvac8.get().isdigit():  
            messagebox.showinfo("Error", "Please Enter number of vacancies for Decision Making")
            return

        Job_Title = Entt.get()
        Qualification = EntQ.get()
        Experience_Year = EntEXP.get()
        py  = chek1.get()               
        cp  = chek2.get()      
        fin = chek3.get()     
        aud = chek4.get()
        PS  = chek5.get()
        ILL = chek6.get()
        TL  = chek7.get()
        DM  = chek8.get()
        pvac = Entvac1.get()
        cpvac = Entvac2.get()
        finvac = Entvac3.get()
        audvac = Entvac4.get()
        PSvac = Entvac5.get()
        ILLvac = Entvac6.get()
        TLvac = Entvac7.get()
        DMvac = Entvac8.get()

        if py == 1 or cp == 1 or fin == 1 or aud == 1 or PS == 1 or ILL == 1 or TL == 1 or DM == 1:
       
            sheet = "Job_Create"
            if os.path.exists("HR_job.xlsx"):
                wb = load_workbook("HR_job.xlsx")
            else:
                wb = Workbook()
                if "Sheet" in wb.sheetnames:
                    pass        

            if sheet not in wb.sheetnames:
                ws = wb.create_sheet(title="Job_Create")   
                ws.append(["Job Title", "Qualification","Python", "No vac python", "C++", "No vac c++", "Finance", "No vac finance", "Auditing", "No vac auditing", "Photoshop", "No vac photoshop", "Illustrator", "No vac illustrator", "Team Leadership", "No vac team leadership", "Decision Making", "No vac decision making", "Experience/Year"])
            else:
                ws = wb[sheet]
  
            ws.append([Job_Title, Qualification,py,pvac, cp,cpvac, fin,finvac, aud,audvac, PS,PSvac, ILL,ILLvac, TL,TLvac, DM,DMvac, Experience_Year])
            wb.save("HR_job.xlsx")  
            messagebox.showinfo("Selected", "Congratulations You have Updated Record")
            job_crtFrm.destroy()
        else:
            messagebox.showinfo("You have not Updated", "Please Check it")
            job_crtFrm.destroy()
    lbll=tk.Label(job_crtFrm, text="Owais Enterprize", font=("Arial", 12, "bold"))
    lbll.grid(columnspan=2, padx=3, pady=3)
                
    lblt=tk.Label(job_crtFrm, text="Job Title")
    lblt.grid(column=0, row=1,padx=5, pady=2,sticky="w")
    Entt = tk.Entry(job_crtFrm)
    Entt.grid(column=1, row=1,padx=5, pady=2,sticky="w")

    lblq=tk.Label(job_crtFrm, text="Qualification")
    lblq.grid(column=0, row=2, padx=5, pady=2,sticky="w")
    EntQ = tk.Entry(job_crtFrm)
    EntQ.grid(column=1, row=2 ,padx=5, pady=2,sticky="w")

    lble=tk.Label(job_crtFrm, text="Experience/Year")
    lble.grid(column=0, row=3, padx=5, pady=2,sticky="w")
    EntEXP = tk.Entry(job_crtFrm)
    EntEXP.grid(column=1, row=3, padx=5, pady=2,sticky="w")

#Programming Skills
    lblp=tk.Label(job_crtFrm, text="Programming Skills", font=("Arial", 12, "bold"))
    lblp.grid(columnspan=2, padx=3, pady=3)
    chek1 = tk.IntVar()
    tk.Checkbutton(job_crtFrm, text="number of vacancies for python", variable=chek1).grid(column=0, row=5, padx=5, pady=2,sticky="w")
    chek2 = tk.IntVar()
    
    Entvac1 = tk.Entry(job_crtFrm)
    Entvac1.grid(column=1, row=5, padx=10, pady=1)

    tk.Checkbutton(job_crtFrm, text="number of vacancies for C++", variable=chek2).grid(column=0, row=6, padx=5, pady=2,sticky="w")
    Entvac2 = tk.Entry(job_crtFrm)
    Entvac2.grid(column=1, row=6, padx=10, pady=1)

#Finance Skills
    lblf=tk.Label(job_crtFrm, text="Finance Skills", font=("Arial", 12, "bold"))
    lblf.grid(columnspan=2, padx=3, pady=3)
    chek3 = tk.IntVar()
    tk.Checkbutton(job_crtFrm, text="number of vacancies for Finance", variable=chek3).grid(column=0, row=8, padx=5, pady=2,sticky="w")
    chek4 = tk.IntVar()
    
    Entvac3 = tk.Entry(job_crtFrm)
    Entvac3.grid(column=1, row=8, padx=10, pady=1)

    tk.Checkbutton(job_crtFrm, text="number of vacancies for Auditing", variable=chek4).grid(column=0, row=9, padx=5, pady=2,sticky="w")
    Entvac4 = tk.Entry(job_crtFrm)
    Entvac4.grid(column=1, row=9, padx=10, pady=1)

#Design Skills
    lbld=tk.Label(job_crtFrm, text="Design Skills", font=("Arial", 12, "bold"))
    lbld.grid(columnspan=2, padx=3, pady=3)
    chek5 = tk.IntVar()
    tk.Checkbutton(job_crtFrm, text="number of vacancies for Photoshop", variable=chek5).grid(column=0, row=11, padx=5, pady=2,sticky="w")
    chek6 = tk.IntVar()
    
    Entvac5 = tk.Entry(job_crtFrm)
    Entvac5.grid(column=1, row=11, padx=10, pady=1)

    tk.Checkbutton(job_crtFrm, text="number of vacancies for Illustrator", variable=chek6).grid(column=0, row=12, padx=5, pady=2,sticky="w")
    Entvac6 = tk.Entry(job_crtFrm)
    Entvac6.grid(column=1, row=12, padx=10, pady=1)

#Management Skills
    lblm=tk.Label(job_crtFrm, text="Management Skills", font=("Arial", 12, "bold"))
    lblm.grid(columnspan=2, padx=3, pady=3)
    chek7 = tk.IntVar()
    tk.Checkbutton(job_crtFrm, text="number of vacancies for T.L", variable=chek7).grid(column=0, row=14, padx=5, pady=2,sticky="w")
    chek8 = tk.IntVar()
    
    Entvac7 = tk.Entry(job_crtFrm)
    Entvac7.grid(column=1, row=14, padx=10, pady=1)

    tk.Checkbutton(job_crtFrm, text="number of vacancies for D.M", variable=chek8).grid(column=0, row=15, padx=5, pady=2,sticky="w")
    Entvac8 = tk.Entry(job_crtFrm)
    Entvac8.grid(column=1, row=15, padx=10, pady=1)

    tk.Button(job_crtFrm, text="Submitted", command=Sub1).grid(column=1, row=16, padx=20, pady=2)
    tk.Button(job_crtFrm, text="Back", command=job_crtFrm.destroy).grid(column=0, row=16, padx=20, pady=2)

def main_menu(menu_frame, main_frame):
    for widget in menu_frame.winfo_children():
        widget.destroy()

    title_lbl = tk.Label(menu_frame, text="MENU", font=("Arial", 16, "bold"), bg="lightblue")
    title_lbl.pack(pady=10)

    admin_btn = tk.Button(menu_frame, text="Admin Login", font=("Arial", 12), width=15, bg="white", command=lambda :admin_login(menu_frame,main_frame))
    admin_btn.pack(pady=10)

    worker_btn = tk.Button(menu_frame, text="Worker App", font=("Arial", 12), width=15, bg="white", command=lambda :work_app(main_frame))
    worker_btn.pack(pady=10)

    exit_btn = tk.Button(menu_frame, text="Exit", font=("Arial", 12), width=15, command=del_fun)
    exit_btn.pack(pady=10)
    
#logo
    from PIL import Image, ImageTk
    global bg_logo_restore#Restore logo
    bg_logo = Image.open("owais_logo.png")
    bg_logo = bg_logo.resize((250, 250), Image.Resampling.LANCZOS)
    bg_logo_restore = ImageTk.PhotoImage(bg_logo)
    
    logo_label = tk.Label(menu_frame, image=bg_logo_restore, bg="lightblue")
    logo_label.pack(pady=30)


def admin_menu(menu_frame,main_frame):
    for widget in menu_frame.winfo_children():
            widget.destroy()

    admin_frame = tk.Frame(menu_frame,bg="lightblue", width=200)
    admin_frame.pack()
    admin_frame.tkraise()
    

    tk.Label(admin_frame, text="Admin Menu", font=("Arial", 16, "bold"), bg="lightblue").pack(pady=30)
    tk.Button(admin_frame, text="Create Job", font=("Arial", 12), width=15, bg="lightblue", command=lambda : job_creation(main_frame)).pack(pady=10)
    tk.Button(admin_frame, text="view all worker", font=("Arial", 12), width=15, bg="lightblue", command=lambda : view_all_worker(main_frame)).pack(pady=10)
    tk.Button(admin_frame, text="Decision", font=("Arial", 12), width=15, bg="lightblue", command=lambda :perf_dec(main_frame)).pack(pady=10) # Changed from Performance/Decision
    tk.Button(admin_frame, text="Generate Report", font=("Arial", 12), width=15, bg="lightblue", command=lambda :Gen(main_frame)).pack(pady=10) # Changed from Generate Word Report
    
#Back button
    tk.Button(admin_frame, text="Back", font=("Arial", 12), width=15, bg="lightblue", command=lambda: main_menu(menu_frame, main_frame)).pack(pady=10)


def admin_login(L_frame,R_frame):
    for widget in R_frame.winfo_children():
        widget.destroy()
#Add bg="white"
    login_frame = tk.Frame(R_frame, bg="white")
    login_frame.pack(expand=True)
    login_frame.tkraise()

    lbln = tk.Label(login_frame, text="Owais Enterprize", font=("Arial", 18, "bold"), bg="white")
    lbln.pack(padx=3, pady=3)
    
    tk.Label(login_frame, text="Admin Login", font=("Arial", 18,"bold")).pack(pady=20)
    tk.Label(login_frame,text="Enter Admin Password:").pack(pady=10)
    
    key_entry = tk.Entry(login_frame, show="*")
    key_entry.pack()
    
    def check_pass(L_frame,R_frame):
        key = key_entry.get()

        if key == "1234":
            messagebox.showinfo("Success","Login Successful")
            
            for widget in R_frame.winfo_children():
                widget.destroy()
                
            admin_menu(L_frame,R_frame)
#Image 2:
            from PIL import Image, ImageTk
            global bg_login_img
            bg_img = Image.open("owais_ent.JPEG")
            bg_img = bg_img.resize((500, 300), Image.Resampling.LANCZOS)
            bg_login_img= ImageTk.PhotoImage(bg_img)
            
            welcome_lb1 = tk.Label(R_frame, image=bg_login_img, bg="white")
            welcome_lb1.place(relx=0.5, rely=0.5, anchor="center")
        else:
            messagebox.showerror("Error","Wrong Password")
    tk.Button(login_frame,text="Login",command= lambda : check_pass(L_frame,R_frame)).pack(pady=10)
    
    # tk.Button(login_frame,text="Back",command=lambda: main_menu(L_frame, R_frame)).pack()

def work_app(main_frame):

     
    for widget in main_frame.winfo_children():
            widget.destroy()

    cv_frame = tk.Frame(main_frame)
    cv_frame.pack()
    cv_frame.tkraise()

    def Sub1():
        global emp_id

        if not Entc.get().isdigit():  
            messagebox.showinfo("Error","You have not entered digit number")
            return
        if not EntEXP.get().isdigit(): 
            messagebox.showinfo("Error","You have not entered digit number")
            return

        Name      = Entn.get()
        Contact   = Entc.get()
        Education = EntEd.get()
        Experience = EntEXP.get()
        py  = chek1.get()               
        cp  = chek2.get()      
        fin = chek3.get()     
        aud = chek4.get()
        PS  = chek5.get()
        ILL = chek6.get()
        TL  = chek7.get()
        DM  = chek8.get()  

        sheet = "Performance"
        sheet2= "Job_Create"

        if os.path.exists("HR_job.xlsx"):
            wb_job = load_workbook("HR_job.xlsx")
            if sheet2 in wb_job.sheetnames:
                ws_job = wb_job[sheet2]
                is_selected = False
                for row in ws_job.iter_rows(min_row=2, values_only=True):
                    jobpy  = row[2]
                    jobcp  = row[3]
                    jobfin = row[4]
                    jobaud = row[5]
                    jobPS  = row[6]
                    jobILL = row[7]
                    jobTL  = row[8]
                    jobDM  = row[9]
                       
                    if py == 1 and jobpy == 1:
                        is_selected = True
                    if cp == 1 and jobcp == 1:
                        is_selected = True
                    if fin == 1 and jobfin == 1:
                        is_selected = True
                    if aud == 1 and jobaud == 1:
                        is_selected = True
                    if PS == 1 and jobPS == 1:
                        is_selected = True
                    if ILL == 1 and jobILL == 1:
                        is_selected = True
                    if TL == 1 and jobTL == 1:
                        is_selected = True
                    if DM == 1 and jobDM == 1:
                        is_selected = True
                        
                    if is_selected:     
                        break
                
                if is_selected: 
                    messagebox.showinfo("Selected","Your Skill is Verified")
                else:
                    messagebox.showinfo("Sorry","This Vacancy is not Avaiable")
                    cv_frame.destroy()
                    return

            if not os.path.exists("HR_job.xlsx"):
                wb = Workbook()
            else:
                wb = load_workbook("HR_job.xlsx")
                
            if sheet not in wb.sheetnames:
                ws = wb.create_sheet(title=sheet)
                ws.append(["Emp_ID", "Name", "Contact", "Education","Python", "C++", "Finance", "Auditing","Photoshop", "Illustrator","Team Leadership", "Decision Making", "Experience"])
            else:
                ws = wb[sheet]

            if ws.max_row > 1:
                last_id_value = ws.cell(row=ws.max_row, column=1).value
                if str(last_id_value).isdigit():
                    next_id = int(last_id_value) + 1
                else:
                    next_id = 1
            else:
                next_id = 1

            ws.append([next_id, Name, Contact, Education,py, cp, fin, aud,PS, ILL, TL, DM, Experience])
            wb.save("HR_job.xlsx")

            emp_id = next_id
            
            messagebox.showinfo("Selected", f"Congratulations You are selected")
            cv_frame.destroy()

        else:   
            messagebox.showinfo("Sorry", "There is no vacancy")
            cv_frame.destroy()
           
    
    lbln = tk.Label(cv_frame, text="Owais Enterprize", font=("Arial", 12, "bold"))
    lbln.grid(columnspan=2, padx=5, pady=10)
            
    lbln = tk.Label(cv_frame, text="Name")
    lbln.grid(column=0, row=1,padx=35, pady=6,sticky="w")
    Entn = tk.Entry(cv_frame)
    Entn.grid(column=1, row=1,padx=35, pady=6,sticky="w")

    lblc = tk.Label(cv_frame, text="Contact")
    lblc.grid(column=0, row=2, padx=35, pady=6,sticky="w")
    Entc = tk.Entry(cv_frame)
    Entc.grid(column=1, row=2, padx=35, pady=6,sticky="w")

    lblEd = tk.Label(cv_frame, text="Education")
    lblEd.grid(column=0, row=3, padx=35, pady=6,sticky="w")
    EntEd = tk.Entry(cv_frame)
    EntEd.grid(column=1, row=3, padx=35, pady=6,sticky="w")

    lblEXP = tk.Label(cv_frame, text="Experience")
    lblEXP.grid(column=0, row=4, padx=35, pady=6,sticky="w")
    EntEXP = tk.Entry(cv_frame)
    EntEXP.grid(column=1, row=4,padx=35, pady=6,sticky="w")

# Programming Skills
    lblp=tk.Label(cv_frame, text="Programming Skills", font=("Arial", 12, "bold"))
    lblp.grid(columnspan=2, padx=3, pady=3)
    chek1 = tk.IntVar()
    tk.Checkbutton(cv_frame, text="Python", variable=chek1).grid(column=0, row=6,padx=35, pady=6,sticky="w")
    chek2 = tk.IntVar()
    tk.Checkbutton(cv_frame, text="C++", variable=chek2).grid(column=1, row=6, padx=35, pady=6,sticky="w")

# Finance Skills
    lblf=tk.Label(cv_frame, text="Finance Skills", font=("Arial", 12, "bold"))
    lblf.grid(columnspan=2, padx=3, pady=3)
    chek3 = tk.IntVar()
    tk.Checkbutton(cv_frame, text="Finance", variable=chek3).grid(column=0, row=8,padx=35, pady=6,sticky="w")
    chek4 = tk.IntVar()
    tk.Checkbutton(cv_frame, text="Auditing", variable=chek4).grid(column=1, row=8,padx=35, pady=6,sticky="w")

# Design Skills
    lbld=tk.Label(cv_frame, text="Design Skills", font=("Arial", 12, "bold"))
    lbld.grid(columnspan=2, padx=3, pady=3)
    chek5 = tk.IntVar()
    tk.Checkbutton(cv_frame, text="Photoshop", variable=chek5).grid(column=0, row=10,padx=35, pady=6,sticky="w")
    chek6 = tk.IntVar()
    tk.Checkbutton(cv_frame, text="Illustrator", variable=chek6).grid(column=1, row=10,padx=35, pady=6,sticky="w")

# Management Skills
    lblm=tk.Label(cv_frame, text="Management Skills", font=("Arial", 12, "bold"))
    lblm.grid(columnspan=2, padx=3, pady=3)
    chek7 = tk.IntVar()
    tk.Checkbutton(cv_frame, text="Team Leadership", variable=chek7).grid(column=0, row=12,padx=35, pady=6,sticky="w")
    chek8 = tk.IntVar()
    tk.Checkbutton(cv_frame, text="Decision Making", variable=chek8).grid(column=1, row=12,padx=35, pady=6,sticky="w")

    tk.Button(cv_frame,text="Submitted",command=Sub1).grid(column=1,row=13,padx=20,pady=10)
    tk.Button(cv_frame,text="Back",command=cv_frame.destroy).grid(column=0,row=13,padx=20,pady=10)

def del_fun():
    messagebox.showinfo("Thanks", "Thanks For Using Our Application")
    exit()

def process_admin_login(username, password):
    if password == "1234":
        messagebox.showinfo("Success", "Login Successful")
        admin_menu()
    else:
        messagebox.showerror("Error", "Wrong Password")


