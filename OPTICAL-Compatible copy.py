


"""

ITS VERSION 2 OF OPTICAL CODE !
______________________________________________________________________________________________________________________________________________________________________________________

OWNER OF APPLICATION ----> " SHUBH G W "
APPLICATION CREATED DATE -> " 25.10.2022 , V1 "
                            " 25.6.2026 , V2 "
______________________________________________________________________________________________________________________________________________________________________________________


 # THINGS TO DO FOR V3 : TAKE DRIVE & INFO ON PASSWORD ALONG SCREEN 
                       : AUTOMATIC RELAUNCH THE APP AFTER TAKING PASSWORD
                       : HIDE THE TERMINAL AFTER CONVERTING INTO EXE
                       : IMPROVE MESSAGEBOXES & STATUSBAR 
                       : IN EXCEL SHEET ; # laterly : Add names of variables in different colors & fonts 
                       :
                       
"""

# IMPORTING THE MODULES

try :
    import os
    import time
    import pathlib
    from tkinter import *
    import customtkinter as ck
    from openpyxl.workbook import Workbook
    from openpyxl import load_workbook
    import phonenumbers
    from phonenumbers import phonenumberutil
    from PIL import Image, ImageTk
    from openpyxl import Workbook
    import re
    # import pywhatkit - Import it lately 
    import pyautogui 
    from tkinter import messagebox as sms
    from tkinter import filedialog, messagebox, simpledialog
    from tkinter.ttk import Combobox
    import _tkinter
    from _tkinter import TclError

except Exception as module_imp_err :
    sms.showerror("Note",f"Error in importing some modules : {module_imp_err}")

# setting the path in which our program is kept !

rough_path = str(pathlib.Path(__file__).resolve().parent)
shalshed_path = rough_path.split("/")
base_path = str(shalshed_path)[2:-2]

# ==============================================================================================
# RESPONSIVE SCALING HELPER
# ==============================================================================================
# Every screen in this app was originally laid out with .place(x=.., y=..) using pixel values
# designed for one specific canvas size. That's why it looked fine only on the screen it was
# designed on and got stretched / cropped / torn on any other resolution.
#
# Fix: keep every single x, y, width, height and font-size number exactly as the designer chose
# them, but run each one through Scaler() before using it. Scaler compares the REAL screen size
# (found at runtime with winfo_screenwidth / winfo_screenheight) to the "design canvas" size the
# screen was built for, and works out one uniform multiplier ("scale"). Multiplying every pixel
# value by that same scale means the whole screen shrinks or grows together, keeping every
# proportion, alignment and image exactly as designed - just bigger on a big monitor and smaller
# on a small laptop/tablet screen, instead of stretching one axis or spilling off the edge.
# ==============================================================================================

class Scaler:

    def __init__(self, widget, design_width, design_height, min_scale=0.5, max_scale=1.9, screen_margin=0.90):

        screen_w = widget.winfo_screenwidth()
        screen_h = widget.winfo_screenheight()

        # screen_margin leaves a little room for the taskbar / dock / menu bar
        raw_scale = min(screen_w / design_width, (screen_h * screen_margin) / design_height)
        self.scale = max(min_scale, min(raw_scale, max_scale))

        self.design_width = design_width
        self.design_height = design_height

    def p(self, value):
        """Scale any generic pixel value (a position or a size)."""
        return int(round(value * self.scale))

    # readable aliases - all do the exact same thing as p(), they just read better
    # at the call-site depending on whether a value is an x/y position or a w/h size.
    def x(self, value):
        return self.p(value)

    def y(self, value):
        return self.p(value)

    def w(self, value):
        return max(1, self.p(value))

    def h(self, value):
        return max(1, self.p(value))

    def f(self, size):
        """Scale a font size, never letting the text get too small to read."""
        return max(8, self.p(size))

    def window_size(self):
        return self.w(self.design_width), self.h(self.design_height)

    def centered_geometry(self, widget):
        """A 'WxH+X+Y' geometry string that fits the scaled window and centers it on screen."""
        win_w, win_h = self.window_size()
        screen_w = widget.winfo_screenwidth()
        screen_h = widget.winfo_screenheight()
        pos_x = max(0, (screen_w - win_w) // 2)
        pos_y = max(0, (screen_h - win_h) // 2)
        return f"{win_w}x{win_h}+{pos_x}+{pos_y}"


# THIS IS MAIN WORKING SCREEN 

def working_screen():

    global root
    root = ck.CTkToplevel(starting_screen)

    # Design canvas: the widgets on this screen were laid out for a ~1940x1080 canvas
    # (that's what the background image and the furthest-placed widgets need). The old
    # "780x490" geometry didn't match that at all, which is the real reason things looked
    # cut off / stretched depending on the screen. S scales that whole canvas to fit
    # whatever screen it's actually running on.
    S = Scaler(root, 1960, 1090)

    root.geometry(S.centered_geometry(root))
    root.title("Optical shop")
    root.iconbitmap(f"{base_path}\\credential\\wallpaper\\goggle_icon.png")
    root.resizable(False, False)
    # root.attributes("-fullscreen",True)
    
    BackGroundImage = Image.open(f"{base_path}\\credential\\Wallpaper\\optical_glassmorph_bg.png")
    BackGroundImageResize = BackGroundImage.resize((S.w(1916), S.h(1074)), Image.Resampling.LANCZOS )
    Back_Image = ImageTk.PhotoImage(BackGroundImageResize)
    Background_set = Label(root, image=Back_Image)
    Background_set.place(x=S.x(0), y=S.y(3))

    # FUNCTION TO CHANGE THE THEME - UPGRADE IT LATER IN V
       
    def change_theme():
        pass

        # print(theme_var.get())
        # if theme_var.get()==1:
        #     # ck.set_appearance_mode("light")
        #     print("seted to light mode")
        # else:
        #     # ck.set_appearance_mode("dark")     
        #     print("seted to dark mode")

        # print("Theme changed !")  

    # TAKING ALL THE NECCESARY INFO ABOUT SHOP & OWNER - TAKE IT IN UPGRADE IT LATER IN V3

    try:
        shop_name = pathlib.Path(f'{base_path}\\credential\\owner_info\\shop_name.txt').read_text()
        owner_name = pathlib.Path(f'{base_path}\\credential\\owner_info\\owner_name.txt').read_text()
        owner_number = pathlib.Path(f'{base_path}\\credential\\owner_info\\owner_mobile.txt').read_text()
        owner_email = pathlib.Path(f'{base_path}\\credential\\owner_info\\owner_email.txt').read_text()
        shop_address = pathlib.Path(f'{base_path}\\credential\\owner_info\\shop_address.txt').read_text()
    
    except Exception as d:
        messagebox.showerror('NOTE', 'There is some error in taking info about shop & owner . Go to optical\\bin\\shop_name.txt & write INFO !')

    # DEFINING GENERAL COLORS ACCORDING TO BACKGROUND THEME

    labels_fg_color = "#4598de"
    labels_text_color = "#000000"
    labels_font = ("Agency fb",S.f(35),"bold")

    shop_name_bg = Image.open(f"{base_path}\\credential\\Wallpaper\\yellow_frame.png")
    shop_name_bg_resized = shop_name_bg.resize((S.w(1940), S.h(110)), Image.Resampling.LANCZOS )
    shop_name_bg_ = ImageTk.PhotoImage(shop_name_bg_resized)
    shop_name_bg_label = Label(root,image=shop_name_bg_).place(x=S.x(0), y=S.y(12))
    
    shop_name_label = ck.CTkLabel(root, text=f"😎👓 {shop_name} 👓😎", font=("agency fb",S.f(50),"bold"),text_color="#000000",fg_color="#fea621").place(x=S.x(480), y=S.y(25))
    
    shop_icon_label = ck.CTkLabel(root,fg_color="#ffffff",bg_color="#fea621",text_color="#ffffff", corner_radius=S.p(100), text="", font=("Agency fb",S.f(5),"bold"), width=S.w(70), height=S.h(70)).place(x=S.x(300), y=S.y(20))
    shop_icon_label2 = ck.CTkLabel(root,fg_color="#ffffff",bg_color="#fea621",text_color="#ffffff", corner_radius=S.p(100), text="", font=("Agency fb",S.f(5),"bold"), width=S.w(70), height=S.h(70)).place(x=S.x(1150), y=S.y(20))
    shop_icon_img = Image.open(f"{base_path}\\credential\\wallpaper\\shop_icon.png")
    shop_icon_resized = shop_icon_img.resize((S.w(60), S.h(60)),Image.Resampling.LANCZOS )
    shop_icon_img_final = ImageTk.PhotoImage(shop_icon_resized)
    shop_icon_img_label = Label(root, image=shop_icon_img_final,relief="solid",borderwidth=S.p(0),border=0,fg="#ffffff").place(x=S.x(390), y=S.y(38))
    shop_icon_img_label2 = Label(root, image=shop_icon_img_final,relief="solid",borderwidth=S.p(0),border=0,fg="#ffffff").place(x=S.x(1450), y=S.y(38))

    # THESE ARE BACK FRAMES FOR BETTER LOOK & GOOD BOUNDARIES 

    back_frame1 = ck.CTkFrame(root ,width=S.w(290),height=S.h(270),border_width=S.p(3),fg_color="#3798e3",corner_radius=S.p(20),border_color="#000000",bg_color=labels_fg_color, ).place(x=S.x(40), y=S.y(515))
    back_frame2 = ck.CTkFrame(root ,width=S.w(290),height=S.h(270),border_width=S.p(3),fg_color="#3798e3",corner_radius=S.p(20),border_color="#000000",bg_color=labels_fg_color, ).place(x=S.x(410), y=S.y(515))
    back_frame3 = ck.CTkFrame(root ,width=S.w(200),height=S.h(310),border_width=S.p(3),fg_color="#3798e3",corner_radius=S.p(20),border_color="#000000",bg_color=labels_fg_color, ).place(x=S.x(1290), y=S.y(135))
    back_frame4 = ck.CTkFrame(root ,width=S.w(515),height=S.h(310),border_width=S.p(3),fg_color="#3798e3",corner_radius=S.p(20),border_color="#000000",bg_color=labels_fg_color, ).place(x=S.x(780), y=S.y(135))
    back_frame5 = ck.CTkFrame(root ,width=S.w(270),height=S.h(210),border_width=S.p(2),fg_color="#ffffff",corner_radius=S.p(20),border_color="#000000",bg_color=labels_fg_color ).place(x=S.x(780), y=S.y(515))
    back_frame6 = ck.CTkFrame(root ,width=S.w(400),height=S.h(70),border_width=S.p(2),fg_color="#ffffff",corner_radius=S.p(100),border_color="#000000",bg_color=labels_fg_color ).place(x=S.x(1095), y=S.y(740))
   
    # DEFINING EXIT FUNCTION !

    def want_exit():

        def exit_everything():
            try :
                password_taking_screen.destroy()
            except Exception as pts :
                pass

            try :
                root.destroy()
                starting_screen.destroy()
            
            except Exception as ssr :
                sms.showerror("Note","Their is error in exiting :" ,ssr)

        if (name.get()=="" or number.get()==""):
            exit_everything()
        else :
            exit = messagebox.askyesno('Exit', 'Do You Want To Save The Data !')

            if exit == True:
                messagebox.showinfo('NOTE', 'We Are Submitting The Data !')
                submit()     
            exit_everything()

    # FUNCTION TO CLEAR EVERYTHING FILLED ON ENTRIES & CHECKBUTTONS 

    def clear():

        for index , varb in enumerate(all_vars) :

            if index < 19 : # Bhai zero se start hota hai na !!!!!!!
                varb.set('')
            else :
                varb.set(value=0)
            
    # TO OPEN ALREADY SAVED FILE 

    def open_file():
    
        try:
            file_name = filedialog.askopenfilename(title='Open A Patient File !', filetype=(('xlsx files', '.xlsx'), ('All Files', '*.')))
            file_wb = load_workbook(file_name)
            file_sheet = file_wb.active

            # print(file_sheet["A1"].value)

            for index_2, var_2 in enumerate(all_vars):

                if (file_sheet.cell(row=2,column=index_2+1).value) is None or str(file_sheet.cell(row=2,column=index_2+1).value).strip() == "" :
                    var_2.set('')
                else:                    
                    var_2.set(file_sheet.cell(row=2,column=index_2+1).value)

        except Exception as e:
            messagebox.showerror('NOTE ⚠️', 'Unable To Open This File 😕')
    

        #============================================================================================
        
    # TO SUBMIT THE INFO ABOUT PATIENT 

    def submit():

        # Checking folders [ every_patient_screenshot_folder & every_patient_xlsx_folder & every_patient_xlsx_file ]
    
        screenshots_folder = pathlib.Path(f"{base_path}\\screenshots_folder")
        xlsx_folder = pathlib.Path(f"{base_path}\\xlsx_folder")
        main_xlsx_file = pathlib.Path(f"{base_path}\\main_xlsx_file.xlsx")


        if screenshots_folder.exists():
            pass
        else :
            os.mkdir(screenshots_folder)

        if xlsx_folder.exists():
            pass
        else :
            os.mkdir(xlsx_folder)

        # Working on name of patient =================================================================

        try :
            name_parts = name.get().split(" ")
            nos = name.get().count(" ")

        except :
            sms.showerror("Note","Not a valid name !")

        if nos == 0 :
            file_name = (f"{name}_{date.get()}")
        elif nos == 1 :
            file_name = (f"{name_parts[0]}_{name_parts[1]}_{date.get()}")
        elif nos == 2 :
            file_name = (f"{name_parts[0]}_{name_parts[1]}_{name_parts[2]}_{date.get()}")
        elif nos == 3 :
            file_name = (f"{name_parts[0]}_{name_parts[1]}_{name_parts[2]}_{name_parts[3]}_{date.get()}")
        else :
            file_name = (f"{name_parts[0]}_{date.get()}")

        # Taking screenshot to share with our mighty patient !

        try:

            import pyautogui
            screenshot = pyautogui.screenshot()
            # screenshot.show()
            screenshot_folder = pathlib.Path(screenshots_folder)
            screenshot_path = f"{screenshots_folder}\\{file_name}.png"

            if pathlib.Path(screenshot_path).exists():
                screenshot_path = f"{screenshots_folder}\\{file_name}_2.png"
            screenshot.save(screenshot_path)

        except Exception as e:
            sms.showerror("Note",'There is some error in saving of screenshot : ', e)


        # Append the data into main xlsx file !  ======================================================================

        try :

            if main_xlsx_file.exists() :
                wb = load_workbook(main_xlsx_file)
            else :
                wb = Workbook()

            ws = wb.active
            new_row = ws.max_row
            for index,varb in enumerate(all_vars) :
                ws.cell(column=index+1, row=new_row+1, value=varb.get())
            wb.save(main_xlsx_file)

        except Exception as error :
            sms.showerror("Note","There is some error in saving data in main file")

        patient_xlsx_file = pathlib.Path(f'{base_path}\\xlsx_folder\\{file_name}.xlsx')
        
        try :
            
            if patient_xlsx_file.exists():
                patient_xlsx = pathlib.Path(f'{base_path}\\xlsx_folder\\{file_name}_2.xlsx')
            else:
                patient_xlsx = pathlib.Path(f'{base_path}\\xlsx_folder\\{file_name}.xlsx')

            patients_wb = Workbook()
            patients_ws = patients_wb.active
            new_row_ = patients_ws.max_row
            for index_,varb_ in enumerate(all_vars) :
                patients_ws.cell(column=index_+1, row=new_row_+1, value=varb_.get())
            patients_wb.save(patient_xlsx)            

        except Exception as e:
            sms.showerror("Note",'There is some error in creating of patient file  : ', e)

        # Validating mobile number ! ==============================================================================

        if number.get().startswith("+") :
            phone_string = number.get()
        else:
            phone_string = f"+91{number.get()}"
        
        try:

            parsed_number = phonenumbers.parse(phone_string, None)
            is_valid = phonenumbers.is_valid_number(parsed_number)
            num_type = phonenumberutil.number_type(parsed_number)
            is_mobile = num_type == phonenumberutil.PhoneNumberType.MOBILE

            if is_valid and is_mobile:

                # SENDING THE SS TO PATIENT ONLY IF THE NUMBER IS VALID !

                def send_whatsapp():
                
                    try:
                        import pywhatkit

                    except Exception as k:
                    
                        messagebox.showerror('NOTE', 'Connect To Internet !')
                        # print('There is some error in importing of pywhatkit : ', k)

                    whatsapp_script = whatsapp_script = f'\n🧡 {shop_name} ला भेट दिल्याबद्दल धन्यवाद! 😎\n\n👓 तुमचा दिवस शुभ जावो! .............🌃🌅\n\n🟢 हे ई-कार्ड आणि प्रत्यक्ष प्रत (physical copy) सुरक्षित ठेवा!\n🟢 सांगितल्याप्रमाणे डोळ्यांची काळजी घ्या!\n🟢 तुमचा चष्मा नेहमी स्वच्छ ठेवा!\n🟢 फक्त मऊ कापड आणि चांगल्या दर्जाचे ग्लास क्लिनर वापरा!\n🟢 कोणत्याही समस्येसाठी मालक किंवा डॉक्टरांशी संपर्क साधा!\n\n____________\n\n🧡 Thanks for visiting {shop_name} 😎\n\n👓Wishing you a good day .............🌃🌅\n\n🟢Keep this e-Card safe along with physical copy !\n🟢Take care of your eyes as told !\n🟢Always clean your eyeware !\n🟢Only use soft cloth & good glass cleaner !\n🟢For any issue contact with the Owner / Doctor !\n\n___________\n\n🔻Regards ..........\n {shop_name} by {owner_name}\n\n👨: {owner_name}\n📞: {owner_number}\n📩: {owner_email}\n📍: {shop_address}\n'
                    
                    try:
                        pywhatkit.sendwhats_image(phone_string, screenshot_path, whatsapp_script)

                    except Exception as l:
                        messagebox.showerror('Note', 'Error in sending e-CARD to Patient !')
                        # print('There is some error in sending of screenshot to whatsapp : ', l)

                        want_retry = messagebox.askyesno('NOTE', 'Want To retry to Send Image on Whatsapp ?')

                        if want_retry == True:
                            # print('Okay taking retry for Sending Image to whatapp !')
                            send_whatsapp()
                        else:
                            # print('Okay not taking retry for sending Image to whatapp !')
                            pass

                want_send_image = messagebox.askyesno('NOTE', 'Want To Send Image To Whatsapp ?')

                if want_send_image:
                    # print('Okay Sending Image to whatapp !')
                    send_whatsapp()
                else:
                    pass
                    # print('Okay not Sending Image to whatapp !')

            elif is_valid:
                sms.showerror("Note","InValid mobile number.")
            else:
                sms.showerror("Note","InValid mobile number.")

        except phonenumbers.NumberParseException:
            sms.showerror("Note","The Phone number is not valid") 

    # Declaring variables here  ======================================================

    name = ck.StringVar()
    age = ck.StringVar()
    address = ck.StringVar()
    date = ck.StringVar()
    gender = ck.StringVar()
    number = ck.StringVar()
    sp_note = ck.StringVar()
    SPH = ck.StringVar()
    CYL = ck.StringVar()
    AXIS = ck.StringVar()
    SPH2 = ck.StringVar()
    CYL2 = ck.StringVar()
    AXIS2 = ck.StringVar()
    RE1 = ck.StringVar()
    RE2 = ck.StringVar()
    RE3 = ck.StringVar()
    LE1 = ck.StringVar()
    LE2 = ck.StringVar()
    LE3 = ck.StringVar()

    aniglare = ck.IntVar(value=0) 
    bifocal = ck.IntVar(value=0)
    blue_block = ck.IntVar(value=0)
    bluecontro = ck.IntVar(value=0)
    cr_39 = ck.IntVar(value=0)
    crizal = ck.IntVar(value=0)
    constant_use = ck.IntVar(value=0)
    dibfiocal = ck.IntVar(value=0)
    distant = ck.IntVar(value=0)
    execultive = ck.IntVar(value=0)
    knyptoc = ck.IntVar(value=0)
    near_use = ck.IntVar(value=0)
    photogray = ck.IntVar(value=0)
    photobrown = ck.IntVar(value=0)
    photosun = ck.IntVar(value=0)
    progressive = ck.IntVar(value=0)
    sp2 = ck.IntVar(value=0)
    whiles = ck.IntVar(value=0)

    # LIST OF ALL VARS SO WE CAN USE LOOPS ON THESE !

    all_vars = [name,age,address,date,gender,number,sp_note,SPH,CYL,AXIS,SPH2,CYL2,AXIS2,RE1,RE2,RE3,LE1,LE2,LE3,aniglare,bifocal,blue_block,bluecontro,cr_39,crizal,constant_use,dibfiocal,distant,execultive,knyptoc,near_use,photogray,photobrown,photosun,progressive,sp2,whiles]
    
    name_label = ck.CTkLabel(root, text='Name',fg_color=labels_fg_color, text_color=labels_text_color, font=labels_font,  corner_radius=S.p(0)).place(x=S.x(60), y=S.y(140))
    age_label = ck.CTkLabel(root, text='Age',fg_color=labels_fg_color, text_color=labels_text_color,  font=labels_font, corner_radius=S.p(0) ).place(x=S.x(80), y=S.y(210))
    address_label = ck.CTkLabel(root, text='Address',fg_color=labels_fg_color, text_color=labels_text_color,  font=labels_font,  corner_radius=S.p(0)).place(x=S.x(40), y=S.y(290))
    date_label = ck.CTkLabel(root, text='Date',fg_color=labels_fg_color, text_color=labels_text_color, font=labels_font, corner_radius=S.p(0)).place(x=S.x(410), y=S.y(210))
    mobile_label = ck.CTkLabel(root, text='Mobile',fg_color=labels_fg_color, text_color=labels_text_color,  font=labels_font,  corner_radius=S.p(0)).place(x=S.x(50), y=S.y(375))
    gender_label = ck.CTkLabel(root, text='Gender',fg_color=labels_fg_color, text_color=labels_text_color,  font=labels_font,  corner_radius=S.p(0)).place(x=S.x(400), y=S.y(370))
    sp_note_label = ck.CTkLabel(root, text='Note',fg_color=labels_fg_color, text_color=labels_text_color,  font=("agency fb",S.f(35),"bold"),  corner_radius=S.p(0) ,bg_color=labels_fg_color).place(x=S.x(70), y=S.y(785))
    sph_label = ck.CTkLabel(root, text='SPH',fg_color=labels_fg_color, text_color=labels_text_color,  font=labels_font,  corner_radius=S.p(0)).place(x=S.x(60), y=S.y(520))
    cyl_label = ck.CTkLabel(root, text='CYL',fg_color=labels_fg_color, text_color=labels_text_color, font=labels_font, corner_radius=S.p(0)).place(x=S.x(160), y=S.y(520))
    axis_label = ck.CTkLabel(root, text='AXIS',fg_color=labels_fg_color, text_color=labels_text_color,  font=labels_font,  corner_radius=S.p(0)).place(x=S.x(260), y=S.y(520))
    sph_label2 = ck.CTkLabel(root, text='SPH',fg_color=labels_fg_color, text_color=labels_text_color, font=labels_font, corner_radius=S.p(0)).place(x=S.x(430), y=S.y(520))
    cyl_label2 = ck.CTkLabel(root, text='CYL',fg_color=labels_fg_color, text_color=labels_text_color, font=labels_font,  corner_radius=S.p(0)).place(x=S.x(530), y=S.y(520))
    axis_label2 = ck.CTkLabel(root, text='AXIS',fg_color=labels_fg_color, text_color=labels_text_color, font=labels_font,  corner_radius=S.p(0)).place(x=S.x(630), y=S.y(520))
    right_eye_label = ck.CTkLabel(root, text='RIGHT EYE',fg_color=labels_fg_color, text_color=labels_text_color, corner_radius=S.p(0), font=labels_font ).place(x=S.x(110), y=S.y(660))
    left_eye_label = ck.CTkLabel(root, text='LEFT EYE',fg_color=labels_fg_color, text_color=labels_text_color, corner_radius=S.p(0), font=labels_font ).place(x=S.x(505), y=S.y(660))
    # DV/NV labels
    l16 = ck.CTkLabel(root, text='DV',fg_color=labels_fg_color, text_color=labels_text_color,  font=labels_font,  corner_radius=S.p(0) ,bg_color=labels_fg_color).place(x=S.x(350), y=S.y(583))
    l17 = ck.CTkLabel(root, text='NV', fg_color=labels_fg_color, text_color=labels_text_color,  font=labels_font,  corner_radius=S.p(0),bg_color=labels_fg_color).place(x=S.x(350), y=S.y(720))


    # Gender combobox
    x1 = ck.CTkOptionMenu(root, values=['Male', 'Female' , "Other"],fg_color="#334155", variable=gender, width=S.w(150), font=('agency fb',S.f(30),'bold') , bg_color= labels_fg_color, dropdown_font=("cambria",S.f(20)),dropdown_fg_color=labels_fg_color ).place(x=S.x(500), y=S.y(375))
    
    # Entry fields
    e1 = ck.CTkEntry(root, textvariable=name, width=S.w(550), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(140), y=S.y(140))
    e2 = ck.CTkEntry(root, textvariable=age,width=S.w(200), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font  ).place(x=S.x(140), y=S.y(208))
    e3 = ck.CTkEntry(root, textvariable=address,width=S.w(550), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font  ).place(x=S.x(140), y=S.y(290))
    e4 = ck.CTkEntry(root, textvariable=date, width=S.w(200), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(484), y=S.y(208))
    e5 = ck.CTkEntry(root, textvariable=number,width=S.w(200), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font  ).place(x=S.x(140), y=S.y(370))
    e6 = ck.CTkEntry(root, textvariable=SPH, width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(50), y=S.y(580))
    e7 = ck.CTkEntry(root, textvariable=CYL, width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(150), y=S.y(580))
    e8 = ck.CTkEntry(root, textvariable=AXIS, width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(250), y=S.y(580))
    e9 = ck.CTkEntry(root, textvariable=SPH2,width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font  ).place(x=S.x(420), y=S.y(580))
    e10 = ck.CTkEntry(root, textvariable=CYL2,width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font  ).place(x=S.x(520), y=S.y(580))
    e11 = ck.CTkEntry(root, textvariable=AXIS2, width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(620), y=S.y(580))
    e12 = ck.CTkEntry(root, textvariable=RE1, width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(50), y=S.y(720))
    e13 = ck.CTkEntry(root, textvariable=RE2, width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(150), y=S.y(720))
    e14 = ck.CTkEntry(root, textvariable=RE3, width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(250), y=S.y(720))
    e15 = ck.CTkEntry(root, textvariable=LE1,width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font  ).place(x=S.x(420), y=S.y(720))
    e16 = ck.CTkEntry(root, textvariable=LE2,width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font  ).place(x=S.x(520), y=S.y(720))
    e17 = ck.CTkEntry(root, textvariable=LE3, width=S.w(70), height=S.h(25), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=labels_font ).place(x=S.x(620), y=S.y(720))
    sp_note_entry = ck.CTkEntry(root, textvariable=sp_note, width=S.w(550), height=S.h(20), corner_radius=S.p(100), fg_color="#334155",bg_color=labels_fg_color ,font=("agency fb",S.f(25)) ).place(x=S.x(140), y=S.y(790))

    # Checkbuttons 

    checkbox_font = ("agency fb",S.f(30),"bold")

    c1 = ck.CTkCheckBox(root, text='Constant Use', variable=constant_use,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000", ).place(x=S.x(790), y=S.y(140))
    c2 = ck.CTkCheckBox(root, text='CR 39', variable=cr_39,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(790), y=S.y(190))
    c3 = ck.CTkCheckBox(root, text='Aniglare', variable=aniglare,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(790), y=S.y(240))
    c4 = ck.CTkCheckBox(root, text='Distant', variable=distant,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(790), y=S.y(290))
    c5 = ck.CTkCheckBox(root, text='Photogray', variable=photogray,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(790), y=S.y(340))
    c6 = ck.CTkCheckBox(root, text='Photobrown', variable=photobrown,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(790), y=S.y(390))
    c7 = ck.CTkCheckBox(root, text='Knyptoc', variable=knyptoc,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(980), y=S.y(140))
    c8 = ck.CTkCheckBox(root, text='While', variable=whiles,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(980), y=S.y(190))
    c9 = ck.CTkCheckBox(root, text='Bifocal', variable=bifocal,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(980), y=S.y(240))
    c10 = ck.CTkCheckBox(root, text='Execultive', variable=execultive,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(980), y=S.y(290))
    c11 = ck.CTkCheckBox(root, text='Near Use', variable=near_use,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(980), y=S.y(340))
    c12 = ck.CTkCheckBox(root, text='Photosun', variable=photosun,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(980), y=S.y(390))
    c13 = ck.CTkCheckBox(root, text='Sp2', variable=sp2,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(1130), y=S.y(140))
    c14 = ck.CTkCheckBox(root, text='Crizal', variable=crizal,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(1130), y=S.y(190))
    c15 = ck.CTkCheckBox(root, text='Progressive', variable=progressive,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(1130), y=S.y(240))
    c16 = ck.CTkCheckBox(root, text='Bibfiocal', variable=dibfiocal,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(1130), y=S.y(290))
    c17 = ck.CTkCheckBox(root, text='Bluecontro', variable=bluecontro,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(1130), y=S.y(340))
    c18 = ck.CTkCheckBox(root, text='Blue Block', variable=blue_block,text_color="#000000", corner_radius=S.p(50), border_width=S.p(2),border_color="#ffffff", font=checkbox_font, checkbox_width=S.p(25), fg_color="#334155",bg_color="#479be4", hover=True, hover_color="#000000",  ).place(x=S.x(1130), y=S.y(390))
        
    submit_icon_img = Image.open(f"{base_path}\\credential\\wallpaper\\submit.jpg")
    submit_icon_resized = submit_icon_img.resize((S.w(150), S.h(65)),Image.Resampling.LANCZOS )
    submit_icon_img_final = ImageTk.PhotoImage(submit_icon_resized)
    submit_button = Button(root, image=submit_icon_img_final ,text='',relief = "flat",border=0 , command=submit)
    submit_button.place(x=S.x(1390), y=S.y(935))

    clear_icon_img = Image.open(f"{base_path}\\credential\\wallpaper\\clear.jpg")
    clear_icon_resized = clear_icon_img.resize((S.w(155), S.h(65)),Image.Resampling.LANCZOS )
    clear_icon_img_final = ImageTk.PhotoImage(clear_icon_resized)
    clear_button = Button(root, image=clear_icon_img_final ,text='',relief = "flat",border=0,command=clear)
    clear_button.place(x=S.x(1550), y=S.y(935))

    open_icon_img = Image.open(f"{base_path}\\credential\\wallpaper\\open.jpg")
    open_icon_resized = open_icon_img.resize((S.w(140), S.h(65)),Image.Resampling.LANCZOS )
    open_icon_img_final = ImageTk.PhotoImage(open_icon_resized)
    open_button = Button(root, image=open_icon_img_final ,text='',relief = "flat" , borderwidth=S.p(0),border=0,command=open_file)
    open_button.place(x=S.x(1710), y=S.y(935))  


    owner_image = Image.open(f'{base_path}\\credential\\owner_info\\owner.png')
    owner_resize_image = owner_image.resize((S.w(225), S.h(225)),Image.Resampling.LANCZOS )
    owner_fimg = ImageTk.PhotoImage(owner_resize_image)
    owner_image_set = Label(root, image=owner_fimg, padx=0, pady=0, bg='white', fg='white').place(x=S.x(985), y=S.y(660))

    ocml_image = Image.open(f'{base_path}\\credential\\wallpaper\\ocml.png')
    ocml_resize_image = ocml_image.resize((S.w(60), S.h(200)),Image.Resampling.LANCZOS )
    ocml_fimg = ImageTk.PhotoImage(ocml_resize_image)
    ocml_image_set = Label(root, image=ocml_fimg, padx=0, pady=0, bg='white', fg='white').place(x=S.x(1242), y=S.y(670))  

    # OWNER INFO IN 4RTH FRAME  

    e18 = ck.CTkLabel(root, text=owner_name, height=S.h(30), corner_radius=S.p(100), fg_color="#479be4",bg_color=labels_fg_color ,font=("agency fb",S.f(27),"bold") ,text_color="#000000").place(x=S.x(1050), y=S.y(543))
    e19 = ck.CTkLabel(root, text=owner_number, height=S.h(30), corner_radius=S.p(100), fg_color="#479be4",bg_color=labels_fg_color ,font=("agency fb",S.f(27),"bold"),text_color="#000000" ).place(x=S.x(1050), y=S.y(583))
    e17 = ck.CTkLabel(root, text=owner_email, height=S.h(30), corner_radius=S.p(100), fg_color="#479be4",bg_color=labels_fg_color ,font=("agency fb",S.f(27),"bold") ,text_color="#000000").place(x=S.x(1050), y=S.y(623))
    e17 = ck.CTkLabel(root, text=shop_address, height=S.h(30), corner_radius=S.p(100), fg_color="#479be4",bg_color=labels_fg_color ,font=("agency fb",S.f(27),"bold"),text_color="#000000" ).place(x=S.x(1050), y=S.y(663))
  
    theme_var = ck.IntVar(value=0)

    full_screen = False
    def toggle_fullscreen():
        nonlocal full_screen # the full_screen = False is inside another one function means it is not a global keyword it is a local keyword ; if u r using global then put it on the top of the code ( import level ) or make it nonlocal
        if not full_screen :
            root.attributes("-fullscreen",True)
        else :
            root.attributes("-fullscreen",False)
        full_screen = not full_screen

    buttons_label = ck.CTkFrame(root,fg_color="#FFFFFF", bg_color="#479be4", corner_radius=S.p(100), width=S.w(300), height=S.h(70),border_width=S.p(2),border_color="#000000").place(x=S.x(785), y=S.y(740))
    fs_switch = ck.CTkButton(root,text="Fullscreen", font=("agency fb",S.f(30)),fg_color= "#53FFE8",hover_color="#B9FFF6" ,width=S.w(120), height=S.h(55), text_color="#000000", border_width=S.p(0), command=toggle_fullscreen,bg_color="#ffffff",corner_radius=S.p(20)).place(x=S.x(810), y=S.y(748))
    
    kill_img = Image.open(f"{base_path}\\credential\\wallpaper\\red_cross.png")
    kill_resized = kill_img.resize((S.w(50), S.h(50)),Image.Resampling.LANCZOS )
    kill_img_final = ImageTk.PhotoImage(kill_resized)
    kill_img_button = Button(root, image=kill_img_final,command=want_exit,relief="flat",borderwidth=S.p(0),border=0,cursor="hand2",fg="#ffffff")
    kill_img_button.place(x=S.x(1280), y=S.y(945))
    
    minimize_img = Image.open(f"{base_path}\\credential\\wallpaper\\red_hyphen.png")
    minimize_resized = minimize_img.resize((S.w(50), S.h(50)),Image.Resampling.LANCZOS )
    minimize_img_final = ImageTk.PhotoImage(minimize_resized)
    minimize_img_button = Button(root, image=minimize_img_final,command=lambda: root.iconify(),relief="flat",borderwidth=S.p(0),border=0,cursor="hand2",fg="#ffffff")
    minimize_img_button.place(x=S.x(1220), y=S.y(943))

    root.mainloop()


#  login_screen

def login_screen():

    global starting_screen
    starting_screen = ck.CTk(fg_color="#ffffff")
    starting_screen.title('Login Screen')

    # Design canvas for this screen (the owner photo frame needs ~430px of height, not 400)
    S = Scaler(starting_screen, 800, 430)

    starting_screen.geometry(S.centered_geometry(starting_screen))
    starting_screen.resizable(False, False)
    

    # IT CHECKS THE ENTERED PASSWORD BY USER 

    def check_password():

        try:
            # print("Extracting the password from file")
            file_pass1 = pathlib.Path(f'{base_path}\\credential\\owner_info\\password_file.txt')
            file_pass2 = file_pass1.read_text()
            file_password = int(file_pass2, 2)
            

        except Exception as epff:

            sms.showerror("Note",'There is some error in getting password from file : ', epff)
            # return None

        try:
            # print("Checking the entered password by user")

            if entered_password.get() == str(file_password):
                # print("Entered password is correct")
                # print("Waiting for opening working screen !")
                starting_screen.withdraw()
                # print("Successfully withdrawed the starting login screen")
                working_screen()

            else :    
                messagebox.showerror('NOTE', 'Wrong Password !')
                # print("wrong password")
                entered_password.set('')

        except Exception as cop :
            sms.showerror("Note",'There is some error in checking of password or calling of working screen or in working screen : ', cop)
            
    data_frame = ck.CTkFrame(starting_screen,width=S.w(400),height=S.h(250),border_width=S.p(3),fg_color="#A6BEDF",border_color="#747474",corner_radius=S.p(20)).place(x=S.x(350), y=S.y(110))
    login_label = ck.CTkLabel(starting_screen, fg_color="#A6BEDF", text_color="#000000", corner_radius=S.p(80), text=" Login Screen ", font=("agency fb",S.f(40),"bold"), width=S.w(400), height=S.h(50)).place(x=S.x(350), y=S.y(40))
    
    owner_image_frame = Image.open(f'{base_path}\\credential\\wallpaper\\owner_photo_frame.jpg')
    owner_resize_image_frame = owner_image_frame.resize((S.w(350), S.h(350)),Image.Resampling.LANCZOS )
    owner_fimg_frame = ImageTk.PhotoImage(owner_resize_image_frame)
    owner_image_frame_set = Label(starting_screen, image=owner_fimg_frame, padx=0, pady=0, bg='white', fg='white').place(x=S.x(40), y=S.y(70))
    
    owner_image = Image.open(f'{base_path}\\credential\\owner_info\\owner.png')
    owner_resize_image = owner_image.resize((S.w(280), S.h(280)),Image.Resampling.LANCZOS )
    owner_fimg = ImageTk.PhotoImage(owner_resize_image)
    owner_image_set = Label(starting_screen, image=owner_fimg, padx=0, pady=0, bg='white', fg='white').place(x=S.x(75), y=S.y(100))
   
    entered_password = ck.StringVar()

    password_entry = ck.CTkEntry(starting_screen,textvariable=entered_password, width=S.w(300), height=S.h(80),text_color="#000000", corner_radius=S.p(40),fg_color="#FFFFFF", bg_color="#A6BEDF", font=("agency fb",S.f(40) , "bold")).place(x=S.x(400), y=S.y(140))
    login_button = ck.CTkButton(starting_screen,fg_color="#397FE2",bg_color="#A6BEDF", text_color="#000000", corner_radius=S.p(80), text=" Login ", font=("agency fb",S.f(30),"bold"), width=S.w(160), height=S.h(50),command=check_password,hover_color="#4F83CD").place(x=S.x(380), y=S.y(250))
    login_page_exit = ck.CTkButton(starting_screen,fg_color="#397FE2",bg_color="#A6BEDF", text_color="#000000", corner_radius=S.p(80), text=" Exit ", font=("agency fb",S.f(30),"bold"), width=S.w(160), height=S.h(50),hover_color="#4F83CD",command= starting_screen.destroy).place(x=S.x(560), y=S.y(250))

    starting_screen.mainloop()

# TO TAKE A NEW PASSWORD FOR NEW OWNER 

def take_new_password():


    global password_taking_screen
    password_taking_screen = ck.CTk(fg_color="#f0f0f0")
    password_taking_screen.title('Password Screen')

    # Design canvas for this screen (the 450x450 key image needs ~520px of height, not 400)
    S = Scaler(password_taking_screen, 800, 520)

    password_taking_screen.geometry(S.centered_geometry(password_taking_screen))
    # password_taking_screen.resizable(False, False)

    new_password = ck.StringVar()

    def submit_password():
        nonlocal new_password

        try:
            if new_password.get() == '':
                messagebox.showerror('NOTE', 'Enter Number Only More Than 5 Letters !')
                ln2.configure(text_color = "#FF0000")

            elif len(new_password.get()) < 5:
                messagebox.showerror('NOTE', 'Enter Number Only More Than 5 Letters !')
                ln2.configure(text_color = "#FF0000")
            
            elif new_password.get().isalpha() :
                messagebox.showerror('NOTE', 'Enter Number Only More Than 5 Letters !')
                ln2.configure(text_color = "#FF0000")

            elif new_password.get().isnumeric():
                opening_pw_file = open(f'{base_path}\\credential\\owner_info\\password_file.txt', 'w')
                opening_pw_file.write(bin(int(new_password.get()))[2:])
                opening_pw_file.close()
                messagebox.showinfo('NOTE ⚠️', 'Congrats ! Password Submitted Successfully , Relaunch the app !')
                password_taking_screen.destroy()
            else:
                messagebox.showerror('NOTE', 'Enter Number Only More Than 5 Letters !')
                ln2.configure(text_color = "#FF0000")

        except Exception as p:

            sms.showerror("Note",'There is some error in saving of password : ', p)
            ln2.configure(text_color = "#FF0000")
    
    key_block_img = Image.open(f"{base_path}\\credential\\Wallpaper\\key_3d.png")
    resized_key_block_img = key_block_img.resize((S.w(450), S.h(450)),Image.Resampling.LANCZOS )
    img_final_key_block_img = ImageTk.PhotoImage(resized_key_block_img)
    img_label_key_block = Label(password_taking_screen, image=img_final_key_block_img)
    img_label_key_block.place(x=S.x(50), y=S.y(50))

    ln1 = ck.CTkLabel(password_taking_screen, text=' Please set a Password for future Logins ', fg_color="#00B3FF", text_color="#000000", corner_radius=S.p(80), font=("Agency fb",S.f(30),"bold"), width=S.w(750), height=S.h(50), padx=5, pady=15).place(x=S.x(35), y=S.y(15))
    data_frame2 = ck.CTkFrame(password_taking_screen,width=S.w(400),height=S.h(250),border_width=S.p(3),fg_color="#A6BEDF",border_color="#747474",corner_radius=S.p(20)).place(x=S.x(380), y=S.y(100))
    ln2 = ck.CTkLabel(password_taking_screen, text='Enter Number Only More Than 5 Letters ', text_color="#000000", corner_radius=S.p(80), font=("calibri",S.f(20),"bold"), width=S.w(200), height=S.h(50),bg_color="#A6BEDF")
    ln2.place(x=S.x(385), y=S.y(200))
    
    password_entry = ck.CTkEntry(password_taking_screen, textvariable=new_password , font=('agency fb', S.f(40), 'bold'),width=S.w(250),bg_color="#A6BEDF",corner_radius=S.p(40),height=S.h(70)).place(x=S.x(450), y=S.y(120))
    submit_button = ck.CTkButton(password_taking_screen, text='Submit Password', command=submit_password, font=('calibri', S.f(20), 'bold'),bg_color="#A6BEDF").place(x=S.x(420), y=S.y(270))
    exit_button = ck.CTkButton(password_taking_screen, text='Exit', command=password_taking_screen.destroy,font=('calibri', S.f(20), 'bold'),bg_color="#A6BEDF").place(x=S.x(600), y=S.y(270))

    password_taking_screen.mainloop()

 # CHECK THAT PASSWORD IS OKAY OR NOT 

def check_password_file_exists():

    try:

        password_file_path = pathlib.Path(f'{base_path}\\credential\\owner_info\\password_file.txt')

        if password_file_path.exists():

            # print('already exists password file !')

            if password_file_path.read_text() == '':
                # print('Password file exists but has no password !')
                
                take_new_password()

            else:
                # print('Password file exist & contain password')
                # print("going towards login screen")

                login_screen()

        else:
            # print("Password file doesn't exist !")

            take_new_password()


    except Exception as q:
        sms.showerror("Note",'There is some error in checking password file : ', q)

 
check_password_file_exists()
