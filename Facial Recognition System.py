#Importing all necessary modules
from tkinter import *
import tkinter as tk
from tkinter import filedialog,messagebox
#Libaries needed to access excel spreadsheet
import openpyxl, xlrd
from openpyxl import Workbook
from openpyxl import load_workbook
import pathlib
#Libraries needed for forgotten password
import pandas as pd
import pyodbc
import smtplib
from email.message import EmailMessage
import ssl
import random
#Main libraries needed for the FRS
import cv2 as fr
import face_recognition
from PIL import Image, ImageTk
#DateTime needed for account locking in real time
import os
import datetime
import numpy as np
#Shutil needed to upload photos for detection
import shutil

# create the login window
login = tk.Tk()
login.title("Login Details")
login.configure(background ="gray30")
login.geometry("700x350")
login.eval('tk::PlaceWindow . center')
login.resizable(True,True)
#Creating Frames for credentials 
frame_entry = Frame(login, bg = "gray30")
frame_entry.grid(row = 1, column = 2, padx = 70, pady = 10)


#Attempts user has to log in
attempts = 4
#Counter variable set to 0 for the game 
counter = 0
###
ACCOUNT_FILE = "account_state.txt"
LOCKED_TIME = 20  # 5 minutes in seconds


#Enters the details to check whether they are correct by pressing the enter key
def on_enter(event):
    check_credentials()

# create a function that checks the username and password
def check_credentials():
    #Gets the username and password 
    username = username_entry.get()
    password = password_entry.get()
    police_id = policeid_entry.get()
    if police_id.isdigit():
        police_id = int(police_id)
    #Load the workbook into python 
    file = load_workbook('Database_Login.xlsx')
    #Allows Python to read the excel file 
    df = pd.read_excel('Database_Login.xlsx')
    #Reads the Excel file into a DataFrame
    result = df.loc[:, ['Username', 'Password','PoliceID']]
    #Check if the username and password are correct and checks the police ID
    if (df['Username']==username).any() and (df[df['Username']==username]['Password']==password).any() and (df[df['Username']==username]['PoliceID']== police_id).any():
        if police_id >= 29000000 and police_id <= 30000000:
            print("Access Granted")
            #Lets the user know the username and password have been accepted
            messagebox.showinfo(title = "Access Granted",
                                message = "You have successfully logged in.")
            #Closes the login window in preparation to open the new window for menu
            login.withdraw()
            #Clears the entry boxes of any input
            username_entry.delete(0,END)
            password_entry.delete(0,END)
            policeid_entry.delete(0,END)
            #Function to reset the number of attempts the user once they have been to the menu window
            def reset_attempts():
                #Reset the attempts so if different user tries to login they have 3 attempts
                global attempts
                attempts = 4
            reset_attempts()
            #Function to create a history tab showing all recognised faces
            #Function
            #Function that destroys the menu window when the exit button is pressed
            def quit():
                menu.destroy()
            #Logs the user out to the login window
            def log_out():
                login.deiconify()
                menu.destroy()
            #Photo Upload system window 
            def upload_photo():
                menu.withdraw()
                # Get the path to the user's "Downloads" folder
                downloads_folder = os.path.join(os.path.expanduser("~"), "Downloads")

                # Ask user to select a file from the "Downloads" directory
                filepath = filedialog.askopenfilename(initialdir=downloads_folder, title="Select a Photo",
                                                      filetypes = (('Photo files', "*.jpg;*.bmp;*.gif;*.png;*.jpeg "),('All files','*.*')))
                                                    
                if filepath:
                    # Specify the destination folder of the developer's choice
                    destination_folder = "Criminals"
                    
                    try:
                        print("Photo Selected")
                        # Ask user if they want to confirm, replace, or cancel the upload
                        option = messagebox.askyesno("Upload Options", "What would you like to do with the uploaded photo?\n\n"
                                                                       "Yes: Confirm the upload\n"
                                                                       "No: Replace the photo with another one\n")
                        if option:  # User confirmed to upload the photo
                            # Copy the photo to the destination folder
                            shutil.copy(filepath,destination_folder)
                            messagebox.showinfo(title = "Photo upload",
                                message = "You have successfully uploaded the photo")
                        else: # User chose replace photo chosen
                            upload_photo()  # Call upload_photo function recursively to select another photo

                    except Exception as e:
                        messagebox.showerror(title = "Error!",
                            message = "Error uploading photo")
                menu.deiconify()
                
            def webcam():
                menu.withdraw()
                # Load and store face images in an array so they can be accessed by the program
                stored_faces = []
                stored_names = []

                # Load known face images from the 'Criminals' directory
                #Store the images under face_image and give them a location so they can be found within the program and used for comparison/identification
                criminal_dir = "Criminals"
                for filename in os.listdir(criminal_dir):
                    #Add multiple formats so that it accepts all types of images for efficiency
                    if filename.endswith(('.jpg','.gif','.tiff','.jpeg', '.png','.bmp')):
                        face_image = face_recognition.load_image_file(os.path.join(criminal_dir, filename))
                        face_locations = face_recognition.face_locations(face_image)
                        
                        # Encode each face detected in the image
                        for face_location in face_locations:
                            face_encoding = face_recognition.face_encodings(face_image, [face_location])[0]
                            stored_faces.append(face_encoding)
                            stored_names.append(os.path.splitext(filename)[0])  # Use the filename without extension as the name so the criminal can be identified


                # Create GUI using tkinter and its widgets
                #Create a class so multiple functions can be added and be passed from one another
                class FaceRecognitionProject:
                    def __init__(face, frswin):
                        #This function opens the webcam
                        #It creates the window and frame for the camera to be placed in
                        face.frswin = frswin
                        #Gives the new FRS window a title so the user knows what it does
                        face.frswin.title("Facial Recognition Software")
                        #Module used to capture video from a camera
                        url="http://192.168.54.169:8080/video"
                        face.webcam_frame = fr.VideoCapture(url) #Replace url with 0 to get computer camera
                        #Sets the height and width of the frame at 2000px by 2000px for the camera to be in
                        face.webcam_frame.set(fr.CAP_PROP_FRAME_WIDTH, 2000)
                        face.webcam_frame.set(fr.CAP_PROP_FRAME_HEIGHT, 2000)
                    
                        #Create the label to display text in the frame when it is needed without creating a new label
                        face.label = tk.Label(frswin)
                        face.label.pack()
                        
                        #Create a button for the user to exit the facial recognition software and return to the menu
                        face.quit_button = tk.Button(frswin, text="Exit", command=face.quit, width = 7, height = 1)
                        face.quit_button.pack()

                        #Passes data onto the next function
                        face.update()
                        face.photo = None
                    #Checks to make sure that webcam is successfully capturing frame and freeing resources
                    def capture_frames(face):
                        #Module used to capture video from default camera
                        face.webcam_frame = fr.VideoCapture(url)
                        #Sets the height and width of the frame at 2000px by 2000px for the camera to be in
                        face.webcam_frame.set(fr.CAP_PROP_FRAME_WIDTH, 2000)
                        face.webcam_frame.set(fr.CAP_PROP_FRAME_HEIGHT, 2000)

                        #Creating an infinite loops that checks the frames
                        #If the frame is successfully read it will pass it onto the next function to the process the frame
                        while True:
                            ret, webcam = face.webcam_frame.read()
                            #Creating an if statement to next function if successful
                            if ret:
                                face.process_frame(webcam)
                        #Frees up the system resources after the webcam has been shutdown or manually interrupted
                        face.webcam_frame.release()
                        
                    #Next function passed on from capture_frames() 
                    def process_frame(face, webcam):
                        colour_frame = fr.cvtColor(frame, fr.COLOR_BGR2RGB)
                        face_locations = face_recognition.face_locations(colour_frame)

                        #For all the faces in the camera frame draw a green rectangle around them(thickness = 1)
                        for (top, right, bottom, left) in face_locations:
                            fr.rectangle(webcam, (left, top), (right, bottom), (0, 255, 0), 1)
                        #Converting the photo from .jpg to tkinter format, using PIL, so it can be processed 
                        face.photo = ImageTk.PhotoImage(image=Image.fromarray(webcam))
                        face.label.config(image=face.photo)
                    #Compares the faces to those in the file directory 'Criminals' 
                    def update(face):
                        ret, webcam = face.webcam_frame.read()

                        #If condition if webcam is read successfully then process that code under it
                        if ret:
                            #Changes webcam colour from BGR to RGB
                            webcam = fr.cvtColor(webcam, fr.COLOR_BGR2RGB)
                            #Stores the locations and encodings for live faces in the camera for face recognition
                            face_locations = face_recognition.face_locations(webcam)
                            face_encodings = face_recognition.face_encodings(webcam, face_locations)

                            #Actual face comparison checks if the faces in the box are matched with faces in the variables
                            for (top, right, bottom, left), face_encoding in zip(face_locations, face_encodings):
                                corresponding_faces = face_recognition.compare_faces(stored_faces, face_encoding, tolerance=0.45)
                                #Identity set to unknown for all faces 
                                identity = "Unknown"

                                #If faces match true then the names stored in the variable are used to identify the criminal
                                if True in corresponding_faces:
                                    face_match = corresponding_faces.index(True)
                                    identity = stored_names[face_match]#Write name of criminal on top of box of the face
                                    
                                    
                                #All the faces in the camera frame, draw a green rectangle around them(thickness = 1)
                                fr.rectangle(webcam, (left, top), (right, bottom), (0, 255, 0), 1)
                                #Add green text for identity confirmation (thickness = 2)
                                fr.putText(webcam, identity, (left, top - 15), fr.FONT_HERSHEY_DUPLEX, 0.9, (0, 255, 0), 2)
                                
                            #Converting the photo from .jpg to tkinter format, using PIL, so it can be processed 
                            face.photo = ImageTk.PhotoImage(image=Image.fromarray(webcam), master = frswin)
                            face.label.config(image=face.photo)

                        #Determines how often the 'frswin' should be updated
                        #Set to 5 milliseconds
                        face.frswin.after(5, face.update)

                    #Exit button function    
                    def quit(face):
                        #Brings up previous menu window
                        menu.deiconify()
                        #Destroys FRS window
                        face.frswin.destroy()
                        #Releases webcam from frame so it stops recording
                        face.webcam_frame.release()
                #Start the Webcam
                frswin = Tk()
                #Creates the class to place all the FRS functions
                app = FaceRecognitionProject(frswin)
                #Keeps program responsive
                frswin.mainloop()
            #Creating second window after logging in successfully
            menu = Tk()
            menu.title("Menu")
            menu.configure(background ="gray30")
            menu.geometry("700x350")
            menu.eval('tk::PlaceWindow . center')
            menu.resizable(True,True)
            #Creating Label for home menu
            home_menu = Label(menu, text = "Home Menu",height =1,width = 10, fg = "DarkGoldenrod2", bg = "gray30", font=("Ariel",20)).place(x=270, y=10)
            #Creating Buttons for the home menu for the user to select desired function
            webcam_button = Button(menu, text= "Webcam",height =1,width = 10,fg= "gray30" , command= webcam, font= ("Ariel", 16))
            webcam_button.place(x=285, y=75)
            upload_button = Button(menu, text="Photo Upload",height =1,width = 10,fg= "gray30" ,command= upload_photo, font= ("Ariel", 16))
            upload_button.place(x=285, y=140)
            log_out = Button(menu, text="Log out",height =1,width = 10,fg= "gray30" , command= log_out, font= ("Ariel", 16))
            log_out.place(x=285,y=205)
            quit_button = Button(menu, text = "Exit",height =1,width = 10,fg= "gray30" , command= quit, font= ("Ariel", 16))
            quit_button.place(x=285, y= 270)
            menu.mainloop()
        #Else statement used if the police ID is for another department(Removes the webcam button so cannot access FRS)
        else:
            #Print this statement for the system to keep record
            print("Access Granted")
            #Lets the user know the username and password have been accepted
            messagebox.showinfo(title = "Access Granted",
                                message = "You have successfully logged in.")
            #Closes the login window in preparation to open the new window for menu
            login.withdraw()
            username_entry.delete(0,END)
            password_entry.delete(0,END)
            policeid_entry.delete(0,END)
            #Function to reset the number of attempts the user once they have been to the menu window
            def reset_attempts():
                #Reset the attempts so if different user tries to login they have 3 attempts
                global attempts
                attempts = 4
            reset_attempts()
            #Function that destroys the menu window when the exit button is pressed
            def quit():
                menu.destroy()
            #Logs the user out to the login window
            def log_out():
                login.deiconify()
                menu.destroy()
            #Photo Upload system window 
            def upload_photo():
                menu.withdraw()
                # Get the path to the user's "Downloads" folder
                downloads_folder= os.path.join(os.path.expanduser("~"), "Downloads")

                # Ask user to select a file from the "Downloads" directory
                filepath = filedialog.askopenfilename(initialdir=downloads_folder, title="Select a Photo",
                                                      filetypes = (('Photo files', "*.jpg;*.bmp;*.gif;*.png;*.jpeg"),('All files','*.*')))
                                                    
                if filepath:
                    # Specify the destination folder of the developer's choice
                    destination_folder = "Criminals"
                    
                    try:
                        # Copy the photo to the destination folder
                        shutil.copy(filepath, destination_folder)
                        print("Photo Selected")

                        # Ask user if they want to confirm, replace, or cancel the upload
                        option = messagebox.askyesno("Upload Options", "What would you like to do with the uploaded photo?\n\n"
                                                                       "Yes: Confirm the upload\n"
                                                                       "No: Replace the photo with another one\n")
                        if option:  # User confirmed to upload the photo
                            messagebox.showinfo(title = "Photo upload",
                                message = "You have successfully uploaded the photo")
                        else:  # User chose to replace the photo with another one
                            upload_photo()  # Call upload_photo function recursively to select another photo

                    except Exception as e:
                        messagebox.showerror(title = "Error!",
                            message = "Error uploading photo")
                menu.deiconify()
            #Creating second window after logging in successfully
            menu = Tk()
            menu.title("Menu")
            menu.configure(background ="gray30")
            menu.geometry("700x350")
            menu.eval('tk::PlaceWindow . center')
            menu.resizable(True,True)
            #Creating Label for home menu
            home_menu = Label(menu, text = "Home Menu",height =1,width = 10, fg = "DarkGoldenrod2", bg = "gray30", font=("Ariel",20)).place(x=270, y=10)
            #Creating Buttons for the home menu for the user to select desired function
            upload_button = Button(menu, text="Photo Upload",height =1,width = 10,fg= "gray30" ,command= upload_photo, font= ("Ariel", 16))
            upload_button.place(x=285, y=75) 
            log_out = Button(menu, text="Log out",height =1,width = 10,fg= "gray30" , command= log_out, font= ("Ariel", 16))
            log_out.place(x=285,y=160)
            quit_button = Button(menu, text = "Exit",height =1,width = 10,fg= "gray30" , command= quit, font= ("Ariel", 16))
            quit_button.place(x=285, y= 245)
            menu.mainloop()
            
    elif username == '' or password == '' or not police_id:
        messagebox.showerror(title = "Error!",
                            message = "Field Blank")
        
        
    #When the incorrect username or password is entered    
    elif (df['Username'] != username).any() and (df[df['Username'] != username]['Password'] != password).any() or (df[df['Username'] != username]['PoliceID'] != police_id).any():
        username_entry.delete(0,END)
        password_entry.delete(0,END)
        policeid_entry.delete(0,END)
        print("Access Denied")

        #Making attempts global so it can be used in this function
        global attempts
        attempts -= 1
        multiline_message = f"Username or Password not recognised \n You have {attempts} attempts remaining "
        messagebox.showinfo("Access Denied",multiline_message)
    
        if attempts <= 0:
            print("Account Locked")
            messagebox.showinfo(title = "Account Locked",
                           message = "Your account has been locked. Please try again later.")
            #Creating button file to store it's state
            BUTTON_STATE_FILE = "button_state.txt"
            DISABLE_TIME = 300  # 5 minutes in seconds

            def disable_button():
                login_button.config(state=tk.DISABLED)
                login.bind('<Return>', lambda event: None)  # Disable Enter key functionality
                # Save the time when the button was disabled
                with open(BUTTON_STATE_FILE, "w") as file:
                    file.write(str(datetime.datetime.now()))

                # Schedule re-enabling the button after the specified time interval
                login.after(DISABLE_TIME * 1000, enable_button)

            def enable_button():
                login_button.config(state=tk.NORMAL)
                login.bind('<Return>', login_button.invoke)  # Re-enable Enter key functionality
                # Remove the file that stored the button state
                if os.path.exists(BUTTON_STATE_FILE):
                    os.remove(BUTTON_STATE_FILE)
            #Running function to make sure button is disabled
            def check_button_state():
                if os.path.exists(BUTTON_STATE_FILE):
                    with open(BUTTON_STATE_FILE, "r") as file:
                        #Calculating time the account is locked for so when it is over the button is enabled again
                        disabled_time = datetime.datetime.fromisoformat(file.read())
                        elapsed_time = datetime.datetime.now() - disabled_time
                        remaining_time = DISABLE_TIME - elapsed_time.total_seconds()
                        if remaining_time > 0:
                            login_button.config(state=tk.DISABLED)
                            login.bind('<Return>', lambda event: None)  # Disable Enter key functionality
                            # Schedule re-enabling the button after remaining_time
                            login.after(int(remaining_time * 1000), enable_button)

            disable_button()
            check_button_state()
            
    #If there are errors in the code it will display error        
    else:
        messagebox.showerror(title = "Error!",
                             message = "ERROR!")
    

#Database information 
file = pathlib.Path('Database_Login.xlsx')
if file.exists():
    pass
else:
    file = Workbook()
    sheet = file.active
    sheet['A1'] = "FirstName"
    sheet['B1'] = "Surname"
    sheet['C1'] = "Username"    
    sheet['D1'] = "Password"
    sheet['E1'] = "Email"
    sheet['F1'] = "PoliceID"

    file.save('Database_Login.xlsx')
#Function to create window for registration
def registration():
    #Temporarily withdrawing window until registration is complete
    login.withdraw()
    #Creating the window to retrieve details
    registration = Tk()
    registration.title("Registration")
    registration.geometry("700x350")
    registration.configure(bg = "gray30")
    registration.resizable(True,True)
    registration.eval('tk::PlaceWindow . center')
    #Function to empty entry fields
    def empty():
        username1_entry.delete(0,END)
        password1_entry.delete(0,END)
        firstname_entry.delete(0,END)
        surname_entry.delete(0,END)
        email_entry.delete(0,END)
        police_entry.delete(0,END)
    #Submitting the data to the database    
    def submit():
        file = load_workbook('Database_Login.xlsx')
        sheet = file.active
        email_values = []
        for cell in sheet['E']:
            email_values.append(cell.value)
        username_values = []
        for cell in sheet['C']:
            username_values.append(cell.value)
        firstname = firstname_entry.get()
        surname = surname_entry.get()
        username1 = username1_entry.get()
        password1 = password1_entry.get()
        email = email_entry.get()
        police_id = police_entry.get()
        if police_id.isdigit():
            police_id = int(police_id)
        #Validation checks to make sure all data is entered and is correct
        if firstname =='' or surname =='' or username1 =='' or password1 =='' or email =='':
            messagebox.showerror(title = "Error!",
                            message = "Field Blank")
        #Checking if email already exists
        elif email in email_values:
            messagebox.showerror(title = "Error!",
                            message = "Email already in use")
        #Checking if username already exists    
        elif  username1 in username_values:
            messagebox.showerror(title = "Error!",
                            message = "Username already taken")
        #Making sure the password contains both numbers and letters
        elif password1.isalpha() or password1.isdigit():
            multiline_message = """
            Password doesn't contain any numbers or letters
            Please include letters and numbers.
            """
            messagebox.showerror("Error!",multiline_message)
        #Checking if the password contains more than 8 characters
        elif len(password1) < 8 :
            multiline_message = """
            Password doesn't contain enough characters
            Please ensure it has 8 characters.
            """
            messagebox.showerror("Error!",multiline_message)
        #Making sure the email is valid
        elif '@' not in email:
            messagebox.showerror(title = "Error!",
                            message = "Invalid Email")
        #Checking if police ID is valid
        elif police_id < 21000000 or police_id > 35000000:
            messagebox.showerror(title = "Error!",
                            message = "Invalid Police ID")
        #If the police ID is in letters prompts user with error message
        elif not police_id.isdigit():
            messagebox.showerror(title = "Error!",
                            message = "Invalid Police ID")
        #Else statement if everything successful it will save values in database
        else:
            messagebox.showinfo(title = "Success",
                                message = "Signup Successful")

            
            #Saves the registration details to a Excel database under the correct columns
            file = load_workbook('Database_Login.xlsx')
            sheet = file.active
            sheet.cell(column=1, row=sheet.max_row+1, value =firstname )
            sheet.cell(column=2, row=sheet.max_row, value =surname )
            sheet.cell(column=3, row=sheet.max_row, value =username1 )
            sheet.cell(column=4, row=sheet.max_row, value =password1 )
            sheet.cell(column=5, row=sheet.max_row, value =email )
            sheet.cell(column=6, row=sheet.max_row, value = police_id)
            file.save(r'Database_Login.xlsx')


        
    def exit():
        login.deiconify()
        registration.destroy()
    #Creating names for entering details
    Label(registration, text = "Registration", bg = "gray30",fg = "DarkGoldenrod2",font = ("Ariel",20)).place(x=270,y=30)
    Label(registration, text = "Firstname:", bg = "gray30",fg = "DarkGoldenrod2", font = ("Ariel",12)).place(x=50,y=100)
    Label(registration, text = "Surname:", bg = "gray30",fg = "DarkGoldenrod2", font = ("Ariel",12)).place(x=350 ,y=100)
    Label(registration, text = "Username:", bg = "gray30",fg = "DarkGoldenrod2", font = ("Ariel",12)).place(x=50,y=150 )
    Label(registration, text = "Password:", bg = "gray30",fg = "DarkGoldenrod2", font = ("Ariel",12)).place(x=350,y=150)
    Label(registration, text = "Email:", bg = "gray30",fg = "DarkGoldenrod2", font = ("Ariel",12)).place(x=50,y=200)
    Label(registration, text = "PoliceID:", bg = "gray30",fg = "DarkGoldenrod2", font = ("Ariel",12)).place(x=350,y=200)
    
    #Creating Entry fields for user to enter their details
    firstname_entry = tk.Entry(registration, width = 30)
    firstname_entry.place(x= 150, y= 100)
    
    surname_entry = tk.Entry(registration, width = 30)
    surname_entry.place(x= 450, y=100 )
    
    username1_entry = tk.Entry(registration, width = 30)
    username1_entry.place(x= 150, y= 150)
    
    password1_entry = tk.Entry(registration, width = 30,show = "*")
    password1_entry.place(x= 450, y=150 )
    
    email_entry = tk.Entry(registration, width = 30)
    email_entry.place(x= 150, y=200 )

    police_entry = tk.Entry(registration, width =30)
    police_entry.place(x=450, y=200)

    #Creating Buttons for Signup window
    signup_button = tk.Button(registration, text="Submit",height = 2 ,width = 7,command= submit).place(x= 120, y= 250)
    clear_button = tk.Button(registration, text = "Clear",height = 2 ,width = 7,command = empty). place(x= 345, y= 250)
    exit_button = tk.Button(registration, text = "Exit",height = 2 ,width = 7,command = exit).place(x=570, y= 250)

#Function to clear all data entry from input boxes    
def forgotpassword():
    login.withdraw()
    #Create the main window called resetpass to reset the users password
    resetpass = Tk()
    resetpass.title("Forgotten Password")
    resetpass.configure(background ="gray30")
    resetpass.geometry("700x350")
    resetpass.resizable(True,True)
    resetpass.eval('tk::PlaceWindow . center')
    df = pd.read_excel('Database_Login.xlsx')

    #Function to send code to user through email
    def check_email():
        if email_entry2.get() == '':
            messagebox.showerror(title = "Error!",
                                message = "Field Blank")
        # Check if the username exists in the spreadsheet
        elif email_entry2.get() in df['Email'].values:
            resetpass.withdraw()
            #Generates random string of numbers for the code
            code_generated = [random.randint(100000, 999999)]
            code_generated_str = ', '.join(map(str,code_generated))

            #Store sender's email and password in variable
            automated_email = 'resetpass.noreply1@gmail.com'
            sender_password = 'keap vnbv frek iqzl'
            #Retrieve the users email from the entry box
            email_receiver = email_entry2.get()

            #Identify subject and message for email
            subject = 'Password Recovery'
            body = f''' You have received this email as you have requested a password reset.
            
        Enter this code on the screen:
        {code_generated_str}

        Ensure you don't share this code with anyone.
            '''
            #Create the body and content of the email
            pr = EmailMessage()
            pr['From']= automated_email
            pr['To'] = email_receiver
            pr['Subject']= subject
            pr.set_content(body)

            #Sending the email over the server using gmail and port 587 TLS 
            with smtplib.SMTP('smtp.gmail.com',587) as smtp:
                smtp.starttls()
                smtp.login(automated_email, sender_password)
                smtp.sendmail(automated_email, email_receiver, pr.as_string())
            #Function for enter button which links runs the reset() function 
            def on_return(event):
                reset()
            def reset():
                # For Excel, you can use the pandas library to read and write data
                df = pd.read_excel('Database_Login.xlsx')
                file = load_workbook('Database_Login.xlsx')
                #Retrieve and enter all the values that are required to make a safe and successful change
                code_entered = entry_code.get()
                passwordnew = new_password.get()
                condition_email = 'Email'
                #Find the corresponding value in the correct column
                update_password = df[df[condition_email] == email_entry2.get()].index

                if code_entered == code_generated_str :
                    # Check if the code is correct
                    if not update_password.empty:
                        # Get the index of the row where the condition is met
                        update_password = update_password[0]
                        # Retrieve the old password from password column in the same row
                        old_value = df.at[update_password, 'Password']
                        # Update the value in password column to new password
                        df.at[update_password, 'Password'] = passwordnew
                        # Save the changes back to the Excel file
                        df.to_excel('Database_Login.xlsx', index=False)
                        messagebox.showinfo("Successful", "Password Reset!")
                #Print error if a field is left blank
                elif code_entered == '' or new_password == '':
                    messagebox.showerror("Error", "Field Blank")
                #Print errir if code entered is wrong
                elif code_entered != code_generated_str:
                    messagebox.showerror("Error", "Code Incorrect")
                #If everything correct the username doesn't exist
                else:
                    messagebox.showerror("Error", "Username not found.")
                    
            #Function to return to the login screen
            def exit():
                login.deiconify()
                new_pass.destroy()
            #Creating window to create interactive user interface and adding the widgets
            new_pass = Tk()
            new_pass.title("Reset Password")
            new_pass.configure(background ="gray30")
            new_pass.geometry("700x350")
            new_pass.resizable(True,True)
            new_pass.eval('tk::PlaceWindow . center')
            #Creating labels so user knows where to enter what value e.g. code and new password
            label_code = tk.Label(new_pass, text="Code:",fg = "DarkGoldenrod2",bg="gray30", font = ("Ariel", 15))
            label_code.place(x=65, y= 80)
            entry_code = tk.Entry(new_pass, width = 65) 
            entry_code.place(x=215, y =85)
            # Prompt the user to enter a new password
            label_new_password = tk.Label(new_pass, text="New Password:",fg = "DarkGoldenrod2" ,bg="gray30", font = ("Ariel", 15))
            label_new_password.place(x=65, y= 150)
            new_password = Entry(new_pass, show="*", width =65) 
            new_password.place(x=215, y =155)
            #Creating the button for final window to change the password and check the code entered
            reset_button = Button(new_pass, text = "Reset",fg= "gray30" ,height = 2 ,width = 10, command= reset, font= ("Ariel", 10))
            reset_button.place(x=150, y=250)
            new_pass.bind('<Return>',on_return)
            return_button = Button(new_pass, text = "Exit",fg= "gray30",height = 2 ,width = 10 , command= exit, font= ("Ariel", 10))
            return_button.place(x=500, y=250)

        #Else statement if email entered doesn't exist or invalid email
        else:
            messagebox.showerror(title = "Error!",
                                message = "Email Doesn't exist!")
            
        
    def on_enter(event):
        check_email()
    #Function to return to login screen and destroy reset password window
    def withdraw():
        login.deiconify()
        resetpass.destroy()
    #label for entry box
    Label(resetpass, text = "Email :", bg = "gray30",fg = "DarkGoldenrod2", font = ("Ariel",18)).place(x=90,y=110)
    #Creating entry box for user to enter their email
    email_entry2 = Entry(resetpass, width = 65)
    email_entry2.place(x= 215, y=115)
    #Creating the enter button and linking it to the enter key on the keyboard for the user to submit details
    enter_button = Button(resetpass, text="Submit",width = 10,height = 2 ,command= check_email,font = ("Ariel",10)).place(x= 175, y= 225)
    resetpass.bind("<Return>",on_enter)
    #Creating the button to return to the login screen
    return_button = Button(resetpass, text="Return",width = 10,height = 2 ,command= withdraw,font = ("Ariel",10)).place(x= 475, y= 225)



    




# create the label and entry for the username
username_label = Label(login, text= "Username:",bg = "gray30" ,fg= "DarkGoldenrod2", font = ("Ariel",20))
username_label.place(x=110,y=50)
username_entry = tk.Entry(login ,width = 55)
username_entry.place(x=250,y=60)

# create the label and entry for the password
password_label = tk.Label(login, text="Password:",bg = "gray30" ,fg= "DarkGoldenrod2", font = ("Ariel",20))
password_label.place(x=110.5,y=110)
password_entry = tk.Entry(login, show="*", width = 55)
password_entry.place(x=250,y=120) 

#Create the label and entry for the police ID
id_label = tk.Label(login, text="Police ID:",bg = "gray30" ,fg= "DarkGoldenrod2", font = ("Ariel",20))
id_label.place(x=111,y=170)
policeid_entry = tk.Entry(login, width = 55)
policeid_entry.place(x=250,y=180)

# create a button that will run the check_credentials function when clicked
login_button = Button(login, text="Login",height =2,width = 10, command= check_credentials)
login_button.place(x= 100, y= 250)
login.bind("<Return>",on_enter)
registration_button = Button(login, text = "Registration",height =2,width = 10, command =  registration). place(x= 250, y= 250)
forPass_button = Button(login, text = "Forgot Password",height =2,width = 15, command = forgotpassword). place(x= 387.5, y= 250)
exit_button = Button(login, text = "Exit",height =2,width = 10,command = lambda:login.destroy()).place(x=550, y= 250)

#Mainlooping window
login.mainloop()
