
import win32com.client
import pandas as pd
import os
import base64
from googletrans import Translator


# Start an instance of Excel and outlook
excel = win32com.client.Dispatch("Excel.Application")
outlook = win32com.client.Dispatch('outlook.application')

#Using this module, On email body We are pasting the screenshot of tool with some certain selection which help user to raise ticket
def image_to_base64(image_path):
    """Convert an image file to a base64 encoded string."""
    with open(image_path, "rb") as img_file: #open file as read only binary format
        return base64.b64encode(img_file.read()).decode('utf-8') #change image encoding Base64-encoded

#converting text in excel(english) into turkish language and writing same in email body
def translate_to_turkish(text):
    translator = Translator()
    translated = translator.translate(text, src='en', dest='tr')
    
    # Check if the translation was successful
    if translated and translated.text:
        return translated.text
    else:
        return "no result"

# Get the path of the current script

script_path = os.path.abspath(__file__)
path1=script_path.replace("MultiLanguageMailsender.py","")

# Make Excel visible (optional)
excel.Visible = True

# Open an existing workbook with issues which we need to send to requestor

workbook = excel.Workbooks.open(path1+ "file_with_issues.xlsx") 
ws=workbook.Sheets("Open")
df=pd.DataFrame()
for i in range(3,5+3):
   cell_value=ws.cells(i,4)#column C requestID
   cell_value1=ws.cells(i,8) #Column G request.Owner reciepit email address
   cell_value2=ws.cells(i,27)# column Z Old ticket number 'TCT91832'
   s1=ws.cells(i,12)
   s2=str(s1)
   error1=translate_to_turkish(s2)
   
        #Column K error name want to paste on emailbody
   if len(cell_value1)>0:
        recipient = cell_value1
        subject = 'Action Required: '+str(cell_value2)
        body = "Sayın Uygulama Kullanıcısı"
        mail = outlook.CreateItem(0)  # 0: olMailItem
        mail.To = recipient
        mail.Subject = subject
        img_base64 = image_to_base64(path1+'img1.jpg') #This is screenshot of tool
        mail.htmlbody=html_content = f'''
                <html>
                <head></head>
                <body>
                        Sayın Uygulama Kullanıcısı,
                        <p>Talebiniz {cell_value} satış sipariş numarası için {cell_value2} sistemde bir sorun var.</p>
                                <a href="https://mytoollink">Application Support</a></p>
                                <p>Gönderim bilgilerinizi aşağıdaki gibi doldurun:</p>
                                <img src="data:image/png;base64,{img_base64}" alt="Embedded Image">
                                <p>Gönderim bilgilerinizi aşağıdaki gibi doldurun:<br>
                                ESatış sipariş numarası:mir: {cell_value2}<br>
                                Talep no: {cell_value}<br>
                                hatanın nedeni: {error1}</p>
                                <p> ******************************************************************************</p>

                                Dear Application user,
                                <p>Your Request {cell_value} for sales order no {cell_value2} have some problem in system.</p>
                                <a href="https://myapplication.com">Application Support</a></p>
                                <p>Complete the ticket details as below:</p>
                                <img src="data:image/png;base64,{img_base64}" alt="Embedded Image">
                                <p>Paste the following text into the ticket description:<br>
                                Sales order no: {cell_value2}<br>
                                Request no: {cell_value}<br>
                                Issue error: {s2}</p>
                </body>
                </html>
                '''
        try:
                # Send the email
                #mail.Send()
                mail.save() #saving the email for review
                print(str(cell_value)+" Completed")
                print(f"Email sent to {recipient}")
        except Exception as e:
                print(f"Failed to send email to {recipient}. Error: {e}")

print("All emails have been processed.")
workbook.Close(SaveChanges=False)

