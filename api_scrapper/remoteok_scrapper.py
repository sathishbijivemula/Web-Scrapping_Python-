import requests
import xlwt
from xlwt import Workbook
#from bs4 import BeautifulSoup
import smtplib
from os.path import basename
from email.mime.multipart import MIMEMultipart 
from email.mime.application import MIMEApplication
from email.mime.text import MIMEText
from email.utils import formatdate, COMMASPACE

BASE_URL="https://remoteok.io/api/"
USER_AGENT='Mozilla/5.0 (Macintosh; Intel Mac OS X 12_0_1) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/96.0.4664.45 Safari/537.36'
REQUEST_HEADER={'User-Agent': USER_AGENT,
                 'Accept-Language': 'en-US,en;q=0.5'
                }


def output_jobs_to_xls(data):
    wb = Workbook()
    job_sheet=wb.add_sheet('Jobs')
    headers=list(data[0].keys())
    
    for i in range(len(headers)):
        job_sheet.write(0,i,headers[i])

    for i in range(len(data)):
        job=data[i]
        values=list(job.values())
        for j in range(len(values)):
            job_sheet.write(i+1,j,values[j])
    wb.save('remoteok_jobs.xls')


def get_job_postinsg():
    res=requests.get(BASE_URL,headers=REQUEST_HEADER)
    if res.status_code==200:
        return res.json()
    else:
        print("Error fetching data from remoteok.io")
        return None


def send_email(send_from,subject, send_to, text, files=None):
    assert isinstance(send_to, list)
    msg=MIMEMultipart()
    msg['From']=send_from
    msg['To']=COMMASPACE.join(send_to)
    msg['Date']=formatdate(localtime=True)
    msg['Subject']=subject
    msg.attach(MIMEText(text))

    for file  in files or []:
        with open( file,'rb') as fil:
            part = MIMEApplication(
                fil.read(),
                Name=basename(file)
            )
            part['Content-Disposition']=f'attachment; filename="{basename(file)}"'
            msg.attach(part)

    smtp=smtplib.SMTP('smtp.gmail.com',587)
    smtp.starttls()
    smtp.login('**********@gmail.com',"***************") # use app password for gmail
    smtp.sendmail(send_from, send_to, msg.as_string())
    smtp.close()


if __name__ == "__main__":
    json=get_job_postinsg()[1:] # first element is metadata
    output_jobs_to_xls(json)
    send_email('**********@gmail.com','Job Postings',['**********@gmail.com'],'Please find the attached job listings.',files=['remoteok_jobs.xls'])


