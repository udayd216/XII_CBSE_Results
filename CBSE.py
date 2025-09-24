import base64
import csv
from msilib.schema import File
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.common.exceptions import NoSuchElementException
from csv import writer
import time
import requests
import json
from PIL import Image
import oracledb
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
from selenium.common.exceptions import UnexpectedAlertPresentException

import cv2
import typing
import numpy as np
import pandas as pd
import openpyxl
import urllib.request 
from PIL import Image 
import requests

from mltu.inferenceModel import OnnxInferenceModel
from mltu.utils.text_utils import ctc_decoder, get_cer
from tqdm import tqdm
from mltu.configs import BaseModelConfigs

oracledb.init_oracle_client(lib_dir=r"D:\app\udaykumard\product\instantclient_23_6")
conn = oracledb.connect(user='RESULT', password='LOCALDEV', dsn='192.168.15.208:1521/orcldev')
cur = conn.cursor()


driver = webdriver.Chrome()
driver.maximize_window()

# def Insert_CBSE_SeniorInter_Details():
    
v_process_user = 'C1'
v_displaytype = 'CHANDRA_DESKTOP'
    
if (v_process_user == 'C1'): 
    start_sno = 1; end_sno = 150
elif (v_process_user == 'C2'): 
    start_sno = 7201; end_sno = 7400
elif (v_process_user == 'C3'): 
    start_sno = 7401; end_sno = 8100
elif (v_process_user == 'C4'): 
    start_sno = 2101; end_sno = 2800
elif (v_process_user == 'C5'): 
    start_sno = 2801; end_sno = 3500
elif (v_process_user == 'C6'): 
    start_sno = 3501; end_sno = 4200
elif (v_process_user == 'C7'): 
    start_sno = 4201; end_sno = 4900                
elif (v_process_user == 'C8'): 
    start_sno = 4901; end_sno = 5600                
elif (v_process_user == 'C9'): 
    start_sno = 5601; end_sno = 6300                
elif (v_process_user == 'C10'): 
    start_sno = 6301; end_sno = 7000                

Sno = start_sno  

str_Jeeappno = \
    "SELECT ADMNO, SCHOOLCODE, ADMITCARDID, BRANCH,  COURSE_NAME, BATCH_NAME, SUBBATCH, HTNO FROM I_RESULT_XII_CBSE_2025 WHERE PROCESS_STATUS='P'  AND SNO >='"+str(start_sno)+"' AND  SNO <='"+str(end_sno)+"' ORDER BY SNO"    

cur.execute(str_Jeeappno)
res = cur.fetchall()


for row in res:
    v_Admno = row[0] 
    v_SCode = row[1] 
    v_ACard = row[2] 
    v_Branch = row[3]
    v_Course = row[4]
    v_Batch = row[5]
    v_SubBatch = row[6]
    v_HTNO = row[7]

    max_attempts = 20
    attempts = 0
    login_successful = False
    out_val = ""
    
    try:  
        driver.get("https://cbseresults.nic.in/class_xii_jh_2025/ClassTwelfth_bn_2025.htm")
    
        v_ROLLNO = driver.find_element(By.NAME, "regno")
        v_ROLLNO.send_keys(v_HTNO)

        v_SCHOOLNO = driver.find_element(By.NAME, "sch")
        v_SCHOOLNO.send_keys(v_SCode)

        v_ADMITCARDID = driver.find_element(By.NAME, "admid")
        v_ADMITCARDID.send_keys(v_ACard)

        submit_button = driver.find_element(By.NAME,'B2')
        submit_button.click()
        time.sleep(0.5)
        src = driver.find_element(By.XPATH, '/html/body').text                    
        o_ROLLNO     = driver.find_element(By.XPATH, '/html/body/div/table[1]/tbody/tr[1]/td[2]/font').text
        o_CANDNAME   = driver.find_element(By.XPATH, '/html/body/div/table[1]/tbody/tr[2]/td[2]/font/b').text
        o_MNAME      = driver.find_element(By.XPATH, '/html/body/div/table[1]/tbody/tr[3]/td[2]/font').text
        o_FNAME      = driver.find_element(By.XPATH, '/html/body/div/table[1]/tbody/tr[4]/td[2]/font').text
        o_SCHOOL     = driver.find_element(By.XPATH, '/html/body/div/table[1]/tbody/tr[5]/td[2]/font').text

        o_SUB1_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[2]/td[1]/font').text
        o_SUB1_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[2]/td[2]/font').text
        o_SUB1_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[2]/td[3]/font').text
        o_SUB1_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[2]/td[4]/font').text
        o_SUB1_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[2]/td[5]/font').text
        o_SUB1_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[2]/td[6]/font').text

        o_SUB2_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[3]/td[1]/font').text
        o_SUB2_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[3]/td[2]/font').text
        o_SUB2_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[3]/td[3]/font').text
        o_SUB2_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[3]/td[4]/font').text
        o_SUB2_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[3]/td[5]/font').text
        o_SUB2_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[3]/td[6]/font').text

        o_SUB3_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[4]/td[1]/font').text
        o_SUB3_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[4]/td[2]/font').text
        o_SUB3_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[4]/td[3]/font').text
        o_SUB3_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[4]/td[4]/font').text
        o_SUB3_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[4]/td[5]/font').text
        o_SUB3_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[4]/td[6]/font').text

        o_SUB4_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[5]/td[1]/font').text
        o_SUB4_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[5]/td[2]/font').text
        o_SUB4_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[5]/td[3]/font').text
        o_SUB4_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[5]/td[4]/font').text
        o_SUB4_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[5]/td[5]/font').text
        o_SUB4_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[5]/td[6]/font').text

        o_SUB5_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[6]/td[1]/font').text
        o_SUB5_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[6]/td[2]/font').text
        o_SUB5_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[6]/td[3]/font').text
        o_SUB5_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[6]/td[4]/font').text
        o_SUB5_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[6]/td[5]/font').text
        o_SUB5_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[6]/td[6]/font').text

        o_SUB6_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[7]/td[1]/font').text
        o_SUB6_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[7]/td[2]/font').text
        o_SUB6_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[7]/td[3]').text
        o_SUB6_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[7]/td[4]').text
        o_SUB6_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[7]/td[5]/font').text
        o_SUB6_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[7]/td[6]/font').text

        o_SUB7_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[8]/td[1]/font').text
        o_SUB7_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[8]/td[2]/font').text
        o_SUB7_NAME  = o_SUB7_NAME.replace('&','AND')

        o_SUB7_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[8]/td[3]').text
        o_SUB7_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[8]/td[4]').text
        o_SUB7_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[8]/td[5]/font').text
        o_SUB7_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[8]/td[6]/font').text

        o_SUB8_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[9]/td[1]/font').text
        o_SUB8_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[9]/td[2]/font').text
        o_SUB8_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[9]/td[3]').text
        o_SUB8_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[9]/td[4]').text
        o_SUB8_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[9]/td[5]/font').text
        o_SUB8_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[9]/td[6]/font').text

        if (src.__contains__("Additional Subject")):
            o_SUB9_CODE  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[11]/td[1]/font').text
            o_SUB9_NAME  = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[11]/td[2]/font').text
            o_SUB9_TH    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[11]/td[3]/font').text
            o_SUB9_PR    = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[11]/td[4]/font').text
            o_SUB9_TOT   = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[11]/td[5]/font').text
            o_SUB9_GRADE = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[11]/td[6]/font').text
        else:
            o_SUB9_CODE  = "--"
            o_SUB9_NAME  = "--"
            o_SUB9_TH    = "--"
            o_SUB9_PR    = "--"    
            o_SUB9_TOT   = "--"    
            o_SUB9_GRADE = "--"    

        if (src.__contains__("Additional Subject")):
            o_RESULT     = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[12]/td[2]/b[1]/font').text                     
        else:
            o_RESULT     = driver.find_element(By.XPATH, '/html/body/div/div/center/table/tbody/tr[10]/td[2]/b[1]/font').text  

        insert_Jeemain_result = \
            "INSERT INTO TEMP_SRCBSE_2025 (SLNO, HTNO, NAME, MNAME, FNAME, SCHOOL, SUB1_CODE, SUB1_NAME, SUB1_TH, SUB1_PR, SUB1_TOT, SUB1_GRADE,  \
            SUB2_CODE, SUB2_NAME, SUB2_TH, SUB2_PR, SUB2_TOT, SUB2_GRADE, SUB3_CODE, SUB3_NAME, SUB3_TH, SUB3_PR, SUB3_TOT, SUB3_GRADE, \
            SUB4_CODE, SUB4_NAME, SUB4_TH, SUB4_PR, SUB4_TOT, SUB4_GRADE, SUB5_CODE, SUB5_NAME, SUB5_TH, SUB5_PR, SUB5_TOT, SUB5_GRADE, \
            SUB6_CODE, SUB6_NAME, SUB6_TH, SUB6_PR, SUB6_TOT, SUB6_GRADE, SUB7_CODE, SUB7_NAME, SUB7_TH, SUB7_PR, SUB7_TOT, SUB7_GRADE, \
            SUB8_CODE, SUB8_NAME, SUB8_TH, SUB8_PR, SUB8_TOT, SUB8_GRADE, SUB9_CODE, SUB9_NAME, SUB9_TH, SUB9_PR, SUB9_TOT, SUB9_GRADE, \
            RESULT, ADMNO, ADMSLNO, PROCESS_STATUS, PROCESS_USER) \
            VALUES (OUT_CBSEXII2025_SEQ.NEXTVAL,'"+ str(o_ROLLNO) +"', '"+ str(o_CANDNAME) +"','"+ o_MNAME +"', '"+ o_FNAME +"', '"+ o_SCHOOL + "', \
            '"+ o_SUB1_CODE +"', '"+ o_SUB1_NAME  +"', '"+ o_SUB1_TH +"', '"+ o_SUB1_PR +"', '"+ o_SUB1_TOT +"', '"+ o_SUB1_GRADE +"', \
            '"+ o_SUB2_CODE +"', '"+ o_SUB2_NAME  +"', '"+ o_SUB2_TH +"', '"+ o_SUB2_PR +"', '"+ o_SUB2_TOT +"', '"+ o_SUB2_GRADE +"', \
            '"+ o_SUB3_CODE +"', '"+ o_SUB3_NAME  +"', '"+ o_SUB3_TH +"', '"+ o_SUB3_PR +"', '"+ o_SUB3_TOT +"', '"+ o_SUB3_GRADE +"', \
            '"+ o_SUB4_CODE +"', '"+ o_SUB4_NAME  +"', '"+ o_SUB4_TH +"', '"+ o_SUB4_PR +"', '"+ o_SUB4_TOT +"', '"+ o_SUB4_GRADE +"', \
            '"+ o_SUB5_CODE +"', '"+ o_SUB5_NAME  +"', '"+ o_SUB5_TH +"', '"+ o_SUB5_PR +"', '"+ o_SUB5_TOT +"', '"+ o_SUB5_GRADE +"', \
            '"+ o_SUB6_CODE +"', '"+ o_SUB6_NAME  +"', '"+ o_SUB6_TH +"', '"+ o_SUB6_PR +"', '"+ o_SUB6_TOT +"', '"+ o_SUB6_GRADE +"', \
            '"+ o_SUB7_CODE +"', '"+ o_SUB7_NAME  +"', '"+ o_SUB7_TH +"', '"+ o_SUB7_PR +"', '"+ o_SUB7_TOT +"', '"+ o_SUB7_GRADE +"', \
            '"+ o_SUB8_CODE +"', '"+ o_SUB8_NAME  +"', '"+ o_SUB8_TH +"', '"+ o_SUB8_PR +"', '"+ o_SUB8_TOT +"', '"+ o_SUB8_GRADE +"', \
            '"+ o_SUB9_CODE +"', '"+ o_SUB9_NAME  +"', '"+ o_SUB9_TH +"', '"+ o_SUB9_PR +"', '"+ o_SUB9_TOT +"', '"+ o_SUB9_GRADE +"', \
            '"+ o_RESULT +"',  '"+ str(v_Admno) +"', '"+ str('9999') +"', 'DONE', '"+ v_process_user +"')"
        
        print("SQL Query:", insert_Jeemain_result)  # Print SQL query for debugging
        cur.execute(insert_Jeemain_result) # Execute an INSERT statement
        
        update_Status = "UPDATE I_RESULT_XII_CBSE_2025 SET PROCESS_STATUS = 'DONE', CREATEDDATE = SYSDATE WHERE HTNO = '"+ str(v_HTNO) +"'"
        cur.execute(update_Status) # Execute an UPDATE statement
        conn.commit() # Commit the changes to the database

        
    except Exception as e:
        print(e)
        update_Status = "UPDATE I_RESULT_XII_CBSE_2025 SET PROCESS_STATUS = 'NA', CREATEDDATE = SYSDATE WHERE HTNO = '"+ str(v_HTNO) +"'"
        cur.execute(update_Status) # Execute an UPDATE statement
        conn.commit() # Commit the changes to the database

        
        
                                     
driver.quit()

