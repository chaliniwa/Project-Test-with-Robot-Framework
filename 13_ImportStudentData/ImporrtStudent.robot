*** Settings ***
Library    SeleniumLibrary             
Library    String
Library    ExcelLibrary

*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginadmin
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${BtnImportStu}       //a[contains(text(),'เพิ่มข้อมูลนักศึกษา')]
${LOC_INPUT_FILE}     //input[@type='file']
${BtnUp}              //button[contains(text(),'อัปโหลด')]
${ERR_500_LOCATOR}    //h1[contains(text(),'HTTP Status 500')]
${ExcelData}          12_Data_ ImportStudentData.xlsx
${row}                14

*** Test Cases ***
TC Import Student 
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser    ${URL}    ${Chrome} 
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.3s

            # Login Process
            ${AddminEmail}    Read Excel Cell    ${i}    2
            ${AddminPass}     Read Excel Cell    ${i}    3
            Input Text        ${LogInputEmail}      ${AddminEmail}
            Input Password    ${LogInputPassword}   ${AddminPass}
            Click Button      ${BtnLogin}

            # เข้าหน้าอัปโหลด
            Wait Until Element Is Visible    ${BtnImportStu}    10s
            Click Element     ${BtnImportStu}
            
            # จัดการเรื่องไฟล์
            ${FILE_NAME}    Read Excel Cell    ${i}    5
            ${FILE_NAME_STR}    Convert To String    ${FILE_NAME}

            IF    '${FILE_NAME_STR}' == 'None' or '${FILE_NAME_STR}' == ''
                Log    แถวที่ ${i} ไม่ระบุไฟล์
            ELSE
                Choose File    ${LOC_INPUT_FILE}    C:/Users/icefe/Downloads/${FILE_NAME_STR}
            END
            
            # คลิกปุ่มอัปโหลด
            Wait Until Element Is Visible    ${BtnUp}    10s
            Click Button    ${BtnUp}
            
            ${msg}    Handle Alert    action=ACCEPT
            Sleep    3s 
            
            ${is_server_error}    Run Keyword And Return Status    Wait Until Page Contains Element    ${ERR_500_LOCATOR}    timeout=5s
            ${is_conn_reset}    Run Keyword And Return Status    Title Should Be    localhost
                
            IF    ${is_server_error}
                Write Excel Cell    ${i}    7    Fail
                Write Excel Cell    ${i}    8    Server Error 500: ${msg}
            ELSE IF    ${is_conn_reset}
                Write Excel Cell    ${i}    7    Fail
                Write Excel Cell    ${i}    8    Connection Reset
            ELSE
                # ตรวจสอบความสำเร็จ
                ${success}    Run Keyword And Return Status    Page Should Contain    บันทึกข้อมูลสำเร็จ
                IF    ${success}
                    Write Excel Cell    ${i}    7    Pass
                    Write Excel Cell    ${i}    8    อัปโหลดสำเร็จ: ${msg}
                ELSE                      
                    Write Excel Cell    ${i}    7    Fail
                    Write Excel Cell    ${i}    8    ระบบแจ้งเตือน: ${msg}
                END
            END
            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents