*** Settings ***
Library  SeleniumLibrary             
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginofficer
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${a_Edit}             //a[contains(text(),'แก้ไขข้อมูลส่วนตัว')]
${EditInputFN}        //input[@id='firstName']
${EditInputLN}        //input[@id='lastName']
${EditInputPW}        //input[@id='password']
${BtnEdit}            //button[contains(text(),'แก้ไขข้อมูลเจ้าหน้าที่')]
${ErrorTxt}           //div[@class="error text-center"]
${ExcelData}          05_Data_EditProfile.xlsx
${row}                28
*** Test Cases ***
TC Admin Log 
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser  ${URL}    ${Chrome} 
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            ${Email}    Read Excel Cell    ${i}       3
            Input Text    ${LogInputEmail}    ${Email}
            ${password}    Read Excel Cell    ${i}    6
            Input Password    ${LogInputPassword}    ${password}

            Click Button    ${BtnLogin}
            Sleep    2s
            Click Link    ${a_Edit}
            
            ${FN}    Read Excel Cell    ${i}    4
            IF    "${FN}" == "None"
                Input Text    ${EditInputFN}    ${EMPTY}
            ELSE
                Input Text    ${EditInputFN}   ${FN}
            END
            
            ${LN}    Read Excel Cell    ${i}    5
            IF    "${LN}" == "None"
                Input Text    ${EditInputLN}    ${EMPTY}
            ELSE
                Input Text    ${EditInputLN}     ${LN}
            END

            ${NewPW}    Read Excel Cell    ${i}    7
            IF    "${NewPW}" == "None"
                Input Text    ${EditInputPW}    ${EMPTY}
            ELSE
                Input Password    ${EditInputPW}    ${NewPW}
            END
            
            Click Button    ${BtnEdit}

            ${expResult}    Read Excel Cell    ${i}    8
            ${Result}    Run Keyword And Return Status       Title Should Be    ${expResult} 
            ${ResultTitle}    Run Keyword And Return Status       Title Should Be   จองหอพักในมหาวิทยาลัยแม่โจ้
            ${Titel}    Get Title
            IF    ${Result}
                Write Excel Cell    ${i}    9    Pass
                Write Excel Cell    ${i}    10    Title Page : ${Titel}
            ELSE IF  ${ResultTitle}
                Write Excel Cell    ${i}    9    Fail
                Write Excel Cell    ${i}    10    Title Page : ${Titel}
            ELSE
                ${valMsgFN}    Get Element Attribute    ${EditInputFN}    validationMessage
                ${valMsgLN}    Get Element Attribute    ${EditInputLN}    validationMessage
                ${valMsgPW}    Get Element Attribute    ${EditInputPW}    validationMessage

                IF    '${valMsgFN}' != ''
                    Write Excel Cell    ${i}    10    Email : ${valMsgFN}
                    
                ELSE IF    '${valMsgLN}' != ''
                    Write Excel Cell    ${i}    10    Password : ${valMsgLN}
                ELSE IF    '${valMsgPW}' != ''
                    Write Excel Cell    ${i}    10    Password : ${valMsgPW}
                    
                    Write Excel Cell    ${i}    10    Title Page : ${Titel}
                END
                Write Excel Cell    ${i}    9    Fail
            END
            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents
    
    