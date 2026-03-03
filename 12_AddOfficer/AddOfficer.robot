*** Settings ***
Library  SeleniumLibrary             
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginadmin
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${a_AddOfficer}       //a[contains(text(),'เพิ่มเจ้าหน้าที่')]
${InputFN}            //input[@id='firstName']
${InputLN}            //input[@id='lastName']
${InputId}            //input[@id='email']
${InputPW}            //input[@id='password']
${BtnAddOfficer}      //button[contains(text(),'เพิ่มเจ้าหน้าที่')]
${ExcelData}          13_Data_AddOfficer.xlsx
${row}                38

*** Test Cases ***
TC Add Officer 
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'

            Open Browser  ${URL}    ${Chrome} 
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            ${AddminEmail}    Read Excel Cell    ${i}       3
            Input Text        ${LogInputEmail}    ${AddminEmail}
            ${AddminPass}    Read Excel Cell    ${i}       4
            Input Password    ${LogInputPassword}    ${AddminPass}

            Click Button      ${BtnLogin}
            Click Element    ${a_AddOfficer}
            
            ${FN}    Read Excel Cell    ${i}    5
            IF    "${FN}" == "None"
                Input Text    ${InputFN}    ${EMPTY}
            ELSE
                Input Text    ${InputFN}    ${FN}
            END
            
            ${LN}    Read Excel Cell    ${i}    6
            IF    "${LN}" == "None"
                Input Text    ${InputLN}    ${EMPTY}
            ELSE
                Input Text    ${InputLN}    ${LN}
            END
            
            ${ID}    Read Excel Cell    ${i}    7
            IF    "${ID}" == "None"
                Input Text    ${InputId}    ${EMPTY}
            ELSE
                Input Text    ${InputId}    ${ID}
            END
            
            ${PW}    Read Excel Cell    ${i}    8
            IF    "${PW}" == "None"
                Input Text    ${InputPW}    ${EMPTY}
            ELSE
                Input Text    ${InputPW}    ${PW}
            END

            Click Button    ${BtnAddOfficer}

            ${expResult}    Read Excel Cell    ${i}    9
            ${Result}    Run Keyword And Return Status       Title Should Be    ${expResult} 
            ${ResultTitle}    Run Keyword And Return Status       Title Should Be   จองหอพักในมหาวิทยาลัยแม่โจ้
            ${Titel}    Get Title
            IF    ${Result}
                Write Excel Cell    ${i}    10    Pass
                Write Excel Cell    ${i}    11    Title Page : ${Titel}
            ELSE IF  ${ResultTitle}
                Write Excel Cell    ${i}    10    Fail
                Write Excel Cell    ${i}    11    Title Page : ${Titel}
            ELSE
                ${valMsgFN}    Get Element Attribute    ${InputFN}    validationMessage
                ${valMsgLN}    Get Element Attribute    ${InputLN}    validationMessage
                ${valMsgId}    Get Element Attribute    ${InputId}    validationMessage
                ${valMsgPW}    Get Element Attribute    ${InputPW}    validationMessage

                IF    '${valMsgFN}' != ''
                    Write Excel Cell    ${i}    11    FirstName : ${valMsgFN}
                ELSE IF    '${valMsgLN}' != ''
                    Write Excel Cell    ${i}    11    LastName : ${valMsgLN}
                ELSE IF    '${valMsgId}' != ''
                    Write Excel Cell    ${i}    11    Id/Email : ${valMsgId}
                ELSE IF    '${valMsgPW}' != ''
                    Write Excel Cell    ${i}    11    Password : ${valMsgPW}
                END
                Write Excel Cell    ${i}    10    Fail
            END
            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents


        