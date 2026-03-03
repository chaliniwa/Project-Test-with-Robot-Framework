*** Settings ***
Library  SeleniumLibrary             
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}    http://localhost:8082/ProjectWeb/loginadmin
${Chrome}    Chrome
${locEmail}     //input[@id='email']
${locPass}    //input[@id='password']
${locLoginBtn}    //button[contains(text(),'เข้าสู่ระบบ')]
${errortext-center}    //div[@class='error text-center']
${ExcelData}    11_Data_LoginAdmin.xlsx
${row}    25
*** Test Cases ***
TC Admin Log 
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser  ${URL}    ${Chrome} 
            ...    option=add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2
            ${email}    Read Excel Cell    ${i}    3
            IF    "${email}" == "None"
                Input Text    ${locEmail}   ${EMPTY}
            ELSE
                Input Text    ${locEmail}   ${email}
            END
            
            ${pass}    Read Excel Cell    ${i}   4
            IF    "${pass}" == "None"
                Input Password    ${locPass}    ${EMPTY}
            ELSE
                Input Password    ${locPass}    ${pass}
            END
            
            Click Button    ${locLoginBtn}
            Sleep    5s
            ${expTitel}    Read Excel Cell    ${i}    5
            ${Result}    Run Keyword And Return Status    Title Should Be    ${expTitel} 
            ${Titel}    Get Title
            IF    ${Result}
                Write Excel Cell    ${i}    6    Pass
                
                Write Excel Cell    ${i}    7    Title Page : ${Titel}
            ELSE
                ${valMsgEmail}    Get Element Attribute    ${locEmail}    validationMessage
                ${valMsgPass}     Get Element Attribute    ${locPass}     validationMessage
                IF    '${valMsgEmail}' != ''
                    Log   emailval : ${valMsgEmail}
                    Write Excel Cell    ${i}    7    Email : ${valMsgEmail}
                    
                ELSE IF    '${valMsgPass}' != ''
                    Write Excel Cell    ${i}    7    Password : ${valMsgPass}
                ELSE
                    
                    Write Excel Cell    ${i}    7    Title Page : ${Titel}
                END
                Write Excel Cell    ${i}    6    Fail
            END
            
            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents
    