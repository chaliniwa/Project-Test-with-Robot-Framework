*** Settings ***
Library  SeleniumLibrary             
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginofficer
${Chrome}             Chrome
${locEmail}           //input[@id='email']
${locPass}            //input[@id='password']
${locLoginBtn}        //button[contains(text(),'เข้าสู่ระบบ')]
${errortext-center}   //div[@class='error text-center']
${ExcelData}          04_Data_LoginOfficer.xlsx
${row}                21
*** Test Cases ***
TC Officer Log 
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser  ${URL}    ${Chrome} 
            ...    option=add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.1
            ${Email}    Read Excel Cell    ${i}    3
            IF    "${Email}" == "None"
                Input Text    ${locEmail}   ${EMPTY}
            ELSE
                Input Text    ${locEmail}   ${Email}
            END
            
            ${pass}    Read Excel Cell    ${i}   4
            IF    "${pass}" == "None"
                Input Password    ${locPass}    ${EMPTY}
            ELSE
                Input Password    ${locPass}    ${pass}
            END
            
            Click Button    ${locLoginBtn}
            ${expResult}    Read Excel Cell    ${i}    5
            ${Result}    Run Keyword And Return Status       Title Should Be    ${expResult} 
        
            IF    ${Result}
                Write Excel Cell    ${i}    6    Pass
            ELSE
                # 1. ตรวจสอบข้อความ Error สีแดงบนหน้าจอ (กรณีกรอกครบแต่ข้อมูลผิด)
                ${hasErrorElement}    Run Keyword And Return Status    Element Should Be Visible    ${errortext-center}
                
                IF    ${hasErrorElement}
                    ${actualError}    Get Text    ${errortext-center}
                    Write Excel Cell    ${i}    7    ${actualError}
                
                ELSE
                    # 2. ถ้าไม่มีข้อความสีแดง ให้เช็ค Browser Validation (กรณีลืมกรอกข้อมูล)
                    # ตรวจสอบก่อนว่ายังอยู่ในหน้าที่มีช่อง Input หรือไม่ เพื่อป้องกัน JavaScript Error
                    ${inputExists}    Run Keyword And Return Status    Element Should Be Visible    ${locEmail}
                    
                    IF    ${inputExists}
                        # ใช้ Selenium Keyword ดึง validationMessage แทนการใช้ Execute JavaScript
                        ${valMsgId}      Get Element Attribute    ${locEmail}    validationMessage
                        ${valMsgPass}    Get Element Attribute    ${locPass}      validationMessage
                        
                        IF    '${valMsgId}' != ''
                            Write Excel Cell    ${i}    7   ID : ${valMsgId}
                        ELSE IF    '${valMsgPass}' != ''
                            Write Excel Cell    ${i}    7   Password : ${valMsgPass}
                        END
                    ELSE
                        # กรณีไม่เจอทั้ง Error และช่อง Input (เช่น หน้าเว็บค้างหรือเปลี่ยนไปหน้าอื่น)
                        Write Excel Cell    ${i}    7    Login Failed (Unknown Error)
                    END
                END
                Write Excel Cell    ${i}    6    Fail
            END
        END    
        Close Browser
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents
    