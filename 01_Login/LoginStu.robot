*** Settings ***
Library  SeleniumLibrary             
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/login
${Chrome}             Chrome
${locIdCard}          //input[@id='idCard']
${locPass}            //input[@id='password']
${locLoginBtn}        //button[contains(text(),'เข้าสู่ระบบ')]
${errortext-center}   //div[@class='error text-center']
${ExcelData}          01_Data_Login.xlsx
${row}                16
*** Test Cases ***
TC Admin Log 
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser  ${URL}    ${Chrome} 
            ...    option=add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.1
            ${IdCard}    Read Excel Cell    ${i}    2
            IF    "${IdCard}" == "None"
                Input Text    ${locIdCard}   ${EMPTY}
            ELSE
                Input Text    ${locIdCard}   ${IdCard}
            END
            
            ${pass}    Read Excel Cell    ${i}   3
            IF    "${pass}" == "None"
                Input Password    ${locPass}    ${EMPTY}
            ELSE
                Input Password    ${locPass}    ${pass}
            END
            
            Click Button    ${locLoginBtn}
            ${expResult}    Read Excel Cell    ${i}    4
            ${Result}    Run Keyword And Return Status       Title Should Be    ${expResult} 
        
            IF    ${Result}
                Write Excel Cell    ${i}    5    Pass
            ELSE
                # 1. ตรวจสอบข้อความ Error สีแดงบนหน้าจอ (กรณีกรอกครบแต่ข้อมูลผิด)
                ${hasErrorElement}    Run Keyword And Return Status    Element Should Be Visible    ${errortext-center}
                
                IF    ${hasErrorElement}
                    ${actualError}    Get Text    ${errortext-center}
                    Write Excel Cell    ${i}    6    ${actualError}
                
                ELSE
                    # 2. ถ้าไม่มีข้อความสีแดง ให้เช็ค Browser Validation (กรณีลืมกรอกข้อมูล)
                    # ตรวจสอบก่อนว่ายังอยู่ในหน้าที่มีช่อง Input หรือไม่ เพื่อป้องกัน JavaScript Error
                    ${inputExists}    Run Keyword And Return Status    Element Should Be Visible    ${locIdCard}
                    
                    IF    ${inputExists}
                        # ใช้ Selenium Keyword ดึง validationMessage แทนการใช้ Execute JavaScript
                        ${valMsgId}      Get Element Attribute    ${locIdCard}    validationMessage
                        ${valMsgPass}    Get Element Attribute    ${locPass}      validationMessage
                        
                        IF    '${valMsgId}' != ''
                            Write Excel Cell    ${i}    6   ID : ${valMsgId}
                        ELSE IF    '${valMsgPass}' != ''
                            Write Excel Cell    ${i}    6   Password : ${valMsgPass}
                        END
                    ELSE
                        # กรณีไม่เจอทั้ง Error และช่อง Input (เช่น หน้าเว็บค้างหรือเปลี่ยนไปหน้าอื่น)
                        Write Excel Cell    ${i}    6    Login Failed (Unknown Error)
                    END
                END

                Write Excel Cell    ${i}    5    Fail
            END
            
            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents

