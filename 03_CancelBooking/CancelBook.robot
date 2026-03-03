*** Settings ***
Library  SeleniumLibrary             
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/login
${Chrome}             Chrome
${locIdCard}          //input[@id='idCard']
${locPass}            //input[@id='password']
${BtnlocLogin}        //button[contains(text(),'เข้าสู่ระบบ')]
${BtnCancel}          //button[contains(text(),'ยกเลิกการจอง')]
${locStatus}          //div[@class="student-info mb-4"]/p[6]
${ExcelData}          03_Data_CancelBooking.xlsx
${row}                9
*** Test Cases ***
TC Cancel Booking
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    7    8
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser  ${URL}    ${Chrome} 
            ...    option=add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2
            
            ${Book}    Read Excel Cell    ${i}    3
            Input Text    ${locIdCard}    ${Book}
            ${PW}    Read Excel Cell    ${i}    4
            Input Password    ${locPass}    ${PW}
            Click Button    ${BtnlocLogin}

            # --- ส่วนตรวจสอบว่ามีปุ่มยกเลิกหรือไม่ ---
            ${is_button_exist}    Run Keyword And Return Status    
            ...    Wait Until Element Is Visible    ${BtnCancel}    

            IF    ${is_button_exist}
            
                Click Button    ${BtnCancel}
                Handle Alert    ACCEPT
                
                # --- ส่วนดักจับ Error 500 ---
                # เช็คว่าหน้าเว็บปัจจุบันมีข้อความ HTTP Status 500 หรือไม่
                ${is_error_500}    Run Keyword And Return Status    Page Should Contain    HTTP Status 500
                
                IF    ${is_error_500}
                    Write Excel Cell    ${i}    6    Fail
                    Write Excel Cell    ${i}    7    เกิด error 500
                ELSE
                    ${expResult}    Read Excel Cell    ${i}    5
                    ${fullText}    Get Text    ${locStatus}
                    # ตัดคำว่า "สถานะการจอง:" ออก
                    ${statusOnly}    Replace String    ${fullText}    สถานะการจอง:    ${EMPTY}
                    ${statusOnly}    Strip String      ${statusOnly}
                    
                    ${Result}    Run Keyword And Return Status    
                    ...    Should Be Equal As Strings    ${statusOnly}    ${expResult}
                    IF    ${Result}
                        Write Excel Cell    ${i}    6    Pass
                        Write Excel Cell    ${i}    7    สถานะถูกเปลี่ยนเป็น : ${statusOnly}
                    ELSE
                        Write Excel Cell    ${i}    6    Fail
                        Write Excel Cell    ${i}    7    สถานะถูกเปลี่ยนเป็น : ${statusOnly}
                    END
                END
            ELSE
                # ถ้าไม่เจอปุ่มยกเลิกการจอง
                Write Excel Cell    ${i}    6    Fail
                Write Excel Cell    ${i}    7    ไม่มีการจองให้ยกเลิก
            END
        END
        Close Browser
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents