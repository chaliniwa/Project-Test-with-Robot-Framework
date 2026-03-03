*** Settings ***
Library     SeleniumLibrary             
Library     String
Library     ExcelLibrary

*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/login
${Chrome}             Chrome
${locIdCard}          //input[@id='idCard']
${locPass}            //input[@id='password']
${BtnlocLogin}        //button[contains(text(),'เข้าสู่ระบบ')]
${BtnBook}            //button[contains(text(),'จองห้องพัก')]
${locStatus}          //div[@class="student-info mb-4"]/p[6]
${locTotalBook}       //div[@class="student-info mb-4"]/p[7]
${locSuccessMsg}      //div[contains(text(),'คุณได้ทำการจองหอพักเสร็จสิ้น')]
${ExcelData}          02_Data_BookingDormitory.xlsx
${row}                17

*** Test Cases ***
TC Cancel Booking
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser  ${URL}    ${Chrome} 
            ...    option=add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2s
            
            # --- Login Process ---
            ${IdCard}    Read Excel Cell    ${i}    3
            Input Text        ${locIdCard}    ${IdCard}
            ${PW}        Read Excel Cell    ${i}    4
            Input Password    ${locPass}      ${PW}
            Click Button      ${BtnlocLogin}

            # --- เริ่มการตรวจสอบเงื่อนไข ---
            ${full_status_text}    Get Text    ${locStatus}
            ${full_limit_text}     Get Text    ${locTotalBook}
            ${btn_visible}         Run Keyword And Return Status    Element Should Be Visible    ${BtnBook}

            # กรณีที่ 1: สถานะดำเนินการเสร็จสิ้น
            IF    "ดำเนินการเสร็จสิ้น" in "${full_status_text}"
                Write Excel Cell    ${i}    8    ${full_status_text}
                IF    ${btn_visible} == ${FALSE}
                    Write Excel Cell    ${i}    7    Pass
                ELSE
                    Write Excel Cell    ${i}    7    Fail (พบปุ่มจองทั้งที่เสร็จสิ้นแล้ว)
                    Write Excel Cell    ${i}    8    พบปุ่มจองทั้งที่เสร็จสิ้นแล้ว
                END

            # กรณีที่ 2: สามารถจองได้อีก 0 ครั้ง
            ELSE IF    "0 ครั้ง" in "${full_limit_text}"
                Write Excel Cell    ${i}    8    ${full_limit_text}
                IF    ${btn_visible} == ${FALSE}
                    Write Excel Cell    ${i}    7    Pass
                ELSE
                    Write Excel Cell    ${i}    7    Fail 
                    Write Excel Cell    ${i}    7    พบปุ่มจองทั้งที่โควตาหมด
                END

            # กรณีที่ 3: ยังไม่เสร็จสิ้นและยังมีสิทธิ์จอง (กดจองใหม่)
            ELSE
                IF    ${btn_visible}
                    Click Button    ${BtnBook}
                    Handle Alert    action=ACCEPT
                    # รอข้อความสีเขียวปรากฏ
                    Wait Until Element Is Visible    ${locSuccessMsg}    10s
                    ${success_text}    Get Text      ${locSuccessMsg}
                    Write Excel Cell    ${i}    8    ${success_text}
                    Write Excel Cell    ${i}    7    Pass
                ELSE
                    Write Excel Cell    ${i}    7    Fail (ไม่พบปุ่มจองในสถานะที่ควรจองได้)
                END
            END

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents