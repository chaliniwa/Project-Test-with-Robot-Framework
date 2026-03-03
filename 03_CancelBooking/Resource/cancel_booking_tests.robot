*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    cancel_booking_variables.robot
Resource    cancel_booking_keywords.robot

*** Test Cases ***
TC Cancel Booking Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    6    ${row_end}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            # เตรียมการเริ่มต้น
            Open Browser    ${URL}    ${Chrome}    options=add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.2
            
            # การล็อกอิน
            ${id_val}    Read Excel Cell    ${i}    3
            ${pw_val}    Read Excel Cell    ${i}    4
            Login To System    ${id_val}    ${pw_val}

            # ตรวจสอบปุ่มและดำเนินการยกเลิก
            ${is_button_exist}    Run Keyword And Return Status    Wait Until Element Is Visible    ${BtnCancel}    5s

            IF    ${is_button_exist}
                Click Button    ${BtnCancel}
                Handle Alert    ACCEPT
                
                # ตรวจสอบผลลัพธ์หลังกดปุ่ม
                ${expected}    Read Excel Cell    ${i}    5
                Check Status And Write Result    ${i}    ${expected}
            ELSE
                # กรณีไม่เจอปุ่มยกเลิก
                Write Excel Cell    ${i}    6    Fail
                Write Excel Cell    ${i}    7    ไม่มีการจองให้ยกเลิก
            END
            
            Close Browser
        END
    END
    
    # บันทึกไฟล์เมื่อจบการทำงานทั้งหมด
    Save Excel Document    ${ExcelData}
    Close All Excel Documents