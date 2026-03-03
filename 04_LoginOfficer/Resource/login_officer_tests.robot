*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    login_officer_variables.robot
Resource    login_officer_keywords.robot

*** Test Cases ***
TC Officer Login Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row_count}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            # เตรียมการเริ่มต้น
            Open Browser    ${URL}    ${Chrome}    options=add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.1
            
            # อ่านข้อมูลจาก Excel
            ${Email}    Read Excel Cell    ${i}    3
            ${pass}     Read Excel Cell    ${i}    4
            
            # ทำการ Login
            Login With Officer Credentials    ${Email}    ${pass}
            
            # ตรวจสอบผลลัพธ์
            ${expResult}    Read Excel Cell    ${i}    5
            ${is_success}   Run Keyword And Return Status    Title Should Be    ${expResult}
            
            IF    ${is_success}
                Write Excel Cell    ${i}    6    Pass
            ELSE
                Handle Login Error And Write To Excel    ${i}
            END
            
            Close Browser
        END
    END
    
    # บันทึกไฟล์เมื่อจบการทำงานทั้งหมด
    Save Excel Document    ${ExcelData}
    Close All Excel Documents