*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    admin_login_variables.robot
Resource    admin_login_keywords.robot

*** Test Cases ***
TC Admin Login Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row_end}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            # เตรียมการเริ่มต้น Browser
            Open Browser    ${URL}    ${Chrome}    options=add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.2
            
            # อ่านข้อมูลและดำเนินการล็อกอิน
            ${email_val}    Read Excel Cell    ${i}    3
            ${pass_val}     Read Excel Cell    ${i}    4
            Input Admin Credentials    ${email_val}    ${pass_val}
            
            # ตรวจสอบผลลัพธ์และบันทึก
            ${expected_title}    Read Excel Cell    ${i}    5
            Verify Login Result and Write to Excel    ${i}    ${expected_title}
            
            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents