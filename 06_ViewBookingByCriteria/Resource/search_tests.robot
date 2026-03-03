*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    search_variables.robot
Resource    search_keywords.robot

*** Test Cases ***
TC View Student Booking By Criteria
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row_count}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            # เริ่มต้น Browser และตั้งค่าเบื้องต้น
            Open Browser    ${URL}    ${Chrome} 
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            # ล็อกอินเข้าสู่ระบบ
            ${AdminEmail}    Read Excel Cell    ${i}    3
            ${AdminPass}     Read Excel Cell    ${i}    4
            Login To Admin System    ${AdminEmail}    ${AdminPass}
            
            # ตรวจสอบการค้นหา
            ${SearchText}    Read Excel Cell    ${i}    5
            
            IF    "${SearchText}" == "None"
                Validate Search Field Empty    ${i}
            ELSE
                Search And Verify Table Data    ${i}    ${SearchText}
            END

            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents