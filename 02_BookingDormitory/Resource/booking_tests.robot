*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     booking_variables.robot
Resource     booking_keywords.robot

*** Test Cases ***
TC Booking Management Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row_limit}+1 
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y' 
            Open Browser    ${URL}    ${Chrome}    options=add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.2s
            
            # 1. Login เข้าระบบ
            ${id}    Read Excel Cell    ${i}    3
            ${pw}    Read Excel Cell    ${i}    4
            Login To Dormitory System    ${id}    ${pw}

            # 2. ตรวจสอบเงื่อนไขและดำเนินการจอง
            Process Booking And Verify Conditions     ${i}

            # 3. บันทึกผลและปิดบราวเซอร์เพื่อเริ่มเคสใหม่
            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents