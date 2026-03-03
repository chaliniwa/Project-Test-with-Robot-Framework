*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     remove_news_variables.robot
Resource     remove_news_keywords.robot

*** Test Cases ***
Choice Remove News Alert Verification
    Open Excel Document    ${ExcelData}    Sheet1 
    FOR    ${i}    IN RANGE    2    ${rows}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.3s

            # ล็อกอินและอ่านข้อมูล
            ${email}       Read Excel Cell    ${i}    3
            ${pass_val}    Read Excel Cell    ${i}    4
            Login And Navigate To News    ${email}    ${pass_val}

            # ตรวจสอบแจ้งเตือนการลบ
            ${NewsId}      Read Excel Cell    ${i}    5
            Check Deletion Alert    ${i}    ${NewsId}

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents