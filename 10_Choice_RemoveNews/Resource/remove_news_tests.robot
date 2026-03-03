*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     remove_news_variables.robot
Resource     remove_news_keywords.robot

*** Test Cases ***
Choice Remove News Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${rows_count}+1 
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.7s

            # ล็อกอินและอ่านข้อมูล
            ${email}       Read Excel Cell    ${i}    3
            ${pass_val}    Read Excel Cell    ${i}    4
            Login And Navigate To News List    ${email}    ${pass_val}

            # จัดการข่าวและ Alert
            ${NewsId}            Read Excel Cell    ${i}    5
            ${ActionFromExcel}    Read Excel Cell    ${i}    6
            Handle News Deletion Alert    ${i}    ${NewsId}    ${ActionFromExcel}

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents