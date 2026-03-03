*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     remove_officer_variables.robot
Resource     remove_officer_keywords.robot

*** Test Cases ***
Choice Remove Officer Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    
    FOR    ${idx}    IN RANGE    2    ${total_rows}+1 
        ${allow}    Read Excel Cell    ${idx}    1
        IF    '${allow}' == 'y' 
            OPEN BROWSER    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.5s

            # ขั้นตอนการทำงานผ่าน Keywords
            ${email}       Read Excel Cell    ${idx}    3
            ${pass_val}    Read Excel Cell    ${idx}    4
            Login To Admin System    ${email}    ${pass_val}

            ${idOfficer}          Read Excel Cell    ${idx}    5
            ${expected_action}    Read Excel Cell    ${idx}    6
            Find And Handle Officer Deletion    ${idx}    ${idOfficer}    ${expected_action}

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents