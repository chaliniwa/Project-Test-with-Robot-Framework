*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     remove_officer_variables.robot
Resource     remove_officer_keywords.robot

*** Test Cases ***
Choice Remove Officer Alert Verification
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${idx}    IN RANGE    2    ${rows}+1 
        ${allow}    Read Excel Cell    ${idx}    1
        IF    '${allow}' == 'y' 
            OPEN BROWSER    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.5s

            # อ่านข้อมูลจาก Excel
            ${email}       Read Excel Cell    ${idx}    3
            ${pass_val}    Read Excel Cell    ${idx}    4
            
            # ดำเนินการผ่าน Keywords
            Login To Admin System    ${email}    ${pass_val}
            
            ${idOfficer}    Read Excel Cell    ${idx}    5
            Find Officer And Verify Delete Alert    ${idx}    ${idOfficer}

            # บันทึกผลและปิดบราวเซอร์
            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents