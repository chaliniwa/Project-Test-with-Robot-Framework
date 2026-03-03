*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     add_officer_variables.robot
Resource     add_officer_keywords.robot

*** Test Cases ***
TC Add Officer Workflow
    Open Excel Document    ${ExcelData}    Sheet1 
    FOR    ${i}    IN RANGE    2    ${row_end}+1    
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'    
            # เตรียมการเริ่มต้น Browser
            Open Browser    ${URL}    ${Chrome}  
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            # ขั้นตอนการทำงานผ่าน Keywords
            ${AdminEmail}    Read Excel Cell    ${i}    3
            ${AdminPass}     Read Excel Cell    ${i}    4
            Login To Admin System    ${AdminEmail}    ${AdminPass}   

            ${FN}    Read Excel Cell    ${i}    5
            ${LN}    Read Excel Cell    ${i}    6
            ${ID}    Read Excel Cell    ${i}    7
            ${PW}    Read Excel Cell    ${i}    8
            Fill Add Officer Form    ${FN}    ${LN}    ${ID}    ${PW}

            ${exp}    Read Excel Cell    ${i}    9
            Verify Results And Write Excel    ${i}    ${exp}

            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents