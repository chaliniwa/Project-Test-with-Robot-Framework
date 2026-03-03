*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    login_variables.robot
Resource    login_keywords.robot

*** Test Cases ***
TC Admin Login From Excel
    Open Excel Document    ${ExcelData}    Sheet1
    
    FOR    ${i}    IN RANGE    2    ${row_count}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            # เตรียม Browser
            Open Browser    ${URL}    ${Chrome}    options=add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.1
            
            # อ่านข้อมูลและทำการ Login
            ${IdCard}    Read Excel Cell    ${i}    3
            ${pass}      Read Excel Cell    ${i}    4
            Login With Credentials    ${IdCard}    ${pass}
            
            # ตรวจสอบผลลัพธ์
            ${expResult}    Read Excel Cell    ${i}    5
            ${is_success}   Run Keyword And Return Status    Title Should Be    ${expResult}
            
            IF    ${is_success}
                Write Excel Cell    ${i}    6    Pass
            ELSE
                Capture And Write Error To Excel    ${i}
            END
            
            Close Browser
        END
    END
    
    Save Excel Document    ${ExcelData}
    Close All Excel Documents