*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    edit_profile_variables.robot
Resource    edit_profile_keywords.robot

*** Test Cases ***
TC Edit Officer Profile Workflow
    Open Excel Document    ${ExcelData}    Sheet1 
    FOR    ${i}    IN RANGE    20   ${row_end}+1  
        ${allow}    Read Excel Cell    ${i}    1  
        IF    '${allow}' == 'y'    
            # เตรียมการเริ่มต้น
            Open Browser    ${URL}    ${Chrome}      
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            # ล็อกอินและเข้าหน้าแก้ไข
            ${Email}    Read Excel Cell    ${i}    3
            ${pass}     Read Excel Cell    ${i}    6
            Login To Officer System    ${Email}    ${pass}
            Click Link    ${a_Edit}
            
            # กรอกข้อมูลแก้ไข
            ${FN}       Read Excel Cell    ${i}    4
            ${LN}       Read Excel Cell    ${i}    5
            ${NewPW}    Read Excel Cell    ${i}    7
            Fill Edit Profile Form    ${FN}    ${LN}    ${NewPW}
            
            # ตรวจสอบผลลัพธ์
            ${expected}    Read Excel Cell    ${i}    8
            Handle Results And Validation    ${i}    ${expected}
            
            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents