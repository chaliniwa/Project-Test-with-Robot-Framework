*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     import_student_variables.robot
Resource     import_student_keywords.robot

*** Test Cases ***
TC Import Student Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row_count}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            # เริ่มต้น Browser และตั้งค่าเบื้องต้น
            Open Browser    ${URL}    ${Chrome} 
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.3s

            # ขั้นตอนการทำงานผ่าน Keywords
            ${email}    Read Excel Cell    ${i}    2
            ${pass}     Read Excel Cell    ${i}    3
            Login To Admin System    ${email}    ${pass}

            ${file}     Read Excel Cell    ${i}    5
            Upload Student File    ${file}

            Verify Upload Result And Write Excel    ${i}

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents