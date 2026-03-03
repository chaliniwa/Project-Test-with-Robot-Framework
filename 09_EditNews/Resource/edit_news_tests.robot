*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     edit_news_variables.robot
Resource     edit_news_keywords.robot

*** Test Cases ***
TC Edit News Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    
    FOR    ${i}    IN RANGE    2    ${row_end}+1 
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y' 
            Open Browser    ${URL}    ${Chrome}    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            # 1. Login และตรวจสอบสถานะเซิร์ฟเวอร์
            ${email}    Read Excel Cell    ${i}    3
            ${pass}     Read Excel Cell    ${i}    4
            ${status}   Login And Navigate To Edit Page    ${email}     ${pass}

            IF    ${status} == 500
                Write Excel Cell    ${i}    9     Fail
                Write Excel Cell    ${i}    10    Server Error 500: Database Connection Failed
            ELSE
                # 2. กรอกข้อมูลแก้ไข
                ${name}     Read Excel Cell    ${i}    5
                ${detail}   Read Excel Cell    ${i}    6
                ${image}    Read Excel Cell    ${i}    7
                Fill Edit News Form    ${name}    ${detail}    ${image}

                # 3. ตรวจสอบผลลัพธ์
                ${exp}      Read Excel Cell    ${i}    8
                Verify Results And Write Excel    ${i}    ${exp}
            END

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents