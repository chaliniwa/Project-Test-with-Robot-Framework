*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     add_news_variables.robot
Resource     add_news_keywords.robot

*** Test Cases ***
TC Add News Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row_end}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser    ${URL}    ${Chrome}    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            # 1. Login และตรวจสอบ Error 500 เบื้องต้น
            ${email}    Read Excel Cell    ${i}    3
            ${pass}     Read Excel Cell    ${i}    4
            Login To Officer System    ${email}    ${pass}
            
            ${is_err}   Check Server Error 500
            IF    ${is_err}
                Write Excel Cell    ${i}    9     Fail
                Write Excel Cell    ${i}    10    Server Error 500: Database Connection Failed
            ELSE
                # 2. กรอกข้อมูล
                ${name}     Read Excel Cell    ${i}    5
                ${detail}   Read Excel Cell    ${i}    6
                ${image}    Read Excel Cell    ${i}    7
                Fill Add News Form    ${name}    ${detail}    ${image}

                # 3. ตรวจสอบและบันทึกผล
                ${expected}   Read Excel Cell    ${i}    8
                Verify Results And Record To Excel    ${i}    ${expected}
            END

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents