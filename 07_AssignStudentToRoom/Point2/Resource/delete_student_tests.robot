*** Settings ***
Library      SeleniumLibrary
Library      ExcelLibrary
Resource     delete_student_variables.robot
Resource     delete_student_keywords.robot

*** Test Cases ***
Delete Student Process Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    
    FOR    ${i}    IN RANGE    2    ${row_end}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            # เริ่มต้น Browser และตั้งค่าเบื้องต้น
            OPEN BROWSER    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.3s

            # ดึงข้อมูลจาก Excel และดำเนินการ
            ${email}    Read Excel Cell    ${i}    3
            ${pass}     Read Excel Cell    ${i}    4
            Login And Navigate To Room Management    ${email}    ${pass}

            ${searthRoom}    Read Excel Cell    ${i}    5
            ${room_status}   Select Specific Room    ${searthRoom}

            IF    ${room_status}
                ${stuId}    Read Excel Cell    ${i}    6
                Find And Delete Student ID    ${i}    ${stuId}
            END

            # บันทึกผลและปิด Browser ในแต่ละรอบ
            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents