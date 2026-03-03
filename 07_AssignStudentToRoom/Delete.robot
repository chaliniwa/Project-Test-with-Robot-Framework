*** Settings ***
Library     SeleniumLibrary
Library     String
Library     ExcelLibrary

*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/HomeOfficer
${BROWER}             Chrome
${locEmail}           //input[@id='email']
${locPass}            //input[@id='password']
${a_doom}             //a[@href="ViewDetailDormOfficer?dormId=2"]
${btn_AddStu}         //button[contains(text(),'เพิ่มข้อมูลนักศึกษาเข้าหอพัก')]
${locLoginBtn}        //button[contains(text(),'เข้าสู่ระบบ')]
${tableRoom}          //table[@class='table table-hover table-bordered']
${btn_confirm}        //button[@id='confirmButton']
${tableStu}           //table[@id='t1']
${tableShould}        //table[@id='t2']
${rows}               5
${ExcelData}          07_Data_AssignStudentToRoom.xlsx

*** Test Cases ***
Delete Student Process
    Open Excel Document    ${ExcelData}    Sheet1
    
    FOR    ${i}    IN RANGE    2    3
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            OPEN BROWSER    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.3s

            ${email}    Read Excel Cell    ${i}    3
            ${pass}     Read Excel Cell    ${i}    4
            Input Text        ${locEmail}    ${email}
            Input Password    ${locPass}     ${pass}
            Click Button      ${locLoginBtn}
            Click Element     ${a_doom} 
            Click Button      ${btn_AddStu}

            # --- เลือกห้อง ---
            ${room_count}    Get Element Count    ${tableRoom}//tbody/tr
            ${searthRoom}    Read Excel Cell      ${i}    5
            ${found_room}    Set Variable         ${FALSE}

            FOR    ${r_idx}    IN RANGE    2    ${room_count}+1 
                ${found_room}    Run Keyword And Return Status 
                ...    Table Row Should Contain    ${tableRoom}    ${r_idx}    ${searthRoom}
                IF    ${found_room}
                    Click Button    ${tableRoom}//tbody/tr[${r_idx}]/td[4]/form[1]/button[1]
                    Exit For Loop
                END
            END

            # --- ลบ ID นักศึกษา ---
            # รอให้ตารางรายชื่อในห้องโหลดขึ้นมาก่อน
            Wait Until Element Is Visible    ${tableShould}    10s
            ${stu_count}     Get Element Count    ${tableShould}//tbody/tr
            ${stuId}         Read Excel Cell      ${i}    6
            ${found_stu}     Set Variable         ${FALSE}

            FOR    ${s_idx}    IN RANGE    1    ${stu_count}+1
                ${found_stu}    Run Keyword And Return Status 
                ...    Table Row Should Contain    ${tableShould}    ${s_idx}    ${stuId}

                IF    ${found_stu}
                    # เมื่อเจอแถวนักศึกษา ให้กดปุ่มลบ (Column 6)
                    Click Button    ${tableShould}//tbody/tr[${s_idx}]/td[6]/form[1]/button[1]

                    # ตรวจสอบว่ามี Alert เด้งขึ้นมาจริงไหม
                    ${is_alert}    Run Keyword And Return Status    Handle Alert    ACCEPT

                    IF    ${is_alert}
                        Write Excel Cell    ${i}    8    Pass
                        Write Excel Cell    ${i}    9    Delete Success: ID ${stuId}
                    ELSE
                        Write Excel Cell    ${i}    8    Fail
                        Write Excel Cell    ${i}    9    Delete Failed: No Alert
                    END
                    Exit For Loop
                END
            END

            # กรณีวนหาจนจบแล้วไม่เจอนักศึกษาในห้อง
            IF    not ${found_stu}
                Write Excel Cell    ${i}    8    Fail
                Write Excel Cell    ${i}    9    Student ID ${stuId} not found in this room.
            END

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents