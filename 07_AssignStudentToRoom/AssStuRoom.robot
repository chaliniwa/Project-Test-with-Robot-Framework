*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}            http://localhost:8082/ProjectWeb/HomeOfficer
${BROWER}         Chrome
${locEmail}       //input[@id='email']
${locPass}        //input[@id='password']
${a_doom}         //a[@href="ViewDetailDormOfficer?dormId=2"]
${btn_AddStu}     //button[contains(text(),'เพิ่มข้อมูลนักศึกษาเข้าหอพัก')]
${locLoginBtn}    //button[contains(text(),'เข้าสู่ระบบ')]
${tableRoom}      //table[@class='table table-hover table-bordered']
${btn_confirm}    //button[@id='confirmButton']
${tableStu}       //table[@id='t1']
${tableShould}    //table[@id='t2']
${rows}           9
${ExcelData}      07_Data_AssignStudentToRoom.xlsx

*** Test Cases ***
Assign Student To Room
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${row_idx}    IN RANGE    8    9
        ${allow}    Read Excel Cell    ${row_idx}    1
        IF    '${allow}' == 'y'
            OPEN BROWSER    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.3s

            ${email}    Read Excel Cell    ${row_idx}    3
            ${pass_val}    Read Excel Cell    ${row_idx}    4
            
            Input Text        ${locEmail}    ${email}
            Input Password    ${locPass}     ${pass_val}
            Click Button      ${locLoginBtn}
            Click Element     ${a_doom} 
            Click Button      ${btn_AddStu}

            # --- เลือกห้อง ---
            ${room_count}     Get Element Count    ${tableRoom}//tbody/tr
            ${searchRoom}     Read Excel Cell      ${row_idx}    5

            FOR    ${room_row}    IN RANGE    1    ${room_count}+1 
                ${found_room}    Run Keyword And Return Status 
                ...    Table Row Should Contain    ${tableRoom}    ${room_row}    ${searchRoom}
                IF    ${found_room}
                    Click Button    ${tableRoom}//tbody/tr[${room_row}]/td[4]/form[1]/button[1]
                    Exit For Loop
                END
            END

            # --- เลือกนักศึกษา (รองรับหลายคน) ---
            ${stuId_raw}    Read Excel Cell    ${row_idx}    6
            ${stuId_str}    Convert To String    ${stuId_raw}
            @{stuIds}       Split String         ${stuId_str}

            FOR    ${id}    IN    @{stuIds}
                ${stu_count}    Get Element Count    ${tableStu}//tbody/tr
                FOR    ${stu_row}    IN RANGE    1    ${stu_count}+1
                    ${found_stu}    Run Keyword And Return Status 
                    ...    Table Row Should Contain    ${tableStu}    ${stu_row}    ${id}
                    IF    ${found_stu}
                        Select Checkbox    ${tableStu}//tbody/tr[${stu_row}]/td[1]/input[@value="${id}"]
                        Exit For Loop
                    END
                END
            END
                
            Click Button    ${btn_confirm}
            Handle Alert    ACCEPT
            Reload Page

            # --- ตรวจสอบผล ---
            Sleep    4s
            Execute JavaScript    window.scrollTo(0, document.body.scrollHeight)
            ${is_saved}    Run Keyword And Return Status    Table Should Contain    ${tableShould}    @{stuIds}

            IF    ${is_saved}
                Write Excel Cell    ${row_idx}    8    Pass
                Write Excel Cell    ${row_idx}    9    Student ID ${stuId_str} assigned successfully.
            ELSE
                Write Excel Cell    ${row_idx}    8    Fail
                Write Excel Cell    ${row_idx}    9    Student ID ${stuId_str} not found.
            END
            
            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
        
    Close All Excel Documents