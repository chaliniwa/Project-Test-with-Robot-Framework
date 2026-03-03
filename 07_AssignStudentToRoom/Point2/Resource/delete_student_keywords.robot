*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    delete_student_variables.robot

*** Keywords ***
Login And Navigate To Room Management
    [Arguments]    ${email}    ${password}
    Input Text        ${locEmail}    ${email}
    Input Password    ${locPass}     ${password}
    Click Button      ${locLoginBtn}
    Click Element     ${a_doom} 
    Click Button      ${btn_AddStu}

Select Specific Room
    [Arguments]    ${searchRoom}
    ${room_count}    Get Element Count    ${tableRoom}//tbody/tr
    FOR    ${r_idx}    IN RANGE    2    ${room_count}+1 
        ${found}    Run Keyword And Return Status 
        ...    Table Row Should Contain    ${tableRoom}    ${r_idx}    ${searchRoom}
        IF    ${found}
            Click Button    ${tableRoom}//tbody/tr[${r_idx}]/td[4]/form[1]/button[1]
            RETURN    ${TRUE}
        END
    END
    RETURN    ${FALSE}

Find And Delete Student ID
    [Arguments]    ${row_idx}    ${stuId}
    Wait Until Element Is Visible    ${tableShould}    10s
    ${stu_count}    Get Element Count    ${tableShould}//tbody/tr
    ${found_stu}    Set Variable    ${FALSE}

    FOR    ${s_idx}    IN RANGE    1    ${stu_count}+1
        ${found_stu}    Run Keyword And Return Status 
        ...    Table Row Should Contain    ${tableShould}    ${s_idx}    ${stuId}

        IF    ${found_stu}
            # คลิกปุ่มลบในคอลัมน์ที่ 6
            Click Button    ${tableShould}//tbody/tr[${s_idx}]/td[6]/form[1]/button[1]
            
            # จัดการ Alert และบันทึกผล
            ${is_alert}    Run Keyword And Return Status    Handle Alert    ACCEPT
            IF    ${is_alert}
                Write Excel Cell    ${row_idx}    8    Pass
                Write Excel Cell    ${row_idx}    9    Delete Success: ID ${stuId}
            ELSE
                Write Excel Cell    ${row_idx}    8    Fail
                Write Excel Cell    ${row_idx}    9    Delete Failed: No Alert
            END
            RETURN    ${TRUE}
        END
    END
    
    # กรณีไม่พบนักศึกษา
    Write Excel Cell    ${row_idx}    8    Fail
    Write Excel Cell    ${row_idx}    9    Student ID ${stuId} not found in this room.
    RETURN    ${FALSE}