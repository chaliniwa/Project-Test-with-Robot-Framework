*** Settings ***
Library     SeleniumLibrary
Library     String
Library     ExcelLibrary
Resource    assign_student_variables.robot

*** Keywords ***
Login And Navigate To Add Student Page
    [Arguments]    ${email}    ${pass}
    Input Text        ${locEmail}    ${email}
    Input Password    ${locPass}     ${pass}
    Click Button      ${locLoginBtn}
    Click Element     ${a_doom} 
    Click Button      ${btn_AddStu}

Select Room From Table
    [Arguments]    ${searchRoom}
    ${room_count}    Get Element Count    ${tableRoom}//tbody/tr
    FOR    ${room_row}    IN RANGE    1    ${room_count}+1 
        ${found}    Run Keyword And Return Status 
        ...    Table Row Should Contain    ${tableRoom}    ${room_row}    ${searchRoom}
        IF    ${found}
            Click Button    ${tableRoom}//tbody/tr[${room_row}]/td[4]/form[1]/button[1]
            RETURN    ${TRUE}
        END
    END
    RETURN    ${FALSE}

Select Multiple Students By ID
    [Arguments]    ${stuId_str}
    @{stuIds}    Split String    ${stuId_str}
    FOR    ${id}    IN    @{stuIds}
        ${stu_count}    Get Element Count    ${tableStu}//tbody/tr
        FOR    ${stu_row}    IN RANGE    1    ${stu_count}+1
            ${found_stu}    Run Keyword And Return Status 
            ...    Table Row Should Contain    ${tableStu}    ${stu_row}    ${id}
            IF    ${found_stu}
                Select Checkbox    ${tableStu}//tbody/tr[${stu_row}]/td[1]/input[@value="${id}"]
                BREAK
            END
        END
    END
    RETURN    @{stuIds}

Verify Assignment And Log Results
    [Arguments]    ${row_idx}    ${stuId_str}    @{stuIds}
    Click Button    ${btn_confirm}
    Handle Alert    ACCEPT
    Reload Page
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