*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    assign_student_variables.robot
Resource    assign_student_keywords.robot

*** Test Cases ***
Assign Student To Room Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${row_idx}    IN RANGE    4    ${row_limit}+1
        ${allow}    Read Excel Cell    ${row_idx}    1
        IF    '${allow}' == 'y'
            Open Browser    ${URL}    ${BROWER}    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.3s

            ${email}    Read Excel Cell    ${row_idx}    3
            ${pass}     Read Excel Cell    ${row_idx}    4
            Login And Navigate To Add Student Page    ${email}    ${pass}

            ${searchRoom}    Read Excel Cell    ${row_idx}    5
            Select Room From Table    ${searchRoom}

            ${stuId_raw}    Read Excel Cell    ${row_idx}    6
            ${stuId_str}    Convert To String    ${stuId_raw}
            @{stuIds}       Select Multiple Students By ID    ${stuId_str}

            Verify Assignment And Log Results    ${row_idx}    ${stuId_str}    @{stuIds}

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents