*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   login_officer_variables.robot

*** Keywords ***
Login With Officer Credentials
    [Arguments]    ${Email}    ${pass}
    # จัดการกรณี Email เป็นค่าว่าง
    IF    "${Email}" == "None"
        Input Text    ${locEmail}    ${EMPTY}
    ELSE
        Input Text    ${locEmail}    ${Email}
    END
    
    # จัดการกรณี Password เป็นค่าว่าง
    IF    "${pass}" == "None"
        Input Password    ${locPass}    ${EMPTY}
    ELSE
        Input Password    ${locPass}    ${pass}
    END
    
    Click Button    ${locLoginBtn}

Handle Login Error And Write To Excel
    [Arguments]    ${row_index}
    # 1. ตรวจสอบข้อความ Error สีแดงบนหน้าจอ
    ${hasErrorElement}    Run Keyword And Return Status    Element Should Be Visible    ${errortext-center}
    
    IF    ${hasErrorElement}
        ${actualError}    Get Text    ${errortext-center}
        Write Excel Cell    ${row_index}    7    ${actualError}
    ELSE
        # 2. เช็ค Browser Validation Message (กรณีลืมกรอกข้อมูล)
        ${inputExists}    Run Keyword And Return Status    Element Should Be Visible    ${locEmail}
        IF    ${inputExists}
            ${valMsgEmail}    Get Element Attribute    ${locEmail}    validationMessage
            ${valMsgPass}     Get Element Attribute    ${locPass}     validationMessage
            
            IF    '${valMsgEmail}' != ''
                Write Excel Cell    ${row_index}    7    ID : ${valMsgEmail}
            ELSE IF    '${valMsgPass}' != ''
                Write Excel Cell    ${row_index}    7    Password : ${valMsgPass}
            END
        ELSE
            Write Excel Cell    ${row_index}    7    Login Failed (Unknown Error)
        END
    END
    Write Excel Cell    ${row_index}    6    Fail