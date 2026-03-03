*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   add_officer_variables.robot

*** Keywords ***
Login To Admin System
    [Arguments]    ${AdminEmail}    ${AdminPass}
    Input Text        ${LogInputEmail}       ${AdminEmail}
    Input Password    ${LogInputPassword}    ${AdminPass}
    Click Button      ${BtnLogin}
    Wait Until Element Is Visible    ${a_AddOfficer}
    Click Element     ${a_AddOfficer}

Fill Add Officer Form
    [Arguments]    ${FN}    ${LN}    ${ID}    ${PW}
    # จัดการ First Name
    IF    "${FN}" == "None"
        Input Text    ${InputFN}    ${EMPTY}
    ELSE
        Input Text    ${InputFN}    ${FN}
    END
    
    # จัดการ Last Name
    IF    "${LN}" == "None"
        Input Text    ${InputLN}    ${EMPTY}
    ELSE
        Input Text    ${InputLN}    ${LN}
    END

    # จัดการ ID/Email
    IF    "${ID}" == "None"
        Input Text    ${InputId}    ${EMPTY}
    ELSE
        Input Text    ${InputId}    ${ID}
    END

    # จัดการ Password
    IF    "${PW}" == "None"
        Input Text    ${InputPW}    ${EMPTY}
    ELSE
        Input Text    ${InputPW}    ${PW}
    END
    
    Click Button    ${BtnAddOfficer}

Verify Results And Write Excel
    [Arguments]    ${row_idx}    ${expResult}
    ${CurrentTitle}    Get Title
    ${MatchExp}        Run Keyword And Return Status    Title Should Be    ${expResult}
    ${MatchHome}       Run Keyword And Return Status    Title Should Be    ${HomeTitle}

    IF    ${MatchExp}
        Write Excel Cell    ${row_idx}    10    Pass
        Write Excel Cell    ${row_idx}    11    Title Page : ${CurrentTitle}
    ELSE IF    ${MatchHome}
        Write Excel Cell    ${row_idx}    10    Fail
        Write Excel Cell    ${row_idx}    11    Title Page : ${CurrentTitle}
    ELSE
        # ตรวจสอบ Browser Validation Message กรณีลืมกรอกข้อมูล
        ${valMsgFN}    Get Element Attribute    ${InputFN}    validationMessage
        ${valMsgLN}    Get Element Attribute    ${InputLN}    validationMessage
        ${valMsgId}    Get Element Attribute    ${InputId}    validationMessage
        ${valMsgPW}    Get Element Attribute    ${InputPW}    validationMessage

        IF    '${valMsgFN}' != ''
            Write Excel Cell    ${row_idx}    11    FirstName : ${valMsgFN}
        ELSE IF    '${valMsgLN}' != ''
            Write Excel Cell    ${row_idx}    11    LastName : ${valMsgLN}
        ELSE IF    '${valMsgId}' != ''
            Write Excel Cell    ${row_idx}    11    Id/Email : ${valMsgId}
        ELSE IF    '${valMsgPW}' != ''
            Write Excel Cell    ${row_idx}    11    Password : ${valMsgPW}
        END
        Write Excel Cell    ${row_idx}    10    Fail
    END