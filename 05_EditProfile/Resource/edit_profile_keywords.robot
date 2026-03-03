*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   edit_profile_variables.robot

*** Keywords ***
Login To Officer System
    [Arguments]    ${Email}    ${password}
    Input Text        ${LogInputEmail}       ${Email}
    Input Password    ${LogInputPassword}    ${password}
    Click Button      ${BtnLogin}
    Sleep    2s

Fill Edit Profile Form
    [Arguments]    ${FN}    ${LN}    ${NewPW}
    # จัดการ First Name
    IF    "${FN}" == "None"
        Input Text    ${EditInputFN}    ${EMPTY}
    ELSE
        Input Text    ${EditInputFN}    ${FN}
    END
    
    # จัดการ Last Name
    IF    "${LN}" == "None"
        Input Text    ${EditInputLN}    ${EMPTY}
    ELSE
        Input Text    ${EditInputLN}    ${LN}
    END

    # จัดการ New Password
    IF    "${NewPW}" == "None"
        Input Text    ${EditInputPW}    ${EMPTY}
    ELSE
        Input Password    ${EditInputPW}    ${NewPW}
    END
    
    Click Button    ${BtnEdit}

Handle Results And Validation
    [Arguments]    ${row_idx}    ${expResult}
    ${CurrentTitle}    Get Title
    ${MatchExp}        Run Keyword And Return Status    Title Should Be    ${expResult}
    ${MatchHome}       Run Keyword And Return Status    Title Should Be    ${HomeTitle}

    IF    ${MatchExp}
        Write Excel Cell    ${row_idx}    9     Pass
        Write Excel Cell    ${row_idx}    10    Title Page : ${CurrentTitle}
    ELSE IF    ${MatchHome}
        Write Excel Cell    ${row_idx}    9     Fail
        Write Excel Cell    ${row_idx}    10    Title Page : ${CurrentTitle}
    ELSE
        # กรณีไม่สำเร็จและตรวจสอบ Validation Message
        ${valMsgFN}    Get Element Attribute    ${EditInputFN}    validationMessage
        ${valMsgLN}    Get Element Attribute    ${EditInputLN}    validationMessage
        ${valMsgPW}    Get Element Attribute    ${EditInputPW}    validationMessage

        IF    '${valMsgFN}' != ''
            Write Excel Cell    ${row_idx}    10    First Name Validation : ${valMsgFN}
        ELSE IF    '${valMsgLN}' != ''
            Write Excel Cell    ${row_idx}  10    Last Name Validation : ${valMsgLN}
        ELSE IF    '${valMsgPW}' != ''
            Write Excel Cell    ${row_idx}  10    Password Validation : ${valMsgPW}
        END
        Write Excel Cell    ${row_idx}    9     Fail
    END