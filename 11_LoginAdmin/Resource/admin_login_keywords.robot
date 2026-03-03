*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   admin_login_variables.robot

*** Keywords ***
Input Admin Credentials
    [Arguments]    ${email}    ${pass}
    # ตรวจสอบและกรอก Email
    IF    "${email}" == "None"
        Input Text    ${locEmail}    ${EMPTY}
    ELSE
        Input Text    ${locEmail}    ${email}
    END
    
    # ตรวจสอบและกรอก Password
    IF    "${pass}" == "None"
        Input Password    ${locPass}    ${EMPTY}
    ELSE
        Input Password    ${locPass}    ${pass}
    END
    
    Click Button    ${locLoginBtn}
    Sleep    5s

Verify Login Result and Write to Excel
    [Arguments]    ${row_idx}    ${expTitel}
    ${Result}    Run Keyword And Return Status    Title Should Be    ${expTitel} 
    ${CurrentTitel}    Get Title
    
    IF    ${Result}
        Write Excel Cell    ${row_idx}    6    Pass
        Write Excel Cell    ${row_idx}    7    Title Page : ${CurrentTitel}
    ELSE
        # ตรวจสอบ Browser Validation Message กรณีลืมกรอกข้อมูล
        ${valMsgEmail}    Get Element Attribute    ${locEmail}    validationMessage
        ${valMsgPass}     Get Element Attribute    ${locPass}     validationMessage
        
        IF    '${valMsgEmail}' != ''
            Write Excel Cell    ${row_idx}    7    Email : ${valMsgEmail}
        ELSE IF    '${valMsgPass}' != ''
            Write Excel Cell    ${row_idx}    7    Password : ${valMsgPass}
        ELSE
            Write Excel Cell    ${row_idx}    7    Title Page : ${CurrentTitel}
        END
        Write Excel Cell    ${row_idx}    6    Fail
    END