*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   login_variables.robot

*** Keywords ***
Login With Credentials
    [Arguments]    ${IdCard}    ${pass}
    # จัดการกรณี IdCard เป็นค่าว่าง
    IF    "${IdCard}" == "None"
        Input Text    ${locIdCard}    ${EMPTY}
    ELSE
        Input Text    ${locIdCard}    ${IdCard}
    END
    
    # จัดการกรณี Password เป็นค่าว่าง
    IF    "${pass}" == "None"
        Input Password    ${locPass}    ${EMPTY}
    ELSE
        Input Password    ${locPass}    ${pass}
    END
    
    Click Button    ${locLoginBtn}

Capture And Write Error To Excel
    [Arguments]    ${row_index}
    # 1. ตรวจสอบข้อความ Error สีแดงบนหน้าจอ
    ${hasErrorElement}    Run Keyword And Return Status    Element Should Be Visible    ${errortext-center}
    
    IF    ${hasErrorElement}
        ${actualError}    Get Text    ${errortext-center}
        Write Excel Cell    ${row_index}    7    ${actualError}
    ELSE
        # 2. เช็ค Browser Validation Message
        ${inputExists}    Run Keyword And Return Status    Element Should Be Visible    ${locIdCard}
        IF    ${inputExists}
            ${valMsgId}      Get Element Attribute    ${locIdCard}    validationMessage
            ${valMsgPass}    Get Element Attribute    ${locPass}      validationMessage
            
            IF    '${valMsgId}' != ''
                Write Excel Cell    ${row_index}    7    ID : ${valMsgId}
            ELSE IF    '${valMsgPass}' != ''
                Write Excel Cell    ${row_index}    7    Password : ${valMsgPass}
            END
        ELSE
            Write Excel Cell    ${row_index}    7    Login Failed (Unknown Error)
        END
    END
    Write Excel Cell    ${row_index}    6    Fail