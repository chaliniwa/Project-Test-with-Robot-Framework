*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   add_news_variables.robot

*** Keywords ***
Login To Officer System
    [Arguments]    ${email}    ${password}
    Input Text        ${LogInputEmail}       ${email}
    Input Password    ${LogInputPassword}    ${password}
    Click Button      ${BtnLogin}

Check Server Error 500
    ${is_500}    Run Keyword And Return Status    Page Should Contain    HTTP Status 500
    RETURN    ${is_500}

Fill Add News Form
    [Arguments]    ${name}    ${detail}    ${image}
    Wait Until Element Is Visible    ${a_AddNews}    10s
    Click Link        ${a_AddNews}   
    Wait Until Element Is Visible    ${InputNewsName}    10s
    
    # จัดการกรณีค่าใน Excel เป็น None
    IF    "${name}" == "None"
        Input Text    ${InputNewsName}    ${EMPTY}
    ELSE
        Input Text    ${InputNewsName}    ${name}
    END
    
    IF    "${detail}" == "None"
        Input Text    ${InputDetail}      ${EMPTY}
    ELSE
        Input Text    ${InputDetail}      ${detail}
    END

    IF    "${image}" != "None"
        Choose File    ${InputFile}    C:/Users/icefe/Downloads/${image}
    END
    
    Scroll Element Into View    ${footer}
    Click Button    ${BtnAddNews}

Verify Results And Record To Excel
    [Arguments]    ${row_idx}    ${exp_title}
    ${ResultStatus}   Run Keyword And Return Status    Title Should Be    ${exp_title} 
    ${CurrentTitel}   Get Title

    IF    ${ResultStatus}
        Write Excel Cell    ${row_idx}    9     Pass
        Write Excel Cell    ${row_idx}    10    Title Page : ${CurrentTitel}
    ELSE
        # ตรวจสอบว่ายังอยู่ที่หน้าเดิมเพื่อดึง Validation Message หรือเปลี่ยนเป็นหน้า Error
        ${input_visible}    Run Keyword And Return Status    Element Should Be Visible    ${InputNewsName}
        IF    ${input_visible}
            ${valMsgName}    Get Element Attribute    ${InputNewsName}    validationMessage
            ${valMsgDet}     Get Element Attribute    ${InputDetail}      validationMessage
            ${valMsgFile}    Get Element Attribute    ${InputFile}        validationMessage

            IF    $valMsgName != ''
                Write Excel Cell    ${row_idx}    10   NewsName : ${valMsgName}
            ELSE IF    $valMsgDet != ''
                Write Excel Cell    ${row_idx}    10   NewsDetail : ${valMsgDet}
            ELSE IF    $valMsgFile != ''
                Write Excel Cell    ${row_idx}    10   NewsFile : ${valMsgFile}
            ELSE
                Write Excel Cell    ${row_idx}    10   Validation Fail: ${CurrentTitel}
            END
        ELSE
            Write Excel Cell    ${row_idx}    10   Server Error Occurred : ${CurrentTitel}
        END
        Write Excel Cell    ${row_idx}    9     Fail
    END