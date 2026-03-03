*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   edit_news_variables.robot

*** Keywords ***
Login And Navigate To Edit Page
    [Arguments]    ${email}    ${password}
    Input Text        ${LogInputEmail}       ${email}
    Input Password    ${LogInputPassword}    ${password}
    Click Button      ${BtnLogin}
    
    # ตรวจสอบ Error 500 ทันทีหลัง Login
    ${is_500}    Run Keyword And Return Status    Page Should Contain    HTTP Status 500
    IF    ${is_500}    RETURN    ${500}

    Wait Until Element Is Visible    ${a_News}    10s
    Click Link        ${a_News}   
    Click Link        ${a_NewsId}
    Scroll Element Into View    ${footer} 
    Click Link        ${a_EditNews}
    Wait Until Element Is Visible    ${InputNewsName}    10s
    RETURN    ${200}

Fill Edit News Form
    [Arguments]    ${name}    ${detail}    ${image}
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
    Click Button    ${BtnSave}

Verify Results And Write Excel
    [Arguments]    ${i}    ${expected_title}
    ${ResultStatus}   Run Keyword And Return Status    Title Should Be    ${expected_title} 
    ${Titel}          Get Title

    IF    ${ResultStatus}
        Write Excel Cell    ${i}    9     Pass
        Write Excel Cell    ${i}    10    Title Page : ${Titel}
    ELSE
        ${input_visible}    Run Keyword And Return Status    Element Should Be Visible    ${InputNewsName}
        IF    ${input_visible}
            ${valMsgName}    Get Element Attribute    ${InputNewsName}    validationMessage
            ${valMsgDet}     Get Element Attribute    ${InputDetail}      validationMessage
            ${valMsgFile}    Get Element Attribute    ${InputFile}        validationMessage

            IF    $valMsgName != ''
                Write Excel Cell    ${i}    10   NewsName : ${valMsgName}
            ELSE IF    $valMsgDet != ''
                Write Excel Cell    ${i}    10   NewsDetail : ${valMsgDet}
            ELSE IF    $valMsgFile != ''
                Write Excel Cell    ${i}    10   NewsFile : ${valMsgFile}
            ELSE
                Write Excel Cell    ${i}    10   Validation Fail: ${Titel}
            END
        ELSE
            Write Excel Cell    ${i}    10   Server Error Occurred : ${Titel}
        END
        Write Excel Cell    ${i}    9     Fail
    END