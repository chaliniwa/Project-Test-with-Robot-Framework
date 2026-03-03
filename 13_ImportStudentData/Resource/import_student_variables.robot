*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginadmin
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${BtnImportStu}       //a[contains(text(),'เพิ่มข้อมูลนักศึกษา')]
${LOC_INPUT_FILE}     //input[@type='file']
${BtnUp}              //button[contains(text(),'อัปโหลด')]
${ERR_500_LOCATOR}    //h1[contains(text(),'HTTP Status 500')]
${ExcelData}          13_Data_ ImportStudentData.xlsx
${row_count}          14