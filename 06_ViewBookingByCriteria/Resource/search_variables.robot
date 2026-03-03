*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginadmin
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${a_viewStu}          //a[contains(text(),'รายชื่อนักศึกษา')]
${InputSearch}        //input[@type="search"]
${TableStu}           //table[@id='studentTable']
${ExcelData}          06_Data_ViewBookingByCriteria.xlsx
${row_count}          5