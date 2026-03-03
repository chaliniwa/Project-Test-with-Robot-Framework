*** Variables ***
${URL}             http://localhost:8082/ProjectWeb/HomeOfficer
${BROWER}          Chrome
${locEmail}        //input[@id='email']
${locPass}         //input[@id='password']
${locLoginBtn}     //button[contains(text(),'เข้าสู่ระบบ')]
${a_doom}          //a[@href="ViewDetailDormOfficer?dormId=2"]
${btn_AddStu}      //button[contains(text(),'เพิ่มข้อมูลนักศึกษาเข้าหอพัก')]
${tableRoom}       //table[@class='table table-hover table-bordered']
${btn_confirm}     //button[@id='confirmButton']
${tableStu}        //table[@id='t1']
${tableShould}     //table[@id='t2']
${ExcelData}       07_Data_AssignStudentToRoom.xlsx
${row_limit}       7