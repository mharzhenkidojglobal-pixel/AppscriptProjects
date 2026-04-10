const CONFIG = {
  
  SPREADSHEETID: "14t_T_dWP5OhURq1V1JiwZcBATk8SWuqBh1ZkDxm7uUE", 

  STATUS: {
    ACTIVE: "Active",
    INACTIVE: "Inactive",
    REJECTED: "Not Qualified",
    PENDING: "Pending",
    PASSED: "Qualified",
    NONE: "None",
    FAILED: "Failed",
    SENT: "Sent",
    SCHEDULEDYES: "Yes",
    SCHEDULEDNO: "No",
    STATUSEMPTY: ""
  },
  SHEET: { //sheet title/name
    FORMSHEETNAME: "FormResponses",
    POSITIONSHEETNAME: "Position",
  },
  FORMSHEETCOLUMN: { // cell column field
      APPLICANT_SUBMIT: 0,
      APPLICANT_NAME: 1,
      APPLICANT_EMAIL: 2,
      APPLICANT_POSITION: 3,
      APPLICANT_STATUS: 8,
      APPLICANT_EMAIL_STATUS: 7,
      APPLICANT_BIRTHDATE: 4,
      APPLICANT_YREXPR: 5,
      APPLICANT_SENT_MAIL:10,
      APPLICANT_ASSIGNED_DATE: 11,
      APPLICANT_SCHEDULED: 10,
      APPLICANT_EMAIL_SENT_TIMESTAMP: 8
  },

  POSITIONSHEETCOLUMN: {
      POSITION_NAME: 0,
      POSITION_STATUS: 1
  }
  
};

function sendBtcEmail() {

  const sheet =  SpreadsheetApp.openById(CONFIG.SPREADSHEETID);
  const formsheet = sheet.getSheetByName(CONFIG.SHEET.FORMSHEETNAME);
  const data = formsheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {

    var name = data[i][CONFIG.FORMSHEETCOLUMN.APPLICANT_NAME];
    var position = data[i][CONFIG.FORMSHEETCOLUMN.APPLICANT_POSITION];
    var email = data[i][CONFIG.FORMSHEETCOLUMN.APPLICANT_EMAIL];
    var emailstat = data[i][CONFIG.FORMSHEETCOLUMN.APPLICANT_EMAIL_STATUS];
    
    const yrexp = data[i][CONFIG.FORMSHEETCOLUMN.APPLICANT_YREXPR];
    const birthday = data[i][CONFIG.FORMSHEETCOLUMN.APPLICANT_BIRTHDATE];
   
    Logger.log(MailApp.getRemainingDailyQuota());

    if(MailApp.getRemainingDailyQuota() === 0){ Logger.log("No more credits."); return;}
  
    if(position === "") continue;
    if(calculateAge(birthday) < 25 || !yrsIsQualified(yrexp)) continue;

    if (emailstat === CONFIG.STATUS.SENT || availablePosition(position) === CONFIG.STATUS.INACTIVE) continue;

    Logger.log("Hi. Im here");

    var sent = sentMail(name, position, email);

    if (sent === true){

        var now = new Date();
        formsheet.getRange(i + 1, CONFIG.FORMSHEETCOLUMN.APPLICANT_EMAIL_STATUS + 1).setValue(CONFIG.STATUS.SENT);
        formsheet.getRange(i + 1, CONFIG.FORMSHEETCOLUMN.APPLICANT_EMAIL_SENT_TIMESTAMP + 1).setValue(now);

    }

    

    Utilities.sleep(1000);

  
  }
}

//check position available. result:  Active or Inactive or default "None" it means no such position exist 
function availablePosition(poav){

    const sheet =  SpreadsheetApp.openById(CONFIG.SPREADSHEETID);
  
    const positionSheet = sheet.getSheetByName(CONFIG.SHEET.POSITIONSHEETNAME);
    
    const data = positionSheet.getDataRange().getValues();
    const rows = data.slice(1);
   
   
    const resstat = rows
    .map((row, index) => ({ row, index }))
    .filter(obj => obj.row[CONFIG.POSITIONSHEETCOLUMN.POSITION_NAME] === poav)
    .map(obj => ({
    rowData: obj.row,
    rowNumber: obj.index + 2

    }));

    
    const count = resstat.length || 0;

    if(count === 0) return "None";

    const indexes = resstat.map(item => item.rowNumber);

    return positionSheet.getRange(indexes, CONFIG.POSITIONSHEETCOLUMN.POSITION_STATUS + 1).getValue();    
}

function calculateAge(birthdate) {
  var today = new Date();
  var birth = new Date(birthdate);

  var age = today.getFullYear() - birth.getFullYear();

  var monthDiff = today.getMonth() - birth.getMonth();
  var dayDiff = today.getDate() - birth.getDate();

  // Adjust if birthday hasn't happened yet this year
  if (monthDiff < 0 || (monthDiff === 0 && dayDiff < 0)) {
    age--;
  }

  return age;
}

function yrsIsQualified(expStr) {
  // Extract numbers from string
  var numbers = expStr.match(/\d+/g); // ["1", "2"]

  if (!numbers) return false;

  // Convert to integers
  numbers = numbers.map(Number);

  // Get the highest value in the range
  var maxYears = Math.max(...numbers);

  // Check if >= 3
  return maxYears >= 3;
}

function sentMail(name, position, email){

    try {

      MailApp.sendEmail({

        to: email,
        subject: 'We are pleased to invite you to an initial interview regarding your application for the ' + position + ' position.',
        body: 'Hi ' + name + ', Please choose your available schedule click this link. <a href = "https://calendar.app.google/9A6ou5PqvHnXkoF1A">Schedule Link</a>' 
        
      });

      return true;
      Logger.log("Hey I guess the email is sent.");
     

    } catch (err) {
      return false
    Logger.log("Error happened");
    }

}
