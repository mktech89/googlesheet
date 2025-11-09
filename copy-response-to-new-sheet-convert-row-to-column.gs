    function onFormSubmit(e) {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var formResponsesSheet = ss.getSheetByName("Form Responses 1"); // Adjust if your sheet name is different
      var lastRow = formResponsesSheet.getLastRow();
      var lastResponse = formResponsesSheet.getRange(lastRow, 1, 1, formResponsesSheet.getLastColumn()).getValues()[0];

      // IMPORTANT: Change this index to the column number (1-based) of your desired form field
      var FORM_FIELD_COLUMN_INDEX = 2; // Example: Column C for the field name

      var fieldName = lastResponse[FORM_FIELD_COLUMN_INDEX - 1]; // Adjust for 0-based array index

      if (fieldName) { // Ensure the field has a value
        var newSheetName = fieldName.toString().trim(); // Use the field value as the new sheet name

        // Check if a sheet with this name already exists
        var existingSheet = ss.getSheetByName(newSheetName);

        if (!existingSheet) {
          // Create a new sheet if it doesn't exist
          var newSheet = ss.insertSheet(newSheetName);
          // Optional: Copy headers from the Form Responses sheet
          var headers = formResponsesSheet.getRange(1, 1, 1, formResponsesSheet.getLastColumn()).getValues();
          //newSheet.getRange(1, 1, 1, headers[0].length).setValues(headers);


        // Combine headers and response for transposition
        var dataToTranspose = [headers[0]];

        // Transpose the data
        var transposedData = transposeArray(dataToTranspose);

        // Paste the transposed data into the new sheet
        newSheet.getRange(1, 1, transposedData.length, transposedData[0].length).setValues(transposedData);
        var dataToTranspose1 = [lastResponse];

        // Transpose the data
        var transposedData1 = transposeArray(dataToTranspose1);

        // Paste the transposed data into the new sheet
        newSheet.getRange(1, 2, transposedData1.length, transposedData1[0].length).setValues(transposedData1);
        
        }

        // Copy the latest response to the corresponding sheet
        var targetSheet = ss.getSheetByName(newSheetName);
        //targetSheet.appendRow(lastResponse);
      }
    }


// Helper function to transpose a 2D array
function transposeArray(array) {
  return array[0].map((_, colIndex) => array.map(row => row[colIndex]));
}
