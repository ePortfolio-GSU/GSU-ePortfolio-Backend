/************************************************
 *  * API ENGINE
  * GitHub <-> Apps Script
   ************************************************/

   function doPost(e){

     try{

         const request = JSON.parse(e.postData.contents);

             const result = bridge(request);                                                                                                               return ContentService
                                                                                                                                                                                                                               .createTextOutput(JSON.stringify(result))
                                                                                                                                                                                                                                     .setMimeType(ContentService.MimeType.JSON);

                                                                                                                                                                                                                                       }

                                                                                                                                                                                                                                         catch(err){

                                                                                                                                                                                                                                             return ContentService
                                                                                                                                                                                                                                                   .createTextOutput(JSON.stringify({

                                                                                                                                                                                                                                                           success:false,

                                                                                                                                                                                                                                                                   message:err.toString()

                                                                                                                                                                                                                                                                         }))
                                                                                                                                                                                                                                                                               .setMimeType(ContentService.MimeType.JSON);

                                                                                                                                                                                                                                                                                 }

                                                                                                                                                                                                                                                                                 }



                                                                                                                                                                                                                                                                                 function doGet(){

                                                                                                                                                                                                                                                                                   return ContentService
                                                                                                                                                                                                                                                                                       .createTextOutput(

                                                                                                                                                                                                                                                                                             JSON.stringify({

                                                                                                                                                                                                                                                                                                     system:"GSU Embakasi Academy ePortfolio API",

                                                                                                                                                                                                                                                                                                             version:"3.0",

                                                                                                                                                                                                                                                                                                                     status:"ONLINE"

                                                                                                                                                                                                                                                                                                                           })

                                                                                                                                                                                                                                                                                                                               )
                                                                                                                                                                                                                                                                                                                                   .setMimeType(ContentService.MimeType.JSON);

                                                                                                                                                                                                                                                                                                                                   }
