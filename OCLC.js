function getSPPHoldings(oclc, SPP, ATYPE) {
    // https://developers.google.com/apps-script/reference/url-fetch/url-fetch-app
    console.log(ATYPE)
    let ui = SpreadsheetApp.getUi();
    let numberSPPHoldings = 0 ;
    let retainedBy = [] ;
    let currentOCLC = "" ;

    if (!apiService.hasAccess()) { // check if expired.  not sure this is the right way to do that
      getApiService();
    }
   // should try/except this
     if (apiService.hasAccess()) { //    
      if (ATYPE == "metadata")
        var url = OCLCurl + 'retained-holdings?oclcNumber=' + oclc + '&spProgram=' + SPP ;
      else
         var url = OCLCurl + 'retained-holdings?oclcNumber=' + oclc + '&spProgram=' + SPP ;
      Logger.log("SPP URL: " + url)
      var response = UrlFetchApp.fetch(url, {
        headers: {
           Authorization: 'Bearer ' + apiService.getAccessToken()
        },
        validateHttpsCertificates: false,
        muteHttpExceptions: true
       });
     Logger.log("getSPPHoldings response:" + response)
     ////CHECK RESPONSE HEADER NOT 403 or 404  //Logger.log(response.getHeaders()); //Logger.log(response.getContentText());
      if(response.getResponseCode() != 200) { // not 200
            numberSPPHoldings = "";
            retainedBy = [];
            currentOCLC = "Server Error: " + response.getResponseCode() ;
      } else { //valid response --            // SEA HERE updating this section = commented out old
            var results = JSON.parse(response.getContentText());
            numberSPPHoldings = results.numberOfHoldings ; // will get reset if detailedHoldings
            //retainedBy = ["WORKING ON THIS"]
             
            if (results.detailedHoldings) {
                // in if because SOMETIMES "numberOfHoldings": 1 but no detailed holdings (oclc API glitch) or just  {"numberOfRecords": 0 }
              //currentOCLC = results.briefRecords[0].oclcNumber ;
              //title = results.briefRecords[0].title ;
              //mergedOCLC =results.briefRecords[0].mergedOclcNumbers

              for (const holding of results.detailedHoldings) {
                retainedBy.push(holding.location.holdingLocation);
              }
              // dedup retainedBy - some ocns have muliple LHRs for the same title, e.g. volume, e.g. 47118284 symbol PBU
              retainedBy = Array.from(new Set(retainedBy)) 
              numberSPPHoldings = retainedBy.length

            } // end if detailedHoldings
            
           // else { //  RESPONSE SO THAT CLEAR API had error in holdings - e.g. 23853547
              //ui.alert("ERROR")
            //  return["unknown - api error",[]]
            //  currentOCLC = "API ERROR"
           // }

            
     } // end else valid response
    } // end apiService.hasAccess //Logger.log(apiService.getLastError());
    
 
    return [numberSPPHoldings, retainedBy] ;
} // end getSPPHoldings

//===================================================================================================  
function getWorldCatHoldings(oclc, edition) {
//holdingsAllEditions=true
    //https://americas.api.oclc.org/discovery/worldcat/v1/bibs-holdings?oclcNumber=650&heldInCountry=US =>
    //briefRecords -> institutionHolding -> totalHoldingCount
    if (!apiService.hasAccess()) { // check if expired.  not sure this is the right way to do that
      //Logger.log("no service")
      getApiService();
    }
   //Logger.log("Has Service:" + apiService.hasAccess)
   if (apiService.hasAccess()) {
     Logger.log("has service")
     var url2  = OCLCurl + 'bibs-summary-holdings?oclcNumber=' + oclc + '&holdingsAllEditions=' + edition ;
     // var url2 = OCLCurl + 'bibs-holdings?oclcNumber=' + oclc + '&heldInCountry=US' + '&holdingsAllEditions=' + edition ;

     try { 
        Logger.log("Trying fetch url2")
        var response2 = UrlFetchApp.fetch(url2, {
          headers: {
            Authorization: 'Bearer ' + apiService.getAccessToken()
          },
          validateHttpsCertificates: false,
                  muteHttpExceptions: true
        });
        Logger.log("getWorldCatHoldings URL: " + url2)
        Logger.log("response2: " + response2)
     } catch(err) {
        Logger.log(err);
        Logger.log(err.stack);
        ui.alert(err.name + " , " + err.message); //  
      } // end catch

 

     if(response2.getResponseCode() != 200) {
        if(response2.getResponseCode == 522) {
        return  ["", "Server Timeout", "", ""];
        } else {
        return  ["", "Server Error:" + response2.getResponseCode(), "", ""];
        }
     } else {
       var result2 = JSON.parse(response2.getContentText());
       if (result2.numberOfRecords > 0) {
          var otitle = result2.briefRecords[0].title ;
          var CurrentOCN = result2.briefRecords[0].oclcNumber ;
          holdingsCount = result2.briefRecords[0].institutionHolding.totalHoldingCount ;
          if (result2.briefRecords[0].mergedOclcNumbers ){
            var mergedOCLC = result2.briefRecords[0].mergedOclcNumbers ;
          } else { 
            mergedOCLC = ""; 
          } // end else no merged numbers
       } else { // {numberOfRecords:0}, this happens with invalid ocn e.g. 123456789012345
          holdingsCount = "invalid oclc"
          var otitle = "";
          var CurrentOCN = "" ;
          mergedOCLC = ""
       } // end else numberOfRecords = 0
     }// end valid response
   } else {
       //Logger.log(apiService.getLastError());
       return   "Authorization failed"        
  } // end else doesn't have access
    //Logger.log("Holdings count:" + holdingsCount);
    return [holdingsCount, CurrentOCN, otitle, mergedOCLC];
  
  } // end get worldcat holdings
