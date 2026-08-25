/*************************************************
 ERP SYSTEM - GOOGLE APPS SCRIPT
 Single Code.gs Version
**************************************************/

const SS = SpreadsheetApp.getActiveSpreadsheet();


/*************************************************
 SETUP DATABASE
**************************************************/

function setupERP() {

  const database = {

    Customers:[
      "Customer_ID",
      "Customer_Name",
      "Company",
      "Phone",
      "Email",
      "Address",
      "Status",
      "Created_Date"
    ],

    Projects:[
      "Project_ID",
      "Project_Name",
      "Customer_ID",
      "Start_Date",
      "End_Date",
      "Budget",
      "Actual_Cost",
      "Status"
    ],

    Expenses:[
      "Expense_ID",
      "Date",
      "Category",
      "Description",
      "Vendor",
      "Amount",
      "Payment_Method",
      "Project_ID"
    ],

    Invoices:[
      "Invoice_ID",
      "Customer_ID",
      "Project_ID",
      Invoice_Date",
      "Amount",
      "Paid",
      "Balance",
      "Status"
    ],

    Inventory:[
      "Item_ID",
      "Item_Name",
      "Category",
      "Stock_In",
      "Stock_Out",
      "Balance",
      "Unit_Cost"
    ],

    Suppliers:[
      "Supplier_ID",
      "Supplier_Name",
      "Contact",
      "Payment_Term"
    ],

    Tasks:[
      "Task_ID",
      "Project_ID",
      "Task_Name",
      "Owner",
      "Due_Date",
      "Status"
    ],

    Dashboard:[
      "Metric",
      "Value"
    ]

  };


  Object.keys(database).forEach(sheetName=>{

    let sheet = SS.getSheetByName(sheetName);

    if(!sheet){
      sheet = SS.insertSheet(sheetName);
    }

    sheet.clear();

    sheet
    .getRange(1,1,1,database[sheetName].length)
    .setValues([database[sheetName]]);

    sheet
    .getRange(1,1,1,database[sheetName].length)
    .setFontWeight("bold");

  });


}



/*************************************************
 MENU
**************************************************/

function onOpen(){

 SpreadsheetApp.getUi()
 .createMenu("ERP SYSTEM")
 .addItem("Create Database","setupERP")
 .addItem("Update Dashboard","updateDashboard")
 .addToUi();

}



/*************************************************
 CUSTOMER
**************************************************/

function createCustomer(data){

let sheet =
SS.getSheetByName("Customers");


let id =
"CUS-"+new Date().getTime();


sheet.appendRow([

id,
data.name,
data.company,
data.phone,
data.email,
data.address,
"Active",
new Date()

]);


return id;

}




function getCustomers(){

let sheet =
SS.getSheetByName("Customers");


let data =
sheet.getDataRange().getValues();


return data;

}



/*************************************************
 PROJECT
**************************************************/

function createProject(data){

let sheet =
SS.getSheetByName("Projects");


let id =
"PRO-"+Date.now();


sheet.appendRow([

id,
data.project,
data.customer,
data.start,
data.end,
data.budget,
0,
"Active"

]);


return id;

}




/*************************************************
 EXPENSE
**************************************************/

function createExpense(data){

let sheet =
SS.getSheetByName("Expenses");


let id =
"EXP-"+Date.now();


sheet.appendRow([

id,
new Date(),
data.category,
data.description,
data.vendor,
Number(data.amount),
data.payment,
data.project

]);


}




/*************************************************
 INVOICE
**************************************************/

function createInvoice(data){

let sheet =
SS.getSheetByName("Invoices");


let id =
"INV-"+Date.now();


sheet.appendRow([

id,
data.customer,
data.project,
new Date(),
Number(data.amount),
0,
Number(data.amount),
"Unpaid"

]);


}



/*************************************************
 INVENTORY
**************************************************/

function addInventory(data){

let sheet =
SS.getSheetByName("Inventory");


let id =
"ITEM-"+Date.now();


sheet.appendRow([

id,
data.item,
data.category,
Number(data.qty),
0,
Number(data.qty),
Number(data.cost)

]);

}



/*************************************************
 DASHBOARD
**************************************************/

function updateDashboard(){


let dash =
SS.getSheetByName("Dashboard");


dash.clear();


let revenue =
sumColumn("Invoices",5);


let expense =
sumColumn("Expenses",6);


let profit =
revenue-expense;



dash.appendRow([
"Total Revenue",
revenue
]);


dash.appendRow([
"Total Expense",
expense
]);


dash.appendRow([
"Profit",
profit
]);


dash.appendRow([
"Updated",
new Date()
]);


}




function sumColumn(sheetName,column){

let sheet =
SS.getSheetByName(sheetName);


let values =
sheet
.getRange(2,column,sheet.getLastRow()-1)
.getValues();


return values
.flat()
.reduce(
(total,value)=>
total+(Number(value)||0),
0
);

}



/*************************************************
 WEB APP
**************************************************/

function doGet(){

return HtmlService
.createHtmlOutput(

`
<!DOCTYPE html>

<html>

<head>

<style>

body{
font-family:Arial;
padding:30px;
background:#f5f5f5;
}

.card{

background:white;
padding:20px;
border-radius:15px;
box-shadow:0 5px 15px #ddd;

}

</style>

</head>


<body>


<div class="card">

<h1>
ERP SYSTEM
</h1>


<p>
Google Apps Script ERP
</p>


<ul>

<li>Customer</li>
<li>Project</li>
<li>Expense</li>
<li>Invoice</li>
<li>Inventory</li>
<li>Dashboard</li>

</ul>


</div>


</body>

</html>

`

);

}



/*************************************************
 API RESPONSE
**************************************************/

function apiResponse(data){

return ContentService
.createTextOutput(
JSON.stringify(data)
)
.setMimeType(
ContentService.MimeType.JSON
);

}
