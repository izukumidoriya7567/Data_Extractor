import {PDFLoader} from "@langchain/community/document_loaders/fs/pdf";
import {SystemMessage,HumanMessage} from "@langchain/core/messages";
import {ChatGroq} from "@langchain/groq";
import {z} from "zod";
import ExcelJS from "exceljs";

async function createExcelFile(output){
    const workbook=new ExcelJS.Workbook();
    const workBookName=output.workBookName;
    try{
        var n=output.sheets.length;
        for(var i=0;i<n;i++){
            const sheet=workbook.addWorksheet(output.sheets[i].sheetName);
            var m=output.sheets[i].rows.length;
            for(var j=0;j<m;j++){
                const row=output.sheets[i].rows[j];
                sheet.addRow([row.first,row.second]);
            }
        }
        await workbook.xlsx.writeFile('edgeshot.xlsx');
        console.log('Excel file created!');
    }
    catch(error){
        console.log("Error occurred while creating that Excel File");
    }
}
const format=z.object({
    workBookName:z.string().describe("The name of the workbook in Microsoft Excel File"),
    sheets:z.array(z.object({
        sheetName:z.string().describe("The name of the sheet in the workbook"),
        rows:z.array(z.object({
            first:z.string().describe("The first column value in the row, which is gonna be a variable name"),
            second:z.string().describe("The second column value in the row, which is gonna be the value of the variable"),
        })).describe("It will contain the values of the rows in the excel sheet"),
    })).describe("It is an array of objects, each object represents a sheet in the MS Excel file"),
});

const loader=new PDFLoader("./doc-2.pdf",{
    splitPages:false,
});
const docs=await loader.load();
const data=docs[0].pageContent;

const messages=[
   new SystemMessage(`You are an helpful AI assistant that extracts numerical data from the information provided to you, and divide it into subsections to justify the calculations involved
    and output the data in a structured JSON format that can be used to create a Microsoft Excel Workbook.`),
   new HumanMessage(`${data}`),
];

const llm=new ChatGroq({
    apiKey:process.env.GROQ_API_KEY,
    temperature:1.0,
    model:"meta-llama/llama-4-maverick-17b-128e-instruct",
});

const chain=llm.withStructuredOutput(format);

const output=await chain.invoke(messages);
createExcelFile(output);
var n=output.sheets.length;
for(var i=0;i<n;i++){
    var m=output.sheets[i].rows.length;
    for(var j=0;j<m;j++){
        console.log(`Variable Name: ${output.sheets[i].rows[j].first}, Value: ${output.sheets[i].rows[j].second}`);
    }
    console.log("--------------------------------------------------");
}