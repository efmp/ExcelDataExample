package com.example.lib;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.testng.annotations.DataProvider;
import org.testng.annotations.Test;

import java.io.*;

public class Excel {
    private final String filePath = "src/test/java/com/example/service/data/Data.xlsx";
    private File file;
    private FileInputStream fileInputStream;
    private XSSFWorkbook workbook;
    private XSSFSheet sheet;
    private Row row;
    private Object[][] data;
    private int firstRowNum;
    private int lastRowNum;
    private int firstCellNum;
    private int lastCellNum;

    public int getRow;
    public void readExcel(String sheetName)
    {
        String path = filePath;
        file = new File(path);

        try {
            fileInputStream=new FileInputStream(file);
            workbook=new XSSFWorkbook(fileInputStream);
            sheet=workbook.getSheet(sheetName);
            firstRowNum = sheet.getFirstRowNum();
            lastRowNum = sheet.getLastRowNum();
            row= sheet.getRow(firstRowNum);
            firstCellNum = row.getFirstCellNum();
            lastCellNum = row.getLastCellNum();

            System.out.println("resta fila:"+(lastRowNum-firstRowNum));
            System.out.println("resta columna:"+(lastCellNum-firstCellNum));

            int indexMatriz = 0;
            int cantTest = 0;
            for(int i=firstRowNum+1;i<=lastRowNum;i++) {
                row = sheet.getRow(i);
                String texto = row.getCell(firstRowNum + 1).toString();
                if(texto.equals("SI")){
                    cantTest++;
                }
            }
            data = new Object[cantTest][lastCellNum-firstCellNum];

            //CARGA EN LA MATRIZ
            for(int i=firstRowNum+1;i<=lastRowNum;i++)
            {
                row= sheet.getRow(i);
                String texto = row.getCell(firstRowNum+1).toString();
                if(texto.equals("SI")){
                    for(int j=firstCellNum;j<lastCellNum;j++)
                    {
                        int str1 = i-firstRowNum-1;
                        int str2 = j-firstCellNum;
                        //System.out.println(str1+"-"+str2 + "-"+row.getCell(j).toString());
                        Cell celda = row.getCell(j);
                        String tipo;
                        try{
                             tipo = celda.getCellType().toString();
                        }
                        catch (Exception e){
                             tipo = "NULO";
                        }

                        switch (tipo){
                            case "NUMERIC":
                                int value = (int)celda.getNumericCellValue();
                                data[indexMatriz][j-firstCellNum]=String.valueOf(value);
                                break;
                            case "STRING":
                                data[indexMatriz][j-firstCellNum]=celda.getStringCellValue();
                                break;
                            case "FORMULA":
                                data[indexMatriz][j-firstCellNum]=celda.getCellFormula();
                                break;
                            case "NULO":
                                data[indexMatriz][j-firstCellNum]="";
                                break;
                        }

                    }
                    indexMatriz++;
                }

            }
        } catch (FileNotFoundException e) {
            e.printStackTrace();
        } catch (IOException e) {
            e.printStackTrace();
        }
    }

    public int getRowByTestCase(String sheetName, String value)
    {
        String path = filePath;
        file = new File(path);

        try {
            fileInputStream=new FileInputStream(file);
            workbook=new XSSFWorkbook(fileInputStream);
            sheet=workbook.getSheet(sheetName);
            firstRowNum = sheet.getFirstRowNum();
            lastRowNum = sheet.getLastRowNum();
            row= sheet.getRow(firstRowNum);
            firstCellNum = row.getFirstCellNum();
            lastCellNum = row.getLastCellNum();
            data = new Object[lastRowNum-firstRowNum][lastCellNum-firstCellNum];
            System.out.println("resta fila:"+(lastRowNum-firstRowNum));
            System.out.println("resta columna:"+(lastCellNum-firstCellNum));
            //CARGA EN LA MATRIZ
            for(int i=firstRowNum+1;i<=lastRowNum;i++)
            {
                row= sheet.getRow(i);
                String texto = row.getCell(0).toString();
                if(texto.equals(value)){
                    System.out.println("it is the value:"+ texto);
                    System.out.println("Row: "+ i);
                    getRow = i;
                    break;
                }
                System.out.println("----------------");
            }
            return getRow;
        } catch (FileNotFoundException e) {
            e.printStackTrace();
        } catch (IOException e) {
            e.printStackTrace();
        }
        return -1;
    }
    //MOSTRAR DESDE LA MATRIZ
    public void mostrarDataExcel()
    {

        for(int i=firstRowNum+1;i<=lastRowNum;i++)
            {
                for(int j=firstCellNum;j<lastCellNum;j++)
                {
                    System.out.print(data[i-firstRowNum][j-firstCellNum]+"   ");
                }
                System.out.println();
            }
    }
    //DEVUELVE DATA EN UNA MATRIZ
    public Object[][] getData()
    {
            return data;
    }

    public void setRow(String sheet,String[] args){
        try {
            int row = getRowByTestCase(sheet, args[0]);
            String path = filePath;
            FileInputStream file = new FileInputStream(new File(path));

            XSSFWorkbook workbook = new XSSFWorkbook(file);
            XSSFSheet hoja = workbook.getSheet(sheet);
            Cell cell = null;

            //Update the value of cell
            for(int i=0; i<args.length;i++){
                cell = hoja.getRow(getRow).getCell(i);
                cell.setCellValue(args[i]);
            }

            file.close();

            FileOutputStream outFile =new FileOutputStream(new File(path));
            workbook.write(outFile);
            outFile.close();

        } catch (FileNotFoundException e) {
            e.printStackTrace();
        } catch (IOException e) {
            e.printStackTrace();
        }
    }













////////////////////////////////////////////////////////////////////////////////////////////
    public static void main(String[] args)  throws IOException{
        //crearExcel();
        Excel ex = new Excel();
        //ex.getRowByTestCase("Login","t2");
        String[] values = new String[6];
        values[0]= "t4";
        values[1]= "SI";
        values[2]= "cambio";
        values[3]= "432";
        values[4]= "asdddd";
        values[5]= "LISTO2";
        ex.setRow("Login",values);
    }

    @DataProvider(name = "data")
    public Object[][] getDataUsers(){
        Excel ex = new Excel();
        ex.readExcel("Login");
        return ex.getData();
    }
    @Test(dataProvider = "data")
    public void testExcel(String CasoPrueba,String ejecutar, String tarjeta,String doc,String password,String[] args)
    {
        System.out.println("nombre:"+CasoPrueba);
        System.out.println("correo:"+ejecutar);
        System.out.println("clave:"+tarjeta);
        System.out.println("clave:"+password);
        System.out.println("clave:"+args[0]);

    }


}
