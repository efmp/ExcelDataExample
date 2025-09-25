package com.example.lib.otraversion;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;

//version masivo para ejecutar en solo 1 sesion - 1era fila inicia, y las demas inician segun a peticion, (modificacion para saltarse a la siguiente linea)
public class ExcelDatav2 {
    //private final String filepath = "";
    private Object[][] data;
    public static String ID_ACTUAL;
    public static String FUNCION_ACTUAL;
    public static HashMap<String,String> DATA_CASO;
    public static String EXCEL_PATH;
    public static String SELECCIONAR_REGISTRO;
    public static int CANTIDAD_TOTAL_REGISTRO =0;//puede provocar error si existe test fantasma (registros vacios)


    public void excelPath(String excelName){
        String separator = System.getProperty("file.separator");
        String[] Folders = System.getProperty("user.dir").split(separator);
        String path = System.getProperty("user.dir").replace(Folders[Folders.length-1], "DATA-JOY"+separator+"PortalVentas"+separator);
        EXCEL_PATH = path+excelName+".xlsx";
    }
    public void excelPath(String foldername, String filename){
        String separator = System.getProperty("file.separator");
        String[] Folders = System.getProperty("user.dir").split(separator);
        String path = System.getProperty("user.dir").replace(Folders[Folders.length-1], "DATA-JOY"+separator+foldername+separator);
        EXCEL_PATH = path+filename+".xlsx";
    }

    public void getExecutionsTests(){
        File file = new File(EXCEL_PATH);
        try{
            FileInputStream fileInputStream = new FileInputStream(file);
            XSSFWorkbook  workbook = new XSSFWorkbook(fileInputStream); //libro
            int numHojas = workbook.getNumberOfSheets();    //pestaña / hoja
            int filasObject = 0;
            int cantTest = 0;
            List<HashMap<String,String>> ejecuciones = new ArrayList<>();
            for(int k=0;k<numHojas;k++){

                XSSFSheet hoja = workbook.getSheetAt(k); //obtener una hoja
                String nombreHoja = hoja.getSheetName(); //obtener nombre de hoja
                int numPrimeraFila = hoja.getFirstRowNum();
                int numUltimaFila = hoja.getLastRowNum();
                Row fila = hoja.getRow(numPrimeraFila);
                int numPrimeraColumna = fila.getFirstCellNum();
                int numUltimaColumna = fila.getLastCellNum();

                //region OBTENER INDICE DE COLUMNA EJECUTAR
                int indiceColumnaEjecucion = -1;
                for(int i = numPrimeraColumna; i<numUltimaColumna;i++){
                    Cell celda = fila.getCell(i);
                    String nombreColumna = celda.getStringCellValue();
                    if(nombreColumna.equalsIgnoreCase("Ejecutar?")||nombreColumna.equalsIgnoreCase("Run?")){
                        indiceColumnaEjecucion = celda.getColumnIndex();
                        break;
                    }
                }
                if(indiceColumnaEjecucion<0) continue;
                //endregion

                //region CONTAR FILAS DE EJECUCION
                for(int i = numPrimeraFila+1; i<=numUltimaFila; i++){
                    CANTIDAD_TOTAL_REGISTRO++;
                    fila = hoja.getRow(i);
                    if(fila == null) continue;
                    String texto = obtenerValorDeCelda(fila.getCell(indiceColumnaEjecucion));
                    if(texto.equalsIgnoreCase("SI") ||
                            texto.equalsIgnoreCase("Y")||texto.equalsIgnoreCase("YES")){
                        cantTest++;
                    }
                }
                //endregion
                //region CARGAR MATRIZ
                for(int i=numPrimeraFila+1;i<=numUltimaFila;i++){
                    fila = hoja.getRow(i);
                    try{ // evita que se caiga por falla del archivo excel al encontrar una fila vacia
                        if(fila ==  null) continue;;
                        String txtEjecutar = fila.getCell(indiceColumnaEjecucion).toString();
                        if(txtEjecutar.equalsIgnoreCase("SI")||txtEjecutar.equalsIgnoreCase("YES")||txtEjecutar.equalsIgnoreCase("Y")){
                            HashMap<String,String> dataEjecucion = new HashMap<>();
                            dataEjecucion.put("index", String.valueOf(fila.getRowNum()+1));
                            dataEjecucion.put("ejecutar", obtenerValorDeCelda(fila.getCell(indiceColumnaEjecucion)));
                            dataEjecucion.put("funcion", nombreHoja);
                            ejecuciones.add(dataEjecucion);
                            filasObject++;
                        }
                    }
                    catch (Exception e){
                        System.err.println("Error: No se encuentra siguiente fila para ejecutar");
                        break;
                    }

                }
                //endregion

                data = new Object[filasObject][3];
                for(int i=0;i<ejecuciones.size();i++){
                    data[i][0] = ejecuciones.get(i).get("funcion");
                    data[i][1] = ejecuciones.get(i).get("index");
                    data[i][2] = ejecuciones.get(i).get("ejecutar");
                }
            }

        }
        catch (Exception e){
            e.printStackTrace();
        }

    }
    public Object[][] getData(){
        if(data.length<1) Assertions.fail("habilite un test para ejecutar");
        return data;
    }

    private String obtenerValorDeCelda(Cell celda){
        String tipo;
        String valor = "";
        try {
            tipo = celda.getCellType().toString();
        }
        catch (Exception e){
            tipo = "NULO";
        }
        switch (tipo){
            case "NUMERIC":
                int numericresult = (int) celda.getNumericCellValue();
                valor = String.valueOf(numericresult);
                break;
            case "STRING":
                valor = celda.getStringCellValue();
                break;
            case "FORMULA":
                valor = celda.getCellFormula();
                break;
            case "NULO":
                valor ="";
                break;
        }
        return valor;
    }

    public void obtenerData(){
        File file = new File(EXCEL_PATH);
        try {
            int fila_actual_excel;
            if(SELECCIONAR_REGISTRO == null) fila_actual_excel=Integer.parseInt(ID_ACTUAL);
            else fila_actual_excel=Integer.parseInt(SELECCIONAR_REGISTRO);

            FileInputStream fileInputStream= new FileInputStream(file);
            XSSFWorkbook    workbook = new XSSFWorkbook(fileInputStream);
            Sheet hoja = workbook.getSheet(FUNCION_ACTUAL);
            int numPrimeraFila = hoja.getFirstRowNum();
            int numUltimaFila = hoja.getLastRowNum();
            Row fila = hoja.getRow(numPrimeraFila);
            int numPrimeraColumna = fila.getFirstCellNum();
            int numUltimaColumna = fila.getLastCellNum();

            int indice = 0;
            String[] cabecera = new String[numUltimaColumna];
            for(int i=numPrimeraColumna;i<numUltimaColumna;i++){
                Cell celda = fila.getCell(i);
                String nombreColumna = obtenerValorDeCelda(celda);
                cabecera[i] = nombreColumna.toUpperCase();
                if(nombreColumna.equals("id")){
                    indice = celda.getColumnIndex();
                }
            }
            for(int i=numPrimeraFila+1;i<=numUltimaFila;i++){
                fila = hoja.getRow(i);
                String texto = obtenerValorDeCelda(fila.getCell(indice));
                int id_int = fila_actual_excel-1;
                if(i==id_int){
                    HashMap<String,String> caso = new HashMap<>();
                    for(int j=0;j< cabecera.length;j++) {
                        caso.put(cabecera[j],obtenerValorDeCelda(fila.getCell(j)));
                    }
                    DATA_CASO = caso;
                    return;
                }
            }

        }
        catch (Exception e){
            e.printStackTrace();
        }
        //return new JsonObject();
    }

    public void guardarValorCampo(String campo, String value){
        File file = new File(EXCEL_PATH);

        try{
            int fila_actual_excel;
            if(SELECCIONAR_REGISTRO == null || SELECCIONAR_REGISTRO == "0") fila_actual_excel=Integer.parseInt(ID_ACTUAL);
            else fila_actual_excel=Integer.parseInt(SELECCIONAR_REGISTRO);

            FileInputStream fileInputStream= new FileInputStream(file);
            XSSFWorkbook    workbook = new XSSFWorkbook(fileInputStream);
            Sheet hoja = workbook.getSheet(FUNCION_ACTUAL);
            int numPrimeraFila = hoja.getFirstRowNum();
            int numUltimaFila = hoja.getLastRowNum();
            Row fila = hoja.getRow(numPrimeraFila);
            int numPrimeraColumna = fila.getFirstCellNum();
            int numUltimaColumna = fila.getLastCellNum();

            int indiceColumna = -1;
            int indiceCaseID = 0;

            //obtener el indice de la columna id y del campo ingresado
            for(int i=numPrimeraColumna;i<numUltimaColumna;i++){
                Cell celda = fila.getCell(i);
                String nombreColumna = obtenerValorDeCelda(celda);
                if(nombreColumna.equals(campo)){
                    indiceColumna = celda.getColumnIndex();
                }
                if(nombreColumna.equals("id")){
                    indiceCaseID = celda.getColumnIndex();
                }
            }
            if(indiceColumna==-1){
                if(campo.toUpperCase().equals("RUN?")||campo.toUpperCase().equals("EJECUTAR?")) indiceColumna=0;
                else Assertions.fail("No se existe el campo: "+campo);
            }

            //obtener indice de fila segun el indice del caso
            int indiceFila=0;
            for(int i= numPrimeraFila+1; i<=numUltimaFila;i++){
                fila = hoja.getRow(i);
                String texto = obtenerValorDeCelda(fila.getCell(indiceCaseID));
                if(i== (fila_actual_excel-1)){
                    indiceFila = i;
                    break;
                }
            }

            FileInputStream fit = new FileInputStream(new File(EXCEL_PATH));
            XSSFWorkbook wk= new XSSFWorkbook(fit);
            XSSFSheet hojaExcel = wk.getSheet(FUNCION_ACTUAL);
            Cell cell = hojaExcel.getRow(indiceFila).getCell(indiceColumna);
            System.out.println("FILA: "+indiceFila);
            String tipoCelda;
            try{
                tipoCelda = cell.getCellType().toString();
            }
            catch (Exception e){
                tipoCelda = "NULO";
            }
            if(tipoCelda.equals("NULO")){
                hojaExcel.getRow(indiceFila).createCell(indiceColumna, CellType.STRING).setCellValue(value);
            }
            else{
                cell.setCellValue(value);
            }

            fit.close();
            FileOutputStream outFile = new FileOutputStream(new File(EXCEL_PATH));
            wk.write(outFile);
            outFile.close();


        }
        catch (Exception e){
            e.printStackTrace();
        }
    }

    public String obtenerCampo(String campo){
        String value;
        try{
            value = DATA_CASO.get(campo.toUpperCase());
            return value;
        }catch (Exception e){
            e.printStackTrace();
            Assertions.fail("Campo:"+campo);
        }
        return null;
    }



}
