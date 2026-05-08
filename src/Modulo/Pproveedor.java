/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/Classes/Class.java to edit this template
 */
package Modulo;

import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.List;
import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

/**
 *
 * @author USER
 */
public class Pproveedor {
    
    public static void actualizarProveedor (Proveedor cl, int id){
         try {
    // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/proveedor.xls";

          //  String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/proveedor.xls";

    // ID del cliente a eliminar
            int clienteId = id;

    // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);
            Proveedor nuevoCliente=cl;
    // Buscar la fila que contiene el ID del cliente
            int rowIndexToUpdate = -1;
            for (Row row : sheet) {
        if (row.getCell(0) != null  && (int) row.getCell(0).getNumericCellValue() == clienteId) {
                rowIndexToUpdate = row.getRowNum();
                row.getCell(0).setCellValue(nuevoCliente.getId());
                row.getCell(1).setCellValue(nuevoCliente.getRfc());
                row.getCell(2).setCellValue(nuevoCliente.getNombre());
                row.getCell(3).setCellValue(nuevoCliente.getTelefono());
                row.getCell(4).setCellValue(nuevoCliente.getDireccion());
                row.getCell(5).setCellValue(nuevoCliente.getRazon());
                System.out.println("Cliente actualizado");
            break;
        }
    }
        System.out.println("Id del cliente "+id);
        System.out.println("index to delete:"+ rowIndexToUpdate); 
        System.out.println("numero final de fila:"+ sheet.getLastRowNum());
    // Si se encuentra la fila, eliminarla
        if (rowIndexToUpdate != -1) {
            
            
        } else {
            System.out.println("No se encontró ningún cliente con ID " + clienteId);
        }

    // Guardar los cambios en el archivo Excel
        OutputStream outputStream = new FileOutputStream(filePath);
        workbook.write(outputStream);

    // Cerrar los flujos
        inputStream.close();
        outputStream.close();
        workbook.close();
    
        } catch (Exception e) {
            e.printStackTrace();
        }
    
        
    }
    
    public static List ListarProveedor () throws FileNotFoundException, IOException, InvalidFormatException{
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath2 = directorioActual + "/excel/proveedor.xls";
            //String filePath2 = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/proveedor.xls";
             
             

            List <Proveedor> ListaPr = new ArrayList();
            InputStream inputStream2 = new FileInputStream(filePath2);
            Workbook workbook2 = WorkbookFactory.create(inputStream2);
            Sheet sheet = workbook2.getSheetAt(0);
            
            
           
            for (Row row : sheet) {
                Proveedor cl= new Proveedor();
                DataFormatter formatter = new DataFormatter();
                // cl.setId(Integer.parseInt(row.getCell(0).getStringCellValue()));
              //  double numericValue = row.getCell(0).getNumericCellValue();
                //String stringValue = String.valueOf(numericValue);
               // int integerValue = (int) Math.round(numericValue); // o usar (int) numericValue según tu necesidad
        // Establecer el valor de la celda como entero
                //cl.setId(Integer.parseInt( formatter.formatCellValue(row.getCell(0))));
                String cellContent = formatter.formatCellValue(row.getCell(0));

// Verificar si la cadena no está vacía antes de convertirla a un entero
                if (!cellContent.isEmpty()) {
                    try {
                        int integerValue = Integer.parseInt(cellContent);
                        cl.setId(integerValue);
                    } catch (NumberFormatException e) {
        // Manejar la excepción si el contenido no es un número válido
                        System.out.println("El contenido de la celda no es un número válido: " + cellContent);
                    }
                    } else {
    // Manejar el caso donde la celda está vacía
                        System.out.println("La celda está vacía en la fila: " + row.getRowNum());
                    }
// Establecer el valor de la celda como String
                //cl.setId(Integer.parseInt(stringValue));
                cl.setRfc(formatter.formatCellValue(row.getCell(1)));
                
                cl.setNombre(formatter.formatCellValue(row.getCell(2)));
                cl.setDireccion(formatter.formatCellValue(row.getCell(3)));
                cl.setTelefono(formatter.formatCellValue(row.getCell(4)));
                cl.setRazon(formatter.formatCellValue(row.getCell(5)));
                ListaPr.add(cl);
            }
            return ListaPr; 
              
    }
    
    
       public static void eliminarFila (Proveedor cl, int id){
       try {
    // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/proveedor.xls";
            //String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/proveedor.xls";

    // ID del cliente a eliminar
            int clienteId = id;

    // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);

    // Buscar la fila que contiene el ID del cliente
            int rowIndexToDelete = -1;
            for (Row row : sheet) {
        if (row.getCell(0) != null  && (int) row.getCell(0).getNumericCellValue() == clienteId) {
                rowIndexToDelete = row.getRowNum();
            break;
        }
    }
        System.out.println("Id del cliente "+id);
        System.out.println("index to delete:"+ rowIndexToDelete); 
        System.out.println("numero final de fila:"+ sheet.getLastRowNum());
    // Si se encuentra la fila, eliminarla
        if (rowIndexToDelete != -1) {
            if (rowIndexToDelete==sheet.getLastRowNum()){
                sheet.shiftRows(rowIndexToDelete+1, sheet.getLastRowNum()+1, -1);
            }
            else{
                sheet.shiftRows(rowIndexToDelete+1, sheet.getLastRowNum(), -1);
                System.out.println("Se ha eliminado el cliente con ID " + clienteId);
            }
            
        } else {
            System.out.println("No se encontró ningún cliente con ID " + clienteId);
        }

    // Guardar los cambios en el archivo Excel
        OutputStream outputStream = new FileOutputStream(filePath);
        workbook.write(outputStream);

    // Cerrar los flujos
        inputStream.close();
        outputStream.close();
        workbook.close();
    
        } catch (Exception e) {
            e.printStackTrace();
        }
    
    }
     public static void crearArchivo(Proveedor cl) {
       
        try {
          
            // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/proveedor.xls";
            //String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/proveedor.xls";
            
            // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

            // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);

            // Crear un nuevo cliente
            Proveedor nuevoCliente = cl;
            

            // Crear una nueva fila en la hoja y escribir los datos del cliente
            int rowCount = sheet.getPhysicalNumberOfRows();
            Row newRow = sheet.createRow(rowCount);
            // Iterar sobre las filas existentes en la hoja para verificar si alguna está en blanco
            boolean filaEnBlancoEncontrada = false;
            for (int i = 0; i < rowCount; i++) {
                Row existingRow = sheet.getRow(i);
                boolean filaEnBlanco = true;
                if (existingRow != null) {
        // Verificar si todas las celdas en la fila están en blanco
                for (int j = 0; j < existingRow.getLastCellNum(); j++) {
                    Cell cell = existingRow.getCell(j);
                    if (cell != null ) {
                    filaEnBlanco = false;
                    break;
                }
            }
            if (filaEnBlanco) {
            // Si la fila está en blanco, utiliza esta fila para escribir los datos
                newRow = existingRow;
            filaEnBlancoEncontrada = true;
            break;
            }
        }
    }

// Si no se encontró una fila en blanco, crear una nueva fila
            if (!filaEnBlancoEncontrada) {
                newRow = sheet.createRow(rowCount);
            }
            
            
            
            newRow.createCell(0).setCellValue(nuevoCliente.getId());
            newRow.createCell(1).setCellValue(nuevoCliente.getRfc());
            newRow.createCell(2).setCellValue(nuevoCliente.getNombre());
            newRow.createCell(3).setCellValue(nuevoCliente.getTelefono());
            newRow.createCell(4).setCellValue(nuevoCliente.getDireccion());
            newRow.createCell(5).setCellValue(nuevoCliente.getRazon());
          
            /*
            newRow.createCell(2).setCellValue(nuevoCliente.getNombre());
            newRow.createCell(3).setCellValue(nuevoCliente.getTelefono());
            newRow.createCell(4).setCellValue(nuevoCliente.getDireccion());
            newRow.createCell(4).setCellValue(nuevoCliente.getRazon());*/
            System.out.println(nuevoCliente.getRfc());
            // Guardar los cambios en el archivo Excel
            OutputStream outputStream = new FileOutputStream(filePath);
            workbook.write(outputStream);

            // Cerrar los flujos
            inputStream.close();
            outputStream.close();
            workbook.close();

            System.out.println("Se ha añadido un nuevo cliente al archivo Excel.");
        } catch (Exception e) {
            e.printStackTrace();
        }
    }
     
    
    
}
