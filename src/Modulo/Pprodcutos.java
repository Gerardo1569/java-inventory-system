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
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.List;
import javax.swing.JComboBox;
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
public class Pprodcutos {
    public void ConsultarProveedor (JComboBox proveedor) throws InvalidFormatException, IOException{
         List <Proveedor> ListarPr=Pproveedor.ListarProveedor();
         for (int i=0; i<ListarPr.size(); i++){
           
            proveedor.addItem(ListarPr.get(i).getNombre());
            
         
                    
        }
        
      
    }
    
    
    public static List<String> buscarProducto (Productos cl, String id){
        List<String> filaEncontrada = new ArrayList<>(); 
        try {
    // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/productos.xls";
            //String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/productos.xls";

    // ID del cliente a eliminar
            //int clienteId = id;

    // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);
            Productos nuevoCliente=cl;
            DataFormatter formatter = new DataFormatter();
    // Buscar la fila que contiene el ID del cliente
            int rowIndexToUpdate = -1;
            for (Row row : sheet) {
                if (row.getCell(1) != null  &&  formatter.formatCellValue(row.getCell(1)).equals(id)) {
                    rowIndexToUpdate = row.getRowNum();
                     System.out.println("Producto encontrado:");
                // Imprimir contenido de la fila
                    for (Cell cell : row) {
                        System.out.print(cell.toString() + "\t");
                        filaEncontrada.add(cell.toString());
                    }
                    System.out.println(); // Salto de línea
               
                    
                    
                break;
                }
            }
        System.out.println("Id del cliente "+id);
        System.out.println("index to delete:"+ rowIndexToUpdate); 
        System.out.println("numero final de fila:"+ sheet.getLastRowNum());
    // Si se encuentra la fila, eliminarla
        if (rowIndexToUpdate != -1) {
            
            
        } else {
            System.out.println("No se encontró ningún cliente con ID " + id);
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
        return filaEncontrada;
        
        
        
    }
    
    
    
    public static void actualizarProducto (Productos cl, int id){
         try {
    // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/productos.xls";

           // String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/productos.xls";

    // ID del cliente a eliminar
            int clienteId = id;

    // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);
            Productos nuevoCliente=cl;
    // Buscar la fila que contiene el ID del cliente
            int rowIndexToUpdate = -1;
            for (Row row : sheet) {
                if (row.getCell(0) != null  && (int) row.getCell(0).getNumericCellValue() == clienteId) {
                    rowIndexToUpdate = row.getRowNum();
                    row.createCell(0).setCellValue(nuevoCliente.getId());
                    row.createCell(1).setCellValue(nuevoCliente.getCodigo());
                    row.createCell(2).setCellValue(nuevoCliente.getNombre());
                    row.createCell(3).setCellValue(nuevoCliente.getProveedor());
                    row.createCell(4).setCellValue(nuevoCliente.getStock());
                    row.createCell(5).setCellValue(nuevoCliente.getPrecio());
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
    
    
    
    
    public static void actualizarStock (Productos cl, String id,int stock){
         try {
    // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/productos.xls";
            DataFormatter formatter = new DataFormatter();
           // String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/productos.xls";

    // ID del cliente a eliminar
            //int clienteId = Integer.parseInt(id);

    // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);
            Productos nuevoCliente=cl;
    // Buscar la fila que contiene el ID del cliente
            int rowIndexToUpdate = -1;
            for (Row row : sheet) {
                if (row.getCell(1) != null  &&  formatter.formatCellValue(row.getCell(1)).equals(id)) {
                    rowIndexToUpdate = row.getRowNum();
                    row.createCell(0).setCellValue(nuevoCliente.getId());
                    row.createCell(1).setCellValue(nuevoCliente.getCodigo());
                    row.createCell(2).setCellValue(nuevoCliente.getNombre());
                    row.createCell(3).setCellValue(nuevoCliente.getProveedor());
                    row.createCell(4).setCellValue(stock);//nuevoCliente.getStock()
                    row.createCell(5).setCellValue(nuevoCliente.getPrecio());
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
            System.out.println("No se encontró ningún cliente con ID " + id);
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
    
    
    
    public static void actualizarConfig (Config cl, String id){
         try {
    // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo 
            String filePath = directorioActual + "/excel/empresa.xls";
            
           // String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/empresa.xls";

    // ID del cliente a eliminar
            int clienteId = Integer.parseInt(id);

    // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);
            Config nuevoCliente=cl;
    // Buscar la fila que contiene el ID del cliente
            int rowIndexToUpdate = -1;
            for (Row row : sheet) {
                if (row.getCell(0) != null  && (int) row.getCell(0).getNumericCellValue() == 1) {
                    rowIndexToUpdate = row.getRowNum();
                    row.createCell(0).setCellValue(1);
                    row.createCell(1).setCellValue(nuevoCliente.getNombre());
                    row.createCell(2).setCellValue(nuevoCliente.getRfc());
                    row.createCell(3).setCellValue(nuevoCliente.getTelefono());
                    row.createCell(4).setCellValue(nuevoCliente.getDireccion());
                    
                   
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
    
    
    
    
    
    public static List ListarProductos () throws FileNotFoundException, IOException, InvalidFormatException{
            //String filePath2 = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/productos.xls";
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath2 = directorioActual +"/excel/productos.xls";
 
             

            List <Productos> ListaPr = new ArrayList();
            InputStream inputStream2 = new FileInputStream(filePath2);
            Workbook workbook2 = WorkbookFactory.create(inputStream2);
            Sheet sheet = workbook2.getSheetAt(0);
            
            
           
            for (Row row : sheet) {
                Productos cl= new Productos();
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
                        cl.setStock(Integer.parseInt(formatter.formatCellValue(row.getCell(4))));
                        cl.setPrecio(Integer.parseInt(formatter.formatCellValue(row.getCell(5))));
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
                cl.setCodigo(formatter.formatCellValue(row.getCell(1)));
                
                cl.setNombre(formatter.formatCellValue(row.getCell(2)));
                cl.setProveedor(formatter.formatCellValue(row.getCell(3)));
                
                
//cl.setStock(formatter.formatCellValue(row.getCell(5)));
                ListaPr.add(cl);
            }
            return ListaPr; 
              
    }
    public static void crearArchivo(Productos cl) {
       
        try {
            
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String sube="../";
            String filePath = directorioActual +"/excel/productos.xls";

          
            // Ruta del archivo Excel
            //String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/productos.xls";
            
            // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

            // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);

            // Crear un nuevo cliente
            Productos nuevoCliente = cl;
            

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
            newRow.createCell(1).setCellValue(nuevoCliente.getCodigo());
            newRow.createCell(2).setCellValue(nuevoCliente.getNombre());
            newRow.createCell(3).setCellValue(nuevoCliente.getProveedor());
            newRow.createCell(4).setCellValue(nuevoCliente.getStock());
            newRow.createCell(5).setCellValue(nuevoCliente.getPrecio());
          
            /*
            newRow.createCell(2).setCellValue(nuevoCliente.getNombre());
            newRow.createCell(3).setCellValue(nuevoCliente.getTelefono());
            newRow.createCell(4).setCellValue(nuevoCliente.getDireccion());
            newRow.createCell(4).setCellValue(nuevoCliente.getRazon());*/
            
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
    
    public static void eliminarFila (Productos cl, int id){
       try {
    // Ruta del archivo Excel
    
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String sube="../";
            String filePath = directorioActual + "/excel/productos.xls";

           // String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/productos.xls";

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
    
    
}
