/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/Classes/Class.java to edit this template
 */
package Modulo;
import java.util.Calendar;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

/**
 *
 * @author USER
 */
public class Vventas {
        public static List<String> reportarVentas (Venta cl, int id){
            List<String> filaEncontrada = new ArrayList<>(); 
        try {
    // Ruta del archivo Excel
    
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/ventas2.xls";
           // String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/ventas2.xls";

    // ID del cliente a eliminar
            int Dia=id;

    // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);
            Venta nuevoCliente=cl;
            System.out.println("fecha solicitada: "+Dia);
    // Buscar la fila que contiene el ID del cliente
            int rowIndexToUpdate = -1;
            int saveIndexTem=0;
            for (Row row : sheet) {
                String fecha = row.getCell(4).getStringCellValue();
                String[] partes = fecha.split("/");
                int pares = Integer.parseInt(partes[0]);
                
                System.out.println("fecha encontrada :"+pares);
               /* Calendar calendar = Calendar.getInstance();
                calendar.setTime(fecha);
                int dia = calendar.get(Calendar.DAY_OF_MONTH);
                System.out.println("Día encontrado: " + dia);
                System.out.println("fecha encontrada :"+row.getCell(4).getDateCellValue());
                */
                  
                            
               
                if (row.getCell(4) != null  && pares>=(Dia) ) {
                    rowIndexToUpdate = row.getRowNum();
                    
                // Imprimir contenido de la fila
                        /*filaEncontrada.add(String.valueOf(row.getCell(0).getNumericCellValue()));
                        filaEncontrada.add((row.getCell(1).getStringCellValue()));
                        filaEncontrada.add(String.valueOf(row.getCell(3).getNumericCellValue()));
                        */
                        for (Cell cell : row) {
                        
                            System.out.print(cell.toString() + "\t");
                            filaEncontrada.add(cell.toString());
                            
                            
                        }
                        
                        saveIndexTem=(int) row.getCell(0).getNumericCellValue();
                        
                        
                        
                    
                    
                    
                     // Salto de línea
               
                    
                    
                     
                }
            }
        System.out.println("Fecha "+id);
        System.out.println("index to delete:"+ rowIndexToUpdate); 
        System.out.println("numero final de fila:"+ sheet.getLastRowNum());
    // Si se encuentra la fila, eliminarla
        if (rowIndexToUpdate != -1) {
            
            
        } else {
            System.out.println("No se encontró ninguna fecha: " + Dia);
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
    
        //listar config
        
         public static List<String> listarConfig ( int id){
            List<String> filaEncontrada = new ArrayList<>(); 
            try {
    // Ruta del archivo Excel
                String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
                String filePath = directorioActual + "/excel/empresa.xls";
                
            //    String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/empresa.xls";

    // ID del cliente a eliminar
                int clienteId = id;

    // Cargar el archivo Excel
                InputStream inputStream = new FileInputStream(filePath);
                Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
                Sheet sheet = workbook.getSheetAt(0);
            
            
    // Buscar la fila que contiene el ID del cliente
                int rowIndexToUpdate = -1;
                for (Row row : sheet) {
                    if (row.getCell(0) != null  && (int) row.getCell(0).getNumericCellValue() == clienteId) {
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
            return filaEncontrada;
        
        
        
    }
        
        
        public static List<String> listarVentas (){
            List<String> filaEncontrada = new ArrayList<>(); 
        try {
    // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/ventas2.xls";
            //String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/ventas2.xls";

    // ID del cliente a eliminar
            

    // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

    // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);
           // Venta nuevoCliente=cl;
           
    // Buscar la fila que contiene el ID del cliente
            int rowIndexToUpdate = -1;
            int saveIndexTem=0;
            for (Row row : sheet) {
                 System.out.println(row.getCell(4));
                /*String fecha = row.getCell(4).getStringCellValue();
                String[] partes = fecha.split("/");
                int pares = Integer.parseInt(partes[0]);
                
                System.out.println("fecha encontrada :"+pares);*/
                
               /* Calendar calendar = Calendar.getInstance();
                calendar.setTime(fecha);
                int dia = calendar.get(Calendar.DAY_OF_MONTH);
                System.out.println("Día encontrado: " + dia);
                System.out.println("fecha encontrada :"+row.getCell(4).getDateCellValue());
                */
                  
                            
               
                if (row.getCell(0) != null   ) {
                    rowIndexToUpdate = row.getRowNum();
                    
                // Imprimir contenido de la fila
                        /*filaEncontrada.add(String.valueOf(row.getCell(0).getNumericCellValue()));
                        filaEncontrada.add((row.getCell(1).getStringCellValue()));
                        filaEncontrada.add(String.valueOf(row.getCell(3).getNumericCellValue()));
                        */
                        for (Cell cell : row) {
                        
                            System.out.print(cell.toString() + "\t");
                            filaEncontrada.add(cell.toString());
                            
                            
                        }
                        
                        saveIndexTem=(int) row.getCell(0).getNumericCellValue();
                        
                        
                        
                    
                    
                    
                     // Salto de línea
               
                    
                    
                     
                }
            }
        
        System.out.println("index to delete:"+ rowIndexToUpdate); 
        System.out.println("numero final de fila:"+ sheet.getLastRowNum());
    // Si se encuentra la fila, eliminarla
        if (rowIndexToUpdate != -1) {
            
            
        } else {
           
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
    
    
        public static void crearArchivo(Detalle cl) {
       
        try {
                                      
          
            // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/ventas.xls";
           // String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/ventas.xls";
            
            // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

            // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);

            // Crear un nuevo cliente
            Detalle nuevoCliente = cl;
            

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
            newRow.createCell(1).setCellValue(nuevoCliente.getCod_pro());
            newRow.createCell(2).setCellValue(nuevoCliente.getCantidad());
            newRow.createCell(3).setCellValue(nuevoCliente.getPrecio());
            newRow.createCell(4).setCellValue(nuevoCliente.getId_venta());
            
          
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
        
     public static void registrarVentas (Venta cl) {
       
        try {
                                      
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/ventas2.xls";
            // Ruta del archivo Excel
          //  String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/ventas2.xls";
            
            // Cargar el archivo Excel
            InputStream inputStream = new FileInputStream(filePath);
            Workbook workbook = WorkbookFactory.create(inputStream);

            // Obtener la primera hoja del libro
            Sheet sheet = workbook.getSheetAt(0);

            // Crear un nuevo cliente
            Venta nuevoCliente = cl;
            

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
            newRow.createCell(1).setCellValue(nuevoCliente.getCliente());
            newRow.createCell(2).setCellValue(nuevoCliente.getVendedor());
            newRow.createCell(3).setCellValue(nuevoCliente.getTotal());
            newRow.createCell(4).setCellValue(nuevoCliente.getFecha());
            
          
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
    
     
    public static void eliminarFila (Venta cl, int id){
       try {
    // Ruta del archivo Excel
            String directorioActual = System.getProperty("user.dir");
    // Concatenar la ruta del directorio actual con la ruta relativa del archivo
            String filePath = directorioActual + "/excel/ventas2.xls";
            //String filePath = "C:/Users/USER/Documents/NetBeansProjects/Cabble/excel/ventas2.xls";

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
