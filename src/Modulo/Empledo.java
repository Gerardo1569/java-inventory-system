/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/Classes/Class.java to edit this template
 */
package Modulo;


import java.sql.PreparedStatement;
import java.sql.Connection;
import java.sql.ResultSet;

import java.sql.SQLException;
import java.util.ArrayList;

import java.sql.Date;
import java.util.List;
import javax.swing.JOptionPane;

/**
 *
 * @author USER
 */
public class Empledo {
    conexion cn=new conexion();
    Connection con; 
    PreparedStatement ps;
    ResultSet rs;
    
    
    public void crearEmpledo(){
        String sql= "INSERT INTO empleados (Numero,Nombre, Apellidos, Direccion, Telefono,Fecha, Sueldo, Departamento) VALUES (?,?,?,?,?,?,?,?)";//
        
       
        
        try {
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            ps.setInt(1, 2);
            ps.setString(2, "Juan");
            ps.setString(3,"García");
            ps.setString(4, "Colonia del Carmen #218");
            ps.setInt(5, 771444201);
            ps.setString(6,  "1989-10-29");
            ps.setInt(7, 25000);
            ps.setString(8, "cocteleria");
            
           
            ps.execute();
            System.out.println("empleado creado satisfactoriamente");
            
        }
        catch (SQLException e){
            JOptionPane.showMessageDialog(null,e.toString() );
            
        
        }
        finally{
            try{
                con.close();
            }catch(SQLException e){
                System.out.println(e.toString());
            }
        }
        
        
    
    }
    
     public  String BuscarEmpleado(int id){
        String nombre="";
        String sql="SELECT * FROM empleados WHERE Numero=?";
        try{
            
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            ps.setInt(1,id);
            rs=ps.executeQuery();
            if (rs.next()){
                nombre=(rs.getString("Nombre"));
                System.out.println("Empleado encontrado: "+nombre);
            }
        } catch(Exception e){
            System.out.println(e.toString());
        }
        return nombre;
        
        
    
    
}
     
     
     
public void ModificarEmpleado (int id, String nombre, String Apellidos, String Direccion, int telefono, String Fecha, int Sueldo, String Departamento){
        String sql="UPDATE empleados  SET Numero=?,Nombre=?, Apellidos=?, Direccion=?, Telefono=?,Fecha=?, Sueldo=?, Departamento=? WHERE Numero=?";
      
        try{
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            ps.setInt(1,id);
            
            //rs=ps.executeQuery();
            if (true){
                ps.setString(2, nombre);
                ps.setString(3,Apellidos);
                ps.setString(4, Direccion);
                ps.setInt(5, telefono);
                ps.setString(6,  Fecha);
                ps.setInt(7, Sueldo);
                ps.setString(8, Departamento);
                ps.setInt(9,id);
                ps.execute();
                System.out.println("Empleado modificado");
                
            }
            
            
        }catch(SQLException e){
            System.out.println(e.toString());
            
        }finally{
            try{
                con.close();
            }catch(SQLException e){
                System.out.println(e.toString());
            }
        }
    }


public boolean EliminarEmpleado(int id){
        String sql="DELETE FROM empleados WHERE Numero=?";
        try{
            ps=con.prepareStatement(sql);
            ps.setInt(1, id);
            ps.execute();
            return true;
        }catch(SQLException e){
            System.out.println(e.toString());
            return false;
        }finally{
            try{
                con.close();
            }catch(SQLException e){
            }
        }
    }




    
            
        
            
            
        
        
      
    
      
            
    
}
