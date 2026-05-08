/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/Classes/Class.java to edit this template
 */
package Modulo;

import java.sql.Connection;
import java.sql.ResultSet;
import java.sql.PreparedStatement;
import java.sql.SQLException;

/**
 *
 * @author USER
 */
public class LoginDAO {
    Connection con; 
    PreparedStatement ps; 
    ResultSet rs;
    conexion cn= new conexion();
    
    public Login log(String correo, String pass){
        Login l= new Login();
        String sql= "SELECT* FROM usuarios WHERE correo=? AND pass=?";
        try {
            con= cn.getConection();
            ps= con.prepareStatement(sql);
            ps.setString(1, correo);
            ps.setString(2, pass);
            rs=ps.executeQuery();
            if (rs.next()){
                l.setId(rs.getInt("id"));
                l.setNombre(rs.getString("nombre"));
                l.setCorreo(rs.getString("correo"));
                l.setPass(rs.getString("pass"));
                l.setRol(rs.getString("rol"));
                
            }
             
        } catch(SQLException e){
            System.out.println(e.toString());
        }
        return l;
    }
    
    public boolean Registrar (Login reg){
    
        String sql= "INSERT INTO usuarios (nombre, correo, pass, rol) VALUES (?,?,?,?)";
        try{
            con= cn.getConection();
            ps=con.prepareStatement(sql);
            ps.setString(1, reg.getNombre());
            ps.setString(2, reg.getCorreo());
            ps.setString(3, reg.getPass());
            ps.setString(3, reg.getRol());
            ps.execute();
            return true;
            
            
        }catch(Exception e){
            System.out.println(e.toString());
            return false;
        }
    
    }
}
