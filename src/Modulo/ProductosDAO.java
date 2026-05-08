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
import java.util.List;
import javax.swing.JComboBox;
import javax.swing.JOptionPane;

/**
 *
 * @author USER
 */
public class ProductosDAO {
    conexion cn=new conexion();
    Connection con; 
    PreparedStatement ps;
    ResultSet rs;
    
    
     public boolean RegistrarProducto(Productos Pro){
        String sql= "INSERT INTO productos (codigo,nombre, proveedor, stock, precio) VALUES (?,?,?,?,?)";
        try {
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            ps.setString(1, Pro.getCodigo());
            ps.setString(2, Pro.getNombre());
            ps.setString(3,Pro.getProveedor());
            ps.setInt(4, Pro.getStock());
            ps.setDouble(5, Pro.getPrecio());
           
            ps.execute();
            return true;
        }
        catch (SQLException e){
            JOptionPane.showMessageDialog(null,e.toString() );
            return false;
        
        }
        finally{
            try{
                con.close();
            }catch(SQLException e){
                System.out.println(e.toString());
            }
        }
        
    }
    
     public void ConsultarProveedor (JComboBox proveedor){
         String sql= "SELECT nombre FROM provedor";
         
         try{
             con= cn.getConection();
             ps= con.prepareStatement((sql));
             rs=ps.executeQuery();
             while (rs.next()){
                 proveedor.addItem(rs.getString("nombre"));
                 
             }
         
         }catch (SQLException e){
             System.out.println(e.toString());
         }
     }

     public List ListarProductos (){
        List <Productos> ListaProd = new ArrayList();
        String sql= "SELECT * FROM productos";
        try{
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            rs=ps.executeQuery();
            while (rs.next()){
                Productos pr= new Productos();
                pr.setId(rs.getInt("id"));
                pr.setCodigo(rs.getString("codigo"));
                pr.setNombre(rs.getString("nombre"));
                
                pr.setStock(Integer.parseInt(rs.getString("stock")));
                pr.setPrecio(Double.parseDouble(rs.getString("precio")));
                pr.setProveedor(rs.getString("proveedor"));
                ListaProd.add(pr);
                
            }
        }catch(SQLException e){
            System.out.println(e.toString());
        
        }
        return ListaProd; 
              
    }

     public boolean EliminarProducto(int id){
        String sql="DELETE FROM productos WHERE id=?";
        try{
            con=cn.getConection();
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

     
      public boolean ModificarProducto (Productos pro){
        String sql="UPDATE productos SET codigo=?, nombre=?, proveedor=?, stock=?, precio=? WHERE id=?";
        try{
            ps=con.prepareStatement(sql);
            ps.setString(1,pro.getCodigo());
            ps.setString(2,pro.getNombre());
            ps.setString(3,pro.getProveedor());
            ps.setInt(4,pro.getStock());
            ps.setDouble(5,pro.getPrecio());
            ps.setInt(6, pro.getId());
            ps.execute();
            return true;
            
        }catch(SQLException e){
            System.out.println(e.toString());
            return false;
        }finally{
            try{
                con.close();
            }catch(SQLException e){
                System.out.println(e.toString());
            }
        }
    }

      public Productos BuscarPro(String cod) {
          Productos producto= new Productos();
          String sql="SELECT * FROM productos WHERE codigo=?";
          try{
              con=cn.getConection();
              ps=con.prepareStatement(sql);
              ps.setString(1, cod);
              rs=ps.executeQuery();
              if (rs.next()){
                  producto.setNombre(rs.getString("nombre"));
                  producto.setPrecio(rs.getDouble("precio"));
                  producto.setStock(rs.getInt("stock"));
              }
              
          } catch(SQLException e){
              System.out.println(e.toString());
              
              
          }
          
          return producto;
          
          
      }
      
      public Config BuscarDatos() {
          Config conf= new Config();
          String sql="SELECT * FROM config";
          try{
              con=cn.getConection();
              ps=con.prepareStatement(sql);
              
              rs=ps.executeQuery();
              if (rs.next()){
                  conf.setId(rs.getInt("id"));
                  conf.setRfc(rs.getString("rfc"));
                  conf.setNombre(rs.getString("nombre"));
                  conf.setTelefono(rs.getDouble("telefono"));
                  conf.setDireccion(rs.getString("direccion"));
                  conf.setRazon(rs.getString("razon"));
                    
              
              }
              
          } catch(SQLException e){
              System.out.println(e.toString());
              
              
          }
          
          return conf;
          
          
      }
      
      
      public boolean ModificarDatos (Config conf){
        String sql="UPDATE config SET  nombre=?,rfc=?, telefono=?, direccion=?, razon=? WHERE id=?";
        try{
            ps=con.prepareStatement(sql);
            
            ps.setString(1,conf.getNombre());
            ps.setString(2,conf.getRfc());
            ps.setDouble(3,conf.getTelefono());
            ps.setString(4,conf.getDireccion());
            ps.setString(5,conf.getRazon());
            ps.setInt(6, conf.getId());
            ps.execute();
            return true;
            
        }catch(SQLException e){
            System.out.println(e.toString());
            return false;
        }finally{
            try{
                con.close();
            }catch(SQLException e){
                System.out.println(e.toString());
            }
        }
    }


}
