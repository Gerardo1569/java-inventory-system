/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/Classes/Class.java to edit this template
 */
package Modulo;
import java.sql.PreparedStatement;
import java.sql.Connection;
import java.sql.SQLException;
import java.sql.ResultSet;
import java.util.ArrayList;
import java.util.List;

/**
 *
 * @author USER
 */
public class VentaDao {
    Connection con;
    conexion cn=new conexion();
    PreparedStatement ps;
    ResultSet rs;
    
    int r;
    
    private boolean tablaNoEstaVacia() {
        String sql = "SELECT COUNT(*) FROM ventas";
    
        try {
            ps = con.prepareStatement(sql);
            rs = ps.executeQuery();
        
            if (rs.next()) {
                int rowCount = rs.getInt(1);
                return rowCount > 0;
            }
            
        } catch(SQLException e) {
            System.out.println(e.toString());
        } finally {
            // Cerrar recursos (ps, rs) aquí si es necesario
        }
    
    // La tabla está vacía si no se encontraron filas
        return false;
    }
    
    
    public void reiniciarContadorId(int id) {
        String sql = "ALTER TABLE ventas AUTO_INCREMENT = "+id;
    
        try {
            con = cn.getConection();
            ps = con.prepareStatement(sql);
            ps.executeUpdate();
        } catch(SQLException e) {
            System.out.println(e.toString());
        } finally {
        // Cerrar recursos (ps, con) aquí si es necesario
        }
    }
    
    
    public int IdVenta(){
        int id=0;
        String sql= "SELECT MAX(id) FROM ventas";
        try {
            con= cn.getConection();
            ps=con.prepareStatement(sql);
            rs=ps.executeQuery();
            if(rs.next()){
                id=rs.getInt(1);
             
            
            }
            
        
        
        } catch(SQLException e){
            System.out.println(e.toString());
        
        
        }
        return id;
        
    
    }
    
    
    public int RegistrarVenta(Venta v){
    
        String sql= "INSERT INTO ventas (cliente,vendedor,total,fecha) VALUES (?,?,?,?)";
        try{
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            ps.setString(1,v.getCliente());
            ps.setString(2,v.getVendedor());
            ps.setDouble(3, v.getTotal());
            ps.setString(4,v.getFecha());
            ps.execute();
        } catch(SQLException e){
            System.out.println(e.toString());
        }finally{
            try{
                con.close();
            }catch (SQLException e){
                System.out.println(e.toString());
            
                
            }
        
        }
        return r;
    }
    
    
    public int RegistrarDetalle(Detalle Dv){
        String sql="INSERT INTO detalle (cod_pro, cantidad, precio, id_venta) values (?,?,?,?)";
        try{
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            ps.setString(1, Dv.getCod_pro());
            ps.setInt(2, Dv.getCantidad());
            ps.setDouble(3, Dv.getPrecio());
            ps.setInt(4,Dv.getId());
            ps.execute();
            
        } catch(SQLException e){
            System.out.println(e.toString());
            
        
        } finally{
            try{
                con.close();
            }catch (SQLException e){
                System.out.println(e.toString());
            
                
            }
        
        }
        return r;
        
    
    }

    public boolean ActualizarStock(int cant, String cod){
        
        String sql="UPDATE productos SET stock=? WHERE codigo=?";
        try {
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            ps.setInt(1, cant);
            ps.setString(2,cod);
            ps.execute();
            return true;
        } catch (SQLException e){
            System.out.println(e.toString());
            return false;
        }
    
    
    }

    public List Listarventas (){
        List <Venta> ListaVenta = new ArrayList();
        String sql= "SELECT * FROM ventas";
        try{
            con=cn.getConection();
            ps=con.prepareStatement(sql);
            rs=ps.executeQuery();
            while (rs.next()){
                Venta vent= new Venta();
                vent.setId(rs.getInt("id"));
                vent.setCliente(rs.getString("cliente"));
                vent.setVendedor(rs.getString("vendedor"));
                
              
                vent.setTotal(rs.getDouble("total"));
             
                ListaVenta.add(vent);
                
            }
        }catch(SQLException e){
            System.out.println(e.toString());
        
        }
        return ListaVenta; 
              
    }

    
    
     public boolean EliminarVenta(int id){
        String sql="DELETE FROM ventas WHERE id=?";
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

    
    
}
