package com.example;

import java.sql.*;
import javax.swing.*;
import javax.swing.table.DefaultTableModel;
import java.io.File;
import java.io.IOException;

import jxl.Sheet;
import jxl.Workbook;
import jxl.write.Label;
import jxl.write.WritableSheet;
import jxl.write.WritableWorkbook;
import jxl.write.WriteException;

public class FormDataKaryawan extends JFrame {
    JLabel lblId = new JLabel(".......");
    JTextField txtNama = new JTextField();
    JTextField txtTempat = new JTextField();
    JTextField txtTgl = new JTextField();
    JTextField txtBln = new JTextField();
    JTextField txtThn = new JTextField();
    JTextField txtCari = new JTextField();

    JComboBox<String> cbPendidikan = new JComboBox<>(new String[]{"D3", "S1", "S2"});
    JComboBox<String> cbStatus = new JComboBox<>(new String[]{"Tetap", "Kontrak", "Magang"});

    JButton btnTambah = new JButton("Tambah");
    JButton btnUbah = new JButton("UBAH");
    JButton btnHapus = new JButton("HAPUS");
    JButton btnReset = new JButton("RESET");
    JButton btnCari = new JButton("CARI");
    JButton btnExport = new JButton("EksportToExcel");
    JButton btnImport = new  JButton("importFromExcel");
    DefaultTableModel model = new DefaultTableModel(new String[]{
        "ID", "Nama Lengkap", "Tempat Lahir", "Tgl Lahir",
        "Bulan Lahir", "Tahun Lahir", "Pendidikan", "Status"}, 0);
    JTable tblKaryawan = new JTable(model);

    public FormDataKaryawan() {
        setTitle("FormDataKaryawan");
        setSize(680, 470);
        setDefaultCloseOperation(EXIT_ON_CLOSE);
        setLocationRelativeTo(null);
        setLayout(null);

        // Baris judul dan ID
        JLabel lblJudulId = new JLabel("ID :");
        lblJudulId.setBounds(60, 10, 40, 25);
        lblId.setBounds(110, 10, 80, 25);
        JLabel judul = new JLabel("FORM DATA KARYAWAN");
        judul.setBounds(390, 10, 200, 25);
        add(lblJudulId);
        add(lblId);
        add(judul);

        // Kolom kiri
        tambah("Nama Lengkap", 10, 40, txtNama, 110, 40, 120);
        tambah("Tempat Lahir", 10, 70, txtTempat, 110, 70, 120);

        JLabel lblTgl = new JLabel("Tgl-Bln-Thn Lahir");
        lblTgl.setBounds(10, 100, 100, 25);
        txtTgl.setBounds(110, 100, 30, 25);
        txtBln.setBounds(145, 100, 30, 25);
        txtThn.setBounds(180, 100, 60, 25);
        add(lblTgl);
        add(txtTgl);
        add(txtBln);
        add(txtThn);

        // Kolom tengah
        JLabel lblPend = new JLabel("Pendidikan");
        lblPend.setBounds(250, 40, 110, 25);
        cbPendidikan.setBounds(360, 40, 150, 25);
        JLabel lblStatus = new JLabel("Status Karyawan");
        lblStatus.setBounds(250, 70, 110, 25);
        cbStatus.setBounds(360, 70, 150, 25);
        add(lblPend);
        add(cbPendidikan);
        add(lblStatus);
        add(cbStatus);

        // Tombol kanan
        btnTambah.setBounds(540, 40, 100, 25);
        btnUbah.setBounds(540, 70, 100, 25);
        btnHapus.setBounds(540, 100, 100, 25);
        btnReset.setBounds(540, 130, 100, 25);
        add(btnTambah);
        add(btnUbah);
        add(btnHapus);
        add(btnReset);

        // Pencarian dan tabel
        txtCari.setBounds(110, 130, 300, 25);
        btnCari.setBounds(420, 130, 90, 25);
        add(txtCari);
        add(btnCari);

        JScrollPane sp = new JScrollPane(tblKaryawan);
        sp.setBounds(10, 170, 645, 230);
        add(sp);

        //Export dan import  
        btnExport.setBounds(505, 410, 150, 25);
        btnImport.setBounds(345, 410, 150, 25);
        add(btnExport);
        add(btnImport);
                
        //insert button
        btnTambah.addActionListener(e -> {
            insert();
        });

        //delete button
        btnHapus.addActionListener(e -> {
            delete();
        });

        //update button
        btnUbah.addActionListener(e -> {
           update();
        });

        //reset button
        btnReset.addActionListener(e -> {
            reset();
            loadData();
        });

        //search button
        btnCari.addActionListener(e -> {
            search();
        });

        //export excel 
        btnExport.addActionListener(e -> {
            exporExcel();
        });


        //select dari tabel
        tblKaryawan.getSelectionModel().addListSelectionListener(e -> {
            int baris = tblKaryawan.getSelectedRow();
            if (baris != -1) {
                lblId.setText(String.valueOf(model.getValueAt(baris, 0)));
                txtNama.setText(model.getValueAt(baris, 1).toString());
                txtTempat.setText(model.getValueAt(baris, 2).toString());
                txtTgl.setText(model.getValueAt(baris, 3).toString());
                txtBln.setText(model.getValueAt(baris, 4).toString());
                txtThn.setText(model.getValueAt(baris, 5).toString());
                cbPendidikan.setSelectedItem(model.getValueAt(baris, 6).toString());
                cbStatus.setSelectedItem(model.getValueAt(baris, 7).toString());
            }
        });

        loadData();
        
    }

        private void tambah(String label, int lx, int ly,
                    JTextField tf, int tx, int ty, int tw) {
            JLabel l = new JLabel(label);
            l.setBounds(lx, ly, 100, 25);
            tf.setBounds(tx, ty, tw, 25);
            add(l);
            add(tf);
        }

        private void delete() {
            String sql = "DELETE FROM karyawan WHERE id = ?";
            try {
                Connection conn = Koneksi.getConnection();
                PreparedStatement p = conn.prepareStatement(sql);
                p.setInt(1, Integer.parseInt(lblId.getText()));

                p.executeUpdate();
                p.close();
                loadData();
                JOptionPane.showMessageDialog(this, "data berhasil dihapus");
            } catch (SQLException | NumberFormatException ex) {
               JOptionPane.showMessageDialog(this, "Gagal: " + ex.getMessage());
            }
            
        }

        private void update() {
             String sql = "UPDATE karyawan SET NamaLengkap = ? , TempatLahir = ? , TglLahir = ?, "
                        + "BulanLahir = ?, TahunLahir = ?, Pendidikan = ? , Status = ? "
                        + "WHERE id = ?";

            try {
                Connection conn = Koneksi.getConnection();
                PreparedStatement p = conn.prepareStatement(sql);

                p.setString(1, txtNama.getText());
                p.setString(2, txtTempat.getText());
                p.setInt(3, Integer.parseInt(txtTgl.getText()));
                p.setInt(4, Integer.parseInt(txtBln.getText()));
                p.setInt(5, Integer.parseInt(txtThn.getText()));
                p.setString(6, cbPendidikan.getSelectedItem().toString());
                p.setString(7, cbStatus.getSelectedItem().toString());
                p.setInt(8 , Integer.parseInt(lblId.getText()));

                p.executeUpdate();
                p.close();
                loadData();
                JOptionPane.showMessageDialog(this, "Data tersimpan");


            } catch (SQLException | NumberFormatException ex) {
                JOptionPane.showMessageDialog(this, "Gagal: " + ex.getMessage());
            }
        }

        private void insert() {
            String sql = "INSERT INTO karyawan (NamaLengkap, TempatLahir, TglLahir, "
                + "BulanLahir, TahunLahir, Pendidikan, Status) VALUES (?, ?, ?, ?, ?, ?, ?)";
            try {
                Connection conn = Koneksi.getConnection();
                PreparedStatement p = conn.prepareStatement(sql);

                p.setString(1, txtNama.getText());
                p.setString(2, txtTempat.getText());
                p.setInt(3, Integer.parseInt(txtTgl.getText()));
                p.setInt(4, Integer.parseInt(txtBln.getText()));
                p.setInt(5, Integer.parseInt(txtThn.getText()));
                p.setString(6, cbPendidikan.getSelectedItem().toString());
                p.setString(7, cbStatus.getSelectedItem().toString());

                p.executeUpdate();
                p.close();
                loadData();
                JOptionPane.showMessageDialog(this, "Data tersimpan");
            } catch (SQLException | NumberFormatException ex) {
                JOptionPane.showMessageDialog(this, "Gagal: " + ex.getMessage());
            }
        }

        private void search(){
            try{
                Connection conn = Koneksi.getConnection();
                Statement s = conn.createStatement();
                model.setRowCount(0);
                
                String sql = "SELECT * "
                            + "FROM karyawan WHERE NamaLengkap like'%"+txtCari.getText().toString()+"%'";
                ResultSet r = s.executeQuery(sql);

                   while (r.next()) {
                    Object[] obj = new Object[8];
                    obj[0] = r.getString("id");
                    obj[1] = r.getString("NamaLengkap");
                    obj[2] = r.getString("TempatLahir");
                    obj[3] = r.getInt("TglLahir");
                    obj[4] = r.getInt("BulanLahir");
                    obj[5] = r.getInt("TahunLahir");
                    obj[6] = r.getString("Pendidikan");
                    obj[7] = r.getString("Status");

                    model.addRow(obj);
                }

                r.close();
                s.close();
            } catch (SQLException e) {
                System.out.println("Terjadi error: " + e.getMessage());
            }
         
        }

        private void reset(){
            txtNama.setText(null);
            txtTempat.setText(null);
            txtTgl.setText(null);
            txtBln.setText(null);
            txtThn.setText(null);
            lblId.setText("......");
            cbPendidikan.setSelectedItem(0);
            cbStatus.setSelectedItem(0);
        }


        private void loadData() {
            model.setRowCount(0);
            try {
                Connection conn = Koneksi.getConnection();
                Statement s = conn.createStatement();

                String sql = "SELECT * FROM karyawan";
                ResultSet r = s.executeQuery(sql);

                while (r.next()) {
                    Object[] obj = new Object[8];
                    obj[0] = r.getString("id");
                    obj[1] = r.getString("NamaLengkap");
                    obj[2] = r.getString("TempatLahir");
                    obj[3] = r.getInt("TglLahir");
                    obj[4] = r.getInt("BulanLahir");
                    obj[5] = r.getInt("TahunLahir");
                    obj[6] = r.getString("Pendidikan");
                    obj[7] = r.getString("Status");

                    model.addRow(obj);
                }

                r.close();
                s.close();
            } catch (SQLException e) {
                System.out.println("Terjadi error: " + e.getMessage());
            }
            
        }
        
        private void exporExcel() {
            try {
                WritableWorkbook wb = Workbook.createWorkbook(new File("karyawan.xls"));
                
                WritableSheet sheet = wb.createSheet("Karyawan", 0);
                
                //tabel head
                for (int k = 0; k < model.getColumnCount(); k++) {
                    sheet.addCell(new Label(k , 0 , model.getColumnName(k).toString()));
                }

                for (int b = 0; b < model.getRowCount(); b++) {
                    for (int k = 0; k < model.getColumnCount(); k++) {
                        String data = model.getValueAt(b, k).toString();

                        sheet.addCell(new Label(k , b + 1 , data));
                    }
                }

                wb.write();
                wb.close();

                JOptionPane.showMessageDialog(this, "berhasil dibuat");

            }  catch (IOException | WriteException ex) {
                JOptionPane.showMessageDialog(this, "Gagal export: " + ex.getMessage());
            }
        }

}