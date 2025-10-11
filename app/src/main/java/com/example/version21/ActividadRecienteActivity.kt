package com.example.version21

import android.app.Activity
import android.app.AlertDialog
import android.content.Intent
import android.net.Uri
import android.os.Bundle
import android.os.Environment
import android.view.MenuItem
import android.view.View
import android.view.ViewGroup
import android.widget.*
import androidx.appcompat.app.ActionBarDrawerToggle
import androidx.appcompat.app.AppCompatActivity
import androidx.appcompat.widget.Toolbar
import androidx.core.content.ContextCompat
import androidx.core.view.GravityCompat
import androidx.drawerlayout.widget.DrawerLayout
import com.google.android.material.navigation.NavigationView
import com.google.firebase.auth.FirebaseAuth
import com.google.firebase.firestore.FirebaseFirestore
import org.apache.poi.ss.usermodel.WorkbookFactory // Se mantiene la importación, aunque ya no se lea el contenido
import java.io.*
import java.text.SimpleDateFormat
import java.util.*

class ActividadRecienteActivity : AppCompatActivity(), NavigationView.OnNavigationItemSelectedListener {

    private lateinit var drawerLayout: DrawerLayout
    private lateinit var navigationView: NavigationView
    private lateinit var toolbar: Toolbar
    private lateinit var spinnerSubestaciones: Spinner
    private lateinit var txtFechaModificacion: TextView
    private lateinit var txtContadorSesiones: TextView
    private lateinit var btnDescargarExcel: Button
    private lateinit var btnSubirExcel: Button
    private lateinit var btnEliminarExcel: Button
    private var archivoReciente: File? = null
    // --- CAMBIO: Nueva referencia a txtNombreArchivoExcel ---
    private lateinit var txtNombreArchivoExcel: TextView // Renombrado de txtContenidoExcel

    private val REQUEST_CODE_PICK_FILE = 1001
    private var subestacionSeleccionada: String? = null

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.actividad_reciente)

        drawerLayout = findViewById(R.id.drawerLayout)
        navigationView = findViewById(R.id.navigationView)
        toolbar = findViewById(R.id.toolbar)
        spinnerSubestaciones = findViewById(R.id.spinnerSubestaciones)
        txtFechaModificacion = findViewById(R.id.txtFechaModificacion)
        txtContadorSesiones = findViewById(R.id.txtContadorSesiones)
        btnDescargarExcel = findViewById(R.id.btnDescargarExcel)
        btnSubirExcel = findViewById(R.id.btnSubirExcel)
        btnEliminarExcel = findViewById(R.id.btnEliminarExcel)
        // --- CAMBIO: Inicialización de txtNombreArchivoExcel ---
        txtNombreArchivoExcel = findViewById(R.id.txtNombreArchivoExcel)


        setSupportActionBar(toolbar)
        val toggle = ActionBarDrawerToggle(this, drawerLayout, toolbar, R.string.navigation_drawer_open, R.string.navigation_drawer_close)
        drawerLayout.addDrawerListener(toggle)
        toggle.syncState()
        navigationView.setNavigationItemSelectedListener(this)

        incrementarContadorSesiones()

        val subestaciones = listOf(
            "Subestaciónes", "Abrego", "Aguachica", "Atalaya", "Ayacucho", "Belen", "Buturama", "Cachira", "Campo Dos",
            "Caño Indio", "Convencion", "Cornejo", "Culebra", "El Saman", "El Tarra", "El Zulia", "Escobal", "Gamarra", "Guaduas", "Insula",
            "La Gabarra", "La Mata", "La Miel", "Los Alpes", "Los Mangos", "Los Patios", "Montecitos", "Nuevo Gramalote", "Ocaña", "Oru",
            "Palermo", "Pamplona", "Pelaya", "Panta Tibu", "Planta Zulia", "Salazar", "San Antonio", "San Mateo", "San Pablo", "San Roque",
            "Sardinata", "Sevilla", "Socuavo"
        )

        val adapter = object : ArrayAdapter<String>(this, android.R.layout.simple_spinner_item, subestaciones) {
            override fun isEnabled(position: Int) = position != 0
            override fun getDropDownView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getDropDownView(position, convertView, parent) as TextView
                view.setTextColor(ContextCompat.getColor(context, android.R.color.white))
                view.setBackgroundColor(ContextCompat.getColor(context, android.R.color.black))
                if (position == 0) view.setTextColor(ContextCompat.getColor(context, android.R.color.darker_gray))
                return view
            }

            override fun getView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getView(position, convertView, parent) as TextView
                view.setTextColor(ContextCompat.getColor(context, android.R.color.white))
                view.setBackgroundColor(ContextCompat.getColor(context, android.R.color.black))
                return view
            }
        }

        adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)
        spinnerSubestaciones.adapter = adapter
        spinnerSubestaciones.setSelection(0)

        // --- CAMBIO: Ocultar inicialmente el nombre del archivo también ---
        btnDescargarExcel.visibility = View.GONE
        btnSubirExcel.visibility = View.GONE
        btnEliminarExcel.visibility = View.GONE
        txtFechaModificacion.text = ""
        txtNombreArchivoExcel.text = "" // Vaciar el texto inicialmente
        txtNombreArchivoExcel.visibility = View.GONE // Ocultar inicialmente

        spinnerSubestaciones.onItemSelectedListener = object : AdapterView.OnItemSelectedListener {
            override fun onItemSelected(parent: AdapterView<*>, view: View?, position: Int, id: Long) {
                if (position == 0) {
                    txtFechaModificacion.text = ""
                    txtNombreArchivoExcel.text = "" // Vaciar el texto
                    txtNombreArchivoExcel.visibility = View.GONE // Ocultar el nombre del archivo
                    btnDescargarExcel.visibility = View.GONE // Ocultar el botón de descarga
                    btnEliminarExcel.visibility = View.GONE
                    btnSubirExcel.visibility = View.GONE
                    archivoReciente = null
                    subestacionSeleccionada = null
                } else {
                    subestacionSeleccionada = parent.getItemAtPosition(position).toString()
                    mostrarUltimoArchivoExcel(subestacionSeleccionada!!)
                    btnSubirExcel.visibility = View.VISIBLE
                }
                cargarNombreUsuario()
            }

            override fun onNothingSelected(parent: AdapterView<*>) {}
        }

        btnSubirExcel.setOnClickListener {
            val intent = Intent(Intent.ACTION_OPEN_DOCUMENT).apply {
                type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                addCategory(Intent.CATEGORY_OPENABLE)
            }
            startActivityForResult(intent, REQUEST_CODE_PICK_FILE)
        }

        btnEliminarExcel.setOnClickListener {
            archivoReciente?.let {
                if (it.exists() && it.delete()) {
                    Toast.makeText(this, "Archivo eliminado", Toast.LENGTH_SHORT).show()
                    archivoReciente = null
                    txtNombreArchivoExcel.text = "" // Vaciar texto
                    txtNombreArchivoExcel.visibility = View.GONE // Ocultar
                    txtFechaModificacion.text = ""
                    btnDescargarExcel.visibility = View.GONE // Ocultar
                    btnEliminarExcel.visibility = View.GONE
                } else {
                    Toast.makeText(this, "No se pudo eliminar el archivo", Toast.LENGTH_SHORT).show()
                }
            }
        }
    }

    // --- CAMBIO: Modificación en mostrarUltimoArchivoExcel ---
    private fun mostrarUltimoArchivoExcel(subestacion: String) {
        val dir = File(getExternalFilesDir(Environment.DIRECTORY_DOCUMENTS), "ExcelSubestaciones")
        val archivos = dir.listFiles { file -> file.name.startsWith(subestacion) && file.name.endsWith(".xlsx") }
        archivoReciente = archivos?.sortedByDescending { it.lastModified() }?.firstOrNull()

        if (archivoReciente != null) {
            val formato = SimpleDateFormat("dd/MM/yyyy HH:mm:ss", Locale.getDefault())
            val fechaMod = formato.format(Date(archivoReciente!!.lastModified()))
            txtFechaModificacion.text = "Última modificación: $fechaMod"

            // Mostrar el nombre del archivo y hacerlo visible
            txtNombreArchivoExcel.text = "Archivo: ${archivoReciente!!.name}"
            txtNombreArchivoExcel.visibility = View.VISIBLE
            btnDescargarExcel.visibility = View.VISIBLE // Hacer visible el botón de descarga
            btnEliminarExcel.visibility = View.VISIBLE

            btnDescargarExcel.setOnClickListener {
                try {
                    val destino = File(getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS), archivoReciente!!.name)
                    archivoReciente!!.copyTo(destino, overwrite = true)
                    Toast.makeText(this, "Archivo descargado: ${destino.absolutePath}", Toast.LENGTH_LONG).show()
                } catch (e: Exception) {
                    Toast.makeText(this, "Error al descargar: ${e.message}", Toast.LENGTH_SHORT).show()
                }
            }
            // --- CAMBIO: Eliminada la llamada a mostrarContenidoExcel ---
            // mostrarContenidoExcel(archivoReciente!!) // Ya no necesitamos leer el contenido
        } else {
            txtFechaModificacion.text = "No hay archivo guardado para esta subestación."
            txtNombreArchivoExcel.text = "" // Vaciar texto
            txtNombreArchivoExcel.visibility = View.GONE // Ocultar el nombre del archivo
            btnDescargarExcel.visibility = View.GONE // Ocultar el botón de descarga
            btnEliminarExcel.visibility = View.GONE
        }
    }

    // --- CAMBIO: Eliminada la función mostrarContenidoExcel ---
    /*
    private fun mostrarContenidoExcel(archivo: File) {
        try {
            FileInputStream(archivo).use { fis ->
                val workbook = WorkbookFactory.create(fis)
                val hoja = workbook.getSheetAt(0)
                val sb = StringBuilder()

                for (fila in hoja) {
                    for (celda in fila) {
                        sb.append(celda.toString()).append(" | ")
                    }
                    sb.append("\n")
                }

                txtContenidoExcel.text = sb.toString()
                workbook.close()
            }
        } catch (e: Exception) {
            txtContenidoExcel.text = "Error al leer Excel: ${e.message}"
        }
    }
    */

    override fun onActivityResult(requestCode: Int, resultCode: Int, data: Intent?) {
        super.onActivityResult(requestCode, resultCode, data)
        if (requestCode == REQUEST_CODE_PICK_FILE && resultCode == Activity.RESULT_OK) {
            data?.data?.let { uri ->
                guardarArchivoSeleccionado(uri)
            }
        }
    }

    private fun cargarNombreUsuario() {
        val userId = FirebaseAuth.getInstance().currentUser?.uid ?: return
        val db = FirebaseFirestore.getInstance()

        db.collection("usuarios").document(userId).get()
            .addOnSuccessListener { doc ->
                val nombre = doc.getString("nombre") ?: "Usuario"
                val headerView = navigationView.getHeaderView(0)
                val textNombreUsuario = headerView.findViewById<TextView>(R.id.textNombreUsuario)
                textNombreUsuario.text = "Hola, $nombre"
            }
            .addOnFailureListener {
                Toast.makeText(this, "Error cargando nombre de usuario", Toast.LENGTH_SHORT).show()
            }
    }

    private fun guardarArchivoSeleccionado(uri: Uri) {
        val subestacion = subestacionSeleccionada ?: return
        val dir = File(getExternalFilesDir(Environment.DIRECTORY_DOCUMENTS), "ExcelSubestaciones")
        if (!dir.exists()) dir.mkdirs()

        val timestamp = SimpleDateFormat("yyyyMMdd_HHmmss", Locale.getDefault()).format(Date())
        val nombreArchivo = "$subestacion-$timestamp.xlsx"
        val archivoDestino = File(dir, nombreArchivo)

        try {
            contentResolver.openInputStream(uri)?.use { input ->
                FileOutputStream(archivoDestino).use { output ->
                    input.copyTo(output)
                }
            }
            Toast.makeText(this, "Archivo guardado exitosamente", Toast.LENGTH_SHORT).show()
            mostrarUltimoArchivoExcel(subestacion)
        } catch (e: IOException) {
            Toast.makeText(this, "Error al guardar el archivo: ${e.message}", Toast.LENGTH_SHORT).show()
        }
    }

    private fun incrementarContadorSesiones() {
        val prefs = getSharedPreferences("mis_preferencias", MODE_PRIVATE)
        val contador = prefs.getInt("contador_sesiones", 0) + 1
        val historial = prefs.getStringSet("historial_sesiones", mutableSetOf())?.toMutableSet() ?: mutableSetOf()
        val fechaActual = SimpleDateFormat("dd/MM/yyyy HH:mm:ss", Locale.getDefault()).format(Date())
        historial.add(fechaActual)

        prefs.edit()
            .putInt("contador_sesiones", contador)
            .putStringSet("historial_sesiones", historial)
            .apply()

        txtContadorSesiones.text = "Sesiones iniciadas: $contador"
    }

    override fun onNavigationItemSelected(item: MenuItem): Boolean {
        when (item.itemId) {
            R.id.nav_info -> {
                if (this !is InformacionActivity) {
                    val intent = Intent(this, InformacionActivity::class.java)
                    intent.flags = Intent.FLAG_ACTIVITY_REORDER_TO_FRONT
                    startActivity(intent)
                }
            }
            R.id.nav_subestaciones -> {
                if (this !is SubestacionesActivity) {
                    val intent = Intent(this, SubestacionesActivity::class.java)
                    intent.flags = Intent.FLAG_ACTIVITY_REORDER_TO_FRONT
                    startActivity(intent)
                }
            }
            R.id.nav_activity -> {
                val intent = Intent(this, ActividadRecienteActivity::class.java)
                startActivity(intent)
            }

            R.id.cambio_contraseña -> {
                val intent = Intent(this, CambiocontrasenaActivity::class.java)
                startActivity(intent)
            }

            R.id.nav_usuarios -> {
                val user = FirebaseAuth.getInstance().currentUser
                if (Admins.esAdminPorUid(user?.uid)) {
                    startActivity(Intent(this, UsuariosActivity::class.java))
                } else {
                    Toast.makeText(this, "Acceso solo para administradores", Toast.LENGTH_SHORT).show()
                }
            }

            R.id.nav_logout -> {
                val builder = AlertDialog.Builder(this)
                builder.setMessage("¿Quieres cerrar sesión?")
                    .setCancelable(false)
                    .setPositiveButton("Sí") { _, _ ->
                        // Cerrar sesión en Firebase
                        FirebaseAuth.getInstance().signOut()

                        val intent = Intent(this, MainActivity::class.java)
                        intent.flags = Intent.FLAG_ACTIVITY_NEW_TASK or Intent.FLAG_ACTIVITY_CLEAR_TASK
                        startActivity(intent)
                        finish()

                        Toast.makeText(this, "Sesión cerrada", Toast.LENGTH_SHORT).show()
                    }
                    .setNegativeButton("No") { dialog, _ ->
                        dialog.dismiss()
                    }
                builder.create().show()
            }
        }
        drawerLayout.closeDrawer(GravityCompat.START)
        return true
    }

    override fun onBackPressed() {
        if (drawerLayout.isDrawerOpen(GravityCompat.START)) {
            drawerLayout.closeDrawer(GravityCompat.START)
        } else {
            super.onBackPressed()
        }
    }
}