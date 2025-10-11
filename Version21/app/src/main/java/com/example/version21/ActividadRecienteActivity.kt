package com.example.version21

import android.content.Intent
import android.os.Bundle
import android.os.Environment
import android.view.MenuItem
import android.view.View
import android.view.ViewGroup
import android.widget.*
import androidx.appcompat.app.ActionBarDrawerToggle
import androidx.appcompat.app.AppCompatActivity
import androidx.appcompat.widget.Toolbar
import androidx.core.view.GravityCompat
import androidx.drawerlayout.widget.DrawerLayout
import com.google.android.material.navigation.NavigationView
import com.google.firebase.auth.FirebaseAuth
import org.apache.poi.ss.usermodel.WorkbookFactory
import java.io.File
import java.io.FileInputStream
import java.io.IOException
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
    private lateinit var txtContenidoExcel: TextView

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.actividad_reciente)

        // Inicializa vistas
        drawerLayout = findViewById(R.id.drawerLayout)
        navigationView = findViewById(R.id.navigationView)
        toolbar = findViewById(R.id.toolbar)
        spinnerSubestaciones = findViewById(R.id.spinnerSubestaciones)
        txtFechaModificacion = findViewById(R.id.txtFechaModificacion)
        txtContadorSesiones = findViewById(R.id.txtContadorSesiones)
        btnDescargarExcel = findViewById(R.id.btnDescargarExcel)
        txtContenidoExcel = findViewById(R.id.txtContenidoExcel)

        setSupportActionBar(toolbar)

        val toggle = ActionBarDrawerToggle(
            this, drawerLayout, toolbar,
            R.string.navigation_drawer_open,
            R.string.navigation_drawer_close
        )
        drawerLayout.addDrawerListener(toggle)
        toggle.syncState()
        navigationView.setNavigationItemSelectedListener(this)

        // Incrementar y mostrar contador de sesiones con historial
        incrementarContadorSesiones()

        val subestaciones = listOf(
            "Subestaciónes", "Abrego", "Aguachica", "Atalaya", "Ayacucho", "Belen", "Buturama",
            "Cachira", "Campo Dos", "Caño Indio", "Convencion", "Cornejo", "Culebra",
            "El Saman", "El Tarra", "El Zulia", "Escobal", "Gamarra", "Guaduas", "Insula",
            "La Gabarra", "La Mata", "La Miel", "Los Alpes", "Los Mangos", "Los Patios",
            "Montecitos", "Nuevo Gramalote", "Ocaña", "Oru", "Palermo", "Pamplona",
            "Pelaya", "Panta Tibu", "Planta Zulia", "Salazar", "San Antonio", "San Mateo",
            "San Pablo", "San Roque", "Sardinata", "Sevilla", "Socuavo"
        )

        val adapter = object : ArrayAdapter<String>(
            this,
            android.R.layout.simple_spinner_item,
            subestaciones
        ) {
            override fun isEnabled(position: Int): Boolean = position != 0

            override fun getDropDownView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getDropDownView(position, convertView, parent) as TextView
                view.setTextColor(resources.getColor(android.R.color.white))
                view.setBackgroundColor(resources.getColor(android.R.color.black))
                if (position == 0) {
                    view.setTextColor(resources.getColor(android.R.color.darker_gray))
                }
                return view
            }

            override fun getView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getView(position, convertView, parent) as TextView
                view.setTextColor(resources.getColor(android.R.color.white))
                view.setBackgroundColor(resources.getColor(android.R.color.black))
                return view
            }
        }

        adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)
        spinnerSubestaciones.adapter = adapter
        spinnerSubestaciones.setSelection(0)

        btnDescargarExcel.visibility = View.GONE
        txtFechaModificacion.text = ""
        txtContenidoExcel.text = ""

        spinnerSubestaciones.onItemSelectedListener = object : AdapterView.OnItemSelectedListener {
            override fun onItemSelected(parent: AdapterView<*>, view: View?, position: Int, id: Long) {
                val seleccion = parent.getItemAtPosition(position).toString()
                if (position == 0) {
                    Toast.makeText(this@ActividadRecienteActivity, "Por favor, seleccione una subestación.", Toast.LENGTH_SHORT).show()
                    txtFechaModificacion.text = ""
                    btnDescargarExcel.visibility = View.GONE
                    txtContenidoExcel.text = ""
                } else {
                    val archivo = File(getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS), "$seleccion.xlsx")

                    if (archivo.exists()) {
                        val fechaMod = Date(archivo.lastModified())
                        val formato = SimpleDateFormat("dd/MM/yyyy HH:mm:ss", Locale.getDefault())
                        txtFechaModificacion.text = "Última modificación: ${formato.format(fechaMod)}"
                        btnDescargarExcel.visibility = View.VISIBLE

                        btnDescargarExcel.setOnClickListener {
                            try {
                                val destino = File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS), archivo.name)
                                archivo.copyTo(destino, overwrite = true)
                                Toast.makeText(this@ActividadRecienteActivity, "Archivo descargado en: ${destino.absolutePath}", Toast.LENGTH_LONG).show()
                            } catch (e: IOException) {
                                Toast.makeText(this@ActividadRecienteActivity, "Error al copiar archivo", Toast.LENGTH_SHORT).show()
                            }
                        }

                        mostrarContenidoExcel(archivo)
                    } else {
                        txtFechaModificacion.text = "No hay archivo guardado aún para esta subestación."
                        btnDescargarExcel.visibility = View.GONE
                        txtContenidoExcel.text = ""
                    }
                }
            }

            override fun onNothingSelected(parent: AdapterView<*>) {}
        }
    }

    private fun mostrarContenidoExcel(archivo: File) {
        try {
            val fis = FileInputStream(archivo)
            val workbook = WorkbookFactory.create(fis)
            val hoja = workbook.getSheetAt(0)
            val sb = StringBuilder()

            for (fila in hoja) {
                for (celda in fila) {
                    sb.append(celda.toString()).append(" | ")
                }
                sb.append("\n")
            }

            runOnUiThread {
                txtContenidoExcel.text = sb.toString()
            }

            fis.close()
        } catch (e: Exception) {
            runOnUiThread {
                txtContenidoExcel.text = "Error al leer el contenido del archivo: ${e.message}"
            }
            e.printStackTrace()
        }
    }

    private fun incrementarContadorSesiones() {
        val prefs = getSharedPreferences("mis_preferencias", MODE_PRIVATE)

        val contadorActual = prefs.getInt("contador_sesiones", 0)
        val nuevoContador = contadorActual + 1

        // Obtener historial de fechas
        val historial = prefs.getStringSet("historial_sesiones", mutableSetOf())?.toMutableSet() ?: mutableSetOf()
        val formato = SimpleDateFormat("dd/MM/yyyy HH:mm:ss", Locale.getDefault())
        val fechaActual = formato.format(Date())

        historial.add(fechaActual)

        // Guardar todo
        prefs.edit()
            .putInt("contador_sesiones", nuevoContador)
            .putStringSet("historial_sesiones", historial)
            .apply()

        // Mostrar en pantalla
        val texto = buildString {
            append("Sesiones iniciadas: $nuevoContador\nHistorial:\n")
            historial.sorted().forEach { fecha -> append("- $fecha\n") }
        }

        txtContadorSesiones.text = texto.trim()
    }

    override fun onNavigationItemSelected(item: MenuItem): Boolean {
        when (item.itemId) {
            R.id.nav_info -> startActivity(Intent(this, InformacionActivity::class.java).apply {
                flags = Intent.FLAG_ACTIVITY_REORDER_TO_FRONT
            })
            R.id.nav_activity -> {
                drawerLayout.closeDrawer(GravityCompat.START)
                return true
            }
            R.id.cambio_contraseña -> startActivity(Intent(this, CambiocontrasenaActivity::class.java))
            R.id.nav_logout -> mostrarDialogoCerrarSesion()
            R.id.nav_subestaciones -> startActivity(Intent(this, SubestacionesActivity::class.java).apply {
                flags = Intent.FLAG_ACTIVITY_REORDER_TO_FRONT
            })
        }
        drawerLayout.closeDrawer(GravityCompat.START)
        return true
    }

    private fun mostrarDialogoCerrarSesion() {
        val builder = android.app.AlertDialog.Builder(this)
        builder.setMessage("¿Quieres cerrar sesión?")
            .setCancelable(false)
            .setPositiveButton("Sí") { _, _ ->
                FirebaseAuth.getInstance().signOut()
                val intent = Intent(this, MainActivity::class.java)
                intent.flags = Intent.FLAG_ACTIVITY_NEW_TASK or Intent.FLAG_ACTIVITY_CLEAR_TASK
                startActivity(intent)
                finish()
                Toast.makeText(this, "Sesión cerrada", Toast.LENGTH_SHORT).show()
            }
            .setNegativeButton("No") { dialog, _ -> dialog.dismiss() }
        builder.create().show()
    }

    override fun onBackPressed() {
        if (drawerLayout.isDrawerOpen(GravityCompat.START)) {
            drawerLayout.closeDrawer(GravityCompat.START)
        } else {
            super.onBackPressed()
        }
    }
}
