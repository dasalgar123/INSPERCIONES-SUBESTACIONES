package com.example.version21

import android.content.Intent
import android.net.Uri
import android.os.Bundle
import android.view.MenuItem
import android.view.View
import android.view.ViewGroup
import android.widget.*
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.ActionBarDrawerToggle
import androidx.appcompat.app.AppCompatActivity
import androidx.appcompat.widget.Toolbar
import androidx.core.view.GravityCompat
import androidx.drawerlayout.widget.DrawerLayout
import com.google.android.material.navigation.NavigationView
import java.io.File
import java.io.FileOutputStream
import java.io.IOException
import android.app.AlertDialog
import android.graphics.Color
import com.google.firebase.auth.FirebaseAuth
import com.example.version21.CambiocontrasenaActivity
import com.google.firebase.firestore.FirebaseFirestore

class SubestacionesActivity : AppCompatActivity(), NavigationView.OnNavigationItemSelectedListener {

    private lateinit var drawerLayout: DrawerLayout
    private lateinit var navigationView: NavigationView
    private lateinit var spinnerSubestaciones: Spinner
    private lateinit var btnPermisosTrabajo: Button

    // Mapa de subestaciones a sus actividades correspondientes
    private val subestacionesActivities = mapOf(
        "Abrego" to AbregoActivity::class.java,
        "Aguachica" to AguachicaActivity::class.java,
        "Atalaya" to AtalayaActivity::class.java,
        "Ayacucho" to AyacuchoActivity::class.java,
        "Belén" to BelenActivity::class.java,
        "Buturama" to ButuramaActivity::class.java,
        "Cáchira" to CachiraActivity::class.java,
        "Campo Dos" to CampoDosActivity::class.java,
        "Caño Indio" to CanoIndioActivity::class.java,
        "Convención" to ConvencionActivity::class.java,
        "Cornejo" to CornejoActivity::class.java,
        "El Samán" to ElSamanActivity::class.java,
        "El Tarra" to ElTarraActivity::class.java,
        "El Zulia" to ElZuliaActivity::class.java,
        "Escobal" to EscobalActivity::class.java,
        "Gamarra" to GamarraActivity::class.java,
        "Guaduas" to GuaduasActivity::class.java,
        "Insula" to InsulaActivity::class.java,
        "La Culebra" to CulebraActivity::class.java,
        "La Gabarra" to LaGabarraActivity::class.java,
        "La Mata" to LaMataActivity::class.java,
        "La Miel" to LaMielActivity::class.java,
        "Los Alpes" to LosAlpesActivity::class.java,
        "Los Mangos" to LosMangosActivity::class.java,
        "Los Patios" to LosPatiosActivity::class.java,
        "Montecitos" to MontecitosActivity::class.java,
        "Nuevo Gramalote" to NuevoGramaloteActivity::class.java,
        "Ocaña" to OcanaActivity::class.java,
        "Orú" to OruActivity::class.java,
        "Palermo" to PalermoActivity::class.java,
        "Pamplona" to PamplonaActivity::class.java,
        "Pelaya" to PelayaActivity::class.java,
        "Planta Tibú" to PlantaTibuActivity::class.java,
        "Planta Zulia" to PlantaZuliaActivity::class.java,
        "Salazar" to SalazarActivity::class.java,
        "San Antonio" to SanAntonioActivity::class.java,
        "San Mateo" to SanMateoActivity::class.java,
        "San Pablo" to SanPabloActivity::class.java,
        "San Roque" to SanRoqueActivity::class.java,
        "Sardinata" to SardinataActivity::class.java,
        "Sevilla" to SevillaActivity::class.java,
        "Socuavo" to SocuavoActivity::class.java
    )

    private val filePickerLauncher = registerForActivityResult(ActivityResultContracts.GetContent()) { uri ->
        uri?.let { handleSelectedExcelFile(it) }
    }

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.subestaciones)

        val toolbar: Toolbar = findViewById(R.id.toolbar)
        setSupportActionBar(toolbar)

        drawerLayout = findViewById(R.id.drawerLayout)
        navigationView = findViewById(R.id.navigationView)
        navigationView.setNavigationItemSelectedListener(this)

        val toggle = ActionBarDrawerToggle(
            this, drawerLayout, toolbar,
            R.string.navigation_drawer_open,
            R.string.navigation_drawer_close
        )
        drawerLayout.addDrawerListener(toggle)
        toggle.syncState()

        spinnerSubestaciones = findViewById(R.id.spinnerSubestaciones)
        btnPermisosTrabajo = findViewById(R.id.btnPermisosTrabajo)

        // Crear lista de subestaciones con el elemento inicial
        val subestaciones = listOf("Subestaciónes") + subestacionesActivities.keys.sorted()

        val adapter = object : ArrayAdapter<String>(
            this,
            android.R.layout.simple_spinner_item,
            subestaciones
        ) {
            override fun isEnabled(position: Int): Boolean = position != 0

            override fun getDropDownView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getDropDownView(position, convertView, parent)
                val textView = view as TextView
                textView.setTextColor(resources.getColor(android.R.color.white))
                return view
            }
        }

        adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)
        spinnerSubestaciones.adapter = adapter

        spinnerSubestaciones.onItemSelectedListener = object : AdapterView.OnItemSelectedListener {
            override fun onItemSelected(parent: AdapterView<*>, view: View?, position: Int, id: Long) {
                val seleccion = parent.getItemAtPosition(position).toString()
                if (position == 0) return

                // Obtener la actividad correspondiente del mapa
                val activityClass = subestacionesActivities[seleccion]

                if (activityClass != null) {
                    // Iniciar la actividad específica para la subestación seleccionada
                    val intent = Intent(this@SubestacionesActivity, activityClass)
                    startActivity(intent)
                } else {
                    // Si no hay actividad específica, usar la actividad genérica con el archivo Excel
                    val nombreArchivo = "$seleccion.xlsx"
                    try {
                        assets.open(nombreArchivo).close()
                        val intent = Intent(this@SubestacionesActivity, BelenActivity::class.java)
                            .putExtra("nombre_excel", nombreArchivo)
                        startActivity(intent)
                    } catch (e: IOException) {
                        Toast.makeText(this@SubestacionesActivity,
                            "No se encontró actividad ni archivo para $seleccion",
                            Toast.LENGTH_LONG).show()
                    }
                }
            }

            override fun onNothingSelected(parent: AdapterView<*>) {}
        }

        btnPermisosTrabajo.setOnClickListener {
            startActivity(Intent(this, PermisosActivity::class.java))
        }


        cargarNombreUsuario()

    }

    // Resetear el spinner a la posición 0 ("Subestaciones")
    override fun onResume() {
        super.onResume()
        spinnerSubestaciones.setSelection(0, false)
    }

    private fun handleSelectedExcelFile(uri: Uri) {
        try {
            val fullFileName = getFileNameFromUri(uri) ?: "subestacion.xlsx"
            val fileName = fullFileName.substringBeforeLast(".")

            val downloadsDir = File(getExternalFilesDir(null), "Subestaciones")
            if (!downloadsDir.exists()) downloadsDir.mkdirs()

            val destFile = File(downloadsDir, fullFileName)
            contentResolver.openInputStream(uri)?.use { inputStream ->
                FileOutputStream(destFile).use { outputStream ->
                    inputStream.copyTo(outputStream)
                }
            }

            // Buscar si hay una actividad específica para este archivo
            val activityClass = subestacionesActivities.entries.find {
                it.key.equals(fileName, ignoreCase = true)
            }?.value

            val intent = if (activityClass != null) {
                Intent(this, activityClass)
            } else {
                Intent(this, BelenActivity::class.java).apply {
                    putExtra("nombre_excel", fullFileName)
                    putExtra("es_archivo_externo", true)
                    putExtra("nombre_subestacion", fileName)
                }
            }

            startActivity(intent)
            Toast.makeText(this, "Archivo $fileName cargado", Toast.LENGTH_SHORT).show()

        } catch (e: Exception) {
            Toast.makeText(this, "Error al subir el archivo: ${e.message}", Toast.LENGTH_LONG).show()
        }
    }

    private fun getFileNameFromUri(uri: Uri): String? {
        var result: String? = null
        if (uri.scheme == "content") {
            contentResolver.query(uri, null, null, null, null)?.use { cursor ->
                if (cursor.moveToFirst()) {
                    val displayNameIndex = cursor.getColumnIndex("_display_name")
                    if (displayNameIndex != -1) {
                        result = cursor.getString(displayNameIndex)
                    }
                }
            }
        }
        if (result == null) {
            result = uri.path
            val cut = result?.lastIndexOf('/')
            if (cut != -1 && cut != null) {
                result = result?.substring(cut + 1)
            }
        }
        return result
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

    override fun onNavigationItemSelected(item: MenuItem): Boolean {
        when (item.itemId) {
            R.id.nav_info -> {
                val intent = Intent(this, InformacionActivity::class.java)
                intent.flags = Intent.FLAG_ACTIVITY_REORDER_TO_FRONT
                startActivity(intent)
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
        val builder = AlertDialog.Builder(this)
        builder.setMessage("¿Quieres cerrar sesión?")
            .setCancelable(false)
            .setPositiveButton("Sí") { _, _ ->
                val intent = Intent(this, MainActivity::class.java)
                intent.flags = Intent.FLAG_ACTIVITY_NEW_TASK or Intent.FLAG_ACTIVITY_CLEAR_TASK
                startActivity(intent)
                finish()
            }
            .setNegativeButton("No") { dialog, _ ->
                dialog.dismiss()
            }
        builder.create().show()
    }
}