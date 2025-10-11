package com.example.version21


import android.content.Intent
import android.os.Bundle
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
import java.io.IOException
import android.app.AlertDialog
import com.google.firebase.auth.FirebaseAuth
import com.example.version21.CambiocontrasenaActivity
import com.google.firebase.firestore.FirebaseFirestore

class SubestacionesActivity : AppCompatActivity(), NavigationView.OnNavigationItemSelectedListener {

    private lateinit var drawerLayout: DrawerLayout
    private lateinit var navigationView: NavigationView
    private lateinit var spinnerSubestaciones: Spinner
    private lateinit var btnPermisosTrabajo: Button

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
                val view = super.getDropDownView(position, convertView, parent)
                val textView = view as TextView
                textView.setTextColor(resources.getColor(android.R.color.white)) // Cambiado a color negro
                return view
            }
        }

        adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)
        spinnerSubestaciones.adapter = adapter

        spinnerSubestaciones.onItemSelectedListener = object : AdapterView.OnItemSelectedListener {
            override fun onItemSelected(parent: AdapterView<*>, view: View?, position: Int, id: Long) {
                val seleccion = parent.getItemAtPosition(position).toString()
                if (position == 0) return

                val nombreArchivo = "$seleccion.xlsx"
                try {
                    assets.open(nombreArchivo).close()

                    val intent = if (seleccion == "Belen") {
                        Intent(this@SubestacionesActivity, BelenActivity::class.java)
                    } else {
                        Intent(this@SubestacionesActivity, ExcelEditorActivity::class.java)
                            .putExtra("nombre_excel", nombreArchivo)
                    }
                    startActivity(intent)
                } catch (e: IOException) {
                    Toast.makeText(this@SubestacionesActivity, "Excel no encontrado para $seleccion", Toast.LENGTH_LONG).show()
                }
            }

            override fun onNothingSelected(parent: AdapterView<*>) {}
        }

        btnPermisosTrabajo.setOnClickListener {
            startActivity(Intent(this, PermisosActivity::class.java))
        }

        cargarNombreUsuario()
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

