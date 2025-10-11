package com.example.version21

import android.app.AlertDialog
import android.content.Intent
import android.os.Bundle
import android.view.MenuItem
import android.widget.*
import androidx.appcompat.app.AppCompatActivity
import androidx.appcompat.widget.Toolbar
import androidx.core.view.GravityCompat
import androidx.drawerlayout.widget.DrawerLayout
import com.google.android.material.navigation.NavigationView
import androidx.appcompat.app.ActionBarDrawerToggle
import com.google.firebase.firestore.FirebaseFirestore
import com.google.firebase.auth.FirebaseAuth
import com.google.firebase.firestore.ListenerRegistration
import com.example.version21.CambiocontrasenaActivity

class InformacionActivity : AppCompatActivity(), NavigationView.OnNavigationItemSelectedListener {

    private lateinit var drawerLayout: DrawerLayout
    private lateinit var navigationView: NavigationView

    private lateinit var textTipoDocumento: TextView
    private lateinit var textNumeroDocumento: TextView
    private lateinit var textNombre: TextView
    private lateinit var textTelefono: TextView
    private lateinit var textCorreo: TextView
    private lateinit var btnEditarInformacion: Button

    private lateinit var firestore: FirebaseFirestore
    private var userDocListener: ListenerRegistration? = null

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.informacion)

        firestore = FirebaseFirestore.getInstance()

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

        textTipoDocumento = findViewById(R.id.textTipoDocumento)
        textNumeroDocumento = findViewById(R.id.textNumeroDocumento)
        textNombre = findViewById(R.id.textNombre)
        textTelefono = findViewById(R.id.textTelefono)
        textCorreo = findViewById(R.id.textCorreo)
        btnEditarInformacion = findViewById(R.id.btnEditarInformacion)

        getUserInformation()

        btnEditarInformacion.setOnClickListener {
            startActivity(Intent(this, EditarInformacionActivity::class.java))
        }
    }

    private fun getUserInformation() {
        val user = FirebaseAuth.getInstance().currentUser
        if (user != null) {
            val userId = user.uid
            val userDocRef = firestore.collection("usuarios").document(userId)

            userDocListener = userDocRef.addSnapshotListener { documentSnapshot, error ->
                if (error != null) {
                    Toast.makeText(this, "Error al obtener los datos: ${error.message}", Toast.LENGTH_SHORT).show()
                    return@addSnapshotListener
                }

                if (documentSnapshot != null && documentSnapshot.exists()) {
                    val usuario = documentSnapshot.toObject(User::class.java)
                    usuario?.let {
                        textNombre.text = "Nombre: ${it.nombre ?: "No disponible"}"
                        textNumeroDocumento.text = "Número de documento: ${it.numeroDocumento ?: "No disponible"}"
                        textCorreo.text = "Correo: ${it.email ?: "No disponible"}"
                        textTelefono.text = "Teléfono: ${it.telefono ?: "No disponible"}"
                        textTipoDocumento.text = "Tipo de documento: ${it.tipoDocumento ?: "No disponible"}"

                        val headerView = navigationView.getHeaderView(0)
                        val textNombreUsuario = headerView.findViewById<TextView>(R.id.textNombreUsuario)
                        textNombreUsuario.text = "Hola, ${it.nombre ?: "Usuario"}"
                    }
                } else {
                    Toast.makeText(this, "No se encontraron datos del usuario.", Toast.LENGTH_SHORT).show()
                }
            }
        } else {
            Toast.makeText(this, "No se encuentra usuario autenticado.", Toast.LENGTH_SHORT).show()
        }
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

    override fun onDestroy() {
        userDocListener?.remove() // 👈 Importante para evitar fugas de memoria
        super.onDestroy()
    }
}
