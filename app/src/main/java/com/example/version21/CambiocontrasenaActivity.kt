package com.example.version21

import android.app.AlertDialog
import android.content.Intent
import android.os.Bundle
import android.widget.Button
import android.widget.EditText
import android.widget.TextView
import android.widget.Toast
import androidx.appcompat.app.ActionBarDrawerToggle
import androidx.appcompat.app.AppCompatActivity
import androidx.core.view.GravityCompat
import androidx.drawerlayout.widget.DrawerLayout
import com.google.android.material.navigation.NavigationView
import com.google.firebase.auth.EmailAuthProvider
import com.google.firebase.auth.FirebaseAuth
import com.google.firebase.firestore.FirebaseFirestore

class CambiocontrasenaActivity : AppCompatActivity() {

    private lateinit var auth: FirebaseAuth
    private lateinit var drawerLayout: DrawerLayout
    private lateinit var navigationView: NavigationView
    private val firestore = FirebaseFirestore.getInstance()

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.cambio_contrasena)

        auth = FirebaseAuth.getInstance()

        drawerLayout = findViewById(R.id.drawerLayout)
        navigationView = findViewById(R.id.navigationView)
        val toolbar = findViewById<androidx.appcompat.widget.Toolbar>(R.id.toolbar)

        setSupportActionBar(toolbar)

        val toggle = ActionBarDrawerToggle(
            this,
            drawerLayout,
            toolbar,
            R.string.navigation_drawer_open,
            R.string.navigation_drawer_close
        )
        drawerLayout.addDrawerListener(toggle)
        toggle.syncState()

        cargarNombreUsuario() // Cargar nombre después de inicializar navigationView

        navigationView.setNavigationItemSelectedListener { item ->
            when (item.itemId) {
                R.id.nav_info -> {
                    startActivity(Intent(this, InformacionActivity::class.java))
                }
                R.id.nav_activity -> {
                    startActivity(Intent(this, ActividadRecienteActivity::class.java))
                }
                R.id.cambio_contraseña -> {
                    drawerLayout.closeDrawer(GravityCompat.START)
                    return@setNavigationItemSelectedListener true
                }
                R.id.nav_logout -> {
                    val builder = AlertDialog.Builder(this)
                    builder.setMessage("¿Quieres cerrar sesión?")
                        .setCancelable(false)
                        .setPositiveButton("Sí") { _, _ ->
                            auth.signOut()
                            val intent = Intent(this, MainActivity::class.java)
                            intent.flags = Intent.FLAG_ACTIVITY_NEW_TASK or Intent.FLAG_ACTIVITY_CLEAR_TASK
                            startActivity(intent)
                            finish()
                        }
                        .setNegativeButton("No") { dialog, _ -> dialog.dismiss() }
                    builder.create().show()
                }
                R.id.nav_subestaciones -> {
                    startActivity(Intent(this, SubestacionesActivity::class.java))
                }
            }
            drawerLayout.closeDrawer(GravityCompat.START)
            true
        }

        val currentPasswordEditText = findViewById<EditText>(R.id.editTextTextPassword)
        val newPasswordEditText = findViewById<EditText>(R.id.editTextTextPassword3)
        val confirmPasswordEditText = findViewById<EditText>(R.id.editTextTextPassword4)
        val updateButton = findViewById<Button>(R.id.button3)

        updateButton.setOnClickListener {
            val currentPassword = currentPasswordEditText.text.toString()
            val newPassword = newPasswordEditText.text.toString()
            val confirmPassword = confirmPasswordEditText.text.toString()
            val user = auth.currentUser

            if (currentPassword.isEmpty() || newPassword.isEmpty() || confirmPassword.isEmpty()) {
                Toast.makeText(this, "Por favor completa todos los campos", Toast.LENGTH_SHORT).show()
                return@setOnClickListener
            }

            if (newPassword != confirmPassword) {
                Toast.makeText(this, "Las contraseñas no coinciden", Toast.LENGTH_SHORT).show()
                return@setOnClickListener
            }

            if (newPassword.length < 6) {
                Toast.makeText(this, "La nueva contraseña debe tener al menos 6 caracteres", Toast.LENGTH_SHORT).show()
                return@setOnClickListener
            }

            if (user != null && user.email != null) {
                val credential = EmailAuthProvider.getCredential(user.email!!, currentPassword)
                user.reauthenticate(credential)
                    .addOnSuccessListener {
                        user.updatePassword(newPassword)
                            .addOnSuccessListener {
                                Toast.makeText(this, "Contraseña actualizada exitosamente. Inicia sesión nuevamente.", Toast.LENGTH_LONG).show()
                                auth.signOut()
                                val intent = Intent(this, MainActivity::class.java)
                                intent.flags = Intent.FLAG_ACTIVITY_NEW_TASK or Intent.FLAG_ACTIVITY_CLEAR_TASK
                                startActivity(intent)
                                finish()
                            }
                            .addOnFailureListener { exception ->
                                Toast.makeText(this, "Error al actualizar la contraseña: ${exception.message}", Toast.LENGTH_SHORT).show()
                            }
                    }
                    .addOnFailureListener {
                        Toast.makeText(this, "Contraseña actual incorrecta", Toast.LENGTH_SHORT).show()
                    }
            }
        }
    }

    private fun cargarNombreUsuario() {
        val userId = auth.currentUser?.uid ?: return

        firestore.collection("usuarios").document(userId).get()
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
}
