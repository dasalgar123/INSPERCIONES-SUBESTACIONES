package com.example.version21

import android.content.Intent
import android.os.Bundle
import android.view.MenuItem
import android.widget.Toast
import androidx.appcompat.app.ActionBarDrawerToggle
import androidx.appcompat.app.AlertDialog
import androidx.appcompat.app.AppCompatActivity
import androidx.core.view.GravityCompat
import com.example.version21.databinding.UsuariosBinding
import com.google.android.material.navigation.NavigationView
import com.google.firebase.auth.FirebaseAuth
import android.widget.TextView
import com.google.firebase.firestore.FirebaseFirestore

class UsuariosActivity : AppCompatActivity(), NavigationView.OnNavigationItemSelectedListener {

    private lateinit var binding: UsuariosBinding
    private lateinit var toggle: ActionBarDrawerToggle
    private lateinit var firestore: FirebaseFirestore

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        binding = UsuariosBinding.inflate(layoutInflater)
        setContentView(binding.root)

        firestore = FirebaseFirestore.getInstance()

        setSupportActionBar(binding.toolbar)
        supportActionBar?.setDisplayHomeAsUpEnabled(true)

        // Inicialización del toggle igual que en InformacionActivity
        toggle = ActionBarDrawerToggle(
            this,
            binding.drawerLayout,
            binding.toolbar,
            R.string.navigation_drawer_open,
            R.string.navigation_drawer_close
        )

        binding.drawerLayout.addDrawerListener(toggle)
        toggle.syncState()

        binding.navigationView.setNavigationItemSelectedListener(this)

        // Cargar nombre de usuario en el header
        cargarNombreUsuario()
    }

    private fun cargarNombreUsuario() {
        val userId = FirebaseAuth.getInstance().currentUser?.uid ?: return

        firestore.collection("usuarios").document(userId).get()
            .addOnSuccessListener { doc ->
                val nombre = doc.getString("nombre") ?: "Usuario"
                val headerView = binding.navigationView.getHeaderView(0)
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

            R.id.nav_subestaciones -> {
                val intent = Intent(this, SubestacionesActivity::class.java)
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
                if (user != null && Admins.esAdminPorUid(user.uid)) {
                    // Ya estamos en UsuariosActivity, no necesitamos iniciarla de nuevo
                    binding.drawerLayout.closeDrawer(GravityCompat.START)
                } else {
                    Toast.makeText(this, "Acceso solo para administradores", Toast.LENGTH_SHORT).show()
                }
            }

            R.id.nav_logout -> {
                AlertDialog.Builder(this)
                    .setMessage("¿Quieres cerrar sesión?")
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
                    .show()
            }
        }
        binding.drawerLayout.closeDrawer(GravityCompat.START)
        return true
    }

    override fun onOptionsItemSelected(item: MenuItem): Boolean {
        if (toggle.onOptionsItemSelected(item)) {
            return true
        }
        return super.onOptionsItemSelected(item)
    }

    override fun onBackPressed() {
        if (binding.drawerLayout.isDrawerOpen(GravityCompat.START)) {
            binding.drawerLayout.closeDrawer(GravityCompat.START)
        } else {
            super.onBackPressed()
        }
    }
}