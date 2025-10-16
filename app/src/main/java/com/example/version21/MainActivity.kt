package com.example.version21

import android.content.Intent
import android.os.Bundle
import android.util.Log
import android.widget.*
import androidx.activity.enableEdgeToEdge
import androidx.appcompat.app.AlertDialog
import androidx.appcompat.app.AppCompatActivity
import androidx.appcompat.app.AppCompatDelegate
import androidx.core.view.ViewCompat
import androidx.core.view.WindowInsetsCompat
import com.google.firebase.auth.FirebaseAuth
import com.google.firebase.auth.ktx.auth
import com.google.firebase.firestore.FirebaseFirestore
import com.google.firebase.ktx.Firebase
import android.text.method.HideReturnsTransformationMethod
import android.text.method.PasswordTransformationMethod

class MainActivity : AppCompatActivity() {

    private lateinit var auth: FirebaseAuth
    private lateinit var db: FirebaseFirestore

    private val administradorCorreo = "mttossylcens@gmail.com"

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)

        try {
            Log.d("MainActivity", "Iniciando MainActivity...")
            
            AppCompatDelegate.setDefaultNightMode(AppCompatDelegate.MODE_NIGHT_YES)
            enableEdgeToEdge()
            setContentView(R.layout.activity_main)
            
            Log.d("MainActivity", "Layout cargado correctamente")

            auth = Firebase.auth
            db = FirebaseFirestore.getInstance()
            
            Log.d("MainActivity", "Firebase inicializado correctamente")
            
        } catch (e: Exception) {
            Log.e("MainActivity", "Error en onCreate: ${e.message}", e)
            // Mostrar error al usuario
            Toast.makeText(this, "Error al cargar la aplicación: ${e.message}", Toast.LENGTH_LONG).show()
        }

        try {
            ViewCompat.setOnApplyWindowInsetsListener(findViewById(R.id.main)) { v, insets ->
                val systemBars = insets.getInsets(WindowInsetsCompat.Type.systemBars())
                v.setPadding(systemBars.left, systemBars.top, systemBars.right, systemBars.bottom)
                insets
            }

            val btnRegistrarme = findViewById<Button>(R.id.button2)
            btnRegistrarme.setOnClickListener {
                try {
                    startActivity(Intent(this, RegistrarseActivity::class.java))
                } catch (e: Exception) {
                    Log.e("MainActivity", "Error al abrir RegistrarseActivity: ${e.message}", e)
                    Toast.makeText(this, "Error al abrir registro: ${e.message}", Toast.LENGTH_SHORT).show()
                }
            }
            
            Log.d("MainActivity", "Botón registrarse configurado correctamente")
            
        } catch (e: Exception) {
            Log.e("MainActivity", "Error configurando botones: ${e.message}", e)
            Toast.makeText(this, "Error configurando interfaz: ${e.message}", Toast.LENGTH_SHORT).show()
        }

        val btnIniciarSesion = findViewById<Button>(R.id.button)
        val editTextUsuario = findViewById<EditText>(R.id.editTextText2)
        val editTextContrasena = findViewById<EditText>(R.id.editTextTextPassword2)
        val textOlvidoContrasena = findViewById<TextView>(R.id.textForgotPassword)
        val textOlvidoUsuario = findViewById<TextView>(R.id.textView)
        val showHidePassword = findViewById<ImageView>(R.id.ivTogglePassword)

        // Mostrar/ocultar contraseña al tocar el ícono
        showHidePassword.setOnClickListener {
            if (editTextContrasena.transformationMethod is PasswordTransformationMethod) {
                editTextContrasena.transformationMethod = HideReturnsTransformationMethod.getInstance()
                showHidePassword.setImageResource(android.R.drawable.ic_menu_close_clear_cancel) // ícono para ocultar
            } else {
                editTextContrasena.transformationMethod = PasswordTransformationMethod.getInstance()
                showHidePassword.setImageResource(android.R.drawable.ic_menu_view) // ícono para mostrar
            }
            editTextContrasena.setSelection(editTextContrasena.text.length)
        }

        textOlvidoContrasena.setOnClickListener {
            mostrarDialogoRecuperacionContrasena()
        }

        textOlvidoUsuario.setOnClickListener {
            mostrarDialogoOlvidoUsuario()
        }

        btnIniciarSesion.setOnClickListener {
            val numeroDoc = editTextUsuario.text.toString().trim()
            val password = editTextContrasena.text.toString().trim()

            if (numeroDoc.isEmpty() || password.isEmpty()) {
                Toast.makeText(this, "Por favor, ingrese usuario y contraseña", Toast.LENGTH_SHORT).show()
            } else {
                Toast.makeText(this, "Inicio de sesión exitoso", Toast.LENGTH_SHORT).show()
                startActivity(Intent(this, SubestacionesActivity::class.java))
                finish()
            }
        }
    }

    override fun onStart() {
        super.onStart()
        val currentUser = auth.currentUser
        if (currentUser != null) {
            currentUser.uid.let { userId ->
                db.collection("usuarios").document(userId).get().addOnSuccessListener { document ->
                    if (document != null && document.exists()) {
                        val data = document.data
                        val activeStatus = data?.get("activo") as? Boolean ?: true
                        if (!activeStatus) {
                            auth.signOut()
                            val intent = Intent(this, MainActivity::class.java)
                            intent.addFlags(Intent.FLAG_ACTIVITY_CLEAR_TOP or Intent.FLAG_ACTIVITY_NEW_TASK)
                            startActivity(intent)
                            finish()
                        }
                    }
                }.addOnFailureListener { e ->
                    Log.e("MainActivity", "Error checking active status: ${e.message}")
                    Toast.makeText(this, "Error al verificar el estado de la cuenta: ${e.message}", Toast.LENGTH_LONG).show()
                }
            }
        }
    }

    private fun mostrarDialogoOlvidoUsuario() {
        val textView = TextView(this).apply {
            text =
                "Estimad@ usuari@ le recordamos que su usuario es su mismo número de documento con el que se registró. Si digitó mal su número de documento, comuníquese al siguiente correo:\n\n$administradorCorreo"
            setTextIsSelectable(true)
            textSize = 16f
            setPadding(40, 30, 40, 20)
        }

        AlertDialog.Builder(this).apply {
            setTitle("Recuperación de Usuario")
            setView(textView)
            setPositiveButton("Aceptar", null)
            create().show()
        }
    }

    private fun mostrarDialogoRecuperacionContrasena() {
        AlertDialog.Builder(this).apply {
            setTitle("Recuperar contraseña")
            setMessage("Ingrese su número de documento registrado")

            val input = EditText(this@MainActivity).apply {
                hint = "Número de documento"
                inputType = android.text.InputType.TYPE_CLASS_NUMBER
            }
            setView(input)

            setPositiveButton("Enviar") { _, _ ->
                input.text.toString().trim().takeIf { it.isNotEmpty() }?.let { documento ->
                    verificarYEnviarCorreoRecuperacion(documento)
                } ?: run {
                    Toast.makeText(this@MainActivity, "Ingrese un número de documento", Toast.LENGTH_SHORT).show()
                }
            }
            setNegativeButton("Cancelar", null)
            create().show()
        }
    }

    private fun verificarYEnviarCorreoRecuperacion(numeroDocumento: String) {
        val numeroDocLimpio = numeroDocumento.trim().replace(" ", "")

        db.collection("usuarios")
            .whereEqualTo("numeroDocumento", numeroDocLimpio)
            .get()
            .addOnCompleteListener { task ->
                if (task.isSuccessful) {
                    task.result?.let { documents ->
                        if (documents.isEmpty) {
                            Toast.makeText(this@MainActivity, "Usuario no registrado", Toast.LENGTH_LONG).show()
                        } else {
                            documents.documents.firstOrNull()?.getString("email")?.let { email ->
                                enviarCorreoRecuperacion(email)
                            } ?: Toast.makeText(
                                this@MainActivity,
                                "No se encontró correo asociado",
                                Toast.LENGTH_SHORT
                            ).show()
                        }
                    }
                } else {
                    Toast.makeText(
                        this@MainActivity,
                        "Error al verificar usuario: ${task.exception?.message}",
                        Toast.LENGTH_SHORT
                    ).show()
                    Log.e("Recuperacion", "Error verificando usuario", task.exception)
                }
            }
    }

    private fun enviarCorreoRecuperacion(email: String) {
        auth.sendPasswordResetEmail(email)
            .addOnCompleteListener { task ->
                if (task.isSuccessful) {
                    Toast.makeText(
                        this@MainActivity,
                        "Se ha enviado un correo a $email para restablecer tu contraseña",
                        Toast.LENGTH_LONG
                    ).show()
                    Log.d("Recuperacion", "Correo de recuperación enviado a $email")
                } else {
                    Toast.makeText(
                        this@MainActivity,
                        "Error al enviar el correo: ${task.exception?.message}",
                        Toast.LENGTH_SHORT
                    ).show()
                    Log.e("Recuperacion", "Error enviando correo", task.exception)
                }
            }
    }

    private fun buscarCorreoYAutenticar(numeroDocumento: String, password: String) {
        val numeroDocLimpio = numeroDocumento.trim().replace(" ", "")

        db.collection("usuarios")
            .whereEqualTo("numeroDocumento", numeroDocLimpio)
            .get()
            .addOnCompleteListener { task ->
                if (task.isSuccessful) {
                    val documents = task.result
                    if (documents != null && !documents.isEmpty) {
                        val usuario = documents.documents.first()
                        val email = usuario.getString("email") ?: ""
                        val activo = usuario.getBoolean("activo") ?: true

                        if (!activo) {
                            Toast.makeText(
                                this@MainActivity,
                                "Su cuenta ha sido desactivada. Comuníquese con el administrador al correo $administradorCorreo.",
                                Toast.LENGTH_LONG
                            ).show()
                            return@addOnCompleteListener
                        }
                        autenticarUsuario(email, password)
                    } else {
                        Toast.makeText(this@MainActivity, "Usuario no encontrado", Toast.LENGTH_SHORT).show()
                    }
                } else {
                    Toast.makeText(
                        this@MainActivity,
                        "Error al buscar usuario: ${task.exception?.message}",
                        Toast.LENGTH_SHORT
                    ).show()
                    Log.e("InicioSesion", "Error al buscar usuario", task.exception)
                }
            }
    }

    private fun autenticarUsuario(email: String, password: String) {
        auth.signInWithEmailAndPassword(email, password)
            .addOnCompleteListener { task ->
                if (task.isSuccessful) {
                    val user = auth.currentUser
                    if (user != null && user.isEmailVerified) {
                        Toast.makeText(this@MainActivity, "Inicio de sesión exitoso", Toast.LENGTH_SHORT).show()
                        startActivity(Intent(this@MainActivity, SubestacionesActivity::class.java))
                        finish()
                    } else {
                        auth.signOut()
                        Toast.makeText(
                            this@MainActivity,
                            "Verifica tu correo antes de iniciar sesión",
                            Toast.LENGTH_LONG
                        ).show()
                    }
                } else {
                    Toast.makeText(
                        this@MainActivity,
                        "Contraseña incorrecta: ${task.exception?.message}",
                        Toast.LENGTH_SHORT
                    ).show()
                }
            }
    }
}
