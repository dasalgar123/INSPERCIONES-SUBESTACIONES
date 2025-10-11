package com.example.version21

import android.content.Intent
import android.os.Bundle
import android.util.Patterns
import android.widget.*
import androidx.appcompat.app.AppCompatActivity
import androidx.core.content.ContextCompat
import com.google.firebase.auth.FirebaseAuth
import com.google.firebase.firestore.FirebaseFirestore
import android.view.View
import android.view.ViewGroup

class RegistrarseActivity : AppCompatActivity() {

    private lateinit var auth: FirebaseAuth
    private lateinit var db: FirebaseFirestore

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.registrarse)

        auth = FirebaseAuth.getInstance()
        db = FirebaseFirestore.getInstance()

        val spinnerTipoDocumento = findViewById<Spinner>(R.id.spinner_ipo_documento)
        val adapter = object : ArrayAdapter<CharSequence>(
            this,
            android.R.layout.simple_spinner_item,
            resources.getStringArray(R.array.tipo_documento_array)
        ) {
            override fun getDropDownView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getDropDownView(position, convertView, parent)
                view.setBackgroundColor(ContextCompat.getColor(context, android.R.color.white))
                val textView = view.findViewById<TextView>(android.R.id.text1)
                textView.setTextColor(ContextCompat.getColor(context, android.R.color.black))
                return view
            }

            override fun getView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getView(position, convertView, parent)
                val textView = view.findViewById<TextView>(android.R.id.text1)
                textView.setTextColor(ContextCompat.getColor(context, android.R.color.black))
                return view
            }
        }
        adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)
        spinnerTipoDocumento.adapter = adapter

        val numeroDocumento = findViewById<EditText>(R.id.numero_documento)
        val nombre = findViewById<EditText>(R.id.nombre)
        val numeroTelefonico = findViewById<EditText>(R.id.numero_telefonico)
        val correo = findViewById<EditText>(R.id.correo)
        val contrasena = findViewById<EditText>(R.id.ingresar_contrasena)
        val confirmarContrasena = findViewById<EditText>(R.id.confirmar_contrasena)

        numeroDocumento.setTextColor(ContextCompat.getColor(this, android.R.color.black))
        nombre.setTextColor(ContextCompat.getColor(this, android.R.color.black))
        numeroTelefonico.setTextColor(ContextCompat.getColor(this, android.R.color.black))
        correo.setTextColor(ContextCompat.getColor(this, android.R.color.black))
        contrasena.setTextColor(ContextCompat.getColor(this, android.R.color.black))
        confirmarContrasena.setTextColor(ContextCompat.getColor(this, android.R.color.black))

        val btnRegistrarme = findViewById<Button>(R.id.btn_registrarme)
        val btnRegresar = findViewById<Button>(R.id.btn_regresar)

        btnRegresar.setOnClickListener {
            onBackPressed()
        }

        btnRegistrarme.setOnClickListener {
            val tipoDocumento = spinnerTipoDocumento.selectedItem.toString()
            val numeroDoc = numeroDocumento.text.toString().trim()
            val nombreUsuario = nombre.text.toString().trim()
            val telefonoUsuario = numeroTelefonico.text.toString().trim()
            val correoUsuario = correo.text.toString().trim()
            val pass = contrasena.text.toString().trim()
            val confirmPass = confirmarContrasena.text.toString().trim()

            if (numeroDoc.isEmpty() || nombreUsuario.isEmpty() || telefonoUsuario.isEmpty() ||
                correoUsuario.isEmpty() || pass.isEmpty() || confirmPass.isEmpty()
            ) {
                Toast.makeText(this, "Por favor, complete todos los campos.", Toast.LENGTH_SHORT).show()
            } else if (!Patterns.EMAIL_ADDRESS.matcher(correoUsuario).matches()) {
                Toast.makeText(this, "Ingrese un correo válido.", Toast.LENGTH_SHORT).show()
            } else if (!correoUsuario.endsWith("@cens.com.co")) {
                Toast.makeText(this, "El correo debe terminar en @cens.com.co", Toast.LENGTH_SHORT).show()
            } else if (pass.length < 6) {
                Toast.makeText(this, "La contraseña debe tener al menos 6 caracteres.", Toast.LENGTH_SHORT).show()
            } else if (pass != confirmPass) {
                Toast.makeText(this, "Las contraseñas no coinciden.", Toast.LENGTH_SHORT).show()
            } else {
                verificarUsuarioExistente(
                    tipoDocumento,
                    numeroDoc,
                    nombreUsuario,
                    telefonoUsuario,
                    correoUsuario,
                    pass
                )
            }
        }
    }

    private fun verificarUsuarioExistente(
        tipoDocumento: String,
        numeroDoc: String,
        nombre: String,
        telefono: String,
        correo: String,
        contrasena: String
    ) {
        db.collection("usuarios")
            .whereEqualTo("numeroDocumento", numeroDoc)
            .get()
            .addOnSuccessListener { documents ->
                if (!documents.isEmpty) {
                    Toast.makeText(this, "Ya existe un usuario con este documento.", Toast.LENGTH_LONG).show()
                } else {
                    registrarUsuario(tipoDocumento, numeroDoc, nombre, telefono, correo, contrasena)
                }
            }
            .addOnFailureListener { e ->
                Toast.makeText(this, "Error al verificar usuario: ${e.message}", Toast.LENGTH_SHORT).show()
            }
    }

    private fun registrarUsuario(
        tipoDocumento: String,
        numeroDoc: String,
        nombre: String,
        telefono: String,
        correo: String,
        contrasena: String
    ) {
        auth.createUserWithEmailAndPassword(correo, contrasena)
            .addOnCompleteListener { task ->
                if (task.isSuccessful) {
                    val user = auth.currentUser
                    user?.sendEmailVerification()?.addOnCompleteListener { verifyTask ->
                        if (verifyTask.isSuccessful) {
                            val userId = user.uid
                            val userData = hashMapOf(
                                "tipoDocumento" to tipoDocumento,
                                "numeroDocumento" to numeroDoc,
                                "nombre" to nombre,
                                "telefono" to telefono,
                                "email" to correo,
                                "activo" to false // El usuario estará inactivo hasta verificar correo y activación manual
                            )

                            db.collection("usuarios").document(userId)
                                .set(userData)
                                .addOnSuccessListener {
                                    Toast.makeText(
                                        this,
                                        "Registro exitoso. Revisa tu correo para verificar tu cuenta.",
                                        Toast.LENGTH_LONG
                                    ).show()
                                    auth.signOut()
                                    startActivity(Intent(this, MainActivity::class.java))
                                    finish()
                                }
                                .addOnFailureListener { e ->
                                    Toast.makeText(this, "Error al guardar datos: ${e.message}", Toast.LENGTH_SHORT).show()
                                }
                        } else {
                            Toast.makeText(this, "No se pudo enviar el correo de verificación.", Toast.LENGTH_SHORT).show()
                        }
                    }
                } else {
                    Toast.makeText(this, "Error al registrar usuario: ${task.exception?.message}", Toast.LENGTH_SHORT).show()
                }
            }
    }
}