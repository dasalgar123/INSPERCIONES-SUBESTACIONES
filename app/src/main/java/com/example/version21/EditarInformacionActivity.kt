package com.example.version21

import android.os.Bundle
import android.widget.*
import androidx.appcompat.app.AppCompatActivity
import com.google.firebase.auth.FirebaseAuth
import com.google.firebase.auth.ktx.auth
import com.google.firebase.firestore.FirebaseFirestore
import com.google.firebase.ktx.Firebase

class EditarInformacionActivity : AppCompatActivity() {

    private lateinit var spinnerTipoDocumento: Spinner
    private lateinit var etNumeroDocumento: EditText
    private lateinit var etNombre: EditText
    private lateinit var etTelefono: EditText
    private lateinit var etCorreo: EditText
    private lateinit var btnGuardarCambios: Button

    private val db = FirebaseFirestore.getInstance()
    private val auth = Firebase.auth
    private val currentUser = auth.currentUser



    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.editar_informacion)

        initViews()
        setupSpinner()
        cargarDatosUsuario()
        setupButton()
    }

    private fun initViews() {
        spinnerTipoDocumento = findViewById(R.id.spinnerTipoDocumento)
        etNumeroDocumento = findViewById(R.id.etNumeroDocumento)
        etNombre = findViewById(R.id.etNombre)
        etTelefono = findViewById(R.id.etTelefono)
        etCorreo = findViewById(R.id.etCorreo)
        btnGuardarCambios = findViewById(R.id.btnGuardarCambios)
    }

    private fun setupSpinner() {
        ArrayAdapter.createFromResource(
            this,
            R.array.tipo_documento_array,
            android.R.layout.simple_spinner_item
        ).also { adapter ->
            adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)
            spinnerTipoDocumento.adapter = adapter
        }
    }

    private fun cargarDatosUsuario() {
        currentUser?.uid?.let { userId ->
            db.collection("usuarios").document(userId).get()
                .addOnSuccessListener { document ->
                    if (document.exists()) {
                        document.data?.let { data ->
                            etNumeroDocumento.setText(data["numeroDocumento"]?.toString() ?: "")
                            etNombre.setText(data["nombre"]?.toString() ?: "")
                            etTelefono.setText(data["telefono"]?.toString() ?: "")
                            etCorreo.setText(data["email"]?.toString() ?: "")

                            val tipoDoc = data["tipoDocumento"]?.toString() ?: ""
                            val tiposArray = resources.getStringArray(R.array.tipo_documento_array)
                            val index = tiposArray.indexOf(tipoDoc)
                            if (index >= 0) spinnerTipoDocumento.setSelection(index)
                        }
                    }
                }
                .addOnFailureListener { e ->
                    Toast.makeText(this, "Error al cargar datos: ${e.message}", Toast.LENGTH_SHORT).show()
                }
        } ?: run {
            Toast.makeText(this, "Usuario no autenticado", Toast.LENGTH_SHORT).show()
            finish()
        }
    }

    private fun setupButton() {
        btnGuardarCambios.setOnClickListener {
            if (validarCampos()) {
                guardarCambios()
            }
        }
    }

    private fun validarCampos(): Boolean {
        val correo = etCorreo.text.toString().trim()

        if (!correo.endsWith("@cens.com.co")) {
            etCorreo.error = "El correo debe terminar en @cens.com.co"
            return false
        }

        if (etNumeroDocumento.text.toString().trim().isEmpty()) {
            etNumeroDocumento.error = "Ingrese número de documento"
            return false
        }

        if (etNombre.text.toString().trim().isEmpty()) {
            etNombre.error = "Ingrese su nombre completo"
            return false
        }

        return true
    }

    private fun guardarCambios() {
        currentUser?.uid?.let { userId ->
            val tipoDoc = spinnerTipoDocumento.selectedItem.toString()
            val numeroDoc = etNumeroDocumento.text.toString().trim()
            val nombre = etNombre.text.toString().trim()
            val telefono = etTelefono.text.toString().trim()
            val correo = etCorreo.text.toString().trim()

            // Actualización en Firestore manteniendo el estado activo
            val updates = hashMapOf<String, Any>(
                "tipoDocumento" to tipoDoc,
                "numeroDocumento" to numeroDoc,
                "nombre" to nombre,
                "telefono" to telefono,
                "email" to correo
            )

            db.collection("usuarios").document(userId)
                .update(updates)
                .addOnSuccessListener {
                    // Actualizar email en Firebase Auth si cambió
                    if (currentUser.email != correo) {
                        currentUser.updateEmail(correo)
                            .addOnCompleteListener { task ->
                                if (task.isSuccessful) {
                                    Toast.makeText(this, "Datos actualizados correctamente", Toast.LENGTH_SHORT).show()
                                    finish()
                                } else {
                                    Toast.makeText(this, "Datos guardados pero error al actualizar email: ${task.exception?.message}", Toast.LENGTH_LONG).show()
                                }
                            }
                    } else {
                        Toast.makeText(this, "Datos actualizados correctamente", Toast.LENGTH_SHORT).show()
                        finish()
                    }
                }
                .addOnFailureListener { e ->
                    Toast.makeText(this, "Error al guardar cambios: ${e.message}", Toast.LENGTH_LONG).show()
                }
        } ?: run {
            Toast.makeText(this, "Usuario no autenticado", Toast.LENGTH_SHORT).show()
            finish()
        }
    }
}