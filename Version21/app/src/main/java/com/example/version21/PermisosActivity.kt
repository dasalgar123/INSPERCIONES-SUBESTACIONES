package com.example.version21

import android.os.Bundle
import android.widget.Button
import android.widget.EditText
import android.widget.Toast
import androidx.appcompat.app.AppCompatActivity

class PermisosActivity : AppCompatActivity() {

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.permisos_de_trabajo)

        val nombrePermisoEditText = findViewById<EditText>(R.id.permisoNombre)
        val guardarBtn = findViewById<Button>(R.id.guardarPermisoBtn)

        guardarBtn.setOnClickListener {
            val nombrePermiso = nombrePermisoEditText.text.toString()
            if (nombrePermiso.isNotBlank()) {
                Toast.makeText(this, "Permiso guardado: $nombrePermiso", Toast.LENGTH_SHORT).show()
                // Aquí podrías guardar el permiso en Excel, Firestore, etc.
            } else {
                Toast.makeText(this, "Por favor ingresa un nombre", Toast.LENGTH_SHORT).show()
            }
        }
    }
}
