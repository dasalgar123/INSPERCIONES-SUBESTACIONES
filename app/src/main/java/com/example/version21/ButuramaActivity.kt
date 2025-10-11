package com.example.version21

import android.content.Intent
import android.os.Bundle
import androidx.appcompat.app.AppCompatActivity

class ButuramaActivity : AppCompatActivity() {

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)

        val intent = Intent(this, ButuramaActivity::class.java)
        intent.putExtra("nombre_excel", "Abrego.xlsx")
        startActivity(intent)
        finish()
    }
}
