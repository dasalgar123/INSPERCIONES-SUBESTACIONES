package com.example.version21

import android.content.Intent
import android.os.Bundle
import androidx.appcompat.app.AppCompatActivity

class BelenActivity : AppCompatActivity() {

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)

        val intent = Intent(this, ExcelEditorActivity::class.java)
        intent.putExtra("nombre_excel", "Belen.xlsx")
        startActivity(intent)
        finish()
    }
}
