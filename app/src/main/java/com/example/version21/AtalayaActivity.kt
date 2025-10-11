package com.example.version21

import android.Manifest
import android.app.DatePickerDialog
import android.app.TimePickerDialog
import android.content.ContentValues
import android.content.pm.PackageManager
import android.graphics.Color
import android.os.Build
import android.os.Bundle
import android.os.Environment
import android.provider.MediaStore
import android.view.View
import android.widget.*
import androidx.appcompat.app.AppCompatActivity
import androidx.core.app.ActivityCompat
import androidx.core.content.ContextCompat
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.util.CellReference
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import androidx.activity.result.contract.ActivityResultContracts
import android.net.Uri
import java.io.File
import java.io.FileOutputStream
import java.text.SimpleDateFormat
import androidx.core.content.FileProvider
import java.io.IOException
import android.view.ViewGroup
import org.apache.poi.ss.usermodel.ClientAnchor
import org.apache.poi.ss.usermodel.Workbook
import java.util.*

class AtalayaActivity : AppCompatActivity() {

    // Declaración de variables
    private lateinit var editTextOT: EditText
    private lateinit var editTextFecha: EditText
    private lateinit var editTextHora: EditText
    private lateinit var editTextEjecuto: EditText
    private lateinit var btnGuardar: Button
    private lateinit var editObservaciones: EditText
    private lateinit var radioGroupAseo: RadioGroup
    private lateinit var radioGroupConexionado: RadioGroup
    private lateinit var radioGroupAlarmas: RadioGroup
    private lateinit var imageViewFirma: ImageView
    private var imageUriFirma: Uri? = null
    private lateinit var btnFirmar: Button
    private val getContentFirma =
        registerForActivityResult(ActivityResultContracts.GetContent()) { uri: Uri? ->
            uri?.let {
                imageUriFirma = it
                imageViewFirma.setImageURI(it)
            }
        }


    private val excelFileName = "Atalaya.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101


    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.Spinner_estadoFisicoR,
        R.id.Spinner_estadoFisicoS,
        R.id.Spinner_estadoFisicoT,
        R.id.Spinner_conEntradaR,
        R.id.Spinner_conEntradaS,
        R.id.Spinner_conEntradaT,
        R.id.Spinner_conSalidaR,
        R.id.Spinner_conSalidaS,
        R.id.Spinner_conSalidaT,
        R.id.Spinner_conductoresR,
        R.id.Spinner_conductoresS,
        R.id.Spinner_conductoresT,
        R.id.Spinner_conexionR,
        R.id.Spinner_conexionS,
        R.id.Spinner_conexionT,
        R.id.Spinner_estadoFisicoR2,
        R.id.Spinner_estadoFisicoS2,
        R.id.Spinner_estadoFisicoT2,
        R.id.Spinner_conEntradaR2,
        R.id.Spinner_conEntradaS2,
        R.id.Spinner_conEntradaT2,
        R.id.Spinner_conSalidaR2,
        R.id.Spinner_conSalidaS2,
        R.id.Spinner_conSalidaT2,
        R.id.Spinner_conductoresR2,
        R.id.Spinner_conductoresS2,
        R.id.Spinner_conductoresT2,
        R.id.Spinner_conexionR2,
        R.id.Spinner_conexionS2,
        R.id.Spinner_conexionT2,
        R.id.Spinner_estadoFisicoR3,
        R.id.Spinner_estadoFisicoS3,
        R.id.Spinner_estadoFisicoT3,
        R.id.Spinner_conEntradaR3,
        R.id.Spinner_conEntradaS3,
        R.id.Spinner_conEntradaT3,
        R.id.Spinner_conSalidaR3,
        R.id.Spinner_conSalidaS3,
        R.id.Spinner_conSalidaT3,
        R.id.Spinner_conductoresR3,
        R.id.Spinner_conductoresS3,
        R.id.Spinner_conductoresT3,
        R.id.Spinner_conexionR3,
        R.id.Spinner_conexionS3,
        R.id.Spinner_conexionT3,
        R.id.spinner_estadoFisicoTanque_IT84,
        R.id.spinner_estadoFisicoGabinete_IT84,
        R.id.spinner_breakers_IT84,
        R.id.spinner_display_IT84,
        R.id.spinner_aseoGabinete_IT84,
        R.id.spinner_opRemota_IT84,
        R.id.spinner_pruebaAC_IT84,
        R.id.spinner_pruebaDC_IT84,
        R.id.spinner_estadoFisicoEquipo_ST84,
        R.id.spinner_conexionesEntrada_ST84,
        R.id.spinner_conexionadoSalida_ST84,
        R.id.spinner_conductoresPuestaTierra_ST84,
        R.id.spinner_conexionesPuestaTierra_ST84,
        R.id.spinner_gabDeControl_ST84,
        R.id.spinner_accionamiento_ST84,
        R.id.spinner_transformador_faseR_alta,
        R.id.spinner_transformador_faseR_baja,
        R.id.spinner_transformador_faseS_alta,
        R.id.spinner_transformador_faseS_baja,
        R.id.spinner_transformador_faseT_alta,
        R.id.spinner_transformador_faseT_baja,
        R.id.spinner_silicaGel,
        R.id.spinner_estadoFisicoTanque_IT85,
        R.id.spinner_estadoFisicoGabinete_IT85,
        R.id.spinner_breakers_IT85,
        R.id.spinner_display_IT85,
        R.id.spinner_aseoGabinete_IT85,
        R.id.spinner_opRemota_IT85,
        R.id.spinner_pruebaAC_IT85,
        R.id.spinner_pruebaDC_IT85,
        R.id.spinner_estado_fisico_equipo_13_8,
        R.id.spinner_conexiones_entrada_13_8,
        R.id.spinner_conexionado_salida_13_8,
        R.id.spinner_conductores_tierra_13_8,
        R.id.spinner_conexiones_tierra_13_8,
        R.id.spinner_estado_fisico_equipo_13_8_2,
        R.id.spinner_conexiones_entrada_13_8_2,
        R.id.spinner_conexionado_salida_13_8_2,
        R.id.spinner_conductores_tierra_13_8_2,
        R.id.spinner_conexiones_tierra_13_8_2,
        R.id.spinner_estado_fisico_tanque_C_86,
        R.id.spinner_estado_fisico_gabinete_C_86,
        R.id.spinner_breakers_C_86,
        R.id.spinner_display_C_86,
        R.id.spinner_aseo_gabinete_C_86,
        R.id.spinner_op_remota_C_86,
        R.id.spinner_prueba_ac_C_86,
        R.id.spinner_prueba_dc_C_86,
        R.id.spinner_estado_fisico_tanque_C_87,
        R.id.spinner_estado_fisico_gabinete_C_87,
        R.id.spinner_breakers_C_87,
        R.id.spinner_display_C_87,
        R.id.spinner_aseo_gabinete_C_87,
        R.id.spinner_op_remota_C_87,
        R.id.spinner_prueba_ac_C_87,
        R.id.spinner_prueba_dc_C_87,
        R.id.spinner_estado_fisico_tanque_C_88,
        R.id.spinner_estado_fisico_gabinete_C_88,
        R.id.spinner_breakers_C_88,
        R.id.spinner_display_C_88,
        R.id.spinner_aseo_gabinete_C_88,
        R.id.spinner_op_remota_C_88,
        R.id.spinner_prueba_ac_C_88,
        R.id.spinner_prueba_dc_C_88,
        R.id.spinner_estado_inversores_SFV,
        R.id.spinner_breakers_dc_SFV,
        R.id.spinner_breakers_ac_SFV,
        R.id.spinner_leds_operacion_SFV,
        R.id.spinner_limpieza_gabinete_SFV,
        R.id.spinner_sist_tierra_SFV,
        R.id.spinner_paneles_solares_SFV,
        R.id.spinner_estado_estructura_SFV,
        R.id.spinner_baterias_respaldo_SFV,
        R.id.spinner_estado_gabinete_SFV,
        R.id.spinner_voltaje_baterias_SFV,
        R.id.spinner_voltaje_paneles_SFV,


        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "K5",
        R.id.editFecha to "AS5",
        R.id.editHora to "BF5",
        R.id.editEjecuto to "K6",
        R.id.editObservaciones to "B22",
        R.id.editText_noManiobras_IT84 to "P37",
        R.id.editObservaciones2 to "AP27",
        R.id.editText_temperaturas_aceite to "Q41",
        R.id.editText_temperaturas_devanados to "W41",
        R.id.editText_posicionConmutador to "AM41",
        R.id.editObservaciones3 to "Q44",
        R.id.editText_noManiobras_IT85 to "P60",
        R.id.editObservaciones4 to "U58",
        R.id.edittext_no_maniobras_C_86 to "P75",
        R.id.edittext_no_maniobras_C_87 to "AK75",
        R.id.edittext_no_maniobras_C_88 to "BF75",
        R.id.editObservaciones5 to "B85",
        R.id.editObservaciones6 to "AG85",
        R.id.editObservaciones7 to "AG89",
        R.id.editObservaciones8 to "AG105",
        R.id.editcargo to "H118",
        R.id.imageViewFirma to "J114",
        R.id.radioCuba20 to "AX46",
        R.id.radioCuba25 to "AX44",
        R.id.radioCuba80 to "AX42",
        R.id.radioOLTC20 to "BH46",
        R.id.radioOLTC25 to "BH44",
        R.id.radioOLTC80 to "BH42",
        R.id.radio_iluminacion_optimo to "V79",
        R.id.radio_iluminacion_regular to "AE79",
        R.id.radio_aseo_optimo to "V80",
        R.id.radio_aseo_regular to "AE80",
        R.id.radio_estado_equipos_optimo to "V81",
        R.id.radio_estado_equipos_regular to "AE81",
        R.id.radio_ups_optimo to "V82",
        R.id.radio_ups_regular to "AE82",
        R.id.radio_breakers_baja_tension_optimo to "V83",
        R.id.radio_breakers_baja_tension_regular to "AE83",
        R.id.radio_aseo_calidad_potencia_optimo to "BA79",
        R.id.radio_aseo_calidad_potencia_regular to "BI79",
        R.id.radio_iluminacion_calidad_potencia_optimo to "BA80",
        R.id.radio_iluminacion_calidad_potencia_regular to "BI80",
        R.id.radio_leds_operacion_calidad_potencia_optimo to "BA81",
        R.id.radio_leds_operacion_calidad_potencia_regular to "BI81",
        R.id.radio_conexiones_calidad_potencia_optimo to "BA82",
        R.id.radio_conexiones_calidad_potencia_regular to "BI82",
        R.id.radio_estado_gabinete_calidad_potencia_optimo to "BA83",
        R.id.radio_estado_gabinete_calidad_potencia_regular to "BI83",
        R.id.radio_iluminacion_general_optimo to "Q90",
        R.id.radio_iluminacion_general_mal_est to "AA90",
        R.id.radio_aseo_general_optimo to "Q91",
        R.id.radio_aseo_general_mal_est to "AA91",
        R.id.radio_maleza_general_optimo to "Q92",
        R.id.radio_maleza_general_mal_est to "AA92",
        R.id.radio_encerramiento_general_optimo to "Q93",
        R.id.radio_encerramiento_general_mal_est to "AA93",
        R.id.radio_luminarias_general_optimo to "Q94",
        R.id.radio_luminarias_general_mal_est to "AA94",
        R.id.radio_tapas_carcamos_general_optimo to "Q95",
        R.id.radio_tapas_carcamos_general_mal_est to "AA95",
        R.id.radio_extintores_general_optimo to "Q96",
        R.id.radio_extintores_general_mal_est to "AA96",
        R.id.radio_ahuyentador_avifauna_general_optimo to "Q97",
        R.id.radio_ahuyentador_avifauna_general_mal_est to "AA97",
        R.id.radio_estado_bases_general_optimo to "Q98",
        R.id.radio_estado_bases_general_mal_est to "AA98",
        R.id.radio_motobomba_general_optimo to "Q99",
        R.id.radio_motobomba_general_mal_est to "AA99",
        R.id.radio_trafo_serv_aux_general_optimo to "Q100",
        R.id.radio_trafo_serv_aux_general_mal_est to "AA100",
        R.id.radio_voltaje_serv_aux_general_optimo to "Q101",
        R.id.radio_voltaje_serv_aux_general_mal_est to "AA101",
        R.id.radio_corriente_serv_aux_general_optimo to "Q102",
        R.id.radio_corriente_serv_aux_general_mal_est to "AA102",

        // Spinners
        R.id.Spinner_estadoFisicoR to "M16",
        R.id.Spinner_estadoFisicoS to "P16",
        R.id.Spinner_estadoFisicoT to "S16",
        R.id.Spinner_conEntradaR to "M17",
        R.id.Spinner_conEntradaS to "P17",
        R.id.Spinner_conEntradaT to "S17",
        R.id.Spinner_conSalidaR to "M18",
        R.id.Spinner_conSalidaS to "P18",
        R.id.Spinner_conSalidaT to "S18",
        R.id.Spinner_conductoresR to "M19",
        R.id.Spinner_conductoresS to "P19",
        R.id.Spinner_conductoresT to "S19",
        R.id.Spinner_conexionR to "M20",
        R.id.Spinner_conexionS to "P20",
        R.id.Spinner_conexionT to "S20",
        R.id.Spinner_estadoFisicoR2 to "AG16",
        R.id.Spinner_estadoFisicoS2 to "AJ16",
        R.id.Spinner_estadoFisicoT2 to "AM16",
        R.id.Spinner_conEntradaR2 to "AG17",
        R.id.Spinner_conEntradaS2 to "AJ17",
        R.id.Spinner_conEntradaT2 to "AM17",
        R.id.Spinner_conSalidaR2 to "AG18",
        R.id.Spinner_conSalidaS2 to "AJ18",
        R.id.Spinner_conSalidaT2 to "AM18",
        R.id.Spinner_conductoresR2 to "AG19",
        R.id.Spinner_conductoresS2 to "AJ19",
        R.id.Spinner_conductoresT2 to "AM19",
        R.id.Spinner_conexionR2 to "AG20",
        R.id.Spinner_conexionS2 to "AJ20",
        R.id.Spinner_conexionT2 to "AM20",
        R.id.Spinner_estadoFisicoR3 to "BB16",
        R.id.Spinner_estadoFisicoS3 to "BE16",
        R.id.Spinner_estadoFisicoT3 to "BH16",
        R.id.Spinner_conEntradaR3 to "BB17",
        R.id.Spinner_conEntradaS3 to "BE17",
        R.id.Spinner_conEntradaT3 to "BH17",
        R.id.Spinner_conSalidaR3 to "BB18",
        R.id.Spinner_conSalidaS3 to "BE18",
        R.id.Spinner_conSalidaT3 to "BH18",
        R.id.Spinner_conductoresR3 to "BB19",
        R.id.Spinner_conductoresS3 to "BE19",
        R.id.Spinner_conductoresT3 to "BH19",
        R.id.Spinner_conexionR3 to "BB20",
        R.id.Spinner_conexionS3 to "BE20",
        R.id.Spinner_conexionT3 to "BH20",
        R.id.spinner_estadoFisicoTanque_IT84 to "P29",
        R.id.spinner_estadoFisicoGabinete_IT84 to "P30",
        R.id.spinner_breakers_IT84 to "P31",
        R.id.spinner_display_IT84 to "P32",
        R.id.spinner_aseoGabinete_IT84 to "P33",
        R.id.spinner_opRemota_IT84 to "P34",
        R.id.spinner_pruebaAC_IT84 to "P35",
        R.id.spinner_pruebaDC_IT84 to "P36",
        R.id.spinner_estadoFisicoEquipo_ST84 to "AK29",
        R.id.spinner_conexionesEntrada_ST84 to "AK30",
        R.id.spinner_conexionadoSalida_ST84 to "AK31",
        R.id.spinner_conductoresPuestaTierra_ST84 to "AK32",
        R.id.spinner_conexionesPuestaTierra_ST84 to "AK33",
        R.id.spinner_gabDeControl_ST84 to "AK34",
        R.id.spinner_accionamiento_ST84 to "AK35",
        R.id.spinner_transformador_faseR_alta to "G45",
        R.id.spinner_transformador_faseR_baja to "K45",
        R.id.spinner_transformador_faseS_alta to "G46",
        R.id.spinner_transformador_faseS_baja to "K46",
        R.id.spinner_transformador_faseT_alta to "G47",
        R.id.spinner_transformador_faseT_baja to "K47",
        R.id.spinner_silicaGel to "AB41",
        R.id.spinner_estadoFisicoTanque_IT85 to "P52",
        R.id.spinner_estadoFisicoGabinete_IT85 to "P53",
        R.id.spinner_breakers_IT85 to "P54",
        R.id.spinner_display_IT85 to "P55",
        R.id.spinner_aseoGabinete_IT85 to "P56",
        R.id.spinner_opRemota_IT85 to "P57",
        R.id.spinner_pruebaAC_IT85 to "P58",
        R.id.spinner_pruebaDC_IT85 to "P59",
        R.id.spinner_estado_fisico_equipo_13_8 to "AK52",
        R.id.spinner_conexiones_entrada_13_8 to "AK53",
        R.id.spinner_conexionado_salida_13_8 to "AK54",
        R.id.spinner_conductores_tierra_13_8 to "AK55",
        R.id.spinner_conexiones_tierra_13_8 to "AK56",
        R.id.spinner_estado_fisico_equipo_13_8_2 to "BF52",
        R.id.spinner_conexiones_entrada_13_8_2 to "BF53",
        R.id.spinner_conexionado_salida_13_8_2 to "BF54",
        R.id.spinner_conductores_tierra_13_8_2 to "BF55",
        R.id.spinner_conexiones_tierra_13_8_2 to "BF56",
        R.id.spinner_estado_fisico_tanque_C_86 to "P67",
        R.id.spinner_estado_fisico_gabinete_C_86 to "P68",
        R.id.spinner_breakers_C_86 to "P69",
        R.id.spinner_display_C_86 to "P70",
        R.id.spinner_aseo_gabinete_C_86 to "P71",
        R.id.spinner_op_remota_C_86 to "P72",
        R.id.spinner_prueba_ac_C_86 to "P73",
        R.id.spinner_prueba_dc_C_86 to "P74",
        R.id.spinner_estado_fisico_tanque_C_87 to "AK67",
        R.id.spinner_estado_fisico_gabinete_C_87 to "AK68",
        R.id.spinner_breakers_C_87 to "AK69",
        R.id.spinner_display_C_87 to "AK70",
        R.id.spinner_aseo_gabinete_C_87 to "AK71",
        R.id.spinner_op_remota_C_87 to "AK72",
        R.id.spinner_prueba_ac_C_87 to "AK73",
        R.id.spinner_prueba_dc_C_87 to "AK74",
        R.id.spinner_estado_fisico_tanque_C_88 to "BF67",
        R.id.spinner_estado_fisico_gabinete_C_88 to "BF68",
        R.id.spinner_breakers_C_88 to "BF69",
        R.id.spinner_display_C_88 to "BF70",
        R.id.spinner_aseo_gabinete_C_88 to "BF71",
        R.id.spinner_op_remota_C_88 to "BF72",
        R.id.spinner_prueba_ac_C_88 to "BF73",
        R.id.spinner_prueba_dc_C_88 to "BF74",
        R.id.spinner_estado_inversores_SFV to "L107",
        R.id.spinner_breakers_dc_SFV to "L108",
        R.id.spinner_breakers_ac_SFV to "L109",
        R.id.spinner_leds_operacion_SFV to "L110",
        R.id.spinner_limpieza_gabinete_SFV to "L111",
        R.id.spinner_sist_tierra_SFV to "L112",
        R.id.spinner_paneles_solares_SFV to "AA107",
        R.id.spinner_estado_estructura_SFV to "AA108",
        R.id.spinner_baterias_respaldo_SFV to "AA109",
        R.id.spinner_estado_gabinete_SFV to "AA110",
        R.id.spinner_voltaje_baterias_SFV to "AA111",
        R.id.spinner_voltaje_paneles_SFV to "AA112",

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.atalaya)

        initViews()
        setupSpinners()
        setupListeners()
        cargarDatosDesdeExcel()
    }

    private fun initViews() {
        editTextOT = findViewById(R.id.editNumeroOT)
        editTextFecha = findViewById(R.id.editFecha)
        editTextHora = findViewById(R.id.editHora)
        editTextEjecuto = findViewById(R.id.editEjecuto)
        btnGuardar = findViewById(R.id.btnGuardar)
        editObservaciones = findViewById(R.id.editObservaciones)
        btnFirmar = findViewById(R.id.btnFirmar)
        imageViewFirma = findViewById(R.id.imageViewFirma)


        // Prevenir entrada manual en campos de fecha y hora
        editTextFecha.keyListener = null
        editTextHora.keyListener = null
    }

    private fun setupSpinners() {
        val adapter = object : ArrayAdapter<String>(
            this,
            android.R.layout.simple_spinner_item,
            spinnerOptions
        ) {
            override fun getView(position: Int, convertView: View?, parent: ViewGroup): View {
                // Vista cuando el spinner está cerrado
                val view = super.getView(position, convertView, parent).apply {
                    // Fondo blanco para el spinner cerrado
                    setBackgroundColor(Color.WHITE)
                }
                (view as? TextView)?.apply {
                    // Texto negro para el spinner cerrado
                    setTextColor(Color.BLACK)
                    // Opcional: ajustar tamaño y estilo del texto
                    textSize = 16f
                    setPadding(16, 16, 16, 16) // Padding para mejor visualización
                }
                return view
            }

            override fun getDropDownView(
                position: Int,
                convertView: View?,
                parent: ViewGroup
            ): View {
                // Vista para los elementos del dropdown
                val view = super.getDropDownView(position, convertView, parent).apply {
                    // Fondo blanco para los elementos del dropdown
                    setBackgroundColor(Color.WHITE)
                }
                (view as? TextView)?.apply {
                    // Texto negro para los elementos del dropdown
                    setTextColor(Color.BLACK)
                    // Opcional: ajustar tamaño y estilo del texto
                    textSize = 16f
                    setPadding(
                        32,
                        16,
                        16,
                        16
                    ) // Más padding a la izquierda para mejor visualización
                }
                return view
            }
        }

        // Estilo para el dropdown
        adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)

        // Aplicar a todos los spinners
        spinnerIds.forEach { spinnerId ->
            findViewById<Spinner>(spinnerId).apply {
                this.adapter = adapter
                // Fondo blanco para el spinner (vista principal)
                setBackgroundColor(Color.WHITE)
            }
        }
    }


    private fun setupListeners() {
        editTextFecha.setOnClickListener { showDatePickerDialog() }
        editTextHora.setOnClickListener { showTimePickerDialog() }
        btnFirmar.setOnClickListener {
            getContentFirma.launch("image/*")
        }


        btnGuardar.setOnClickListener {
            if (validateInputs()) {
                if (checkStoragePermission()) {
                    guardarEnExcel()
                }
            }
        }
    }


    private fun validateInputs(): Boolean {
        if (editTextOT.text.toString().trim().isEmpty()) {
            showError("Ingresa un número de OT")
            return false
        }
        if (editTextFecha.text.toString().trim().isEmpty()) {
            showError("Selecciona una fecha")
            return false
        }
        if (editTextHora.text.toString().trim().isEmpty()) {
            showError("Selecciona una hora")
            return false
        }
        if (editTextEjecuto.text.toString().trim().isEmpty()) {
            showError("Ingresa quien ejecutó")
            return false
        }
        return true
    }

    private fun showDatePickerDialog() {
        val c = Calendar.getInstance()
        DatePickerDialog(
            this,
            { _, year, monthOfYear, dayOfMonth ->
                editTextFecha.setText(
                    String.format(
                        "%02d/%02d/%04d",
                        dayOfMonth,
                        monthOfYear + 1,
                        year
                    )
                )
            },
            c.get(Calendar.YEAR), c.get(Calendar.MONTH), c.get(Calendar.DAY_OF_MONTH)
        ).show()
    }

    private fun showTimePickerDialog() {
        val c = Calendar.getInstance()
        TimePickerDialog(
            this,
            { _, hourOfDay, minute ->
                val amPm = if (hourOfDay < 12) "AM" else "PM"
                val hourFormatted = if (hourOfDay % 12 == 0) 12 else hourOfDay % 12
                editTextHora.setText(String.format("%02d:%02d %s", hourFormatted, minute, amPm))
            },
            c.get(Calendar.HOUR_OF_DAY), c.get(Calendar.MINUTE), false
        ).show()
    }


// Similar para los RadioGroup de Conexionado y Alarmas

    private fun checkStoragePermission(): Boolean {
        return if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
            true
        } else {
            if (ContextCompat.checkSelfPermission(
                    this, Manifest.permission.WRITE_EXTERNAL_STORAGE
                ) != PackageManager.PERMISSION_GRANTED
            ) {
                ActivityCompat.requestPermissions(
                    this,
                    arrayOf(Manifest.permission.WRITE_EXTERNAL_STORAGE),
                    REQUEST_CODE_WRITE_EXTERNAL_STORAGE
                )
                false
            } else {
                true
            }
        }
    }

    override fun onRequestPermissionsResult(
        requestCode: Int,
        permissions: Array<out String>,
        grantResults: IntArray
    ) {
        super.onRequestPermissionsResult(requestCode, permissions, grantResults)
        if (requestCode == REQUEST_CODE_WRITE_EXTERNAL_STORAGE) {
            if (grantResults.isNotEmpty() && grantResults[0] == PackageManager.PERMISSION_GRANTED) {
                if (validateInputs()) {
                    guardarEnExcel()
                }
            } else {
                showError("Permiso de almacenamiento requerido")
            }
        }
    }

    private fun cargarDatosDesdeExcel() {
        try {
            assets.open(excelFileName).use { inputStream ->
                val workbook = XSSFWorkbook(inputStream)
                val sheet = workbook.getSheetAt(0)

                cellMapping.forEach { (viewId, cellRef) ->
                    try {
                        val cell = CellReference(cellRef)
                        val row = sheet.getRow(cell.row) ?: return@forEach
                        val excelCell = row.getCell(cell.col.toInt()) ?: return@forEach

                        val cellValue = when {
                            excelCell.cellType == CellType.STRING -> excelCell.stringCellValue
                            excelCell.cellType == CellType.NUMERIC -> excelCell.numericCellValue.toString()
                            else -> ""
                        }

                        when (viewId) {
                            in spinnerIds -> {
                                val spinner = findViewById<Spinner>(viewId)
                                val position = spinnerOptions.indexOfFirst { it == cellValue }
                                if (position >= 0) spinner.setSelection(position)
                            }

                            else -> {
                                val editText = findViewById<EditText>(viewId)
                                editText.setText(cellValue)
                            }

                        }
                    } catch (e: Exception) {
                        e.printStackTrace()
                    }
                }

                workbook.close()
            }
        } catch (e: Exception) {
            // No mostrar error si el archivo no existe aún
        }
    }

    private fun guardarEnExcel() {
        try {
            // 1. Verificar si el archivo existe en assets
            if (!assets.list("")?.contains(excelFileName)!!) {
                showError("Archivo Excel no encontrado en assets")
                return
            }

            // 2. Crear workbook desde assets
            val workbook = assets.open(excelFileName).use { XSSFWorkbook(it) }
            val sheet = workbook.getSheetAt(0) ?: throw Exception("Hoja no encontrada")

            // 3. Guardar datos principales en Excel
            cellMapping.forEach { (viewId, cellRef) ->
                try {
                    val ref = CellReference(cellRef)
                    val row = sheet.getRow(ref.row) ?: sheet.createRow(ref.row)
                    val cell = row.getCell(ref.col.toInt()) ?: row.createCell(ref.col.toInt())

                    when (viewId) {
                        R.id.editNumeroOT,
                        R.id.editFecha,
                        R.id.editHora,
                        R.id.editEjecuto,
                        R.id.editObservaciones,
                        R.id.editText_noManiobras_IT84,
                        R.id.editObservaciones2,
                        R.id.editText_temperaturas_aceite,
                        R.id.editText_temperaturas_devanados,
                        R.id.editText_posicionConmutador,
                        R.id.editObservaciones3,
                        R.id.editText_noManiobras_IT85,
                        R.id.editObservaciones4,
                        R.id.edittext_no_maniobras_C_86,
                        R.id.edittext_no_maniobras_C_87,
                        R.id.edittext_no_maniobras_C_88,
                        R.id.editObservaciones5,
                        R.id.editObservaciones6,
                        R.id.editObservaciones7,
                        R.id.editObservaciones8,
                        R.id.editcargo, -> {
                            val editText = findViewById<EditText>(viewId)
                            cell.setCellValue(editText.text.toString())
                        }

                        in spinnerIds -> {
                            val spinner = findViewById<Spinner>(viewId)
                            cell.setCellValue(spinner.selectedItem.toString())
                        }

                        R.id.imageViewFirma -> {
                            if (imageUriFirma != null) {
                                try {
                                    val inputStream =
                                        contentResolver.openInputStream(imageUriFirma!!)
                                    val bytes = inputStream?.readBytes()
                                    inputStream?.close()

                                    if (bytes != null) {
                                        // Guarda texto para referencia
                                        cell.setCellValue("")

                                        // Inserta imagen
                                        val pictureIdx =
                                            workbook.addPicture(bytes, Workbook.PICTURE_TYPE_PNG)
                                        val creationHelper = workbook.creationHelper
                                        val drawing = sheet.createDrawingPatriarch()

                                        val anchor = creationHelper.createClientAnchor()
                                        anchor.setCol1(cell.columnIndex)
                                        anchor.setRow1(cell.rowIndex)
                                        anchor.setCol2(cell.columnIndex + 15)
                                        anchor.setRow2(cell.rowIndex + 3)
                                        anchor.anchorType = ClientAnchor.AnchorType.MOVE_AND_RESIZE

                                        drawing.createPicture(anchor, pictureIdx)
                                    }
                                } catch (e: Exception) {
                                    e.printStackTrace()
                                }
                            }
                        }


                        R.id.radioCuba20,
                        R.id.radioCuba25,
                        R.id.radioCuba80,
                        R.id.radioOLTC20,
                        R.id.radioOLTC25,
                        R.id.radioOLTC80,
                        R.id.radio_iluminacion_optimo,
                        R.id.radio_iluminacion_regular,
                        R.id.radio_aseo_optimo,
                        R.id.radio_aseo_regular,
                        R.id.radio_estado_equipos_optimo,
                        R.id.radio_estado_equipos_regular,
                        R.id.radio_ups_optimo,
                        R.id.radio_ups_regular,
                        R.id.radio_breakers_baja_tension_optimo,
                        R.id.radio_breakers_baja_tension_regular,
                        R.id.radio_aseo_calidad_potencia_optimo,
                        R.id.radio_aseo_calidad_potencia_regular,
                        R.id.radio_iluminacion_calidad_potencia_optimo,
                        R.id.radio_iluminacion_calidad_potencia_regular,
                        R.id.radio_leds_operacion_calidad_potencia_optimo,
                        R.id.radio_leds_operacion_calidad_potencia_regular,
                        R.id.radio_conexiones_calidad_potencia_optimo,
                        R.id.radio_conexiones_calidad_potencia_regular,
                        R.id.radio_estado_gabinete_calidad_potencia_optimo,
                        R.id.radio_estado_gabinete_calidad_potencia_regular,
                        R.id.radio_iluminacion_general_optimo,
                        R.id.radio_iluminacion_general_mal_est,
                        R.id.radio_aseo_general_optimo,
                        R.id.radio_aseo_general_mal_est,
                        R.id.radio_maleza_general_optimo,
                        R.id.radio_maleza_general_mal_est,
                        R.id.radio_encerramiento_general_optimo,
                        R.id.radio_encerramiento_general_mal_est,
                        R.id.radio_luminarias_general_optimo,
                        R.id.radio_luminarias_general_mal_est,
                        R.id.radio_tapas_carcamos_general_optimo,
                        R.id.radio_tapas_carcamos_general_mal_est,
                        R.id.radio_extintores_general_optimo,
                        R.id.radio_extintores_general_mal_est,
                        R.id.radio_ahuyentador_avifauna_general_optimo,
                        R.id.radio_ahuyentador_avifauna_general_mal_est,
                        R.id.radio_estado_bases_general_optimo,
                        R.id.radio_estado_bases_general_mal_est,
                        R.id.radio_motobomba_general_optimo,
                        R.id.radio_motobomba_general_mal_est,
                        R.id.radio_trafo_serv_aux_general_optimo,
                        R.id.radio_trafo_serv_aux_general_mal_est,
                        R.id.radio_voltaje_serv_aux_general_optimo,
                        R.id.radio_voltaje_serv_aux_general_mal_est,
                        R.id.radio_corriente_serv_aux_general_optimo,
                        R.id.radio_corriente_serv_aux_general_mal_est, -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


//            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
//            val cellOTExtra = CellReference("I58")
//            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
//            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())
//
//            val cellFechaExtra = CellReference("AP58")
//            val rowFechaExtra =
//                sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
//            rowFechaExtra.createCell(cellFechaExtra.col.toInt())
//                .setCellValue(editTextFecha.text.toString())
//
            val cellEjecutoExtra = CellReference("H117")
            val rowEjecutoExtra =
                sheet.getRow(cellEjecutoExtra.row) ?: sheet.createRow(cellEjecutoExtra.row)
            rowEjecutoExtra.createCell(cellEjecutoExtra.col.toInt())
                .setCellValue(editTextEjecuto.text.toString())

            // 4. Guardar el archivo
            guardarArchivoExcel(workbook)


        } catch (e: Exception) {
            showError("Error: ${e.localizedMessage}")
            e.printStackTrace()
        }
    }


    private fun guardarArchivoExcel(workbook: XSSFWorkbook) {
        try {
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                saveWithMediaStore(workbook)
            } else {
                saveWithFileApi(workbook)
            }
            workbook.close()
            showSuccess("Archivo guardado en Descargas")
        } catch (e: Exception) {
            throw Exception("Error al guardar archivo: ${e.localizedMessage}")
        }
    }

    private fun saveWithMediaStore(workbook: XSSFWorkbook) {
        try {
            val contentResolver = contentResolver


            // Crear nuevo archivo
            val contentValues = ContentValues().apply {
                put(MediaStore.MediaColumns.DISPLAY_NAME, excelFileName)
                put(
                    MediaStore.MediaColumns.MIME_TYPE,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS)
            }

            contentResolver.insert(MediaStore.Files.getContentUri("external"), contentValues)
                ?.let { uri ->
                    contentResolver.openOutputStream(uri)?.use { outputStream ->
                        workbook.write(outputStream)
                    }
                } ?: throw Exception("No se pudo crear el archivo")
        } catch (e: Exception) {
            throw Exception("Error MediaStore: ${e.localizedMessage}")
        }
    }

    private fun saveWithFileApi(workbook: XSSFWorkbook) {
        try {
            val downloadsDir =
                Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS)
            val excelFile = File(downloadsDir, excelFileName)

            // Eliminar archivo existente si hay
            if (excelFile.exists() && !excelFile.delete()) {
                throw Exception("No se pudo eliminar el archivo existente")
            }

            // Crear nuevo archivo
            FileOutputStream(excelFile).use { outputStream ->
                workbook.write(outputStream)
            }
        } catch (e: Exception) {
            throw Exception("Error File API: ${e.localizedMessage}")
        }
    }

    private fun showSuccess(message: String) {
        Toast.makeText(this, message, Toast.LENGTH_LONG).show()
    }

    private fun showError(message: String) {
        Toast.makeText(this, message, Toast.LENGTH_LONG).show()
    }


    override fun onBackPressed() {
        android.app.AlertDialog.Builder(this).apply {
            setTitle("¿Deseas regresar?")
            setMessage("Si no has guardado, se perderán los datos")
            setPositiveButton("Sí") { _, _ -> finish() }
            setNegativeButton("No") { dialog, _ -> dialog.dismiss() }
            show()
        }
    }
}