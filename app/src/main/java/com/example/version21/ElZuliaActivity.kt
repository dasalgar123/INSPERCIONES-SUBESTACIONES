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

class ElZuliaActivity : AppCompatActivity() {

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


    private val excelFileName = "Zulia.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101


    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerEstadoTanque,
        R.id.spinnerEstadoGabinete,
        R.id.spinnerBreakers,
        R.id.spinnerDisplay,
        R.id.spinnerAseoGabinete,
        R.id.spinnerOpRemota,
        R.id.spinnerPruebaAC,
        R.id.spinnerPruebaDC,
        R.id.spinnerEstadoFisicoEquipoR,
        R.id.spinnerEstadoFisicoEquipoS,
        R.id.spinnerEstadoFisicoEquipoT,
        R.id.spinnerConexionesEntradaR,
        R.id.spinnerConexionesEntradaS,
        R.id.spinnerConexionesEntradaT,
        R.id.spinnerConexionadoSalidaR,
        R.id.spinnerConexionadoSalidaS,
        R.id.spinnerConexionadoSalidaT,
        R.id.spinnerConductoresPuestaTierraR,
        R.id.spinnerConductoresPuestaTierraS,
        R.id.spinnerConductoresPuestaTierraT,
        R.id.spinnerConexionesPuestaTierraR,
        R.id.spinnerConexionesPuestaTierraS,
        R.id.spinnerConexionesPuestaTierraT,
        R.id.spinnerEstadoFisicoEquipoR_Tension,
        R.id.spinnerEstadoFisicoEquipoS_Tension,
        R.id.spinnerEstadoFisicoEquipoT_Tension,
        R.id.spinnerConexionesEntradaR_Tension,
        R.id.spinnerConexionesEntradaS_Tension,
        R.id.spinnerConexionesEntradaT_Tension,
        R.id.spinnerConexionadoSalidaR_Tension,
        R.id.spinnerConexionadoSalidaS_Tension,
        R.id.spinnerConexionadoSalidaT_Tension,
        R.id.spinnerConductoresPuestaTierraR_Tension,
        R.id.spinnerConductoresPuestaTierraS_Tension,
        R.id.spinnerConductoresPuestaTierraT_Tension,
        R.id.spinnerConexionesPuestaTierraR_Tension,
        R.id.spinnerConexionesPuestaTierraS_Tension,
        R.id.spinnerConexionesPuestaTierraT_Tension,
        R.id.spinnerConexionesEntradaR13,
        R.id.spinnerConexionesEntradaS13,
        R.id.spinnerConexionesEntradaT13,
        R.id.spinnerConexionadoSalidaR13,
        R.id.spinnerConexionadoSalidaS13,
        R.id.spinnerConexionadoSalidaT13,
        R.id.spinnerConductoresPuestaTierraR13,
        R.id.spinnerConductoresPuestaTierraS13,
        R.id.spinnerConductoresPuestaTierraT13,
        R.id.spinnerConexionesPuestaTierraR13,
        R.id.spinnerConexionesPuestaTierraS13,
        R.id.spinnerConexionesPuestaTierraT13,
        R.id.spinnerConexionesEntradaR13Tension,
        R.id.spinnerConexionesEntradaS13Tension,
        R.id.spinnerConexionesEntradaT13Tension,
        R.id.spinnerConexionadoSalidaR13Tension,
        R.id.spinnerConexionadoSalidaS13Tension,
        R.id.spinnerConexionadoSalidaT13Tension,
        R.id.spinnerConductoresPuestaTierraR13Tension,
        R.id.spinnerConductoresPuestaTierraS13Tension,
        R.id.spinnerConductoresPuestaTierraT13Tension,
        R.id.spinnerConexionesPuestaTierraR13Tension,
        R.id.spinnerConexionesPuestaTierraS13Tension,
        R.id.spinnerConexionesPuestaTierraT13Tension,
        R.id.spinnerEstadoTanqueAlejandra,
        R.id.spinnerEstadoGabineteAlejandra,
        R.id.spinnerBreakersAlejandra,
        R.id.spinnerDisplayAlejandra,
        R.id.spinnerAseoGabineteAlejandra,
        R.id.spinnerOpRemotaAlejandra,
        R.id.spinnerPruebaACAlejandra,
        R.id.spinnerPruebaDCAlejandra,
        R.id.spinnerEstadoTanqueBorriqueros,
        R.id.spinnerEstadoGabineteBorriqueros,
        R.id.spinnerBreakersBorriqueros,
        R.id.spinnerDisplayBorriqueros,
        R.id.spinnerAseoGabineteBorriqueros,
        R.id.spinnerOpRemotaBorriqueros,
        R.id.spinnerPruebaACBorriqueros,
        R.id.spinnerPruebaDCBorriqueros,
        R.id.spinnerEstadoTanqueZulia,
        R.id.spinnerEstadoGabineteZulia,
        R.id.spinnerBreakersZulia,
        R.id.spinnerDisplayZulia,
        R.id.spinnerAseoGabineteZulia,
        R.id.spinnerOpRemotaZulia,
        R.id.spinnerPruebaACZulia,
        R.id.spinnerPruebaDCZulia,
        R.id.spinnerIluminacionInstGen,
        R.id.spinnerAseoInstGen,
        R.id.spinnerMalezaInstGen,
        R.id.spinnerEncerramientoInstGen,
        R.id.spinnerLuminariasInstGen,
        R.id.spinnerTapasCarcamosInstGen,
        R.id.spinnerExtintoresInstGen,
        R.id.spinnerAhuyentadorAvifaunaInstGen,
        R.id.spinnerEstadoBasesInstGen,
        R.id.spinnerMotobombaInstGen,
        R.id.spinnerTrafoServAuxInstGen,
        R.id.spinnerVoltajeServAuxInstGen,
        R.id.spinnerCorrienteServAuxInstGen,
        R.id.spinnerEstadoInversoresFoto,
        R.id.spinnerBreakersDCFoto,
        R.id.spinnerBreakersACFoto,
        R.id.spinnerLedsOperacionFoto,
        R.id.spinnerLimpiezaGabineteFoto,
        R.id.spinnerSistTierraFoto,
        R.id.spinnerPanelesSolaresFoto,
        R.id.spinnerEstadoEstructuraFoto,
        R.id.spinnerBateriasRespaldoFoto,
        R.id.spinnerEstadoGabineteFoto,
        R.id.spinnerVoltajeBateriasFoto,
        R.id.spinnerVoltajePanelesFoto,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "K5",
        R.id.editFecha to "AP5",
        R.id.editHora to "BC5",
        R.id.editEjecuto to "K6",
        R.id.editTextNoManiobras to "N23",
        R.id.editObservaciones to "S21",
        R.id.editAceite to "O27",
        R.id.editAT to "U27",
        R.id.editBT to "Z27",
        R.id.editColorTrafo to "AE27",
        R.id.editColorComm to "AJ27",
        R.id.editPosicion to "AO27",
        R.id.editNoMando to "AS27",
        R.id.editAltaR to "G31",
        R.id.editBajaR to "K31",
        R.id.editAltaS to "G32",
        R.id.editBajaS to "K32",
        R.id.editAltaT to "G33",
        R.id.editBajaT to "K33",
        R.id.editObservaciones2 to "O30",
        R.id.editObservaciones3 to "AS37",
        R.id.editTextNoManiobrasAlejandra to "P57",
        R.id.editTextNoManiobrasBorriqueros to "AK57",
        R.id.editTextNoManiobrasZulia to "BE57",
        R.id.editObservaciones4 to "B73",
        R.id.editObservaciones5 to "AG73",
        R.id.editObservaciones6 to "AG77",
        R.id.editObservaciones7 to "AG87",
        R.id.imageViewFirma to "I96",

        //Radio Buttons
        R.id.radioNivel20 to "AZ32",
        R.id.radioNivel25 to "AZ30",
        R.id.radioNivel80 to "AZ28",
        R.id.radioOLTC20 to "BG32",
        R.id.radioOLTC25 to "BG30",
        R.id.radioOLTC80 to "BG28",
        R.id.radioIluminacionOptimoCom to "V67",
        R.id.radioIluminacionRegularCom to "AE67",
        R.id.radioAseoOptimoCom to "V68",
        R.id.radioAseoRegularCom to "AE68",
        R.id.radioEstadoEquiposOptimoCom to "V69",
        R.id.radioEstadoEquiposRegularCom to "AE69",
        R.id.radioUpsOptimoCom to "V70",
        R.id.radioUpsRegularCom to "AE70",
        R.id.radioBreakersOptimoCom to "V71",
        R.id.radioBreakersRegularCom to "AE71",
        R.id.radioAseoOptimoGabinete to "AZ67",
        R.id.radioAseoRegularGabinete to "BH67",
        R.id.radioIluminacionOptimoGabinete to "AZ69",
        R.id.radioIluminacionRegularGabinete to "BH69",
        R.id.radioLedsOptimoGabinete to "AZ70",
        R.id.radioLedsRegularGabinete to "BH70",
        R.id.radioConexionesOptimoGabinete to "AZ71",
        R.id.radioConexionesRegularGabinete to "BH71",
        R.id.radioEstadoOptimoGabinete to "AZ72",
        R.id.radioEstadoRegularGabinete to "BH72",

        // Spinners
        R.id.spinnerEstadoTanque to "N15",
        R.id.spinnerEstadoGabinete to "N16",
        R.id.spinnerBreakers to "N17",
        R.id.spinnerDisplay to "N18",
        R.id.spinnerAseoGabinete to "N19",
        R.id.spinnerOpRemota to "N20",
        R.id.spinnerPruebaAC to "N21",
        R.id.spinnerPruebaDC to "N22",
        R.id.spinnerEstadoFisicoEquipoR to "AF15",
        R.id.spinnerEstadoFisicoEquipoS to "AI15",
        R.id.spinnerEstadoFisicoEquipoT to "AL15",
        R.id.spinnerConexionesEntradaR to "AF16",
        R.id.spinnerConexionesEntradaS to "AI16",
        R.id.spinnerConexionesEntradaT to "AL16",
        R.id.spinnerConexionadoSalidaR to "AF17",
        R.id.spinnerConexionadoSalidaS to "AI17",
        R.id.spinnerConexionadoSalidaT to "AL17",
        R.id.spinnerConductoresPuestaTierraR to "AF18",
        R.id.spinnerConductoresPuestaTierraS to "AI18",
        R.id.spinnerConductoresPuestaTierraT to "AL18",
        R.id.spinnerConexionesPuestaTierraR to "AF19",
        R.id.spinnerConexionesPuestaTierraS to "AI19",
        R.id.spinnerConexionesPuestaTierraT to "AL19",
        R.id.spinnerEstadoFisicoEquipoR_Tension to "BA15",
        R.id.spinnerEstadoFisicoEquipoS_Tension to "BD15",
        R.id.spinnerEstadoFisicoEquipoT_Tension to "BG15",
        R.id.spinnerConexionesEntradaR_Tension to "BA16",
        R.id.spinnerConexionesEntradaS_Tension to "BD16",
        R.id.spinnerConexionesEntradaT_Tension to "BG16",
        R.id.spinnerConexionadoSalidaR_Tension to "BA17",
        R.id.spinnerConexionadoSalidaS_Tension to "BD17",
        R.id.spinnerConexionadoSalidaT_Tension to "BG17",
        R.id.spinnerConductoresPuestaTierraR_Tension to "BA18",
        R.id.spinnerConductoresPuestaTierraS_Tension to "BD18",
        R.id.spinnerConductoresPuestaTierraT_Tension to "BG18",
        R.id.spinnerConexionesPuestaTierraR_Tension to "BA19",
        R.id.spinnerConexionesPuestaTierraS_Tension to "BD19",
        R.id.spinnerConexionesPuestaTierraT_Tension to "BG19",
        R.id.spinnerConexionesEntradaR13 to "O41",
        R.id.spinnerConexionesEntradaS13 to "R41",
        R.id.spinnerConexionesEntradaT13 to "U41",
        R.id.spinnerConexionadoSalidaR13 to "O42",
        R.id.spinnerConexionadoSalidaS13 to "R42",
        R.id.spinnerConexionadoSalidaT13 to "U42",
        R.id.spinnerConductoresPuestaTierraR13 to "O43",
        R.id.spinnerConductoresPuestaTierraS13 to "R43",
        R.id.spinnerConductoresPuestaTierraT13 to "U43",
        R.id.spinnerConexionesPuestaTierraR13 to "O44",
        R.id.spinnerConexionesPuestaTierraS13 to "R44",
        R.id.spinnerConexionesPuestaTierraT13 to "U44",
        R.id.spinnerConexionesEntradaR13Tension to "AK41",
        R.id.spinnerConexionesEntradaS13Tension to "AN41",
        R.id.spinnerConexionesEntradaT13Tension to "AQ41",
        R.id.spinnerConexionadoSalidaR13Tension to "AK42",
        R.id.spinnerConexionadoSalidaS13Tension to "AN42",
        R.id.spinnerConexionadoSalidaT13Tension to "AQ42",
        R.id.spinnerConductoresPuestaTierraR13Tension to "AK43",
        R.id.spinnerConductoresPuestaTierraS13Tension to "AN43",
        R.id.spinnerConductoresPuestaTierraT13Tension to "AQ43",
        R.id.spinnerConexionesPuestaTierraR13Tension to "AK44",
        R.id.spinnerConexionesPuestaTierraS13Tension to "AN44",
        R.id.spinnerConexionesPuestaTierraT13Tension to "AQ44",
        R.id.spinnerEstadoTanqueAlejandra to "P49",
        R.id.spinnerEstadoGabineteAlejandra to "P50",
        R.id.spinnerBreakersAlejandra to "P51",
        R.id.spinnerDisplayAlejandra to "P52",
        R.id.spinnerAseoGabineteAlejandra to "P53",
        R.id.spinnerOpRemotaAlejandra to "P54",
        R.id.spinnerPruebaACAlejandra to "P55",
        R.id.spinnerPruebaDCAlejandra to "P56",
        R.id.spinnerEstadoTanqueBorriqueros to "AK49",
        R.id.spinnerEstadoGabineteBorriqueros to "AK50",
        R.id.spinnerBreakersBorriqueros to "AK51",
        R.id.spinnerDisplayBorriqueros to "AK52",
        R.id.spinnerAseoGabineteBorriqueros to "AK53",
        R.id.spinnerOpRemotaBorriqueros to "AK54",
        R.id.spinnerPruebaACBorriqueros to "AK55",
        R.id.spinnerPruebaDCBorriqueros to "AK56",
        R.id.spinnerEstadoTanqueZulia to "BE49",
        R.id.spinnerEstadoGabineteZulia to "BE50",
        R.id.spinnerBreakersZulia to "BE51",
        R.id.spinnerDisplayZulia to "BE52",
        R.id.spinnerAseoGabineteZulia to "BE53",
        R.id.spinnerOpRemotaZulia to "BE54",
        R.id.spinnerPruebaACZulia to "BE55",
        R.id.spinnerPruebaDCZulia to "BE56",
        R.id.spinnerIluminacionInstGen to "L78",
        R.id.spinnerAseoInstGen to "L79",
        R.id.spinnerMalezaInstGen to "L80",
        R.id.spinnerEncerramientoInstGen to "L81",
        R.id.spinnerLuminariasInstGen to "L82",
        R.id.spinnerTapasCarcamosInstGen to "L83",
        R.id.spinnerExtintoresInstGen to "L84",
        R.id.spinnerAhuyentadorAvifaunaInstGen to "AA78",
        R.id.spinnerEstadoBasesInstGen to "AA79",
        R.id.spinnerMotobombaInstGen to "AA80",
        R.id.spinnerTrafoServAuxInstGen to "AA81",
        R.id.spinnerVoltajeServAuxInstGen to "AA82",
        R.id.spinnerCorrienteServAuxInstGen to "AA83",
        R.id.spinnerEstadoInversoresFoto to "L89",
        R.id.spinnerBreakersDCFoto to "L90",
        R.id.spinnerBreakersACFoto to "L91",
        R.id.spinnerLedsOperacionFoto to "L92",
        R.id.spinnerLimpiezaGabineteFoto to "L93",
        R.id.spinnerSistTierraFoto to "L94",
        R.id.spinnerPanelesSolaresFoto to "AA89",
        R.id.spinnerEstadoEstructuraFoto to "AA90",
        R.id.spinnerBateriasRespaldoFoto to "AA91",
        R.id.spinnerEstadoGabineteFoto to "AA92",
        R.id.spinnerVoltajeBateriasFoto to "AA93",
        R.id.spinnerVoltajePanelesFoto to "AA94",

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.zulia)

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
                        R.id.editTextNoManiobras,
                        R.id.editObservaciones,
                        R.id.editAceite,
                        R.id.editAT,
                        R.id.editBT,
                        R.id.editColorTrafo,
                        R.id.editColorComm,
                        R.id.editPosicion,
                        R.id.editNoMando,
                        R.id.editAltaR,
                        R.id.editBajaR,
                        R.id.editAltaS,
                        R.id.editBajaS,
                        R.id.editAltaT,
                        R.id.editBajaT,
                        R.id.editObservaciones2,
                        R.id.editObservaciones3,
                        R.id.editTextNoManiobrasAlejandra,
                        R.id.editTextNoManiobrasBorriqueros,
                        R.id.editTextNoManiobrasZulia,
                        R.id.editObservaciones4,
                        R.id.editObservaciones5,
                        R.id.editObservaciones6,
                        R.id.editObservaciones7, -> {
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
                                    val inputStream = contentResolver.openInputStream(imageUriFirma!!)
                                    val bytes = inputStream?.readBytes()
                                    inputStream?.close()

                                    if (bytes != null) {
                                        // Guarda texto para referencia
                                        cell.setCellValue("")

                                        // Inserta imagen
                                        val pictureIdx = workbook.addPicture(bytes, Workbook.PICTURE_TYPE_PNG)
                                        val creationHelper = workbook.creationHelper
                                        val drawing = sheet.createDrawingPatriarch()

                                        val anchor = creationHelper.createClientAnchor()
                                        anchor.setCol1(cell.columnIndex)
                                        anchor.setRow1(cell.rowIndex)
                                        anchor.setCol2(cell.columnIndex + 15)
                                        anchor.setRow2(cell.rowIndex + 2)
                                        anchor.anchorType = ClientAnchor.AnchorType.MOVE_AND_RESIZE

                                        drawing.createPicture(anchor, pictureIdx)
                                    }
                                } catch (e: Exception) {
                                    e.printStackTrace()
                                }
                            }
                        }


                        R.id.radioNivel20,
                        R.id.radioNivel25,
                        R.id.radioNivel80,
                        R.id.radioOLTC20,
                        R.id.radioOLTC25,
                        R.id.radioOLTC80,
                        R.id.radioIluminacionOptimoCom,
                        R.id.radioIluminacionRegularCom,
                        R.id.radioAseoOptimoCom,
                        R.id.radioAseoRegularCom,
                        R.id.radioEstadoEquiposOptimoCom,
                        R.id.radioEstadoEquiposRegularCom,
                        R.id.radioUpsOptimoCom,
                        R.id.radioUpsRegularCom,
                        R.id.radioBreakersOptimoCom,
                        R.id.radioBreakersRegularCom,
                        R.id.radioAseoOptimoGabinete,
                        R.id.radioAseoRegularGabinete,
                        R.id.radioIluminacionOptimoGabinete,
                        R.id.radioIluminacionRegularGabinete,
                        R.id.radioLedsOptimoGabinete,
                        R.id.radioLedsRegularGabinete,
                        R.id.radioConexionesOptimoGabinete,
                        R.id.radioConexionesRegularGabinete,
                        R.id.radioEstadoOptimoGabinete,
                        R.id.radioEstadoRegularGabinete, -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
            val cellOTExtra = CellReference("K62")
            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())

            val cellFechaExtra = CellReference("AP62")
            val rowFechaExtra =
                sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
            rowFechaExtra.createCell(cellFechaExtra.col.toInt())
                .setCellValue(editTextFecha.text.toString())

            val cellHoraExtra = CellReference("BC62")
            val rowHoraExtra =
                sheet.getRow(cellHoraExtra.row) ?: sheet.createRow(cellHoraExtra.row)
            rowHoraExtra.createCell(cellHoraExtra.col.toInt())
                .setCellValue(editTextHora.text.toString())
//
            val cellEjecutoExtra = CellReference("K63")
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