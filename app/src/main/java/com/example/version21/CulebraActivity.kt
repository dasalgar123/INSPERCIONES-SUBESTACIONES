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

class CulebraActivity : AppCompatActivity() {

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


    private val excelFileName = "Culebra.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101


    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerEstadoFisicoTanque,
        R.id.spinnerEstadoFisicoGabinete,
        R.id.spinnerBreakers,
        R.id.spinnerDisplay,
        R.id.spinnerAseoGabinete,
        R.id.spinnerOpRemota,
        R.id.spinnerPruebaAC,
        R.id.spinnerPruebaDC,
        R.id.spinnerEstadoFisicoEquipoTT,
        R.id.spinnerConexionesEntradaTT,
        R.id.spinnerConexionadoSalidaTT,
        R.id.spinnerConductoresTierraTT,
        R.id.spinnerConexionesPuestaTierraTT,
        R.id.spinnerEstadoFisicoEquipoTC,
        R.id.spinnerConexionesEntradaTC,
        R.id.spinnerConexionadoSalidaTC,
        R.id.spinnerConductoresTierraTC,
        R.id.spinnerConexionesPuestaTierraTC,
        R.id.spinnerSilicaGel,
        R.id.spinnerEstadoFisicoEquipoTC13_8,
        R.id.spinnerConexionesEntradaTC13_8,
        R.id.spinnerConexionadoSalidaTC13_8,
        R.id.spinnerConductoresTierraTC13_8,
        R.id.spinnerConexionesPuestaTierraTC13_8,
        R.id.spinnerEstadoFisicoEquipoTT13_8,
        R.id.spinnerConexionesEntradaTT13_8,
        R.id.spinnerConexionadoSalidaTT13_8,
        R.id.spinnerConductoresTierraTT13_8,
        R.id.spinnerConexionesPuestaTierraTT13_8,
        R.id.spinnerEstadoFisicoTanque2,
        R.id.spinnerEstadoFisicoGabinete2,
        R.id.spinnerBreakers2,
        R.id.spinnerDisplay2,
        R.id.spinnerAseoGabinete2,
        R.id.spinnerOpRemota2,
        R.id.spinnerPruebaAC2,
        R.id.spinnerPruebaDC2,
        R.id.spinnerEstadoFisicoTanque3,
        R.id.spinnerEstadoFisicoGabinete3,
        R.id.spinnerBreakers3,
        R.id.spinnerDisplay3,
        R.id.spinnerAseoGabinete3,
        R.id.spinnerOpRemota3,
        R.id.spinnerPruebaAC3,
        R.id.spinnerPruebaDC3,
        R.id.spinnerEstadoinversores,
        R.id.spinnerBrakerDC,
        R.id.spinnerBrakerAC,
        R.id.spinnerLedsOperaciones,
        R.id.spinnerLimpiezaGabinete,
        R.id.spinnerSisyt_tierra,
        R.id.spinnerPaneles_solares,
        R.id.spinnerEstado_Estructura,
        R.id.spinnerBaterias_respaldo,
        R.id.spinnerEstado_Gabinete,
        R.id.spinnerVoltaje_Baterias,
        R.id.spinnerVoltaje_Paneles,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "K5",
        R.id.editFecha to "AP5",
        R.id.editHora to "BD5",
        R.id.editEjecuto to "K6",
        R.id.editTextNoManiobras to "P22",
        R.id.editObservaciones to "U20",
        R.id.edit_fase_r_alta to "G30",
        R.id.edit_fase_r_baja to "K30",
        R.id.edit_fase_s_alta to "G31",
        R.id.edit_fase_s_baja to "K31",
        R.id.edit_fase_t_alta to "G32",
        R.id.edit_fase_t_baja to "K32",
        R.id.editTextAceite to "O26",
        R.id.editTextDevanado to "W26",
        R.id.editTextPosicionConmutador to "AO26",
        R.id.editObservaciones2 to "O29",
        R.id.editObservaciones3 to "AR35",
        R.id.editTextNoManiobras2 to "R54",
        R.id.editTextNoManiobras3 to "AM54",
        R.id.editObservaciones4 to "AR35",
        R.id.editObservaciones5 to "AR44",
        R.id.editObservaciones6 to "B71",
        R.id.editObservaciones7 to "AG71",
        R.id.editObservaciones8 to "AG75",
        R.id.editObservaciones9 to "AG91",
        R.id.editObservaciones10 to "B101",
        R.id.imageViewFirma to "I107",
        R.id.editRevisado to "I109",
        R.id.editCargo to "I110",
        R.id.radioCuba20 to "BA31",
        R.id.radioCuba25 to "BA29",
        R.id.radioCuba80 to "BA27",
        R.id.radioOLTC20 to "BH31",
        R.id.radioOLTC25 to "BH29",
        R.id.radioOLTC80 to "BH27",
        R.id.radioIluminacionOptimo to "U65",
        R.id.radioIluminacionRegular to "AD65",
        R.id.radioAseoOptimo to "U66",
        R.id.radioAseoRegular to "AD66",
        R.id.radioEstadoEquiposOptimo to "U67",
        R.id.radioEstadoEquiposAnormal to "AD67",
        R.id.radioReguladorOptimo to "U68",
        R.id.radioReguladorAnormal to "AD68",
        R.id.radioBreakersBajaTensionOptimo to "U69",
        R.id.radioBreakersBajaTensionAnormal to "AD69",
        R.id.radioAseoOptimoCalidadPotencia to "BA65",
        R.id.radioAseoRegularCalidadPotencia to "BI65",
        R.id.radioIluminacionOptimoCalidadPotencia to "BA66",
        R.id.radioIluminacionRegularCalidadPotencia to "BI66",
        R.id.radioLedsOperacionOptimoCalidadPotencia to "BA67",
        R.id.radioLedsOperacionRegularCalidadPotencia to "BI67",
        R.id.radioConexionesOptimoCalidadPotencia to "BA68",
        R.id.radioConexionesRegularCalidadPotencia to "BI68",
        R.id.radioEstadoGabineteOptimoCalidadPotencia to "BA69",
        R.id.radioEstadoGabineteRegularCalidadPotencia to "BI69",
        R.id.radioIluminacionOptimoInstalaciones to "U76",
        R.id.radioIluminacionMalEstadoInstalaciones to "AD76",
        R.id.radioAseoOptimoInstalaciones to "U77",
        R.id.radioAseoMalEstadoInstalaciones to "AD77",
        R.id.radioMalezaOptimoInstalaciones to "U78",
        R.id.radioMalezaMalEstadoInstalaciones to "AD78",
        R.id.radioEncerramientoOptimoInstalaciones to "U79",
        R.id.radioEncerramientoMalEstadoInstalaciones to "AD79",
        R.id.radioLuminariasOptimoInstalaciones to "U80",
        R.id.radioLuminariasMalEstadoInstalaciones to "AD80",
        R.id.radioTapasCarcamosOptimoInstalaciones to "U81",
        R.id.radioTapasCarcamosMalEstadoInstalaciones to "AD81",
        R.id.radioAhuyentadorAvifaunaOptimoInstalaciones to "U82",
        R.id.radioAhuyentadorAvifaunaMalEstadoInstalaciones to "AD82",
        R.id.radioExtintoresOptimoInstalaciones to "U83",
        R.id.radioExtintoresMalEstadoInstalaciones to "AD83",
        R.id.radioEstadoBasesOptimoInstalaciones to "U84",
        R.id.radioEstadoBasesMalEstadoInstalaciones to "AD84",
        R.id.radioMotobombaOptimoInstalaciones to "U85",
        R.id.radioMotobombaMalEstadoInstalaciones to "AD85",
        R.id.radioTrafoServAuxOptimoInstalaciones to "U86",
        R.id.radioTrafoServAuxMalEstadoInstalaciones to "AD86",
        R.id.radioVoltajeServAuxOptimoInstalaciones to "U87",
        R.id.radioVoltajeServAuxMalEstadoInstalaciones to "AD87",
        R.id.radioCorrienteServAuxOptimoInstalaciones to "U88",
        R.id.radioCorrienteServAuxMalEstadoInstalaciones to "AD88",



        // Spinners
        R.id.spinnerEstadoFisicoTanque to "P14",
        R.id.spinnerEstadoFisicoGabinete to "P15",
        R.id.spinnerBreakers to "P16",
        R.id.spinnerDisplay to "P17",
        R.id.spinnerAseoGabinete to "P18",
        R.id.spinnerOpRemota to "P19",
        R.id.spinnerPruebaAC to "P20",
        R.id.spinnerPruebaDC to "P21",
        R.id.spinnerEstadoFisicoEquipoTT to "AK14",
        R.id.spinnerConexionesEntradaTT to "AK15",
        R.id.spinnerConexionadoSalidaTT to "AK16",
        R.id.spinnerConductoresTierraTT to "AK17",
        R.id.spinnerConexionesPuestaTierraTT to "AK18",
        R.id.spinnerEstadoFisicoEquipoTC to "BF14",
        R.id.spinnerConexionesEntradaTC to "BF15",
        R.id.spinnerConexionadoSalidaTC to "BF16",
        R.id.spinnerConductoresTierraTC to "BF17",
        R.id.spinnerConexionesPuestaTierraTC to "BF18",
        R.id.spinnerSilicaGel to "AE26",
        R.id.spinnerEstadoFisicoEquipoTC13_8 to "R37",
        R.id.spinnerConexionesEntradaTC13_8 to "R38",
        R.id.spinnerConexionadoSalidaTC13_8 to "R39",
        R.id.spinnerConductoresTierraTC13_8 to "R40",
        R.id.spinnerConexionesPuestaTierraTC13_8 to "R41",
        R.id.spinnerEstadoFisicoEquipoTT13_8 to "AM37",
        R.id.spinnerConexionesEntradaTT13_8 to "AM38",
        R.id.spinnerConexionadoSalidaTT13_8 to "AM39",
        R.id.spinnerConductoresTierraTT13_8 to "AM40",
        R.id.spinnerConexionesPuestaTierraTT13_8 to "AM41",
        R.id.spinnerEstadoFisicoTanque2 to "R46",
        R.id.spinnerEstadoFisicoGabinete2 to "R47",
        R.id.spinnerBreakers2 to "R48",
        R.id.spinnerDisplay2 to "R49",
        R.id.spinnerAseoGabinete2 to "R50",
        R.id.spinnerOpRemota2 to "R51",
        R.id.spinnerPruebaAC2 to "R52",
        R.id.spinnerPruebaDC2 to "R53",
        R.id.spinnerEstadoFisicoTanque3 to "AM46",
        R.id.spinnerEstadoFisicoGabinete3 to "AM47",
        R.id.spinnerBreakers3 to "AM48",
        R.id.spinnerDisplay3 to "AM49",
        R.id.spinnerAseoGabinete3 to "AM50",
        R.id.spinnerOpRemota3 to "AM51",
        R.id.spinnerPruebaAC3 to "AM52",
        R.id.spinnerPruebaDC3 to "AM53",
        R.id.spinnerEstadoinversores to "L93",
        R.id.spinnerBrakerDC to "L94",
        R.id.spinnerBrakerAC to "L95",
        R.id.spinnerLedsOperaciones to "L96",
        R.id.spinnerLimpiezaGabinete to "L97",
        R.id.spinnerSisyt_tierra to "L98",
        R.id.spinnerPaneles_solares to "AA93",
        R.id.spinnerEstado_Estructura to "AA94",
        R.id.spinnerBaterias_respaldo to "AA95",
        R.id.spinnerEstado_Gabinete to "AA96",
        R.id.spinnerVoltaje_Baterias to "AA97",
        R.id.spinnerVoltaje_Paneles to "AA98",


        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.culebra)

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
                        R.id.edit_fase_r_alta,
                        R.id.edit_fase_r_baja,
                        R.id.edit_fase_s_alta,
                        R.id.edit_fase_s_baja,
                        R.id.edit_fase_t_alta,
                        R.id.edit_fase_t_baja,
                        R.id.editTextAceite,
                        R.id.editTextDevanado,
                        R.id.editTextPosicionConmutador,
                        R.id.editObservaciones2,
                        R.id.editObservaciones3,
                        R.id.editTextNoManiobras2,
                        R.id.editTextNoManiobras3,
                        R.id.editObservaciones4,
                        R.id.editObservaciones5,
                        R.id.editObservaciones6,
                        R.id.editObservaciones7,
                        R.id.editObservaciones8,
                        R.id.editObservaciones9,
                        R.id.editObservaciones10,
                        R.id.editRevisado,
                        R.id.editCargo, -> {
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
                                        anchor.setRow2(cell.rowIndex + 1)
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
                        R.id.radioIluminacionOptimo,
                        R.id.radioIluminacionRegular,
                        R.id.radioAseoOptimo,
                        R.id.radioAseoRegular,
                        R.id.radioEstadoEquiposOptimo,
                        R.id.radioEstadoEquiposAnormal,
                        R.id.radioReguladorOptimo,
                        R.id.radioReguladorAnormal,
                        R.id.radioBreakersBajaTensionOptimo,
                        R.id.radioBreakersBajaTensionAnormal,
                        R.id.radioAseoOptimoCalidadPotencia,
                        R.id.radioAseoRegularCalidadPotencia,
                        R.id.radioIluminacionOptimoCalidadPotencia,
                        R.id.radioIluminacionRegularCalidadPotencia,
                        R.id.radioLedsOperacionOptimoCalidadPotencia,
                        R.id.radioLedsOperacionRegularCalidadPotencia,
                        R.id.radioConexionesOptimoCalidadPotencia,
                        R.id.radioConexionesRegularCalidadPotencia,
                        R.id.radioEstadoGabineteOptimoCalidadPotencia,
                        R.id.radioEstadoGabineteRegularCalidadPotencia,
                        R.id.radioIluminacionOptimoInstalaciones,
                        R.id.radioIluminacionMalEstadoInstalaciones,
                        R.id.radioAseoOptimoInstalaciones,
                        R.id.radioAseoMalEstadoInstalaciones,
                        R.id.radioMalezaOptimoInstalaciones,
                        R.id.radioMalezaMalEstadoInstalaciones,
                        R.id.radioEncerramientoOptimoInstalaciones,
                        R.id.radioEncerramientoMalEstadoInstalaciones,
                        R.id.radioLuminariasOptimoInstalaciones,
                        R.id.radioLuminariasMalEstadoInstalaciones,
                        R.id.radioTapasCarcamosOptimoInstalaciones,
                        R.id.radioTapasCarcamosMalEstadoInstalaciones,
                        R.id.radioAhuyentadorAvifaunaOptimoInstalaciones,
                        R.id.radioAhuyentadorAvifaunaMalEstadoInstalaciones,
                        R.id.radioExtintoresOptimoInstalaciones,
                        R.id.radioExtintoresMalEstadoInstalaciones,
                        R.id.radioEstadoBasesOptimoInstalaciones,
                        R.id.radioEstadoBasesMalEstadoInstalaciones,
                        R.id.radioMotobombaOptimoInstalaciones,
                        R.id.radioMotobombaMalEstadoInstalaciones,
                        R.id.radioTrafoServAuxOptimoInstalaciones,
                        R.id.radioTrafoServAuxMalEstadoInstalaciones,
                        R.id.radioVoltajeServAuxOptimoInstalaciones,
                        R.id.radioVoltajeServAuxMalEstadoInstalaciones,
                        R.id.radioCorrienteServAuxOptimoInstalaciones,
                        R.id.radioCorrienteServAuxMalEstadoInstalaciones, -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
            val cellOTExtra = CellReference("K60")
            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())

            val cellFechaExtra = CellReference("AP60")
            val rowFechaExtra =
                sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
            rowFechaExtra.createCell(cellFechaExtra.col.toInt())
                .setCellValue(editTextFecha.text.toString())

            val cellHoraExtra = CellReference("BD60")
            val rowHoraExtra =
                sheet.getRow(cellHoraExtra.row) ?: sheet.createRow(cellHoraExtra.row)
            rowHoraExtra.createCell(cellHoraExtra.col.toInt())
                .setCellValue(editTextHora.text.toString())

            val cellEjecutoExtra = CellReference("K61")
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