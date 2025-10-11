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

class EscobalActivity : AppCompatActivity() {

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


    private val excelFileName = "Escobal.xlsx"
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
        R.id.spinnerEstadoFisicoR,
        R.id.spinnerEstadoFisicoS,
        R.id.spinnerEstadoFisicoT,
        R.id.spinnerConexionEntradaR,
        R.id.spinnerConexionEntradaS,
        R.id.spinnerConexionEntradaT,
        R.id.spinnerConexionSalidaR,
        R.id.spinnerConexionSalidaS,
        R.id.spinnerConexionSalidaT,
        R.id.spinnerConductoresR,
        R.id.spinnerConductoresS,
        R.id.spinnerConductoresT,
        R.id.spinnerConexionesR,
        R.id.spinnerConexionesS,
        R.id.spinnerConexionesT,
        R.id.spinnerEstadoFisicoR_TI,
        R.id.spinnerEstadoFisicoS_TI,
        R.id.spinnerEstadoFisicoT_TI,
        R.id.spinnerConexionEntradaR_TI,
        R.id.spinnerConexionEntradaS_TI,
        R.id.spinnerConexionEntradaT_TI,
        R.id.spinnerConexionSalidaR_TI,
        R.id.spinnerConexionSalidaS_TI,
        R.id.spinnerConexionSalidaT_TI,
        R.id.spinnerConductoresR_TI,
        R.id.spinnerConductoresS_TI,
        R.id.spinnerConductoresT_TI,
        R.id.spinnerConexionesR_TI,
        R.id.spinnerConexionesS_TI,
        R.id.spinnerConexionesT_TI,
        R.id.spinnerSilicaGel,
        R.id.spinnerRelesproteccion,
        R.id.spinnerEquiposmedia,
        R.id.spinnerMandos,
        R.id.spinnerSeñalizaciones,
        R.id.spinnerBorneras,
        R.id.spinnerCableado,
        R.id.spinnerCablepotencia,
        R.id.spinnerAisladores,
        R.id.spinnerBreaker,
        R.id.spinnerIluminacionCeldas,
        R.id.spinnerResortes,
        R.id.spinnerRuidos,
        R.id.spinnerPilotos,
        R.id.spinnerLimpieza,
        R.id.spinnerDpsLinea,
        R.id.spinnerConectoresCuchillas,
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
        R.id.spinnerEstadoFisicoTanque4,
        R.id.spinnerEstadoFisicoGabinete4,
        R.id.spinnerBreakers4,
        R.id.spinnerDisplay4,
        R.id.spinnerAseoGabinete4,
        R.id.spinnerOpRemota4,
        R.id.spinnerPruebaAC4,
        R.id.spinnerPruebaDC4,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "I4",
        R.id.editFecha to "AP4",
        R.id.editHora to "BJ4",
        R.id.editEjecuto to "I5",
        R.id.editTextNoManiobras to "M23",
        R.id.editObservaciones to "R21",
        R.id.editAltaR to "F32",
        R.id.editBajaR to "J32",
        R.id.editAltaS to "F33",
        R.id.editBajaS to "J33",
        R.id.editAltaT to "F34",
        R.id.editBajaT to "J34",
        R.id.editAceite to "P28",
        R.id.editDevAT to "U28",
        R.id.editDevBT to "Z28",
        R.id.editPosicionConmutador to "AT28",
        R.id.editObservaciones2 to "P31",
        R.id.editTextNoManiobras2 to "AD47",
        R.id.editObservaciones3 to "AK38",
        R.id.editTextNoManiobras3 to "M60",
        R.id.editTextNoManiobras4 to "AE60",
        R.id.editTextNoManiobras5 to "AW60",
        R.id.editObservaciones4 to "BC50",
        R.id.editTextVoltajeLeido to "O72",
        R.id.editTextVoltajeMedido to "AE72",
        R.id.editTextCorrienteLeida to "O73",
        R.id.editTextCorrienteMedida to "AE73",
        R.id.editObservaciones5 to "A75",
        R.id.editTextVoltajeBanco to "AY73",
        R.id.editTextExtractor to "BJ73",
        R.id.editObservaciones6 to "AK75",
        R.id.editTextVoltBateria to "O85",
        R.id.editTextHorasTrabajo to "AE85",
        R.id.editObservaciones7 to "A87",
        R.id.editObservaciones8 to "AK88",
        R.id.editObservaciones9 to "Y91",
        R.id.editRevisado to "J94",
        R.id.editCargo to "J95",
        R.id.imageViewFirma to "K92",

        //Radio Buttons
        R.id.radioCuba20 to "BI33",
        R.id.radioCuba25 to "BI31",
        R.id.radioCuba80 to "BI29",
        R.id.radioOLTC20 to "BR33",
        R.id.radioOLTC25 to "BR31",
        R.id.radioOLTC80 to "BR29",
        R.id.radioAseoOptimo to "T68",
        R.id.radioAseoRegular to "AE68",
        R.id.radioConexionadoOptimo to "T69",
        R.id.radioConexionadoRegular to "AE69",
        R.id.radioAlarmasOptimo to "T70",
        R.id.radioAlarmasRegular to "AE70",
        R.id.radioMedidasOptimas to "T71",
        R.id.radioMedidasFueraServicio to "AE71",
        R.id.radioIluminacionOptimo to "BC68",
        R.id.radioIluminacionRegular to "BN68",
        R.id.radioAseoOptimo2 to "BC69",
        R.id.radioAseoRegular2 to "BN69",
        R.id.radioNivelAguaOptimo to "BC70",
        R.id.radioNivelAguaBajo to "BN70",
        R.id.radioSulfatoSi to "BC71",
        R.id.radioSulfatoNo to "BN71",
        R.id.radioCargadorSi to "BC72",
        R.id.radioCargadorNo to "BN72",
        R.id.radioAceiteNormal to "T80",
        R.id.radioAceiteBajo to "AE80",
        R.id.radioAguaNormal to "T81",
        R.id.radioAguaBajo to "AE81",
        R.id.radioCombustibleNormal to "T82",
        R.id.radioCombustibleBajo to "AE82",
        R.id.radioIluminacionOptimo2 to "T83",
        R.id.radioIluminacionRegular2 to "AE83",
        R.id.radioAseoOptimo3 to "T84",
        R.id.radioAseoRegular3 to "AE84",
        R.id.radioIluminacionOptimaPt to "BC80",
        R.id.radioIluminacionRegularPt to "BN80",
        R.id.radioLumSiPt to "BC81",
        R.id.radioLumNoPt to "BN81",
        R.id.radioAseoOptimoPt to "BC82",
        R.id.radioAseoRegularPt to "BN82",
        R.id.radioMalezaEscazaPt to "BC83",
        R.id.radioMalezaAbundantePt to "BN83",
        R.id.radioTapasOptimoPt to "BC84",
        R.id.radioTapasMalEstadoPt to "BN84",
        R.id.radioExtintoresOptimoPt to "BC85",
        R.id.radioExtintoresMalEstadoPt to "BN85",
        R.id.radioAhuyentadoresOptimoPt to "BC86",
        R.id.radioAhuyentadoresMalEstadoPt to "BN86",

        // Spinners
        R.id.spinnerEstadoFisicoTanque to "M15",
        R.id.spinnerEstadoFisicoGabinete to "M16",
        R.id.spinnerBreakers to "M17",
        R.id.spinnerDisplay to "M18",
        R.id.spinnerAseoGabinete to "M19",
        R.id.spinnerOpRemota to "M20",
        R.id.spinnerPruebaAC to "M21",
        R.id.spinnerPruebaDC to "M22",
        R.id.spinnerEstadoFisicoR to "AE15",
        R.id.spinnerEstadoFisicoS to "AI15",
        R.id.spinnerEstadoFisicoT to "AM15",
        R.id.spinnerConexionEntradaR to "AE16",
        R.id.spinnerConexionEntradaS to "AI16",
        R.id.spinnerConexionEntradaT to "AM16",
        R.id.spinnerConexionSalidaR to "AE17",
        R.id.spinnerConexionSalidaS to "AI17",
        R.id.spinnerConexionSalidaT to "AM17",
        R.id.spinnerConductoresR to "AE18",
        R.id.spinnerConductoresS to "AI18",
        R.id.spinnerConductoresT to "AM18",
        R.id.spinnerConexionesR to "AE19",
        R.id.spinnerConexionesS to "AI19",
        R.id.spinnerConexionesT to "AM19",
        R.id.spinnerEstadoFisicoR_TI to "BD15",
        R.id.spinnerEstadoFisicoS_TI to "BI15",
        R.id.spinnerEstadoFisicoT_TI to "BO15",
        R.id.spinnerConexionEntradaR_TI to "BD16",
        R.id.spinnerConexionEntradaS_TI to "BI16",
        R.id.spinnerConexionEntradaT_TI to "BO16",
        R.id.spinnerConexionSalidaR_TI to "BD17",
        R.id.spinnerConexionSalidaS_TI to "BI17",
        R.id.spinnerConexionSalidaT_TI to "BO17",
        R.id.spinnerConductoresR_TI to "BD18",
        R.id.spinnerConductoresS_TI to "BI18",
        R.id.spinnerConductoresT_TI to "BO18",
        R.id.spinnerConexionesR_TI to "BD19",
        R.id.spinnerConexionesS_TI to "BI19",
        R.id.spinnerConexionesT_TI to "BO19",
        R.id.spinnerSilicaGel to "AF28",
        R.id.spinnerRelesproteccion to "K39",
        R.id.spinnerEquiposmedia to "K40",
        R.id.spinnerMandos to "K41",
        R.id.spinnerSeñalizaciones to "K42",
        R.id.spinnerBorneras to "K43",
        R.id.spinnerCableado to "K44",
        R.id.spinnerCablepotencia to "K45",
        R.id.spinnerAisladores to "K46",
        R.id.spinnerBreaker to "AD39",
        R.id.spinnerIluminacionCeldas to "AD40",
        R.id.spinnerResortes to "AD41",
        R.id.spinnerRuidos to "AD42",
        R.id.spinnerPilotos to "AD43",
        R.id.spinnerLimpieza to "AD44",
        R.id.spinnerDpsLinea to "AD45",
        R.id.spinnerConectoresCuchillas to "AD46",
        R.id.spinnerEstadoFisicoTanque2 to "M52",
        R.id.spinnerEstadoFisicoGabinete2 to "M53",
        R.id.spinnerBreakers2 to "M54",
        R.id.spinnerDisplay2  to "M55",
        R.id.spinnerAseoGabinete2 to "M56",
        R.id.spinnerOpRemota2 to "M57",
        R.id.spinnerPruebaAC2 to "M58",
        R.id.spinnerPruebaDC2 to "M59",
        R.id.spinnerEstadoFisicoTanque3 to "AE52",
        R.id.spinnerEstadoFisicoGabinete3 to "AE53",
        R.id.spinnerBreakers3 to "AE54",
        R.id.spinnerDisplay3  to "AE55",
        R.id.spinnerAseoGabinete3 to "AE56",
        R.id.spinnerOpRemota3 to "AE57",
        R.id.spinnerPruebaAC3 to "AE58",
        R.id.spinnerPruebaDC3 to "AE59",
        R.id.spinnerEstadoFisicoTanque4 to "AW52",
        R.id.spinnerEstadoFisicoGabinete4 to "AW53",
        R.id.spinnerBreakers4 to "AW54",
        R.id.spinnerDisplay4  to "AW55",
        R.id.spinnerAseoGabinete4 to "AW56",
        R.id.spinnerOpRemota4 to "AW57",
        R.id.spinnerPruebaAC4 to "AW58",
        R.id.spinnerPruebaDC4 to "AW59",

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.escobal)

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
                        R.id.editAltaR,
                        R.id.editBajaR,
                        R.id.editAltaS,
                        R.id.editBajaS,
                        R.id.editAltaT,
                        R.id.editBajaT,
                        R.id.editAceite,
                        R.id.editDevAT,
                        R.id.editDevBT,
                        R.id.editPosicionConmutador,
                        R.id.editObservaciones2,
                        R.id.editTextNoManiobras2,
                        R.id.editObservaciones3,
                        R.id.editTextNoManiobras3,
                        R.id.editTextNoManiobras4,
                        R.id.editTextNoManiobras5,
                        R.id.editObservaciones4,
                        R.id.editTextVoltajeLeido,
                        R.id.editTextVoltajeMedido,
                        R.id.editTextCorrienteLeida,
                        R.id.editTextCorrienteMedida,
                        R.id.editObservaciones5,
                        R.id.editTextVoltajeBanco,
                        R.id.editTextExtractor,
                        R.id.editObservaciones6,
                        R.id.editTextVoltBateria,
                        R.id.editTextHorasTrabajo,
                        R.id.editObservaciones7,
                        R.id.editObservaciones8,
                        R.id.editObservaciones9,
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
                        R.id.radioAseoOptimo,
                        R.id.radioAseoRegular,
                        R.id.radioConexionadoOptimo,
                        R.id.radioConexionadoRegular,
                        R.id.radioAlarmasOptimo,
                        R.id.radioAlarmasRegular,
                        R.id.radioMedidasOptimas,
                        R.id.radioMedidasFueraServicio,
                        R.id.radioIluminacionOptimo,
                        R.id.radioIluminacionRegular,
                        R.id.radioAseoOptimo2,
                        R.id.radioAseoRegular2,
                        R.id.radioNivelAguaOptimo,
                        R.id.radioNivelAguaBajo,
                        R.id.radioSulfatoSi,
                        R.id.radioSulfatoNo,
                        R.id.radioCargadorSi,
                        R.id.radioCargadorNo,
                        R.id.radioAceiteNormal,
                        R.id.radioAceiteBajo,
                        R.id.radioAguaNormal,
                        R.id.radioAguaBajo,
                        R.id.radioCombustibleNormal,
                        R.id.radioCombustibleBajo,
                        R.id.radioIluminacionOptimo2,
                        R.id.radioIluminacionRegular2,
                        R.id.radioAseoOptimo3,
                        R.id.radioAseoRegular3,
                        R.id.radioIluminacionOptimaPt,
                        R.id.radioIluminacionRegularPt,
                        R.id.radioLumSiPt,
                        R.id.radioLumNoPt,
                        R.id.radioAseoOptimoPt,
                        R.id.radioAseoRegularPt,
                        R.id.radioMalezaEscazaPt,
                        R.id.radioMalezaAbundantePt,
                        R.id.radioTapasOptimoPt,
                        R.id.radioTapasMalEstadoPt,
                        R.id.radioExtintoresOptimoPt,
                        R.id.radioExtintoresMalEstadoPt,
                        R.id.radioAhuyentadoresOptimoPt,
                        R.id.radioAhuyentadoresMalEstadoPt, -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
            val cellOTExtra = CellReference("I64")
            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())

            val cellFechaExtra = CellReference("AP64")
            val rowFechaExtra =
                sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
            rowFechaExtra.createCell(cellFechaExtra.col.toInt())
                .setCellValue(editTextFecha.text.toString())

            val cellHoraExtra = CellReference("BJ64")
            val rowHoraExtra =
                sheet.getRow(cellHoraExtra.row) ?: sheet.createRow(cellHoraExtra.row)
            rowHoraExtra.createCell(cellHoraExtra.col.toInt())
                .setCellValue(editTextHora.text.toString())

            val cellEjecutoExtra = CellReference("I65")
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