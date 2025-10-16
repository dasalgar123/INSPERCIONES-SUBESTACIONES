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

class PamplonaActivity : AppCompatActivity() {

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


    private val excelFileName = "Pamplona.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101


    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerPorcelana,
        R.id.spinnerConectores,
        R.id.spinnerManometro,
        R.id.spinnerBorneras,
        R.id.spinnerCableado,
        R.id.spinnerBreaker,
        R.id.spinnerIluminacion,
        R.id.spinnerPresionSF6,
        R.id.spinnerLimpieza,
        R.id.spinnerMandos,
        R.id.spinnerPilotos,
        R.id.spinnerStmaMecanico,
        R.id.spinnerGabControl,
        R.id.spinnerPuestatierra,
        R.id.spinnerOperacion,
        R.id.spinnerSP14Conectores,
        R.id.spinnerSP18Conectores,
        R.id.spinnerSP14Porcelana,
        R.id.spinnerSP18Porcelana,
        R.id.spinnerSP14CajaAgrupamiento,
        R.id.spinnerSP18CajaAgrupamiento,
        R.id.spinnerSP14Mecanismo,
        R.id.spinnerSP18Mecanismo,
        R.id.spinnerSP14Accionamiento,
        R.id.spinnerSP18Accionamiento,
        R.id.spinnerSP14GabDeControl,
        R.id.spinnerSP18GabDeControl,
        R.id.spinnerSP14Aisladores,
        R.id.spinnerSP18Aisladores,
        R.id.spinnerSP14PuestaATierra,
        R.id.spinnerSP18PuestaATierra,
        R.id.spinnerTIP11Conectores,
        R.id.spinnerTUP11Conectores,
        R.id.spinnerTIP11Porcelana,
        R.id.spinnerTUP11Porcelana,
        R.id.spinnerTIP11CajaAgrup,
        R.id.spinnerTUP11CajaAgrup,
        R.id.spinnerTIP11Limpieza,
        R.id.spinnerTUP11Limpieza,
        R.id.spinnerTIP11Cableado,
        R.id.spinnerTUP11Cableado,
        R.id.spinnerTIP11PuestaATierra,
        R.id.spinnerTUP11PuestaATierra,
        R.id.spinnerTIP11Aisladores,
        R.id.spinnerTUP11Aisladores,
        R.id.spinnerTIP11PuestaATierra_2,
        R.id.spinnerTUP11PuestaATierra_2,
        R.id.spinnerRelesC1,
        R.id.spinnerRelesC2,
        R.id.spinnerRelesC3,
        R.id.spinnerRelesC4,
        R.id.spinnerMedidaC1,
        R.id.spinnerMedidaC2,
        R.id.spinnerMedidaC3,
        R.id.spinnerMedidaC4,
        R.id.spinnerMandosC1,
        R.id.spinnerMandosC2,
        R.id.spinnerMandosC3,
        R.id.spinnerMandosC4,
        R.id.spinnerSenalC1,
        R.id.spinnerSenalC2,
        R.id.spinnerSenalC3,
        R.id.spinnerSenalC4,
        R.id.spinnerBornerasC1,
        R.id.spinnerBornerasC2,
        R.id.spinnerBornerasC3,
        R.id.spinnerBornerasC4,
        R.id.spinnerCableadoC1,
        R.id.spinnerCableadoC2,
        R.id.spinnerCableadoC3,
        R.id.spinnerCableadoC4,
        R.id.spinnerCablePotenciaC1,
        R.id.spinnerCablePotenciaC2,
        R.id.spinnerCablePotenciaC3,
        R.id.spinnerCablePotenciaC4,
        R.id.spinnerAisladoresC1,
        R.id.spinnerAisladoresC2,
        R.id.spinnerAisladoresC3,
        R.id.spinnerAisladoresC4,
        R.id.spinnerBreakerC1,
        R.id.spinnerBreakerC2,
        R.id.spinnerBreakerC3,
        R.id.spinnerBreakerC4,
        R.id.spinnerIlumC1,
        R.id.spinnerIlumC2,
        R.id.spinnerIlumC3,
        R.id.spinnerIlumC4,
        R.id.spinnerResorteC1,
        R.id.spinnerResorteC2,
        R.id.spinnerResorteC3,
        R.id.spinnerResorteC4,
        R.id.spinnerRuidoC1,
        R.id.spinnerRuidoC2,
        R.id.spinnerRuidoC3,
        R.id.spinnerRuidoC4,
        R.id.spinnerPilotosC1,
        R.id.spinnerPilotosC2,
        R.id.spinnerPilotosC3,
        R.id.spinnerPilotosC4,
        R.id.spinnerLimpiezaC1,
        R.id.spinnerLimpiezaC2,
        R.id.spinnerLimpiezaC3,
        R.id.spinnerLimpiezaC4,
        R.id.spinnerDpsC1,
        R.id.spinnerDpsC2,
        R.id.spinnerDpsC3,
        R.id.spinnerDpsC4,
        R.id.spinnerConectoresC1,
        R.id.spinnerConectoresC2,
        R.id.spinnerConectoresC3,
        R.id.spinnerConectoresC4,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "J5",
        R.id.editFecha to "AQ5",
        R.id.editHora to "BK5",
        R.id.editEjecuto to "J6",
        R.id.editTextnoManiobras to "X21",
        R.id.editObservaciones to "AD13",
        R.id.editObservaciones2 to "AT24",
        R.id.etTempAceite to "R36",
        R.id.etTempDevanado to "AB36",
        R.id.etSilicaGel to "AL36",
        R.id.editObservaciones3 to "A39",
        R.id.editObservaciones4 to "BJ45",
        R.id.editVoltajeLeido to "I61",
        R.id.editVoltajeMedido to "V61",
        R.id.editCorrienteLeida to "I62",
        R.id.editCorrienteMedida to "V62",
        R.id.editObservaciones5 to "A64",
        R.id.editVoltajeBancoBat to "AG62",
        R.id.editExtractor to "AS62",
        R.id.editObservaciones6 to "Y64",
        R.id.editTensionSalida to "BG61",
        R.id.editTVoltMedido to "BS61",
        R.id.editSensorRoedores to "BG62",
        R.id.editCorrMedida to "BS62",
        R.id.editObservaciones7 to "AV64",
        R.id.editVoltBateriaPE to "K74",
        R.id.editHorasTrabajoPE to "V74",
        R.id.editObservaciones8 to "A76",
        R.id.editCargo to "L82",
        R.id.editObservaciones9 to "AV69",
        R.id.imageViewFirma to "M79",


        //Radio Buttons
        R.id.radionivelaceitenormal to "AX36",
        R.id.radionivelaceitebajo to "BD36",
        R.id.radioCuba20 to "BK41",
        R.id.radioCuba25 to "BK39",
        R.id.radioCuba80 to "BK37",
        R.id.radioAseoOptimo to "N58",
        R.id.radioAseoRegular to "V58",
        R.id.radioConexionadoOptimo to "N59",
        R.id.radioConexionadoRegular to "V59",
        R.id.radioAlarmasOptimo to "N60",
        R.id.radioAlarmasRegular to "V60",
        R.id.radioIluminacionOptimo to "AK58",
        R.id.radioIluminacionRegular to "AS58",
        R.id.radioAseoOptimo2 to "AK59",
        R.id.radioAseoRegular2 to "AS59",
        R.id.radioNivelAguaNormal to "AK60",
        R.id.radioNivelAguaBajo to "AS60",
        R.id.radioSulfatoSi to "AK61",
        R.id.radioSulfatoNo to "AS61",
        R.id.radioIluminacionOptimoSA to "BK58",
        R.id.radioIluminacionRegularSA to "BS58",
        R.id.radioAseoOptimoSA to "BK59",
        R.id.radioAseoRegularSA to "BS59",
        R.id.radioTrafoOptimo to "BK60",
        R.id.radioTrafoRegular to "BS60",
        R.id.radioNivelAceiteNormalPE to "O69",
        R.id.radioNivelAceiteBajoPE to "V69",
        R.id.radioNivelAguaNormalPE to "O70",
        R.id.radioNivelAguaBajoPE to "V70",
        R.id.radioCombustibleNormalPE to "O71",
        R.id.radioCombustibleBajoPE to "V71",
        R.id.radioIluminacionOptimoPE to "O72",
        R.id.radioIluminacionRegularPE to "V72",
        R.id.radioAseoOptimoPE to "O73",
        R.id.radioAseoRegularPE to "V73",
        R.id.radioIluminacionOptimoPatio to "AK69",
        R.id.radioIluminacionRegularPatio to "AS69",
        R.id.radioLumDefectuosasSi to "AK70",
        R.id.radioLumDefectuosasNo to "AS70",
        R.id.radioAseoOptimoPatio to "AK71",
        R.id.radioAseoRegularPatio to "AS71",
        R.id.radioMalezaEscaza to "AK72",
        R.id.radioMalezaAbundante to "AS72",
        R.id.radioTapasOptimo to "AK73",
        R.id.radioTapasMalEstado to "AS73",
        R.id.radioExtintoresOptimo to "AK74",
        R.id.radioExtintoresMalEstado to "AS74",
        R.id.radioAhuyentadorOptimo to "AK75",
        R.id.radioAhuyentadorMalEstado to "AS75",
        R.id.radioAccesoPrincipalOptimo to "AK76",
        R.id.radioAccesoPrincipalMalEstado to "AS76",
        R.id.radioCandadoOptimo to "AK77",
        R.id.radioCandadoMalEstado to "AS77",

        // Spinners
        R.id.spinnerPorcelana to "J14",
        R.id.spinnerConectores to "J15",
        R.id.spinnerManometro to "J16",
        R.id.spinnerBorneras to "J17",
        R.id.spinnerCableado to "J18",
        R.id.spinnerBreaker to "J19",
        R.id.spinnerIluminacion to "J20",
        R.id.spinnerPresionSF6 to "J21",
        R.id.spinnerLimpieza to "X14",
        R.id.spinnerMandos to "X15",
        R.id.spinnerPilotos to "X16",
        R.id.spinnerStmaMecanico to "X17",
        R.id.spinnerGabControl to "X18",
        R.id.spinnerPuestatierra to "X19",
        R.id.spinnerOperacion to "X20",
        R.id.spinnerSP14Conectores to "K25",
        R.id.spinnerSP18Conectores to "Q25",
        R.id.spinnerSP14Porcelana to "K26",
        R.id.spinnerSP18Porcelana to "Q26",
        R.id.spinnerSP14CajaAgrupamiento to "K27",
        R.id.spinnerSP18CajaAgrupamiento to "Q27",
        R.id.spinnerSP14Mecanismo to "K28",
        R.id.spinnerSP18Mecanismo to "Q28",
        R.id.spinnerSP14Accionamiento to "K29",
        R.id.spinnerSP18Accionamiento to "Q29",
        R.id.spinnerSP14GabDeControl to "K30",
        R.id.spinnerSP18GabDeControl to "Q30",
        R.id.spinnerSP14Aisladores to "K31",
        R.id.spinnerSP18Aisladores to "Q31",
        R.id.spinnerSP14PuestaATierra to "K32",
        R.id.spinnerSP18PuestaATierra to "Q32",
        R.id.spinnerTIP11Conectores to "AF25",
        R.id.spinnerTUP11Conectores to "AM25",
        R.id.spinnerTIP11Porcelana to "AF26",
        R.id.spinnerTUP11Porcelana to "AM26",
        R.id.spinnerTIP11CajaAgrup to "AF27",
        R.id.spinnerTUP11CajaAgrup to "AM27",
        R.id.spinnerTIP11Limpieza to "AF28",
        R.id.spinnerTUP11Limpieza to "AM28",
        R.id.spinnerTIP11Cableado to "AF29",
        R.id.spinnerTUP11Cableado to "AM29",
        R.id.spinnerTIP11PuestaATierra to "AF30",
        R.id.spinnerTUP11PuestaATierra to "AM30",
        R.id.spinnerTIP11Aisladores to "AF31",
        R.id.spinnerTUP11Aisladores to "AM31",
        R.id.spinnerTIP11PuestaATierra_2 to "AF32",
        R.id.spinnerTUP11PuestaATierra_2 to "AM32",
        R.id.spinnerRelesC1 to "L47",
        R.id.spinnerRelesC2 to "Q47",
        R.id.spinnerRelesC3 to "V47",
        R.id.spinnerRelesC4 to "AA47",
        R.id.spinnerMedidaC1 to "L48",
        R.id.spinnerMedidaC2 to "Q48",
        R.id.spinnerMedidaC3 to "V48",
        R.id.spinnerMedidaC4 to "AA48",
        R.id.spinnerMandosC1 to "L49",
        R.id.spinnerMandosC2 to "Q49",
        R.id.spinnerMandosC3 to "V49",
        R.id.spinnerMandosC4 to "AA49",
        R.id.spinnerSenalC1 to "L50",
        R.id.spinnerSenalC2 to "Q50",
        R.id.spinnerSenalC3 to "V50",
        R.id.spinnerSenalC4 to "AA50",
        R.id.spinnerBornerasC1 to "L51",
        R.id.spinnerBornerasC2 to "Q51",
        R.id.spinnerBornerasC3 to "V51",
        R.id.spinnerBornerasC4 to "AA51",
        R.id.spinnerCableadoC1 to "L52",
        R.id.spinnerCableadoC2 to "Q52",
        R.id.spinnerCableadoC3 to "V52",
        R.id.spinnerCableadoC4 to "AA52",
        R.id.spinnerCablePotenciaC1 to "L53",
        R.id.spinnerCablePotenciaC2 to "Q53",
        R.id.spinnerCablePotenciaC3 to "V53",
        R.id.spinnerCablePotenciaC4 to "AA53",
        R.id.spinnerAisladoresC1 to "L54",
        R.id.spinnerAisladoresC2 to "Q54",
        R.id.spinnerAisladoresC3 to "V54",
        R.id.spinnerAisladoresC4 to "AA54",
        R.id.spinnerBreakerC1 to "AP47",
        R.id.spinnerBreakerC2 to "AU47",
        R.id.spinnerBreakerC3 to "AZ47",
        R.id.spinnerBreakerC4 to "BE47",
        R.id.spinnerIlumC1 to "AP48",
        R.id.spinnerIlumC2 to "AU48",
        R.id.spinnerIlumC3 to "AZ48",
        R.id.spinnerIlumC4 to "BE48",
        R.id.spinnerResorteC1 to "AP49",
        R.id.spinnerResorteC2 to "AU49",
        R.id.spinnerResorteC3 to "AZ49",
        R.id.spinnerResorteC4 to "BE49",
        R.id.spinnerRuidoC1 to "AP50",
        R.id.spinnerRuidoC2 to "AU50",
        R.id.spinnerRuidoC3 to "AZ50",
        R.id.spinnerRuidoC4 to "BE50",
        R.id.spinnerPilotosC1 to "AP51",
        R.id.spinnerPilotosC2 to "AU51",
        R.id.spinnerPilotosC3 to "AZ51",
        R.id.spinnerPilotosC4 to "BE51",
        R.id.spinnerLimpiezaC1 to "AP52",
        R.id.spinnerLimpiezaC2 to "AU52",
        R.id.spinnerLimpiezaC3 to "AZ52",
        R.id.spinnerLimpiezaC4 to "BE52",
        R.id.spinnerDpsC1 to "AP53",
        R.id.spinnerDpsC2 to "AU53",
        R.id.spinnerDpsC3 to "AZ53",
        R.id.spinnerDpsC4 to "BE53",
        R.id.spinnerConectoresC1 to "AP54",
        R.id.spinnerConectoresC2 to "AU54",
        R.id.spinnerConectoresC3 to "AZ54",
        R.id.spinnerConectoresC4 to "BE54",

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.pamplona)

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
                        R.id.editTextnoManiobras,
                        R.id.editObservaciones,
                        R.id.editObservaciones2,
                        R.id.etTempAceite,
                        R.id.etTempDevanado,
                        R.id.etSilicaGel,
                        R.id.editObservaciones3,
                        R.id.editObservaciones4,
                        R.id.editVoltajeLeido,
                        R.id.editVoltajeMedido,
                        R.id.editCorrienteLeida,
                        R.id.editCorrienteMedida,
                        R.id.editObservaciones5,
                        R.id.editVoltajeBancoBat,
                        R.id.editExtractor,
                        R.id.editObservaciones6,
                        R.id.editTensionSalida,
                        R.id.editTVoltMedido,
                        R.id.editSensorRoedores,
                        R.id.editCorrMedida,
                        R.id.editObservaciones7,
                        R.id.editVoltBateriaPE,
                        R.id.editHorasTrabajoPE,
                        R.id.editObservaciones8,
                        R.id.editCargo,
                        R.id.editObservaciones9, -> {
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


                        R.id.radionivelaceitenormal,
                        R.id.radionivelaceitebajo,
                        R.id.radioCuba20,
                        R.id.radioCuba25,
                        R.id.radioCuba80,
                        R.id.radioAseoOptimo,
                        R.id.radioAseoRegular,
                        R.id.radioConexionadoOptimo,
                        R.id.radioConexionadoRegular,
                        R.id.radioAlarmasOptimo,
                        R.id.radioAlarmasRegular,
                        R.id.radioIluminacionOptimo,
                        R.id.radioIluminacionRegular,
                        R.id.radioAseoOptimo2,
                        R.id.radioAseoRegular2,
                        R.id.radioNivelAguaNormal,
                        R.id.radioNivelAguaBajo,
                        R.id.radioSulfatoSi,
                        R.id.radioSulfatoNo,
                        R.id.radioIluminacionOptimoSA,
                        R.id.radioIluminacionRegularSA,
                        R.id.radioAseoOptimoSA,
                        R.id.radioAseoRegularSA,
                        R.id.radioTrafoOptimo,
                        R.id.radioTrafoRegular,
                        R.id.radioNivelAceiteNormalPE,
                        R.id.radioNivelAceiteBajoPE,
                        R.id.radioNivelAguaNormalPE,
                        R.id.radioNivelAguaBajoPE,
                        R.id.radioCombustibleNormalPE,
                        R.id.radioCombustibleBajoPE,
                        R.id.radioIluminacionOptimoPE,
                        R.id.radioIluminacionRegularPE,
                        R.id.radioAseoOptimoPE,
                        R.id.radioAseoRegularPE,
                        R.id.radioIluminacionOptimoPatio,
                        R.id.radioIluminacionRegularPatio,
                        R.id.radioLumDefectuosasSi,
                        R.id.radioLumDefectuosasNo,
                        R.id.radioAseoOptimoPatio,
                        R.id.radioAseoRegularPatio,
                        R.id.radioMalezaEscaza,
                        R.id.radioMalezaAbundante,
                        R.id.radioTapasOptimo,
                        R.id.radioTapasMalEstado,
                        R.id.radioExtintoresOptimo,
                        R.id.radioExtintoresMalEstado,
                        R.id.radioAhuyentadorOptimo,
                        R.id.radioAhuyentadorMalEstado,
                        R.id.radioAccesoPrincipalOptimo,
                        R.id.radioAccesoPrincipalMalEstado,
                        R.id.radioCandadoOptimo,
                        R.id.radioCandadoMalEstado, -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
//            val cellOTExtra = CellReference("M58")
//            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
//            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())
//
//            val cellFechaExtra = CellReference("AR58")
//            val rowFechaExtra =
//                sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
//            rowFechaExtra.createCell(cellFechaExtra.col.toInt())
//                .setCellValue(editTextFecha.text.toString())
//
//            val cellHoraExtra = CellReference("BD60")
//            val rowHoraExtra =
//                sheet.getRow(cellHoraExtra.row) ?: sheet.createRow(cellHoraExtra.row)
//            rowHoraExtra.createCell(cellHoraExtra.col.toInt())
//                .setCellValue(editTextHora.text.toString())
//
//            val cellEjecutoExtra = CellReference("K61")
//            val rowEjecutoExtra =
//                sheet.getRow(cellEjecutoExtra.row) ?: sheet.createRow(cellEjecutoExtra.row)
//            rowEjecutoExtra.createCell(cellEjecutoExtra.col.toInt())
//                .setCellValue(editTextEjecuto.text.toString())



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