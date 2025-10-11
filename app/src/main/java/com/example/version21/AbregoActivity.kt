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

class AbregoActivity : AppCompatActivity() {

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
    private val getContentFirma = registerForActivityResult(ActivityResultContracts.GetContent()) { uri: Uri? ->
        uri?.let {
            imageUriFirma = it
            imageViewFirma.setImageURI(it)
        }
    }



    private val excelFileName = "Abrego.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101



    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerConectores,
        R.id.spinnerBujesAlta,
        R.id.spinnerBujesBaja,
        R.id.spinnerTermometroAceite,
        R.id.spinnerTermometroDevanado,
        R.id.spinnerCablePotencia,
        R.id.spinnerBreaker,
        R.id.spinnerBornera,
        R.id.spinnerCableado,
        R.id.spinnerIluminacion,
        R.id.spinnerLimpieza,
        R.id.spinnerMandos,
        R.id.spinnerRelesProteccion,
        R.id.spinnerEquiposMedida,
        R.id.spinnerMandos2,
        R.id.spinnerSenalizaciones,
        R.id.spinnerBorneras,
        R.id.spinnerCableado2,
        R.id.spinnerCablesPotencia,
        R.id.spinnerAisladoresCuchillas,
        R.id.spinnerBreakerK01,
        R.id.spinnerBreakerK02,
        R.id.spinnerBreakerK03,
        R.id.spinnerBreakerK04,
        R.id.spinnerIluminacionK01,
        R.id.spinnerIluminacionK02,
        R.id.spinnerIluminacionK03,
        R.id.spinnerIluminacionK04,
        R.id.spinnerResortesK01,
        R.id.spinnerResortesK02,
        R.id.spinnerResortesK03,
        R.id.spinnerResortesK04,
        R.id.spinnerSonidoK01,
        R.id.spinnerSonidoK02,
        R.id.spinnerSonidoK03,
        R.id.spinnerSonidoK04,
        R.id.spinnerPilotosK01,
        R.id.spinnerPilotosK02,
        R.id.spinnerPilotosK03,
        R.id.spinnerPilotosK04,
        R.id.spinnerLimpiezaK01,
        R.id.spinnerLimpiezaK02,
        R.id.spinnerLimpiezaK03,
        R.id.spinnerLimpiezaK04,
        R.id.spinnerDpsK01,
        R.id.spinnerDpsK02,
        R.id.spinnerDpsK03,
        R.id.spinnerDpsK04,
        R.id.spinnerConectoresCuchillasK01,
        R.id.spinnerConectoresCuchillasK02,
        R.id.spinnerConectoresCuchillasK03,
        R.id.spinnerConectoresCuchillasK04,
        R.id.spinnerRelesProteccionMod2,
        R.id.spinnerEquiposMedidaMod2,
        R.id.spinnerMandosMod2,
        R.id.spinnerSenalizacionesMod2,
        R.id.spinnerBornerasMod2,
        R.id.spinnerCableadoMod2,
        R.id.spinnerCablesPotenciaMod2,
        R.id.spinnerAisladoresCuchillasMod2,
        R.id.spinnerBreakerABRC1_13_8kv,
        R.id.spinnerBreakerABRC2_13_8kv,
        R.id.spinnerBreakerABRC3_13_8kv,
        R.id.spinnerIluminacionABRC1_13_8kv,
        R.id.spinnerIluminacionABRC2_13_8kv,
        R.id.spinnerIluminacionABRC3_13_8kv,
        R.id.spinnerResortesABRC1_13_8kv,
        R.id.spinnerResortesABRC2_13_8kv,
        R.id.spinnerResortesABRC3_13_8kv,
        R.id.spinnerRuidosABRC1_13_8kv,
        R.id.spinnerRuidosABRC2_13_8kv,
        R.id.spinnerRuidosABRC3_13_8kv,
        R.id.spinnerPilotosABRC1_13_8kv,
        R.id.spinnerPilotosABRC2_13_8kv,
        R.id.spinnerPilotosABRC3_13_8kv,
        R.id.spinnerLimpiezaABRC1_13_8kv,
        R.id.spinnerLimpiezaABRC2_13_8kv,
        R.id.spinnerLimpiezaABRC3_13_8kv,
        R.id.spinnerDpsABRC1_13_8kv,
        R.id.spinnerDpsABRC2_13_8kv,
        R.id.spinnerDpsABRC3_13_8kv,
        R.id.spinnerConectoresCuchillasABRC1_13_8kv,
        R.id.spinnerConectoresCuchillasABRC2_13_8kv,
        R.id.spinnerConectoresCuchillasABRC3_13_8kv,
        R.id.spinnerConectores_13_8,
        R.id.spinnerBujesAlta_13_8,
        R.id.spinnerBujesBaja_13_8,
        R.id.spinnerIluminacion_13_8,
        R.id.spinnerLimpieza_13_8,
        R.id.spinnerPuestaTierra_13_8,
        R.id.spinnerCablePotencia_13_8,
        R.id.etSilicaGel

    )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "I4",
        R.id.editFecha to "AP4",
        R.id.editHora to "BJ4",
        R.id.editEjecuto to "I5",
        R.id.editObservaciones to "AL13",
        R.id.aceite to "O22",
        R.id.devando to "W22",
        R.id.etSilicaGel to "AE22",
        R.id.etPosicionConmutador to "AS22",
        R.id.editObservaciones2 to "A25",
        R.id.editObservaciones3 to "AZ33",
        R.id.editObservaciones4 to "AR48",
        R.id.radioAseoOptimo to "P61",
        R.id.radioAseoRegular to "Y61",
        R.id.radioConexionadoOptimo to "P62",
        R.id.radioConexionadoRegular to "Y62",
        R.id.radioAlarmasOptimo to "P63",
        R.id.radioAlarmasRegular to "Y63",
        R.id.editTextVoltajeLeido to "K65",
        R.id.editTextVoltajeMedido to "V65",
        R.id.editTextCorrienteLeida to "K64",
        R.id.editTextCorrienteMedida to "V64",
        R.id.editObservaciones5 to "A67",
        R.id.radioIluminationOptimo to "AO61",
        R.id.radioIluminationRegular to "AV61",
        R.id.radioAseoOptimoBattery to "AO62",
        R.id.radioAseoRegularBattery to "AV62",
        R.id.radioNivelAguaNormal to "AO63",
        R.id.radioNivelAguaBajo to "AV63",
        R.id.radioSulfatoBornesSi to "AO64",
        R.id.radioSulfatoBornesNo to "AV64",
        R.id.editVoltajeBancoBat to "AK65",
        R.id.editExtractor to "AV65",
        R.id.editObservaciones6 to "AB67",
        R.id.editObservaciones7 to "AY69",
        R.id.radioIluminacionOptimoModuloTransferencia_13_8 to "V72",
        R.id.radioIluminacionRegularModuloTransferencia_13_8 to "AG72",
        R.id.radioAseoOptimoModuloTransferencia_13_8 to "V73",
        R.id.radioAseoRegularModuloTransferencia_13_8 to "AG73",
        R.id.radioAireAcondicionadoOptimoModuloTransferencia_13_8 to "V74",
        R.id.radioAireAcondicionadoRegularModuloTransferencia_13_8 to "AG74",
        R.id.radioSensorRoedoresFuncionandoModuloTransferencia_13_8 to "V75",
        R.id.radioSensorRoedoresFueraServModuloTransferencia_13_8 to "AG75",
        R.id.editObservaciones8 to "A77",
        R.id.radioIluminacionServiciosAuxiliares_Optimo to "BF72",
        R.id.radioIluminacionServiciosAuxiliares_Regular to "BQ72",
        R.id.radioAseoServiciosAuxiliares_Optimo to "BF73",
        R.id.radioAseoServiciosAuxiliares_Regular to "BQ73",
        R.id.radioAireAcondicionadoServiciosAuxiliares_Optimo to "BF74",
        R.id.radioAireAcondicionadoServiciosAuxiliares_Regular to "BQ74",
        R.id.radioSensorRoedoresServiciosAuxiliares_Funcionando to "BF75",
        R.id.radioSensorRoedoresServiciosAuxiliares_FueraServ to "BQ75",
        R.id.editObservaciones9 to "AK77",
        R.id.radioNivelAceiteNormalPlandeTabajo4 to "N81",
        R.id.radioNivelAceiteBajoPlandeTabajo4 to "V81",
        R.id.radioNivelAguaNormalPlandeTabajo4 to "N82",
        R.id.radioNivelAguaBajoPlandeTabajo4 to "V82",
        R.id.radioNivelCombustibleNormalPlandeTabajo4 to "N83",
        R.id.radioNivelCombustibleBajoPlandeTabajo4 to "V83",
        R.id.radioIluminacionOptimoPlandeTabajo4 to "N84",
        R.id.radioIluminacionRegularPlandeTabajo4 to "V84",
        R.id.radioAseoOptimoPlandeTabajo4 to "N85",
        R.id.radioAseoRegularPlandeTabajo4 to "V85",
        R.id.editTextVoltBateriaPlandeTabajo4 to "I86",
        R.id.editTextHorasTrabajoPlandeTabajo4 to "V86",
        R.id.editObservaciones10 to "A88",
        R.id.radioIluminacionOptimaPatio to "AK81",
        R.id.radioIluminacionRegularPatio to "AR81",
        R.id.radioLumDefectuosaSiPatio to "AK82",
        R.id.radioLumDefectuosaNoPatio to "AR82",
        R.id.radioAseoOptimoPatio to "AK83",
        R.id.radioAseoRegularPatio to "AR83",
        R.id.radioMalezaAbundPatio to "AK84",
        R.id.radioMalezaEscasaPatio to "AR84",
        R.id.radioTapaCaramoOptimoPatio to "AK85",
        R.id.radioTapaCaramoMalEstPatio to "AR85",
        R.id.radioExtintoresOptimoPatio to "AK86",
        R.id.radioExtintoresMalEstPatio to "AR86",
        R.id.radioAhuyentadorRoedoresOptimoPatio to "AK87",
        R.id.radioAhuyentadorRoedoresMalEstPatio to "AR87",
        R.id.radioNivel20 to "BI27",
        R.id.radioNivel25 to "BI25",
        R.id.radioNivel80 to "BI23",
        R.id.editObservaciones11 to "AU81",
        R.id.editObservaciones12 to "W89",
        R.id.imageViewFirma to "K90",
        R.id.editCargo to "94",

        // Spinners
        R.id.spinnerConectores to "M13",
        R.id.spinnerBujesAlta to "M14",
        R.id.spinnerBujesBaja to "M15",
        R.id.spinnerTermometroAceite to "M16",
        R.id.spinnerTermometroDevanado to "M17",
        R.id.spinnerCablePotencia to "M18",
        R.id.spinnerBreaker to "AE13",
        R.id.spinnerBornera to "AE14",
        R.id.spinnerCableado to "AE15",
        R.id.spinnerIluminacion to "AE16",
        R.id.spinnerLimpieza to "AE17",
        R.id.spinnerMandos to "AE18",
        R.id.spinnerRelesProteccion to "K33",
        R.id.spinnerEquiposMedida to "K34",
        R.id.spinnerMandos2 to "K35",
        R.id.spinnerSenalizaciones to "K36",
        R.id.spinnerBorneras to "K37",
        R.id.spinnerCableado2 to "K38",
        R.id.spinnerCablesPotencia to "K39",
        R.id.spinnerAisladoresCuchillas to "K40",
        R.id.spinnerBreakerK01 to "AB33",
        R.id.spinnerBreakerK02 to "AH33",
        R.id.spinnerBreakerK03 to "AN33",
        R.id.spinnerBreakerK04 to "AT33",
        R.id.spinnerIluminacionK01 to "AB34",
        R.id.spinnerIluminacionK02 to "AH34",
        R.id.spinnerIluminacionK03 to "AN34",
        R.id.spinnerIluminacionK04 to "AT34",
        R.id.spinnerResortesK01 to "AB35",
        R.id.spinnerResortesK02 to "AH35",
        R.id.spinnerResortesK03 to "AN35",
        R.id.spinnerResortesK04 to "AT35",
        R.id.spinnerSonidoK01 to "AB36",
        R.id.spinnerSonidoK02 to "AH36",
        R.id.spinnerSonidoK03 to "AN36",
        R.id.spinnerSonidoK04 to "AT36",
        R.id.spinnerPilotosK01 to "AB37",
        R.id.spinnerPilotosK02 to "AH37",
        R.id.spinnerPilotosK03 to "AN37",
        R.id.spinnerPilotosK04 to "AT37",
        R.id.spinnerLimpiezaK01 to "AB38",
        R.id.spinnerLimpiezaK02 to "AH38",
        R.id.spinnerLimpiezaK03 to "AN38",
        R.id.spinnerLimpiezaK04 to "AT38",
        R.id.spinnerDpsK01 to "AB39",
        R.id.spinnerDpsK02 to "AH39",
        R.id.spinnerDpsK03 to "AN39",
        R.id.spinnerDpsK04 to "AT39",
        R.id.spinnerConectoresCuchillasK01 to "AB40",
        R.id.spinnerConectoresCuchillasK02 to "AH40",
        R.id.spinnerConectoresCuchillasK03 to "AN40",
        R.id.spinnerConectoresCuchillasK04 to "AT40",
        R.id.EditTextNoMarniobrasK01 to "AB41",
        R.id.EditTextNoManiobrasK02 to "AH41",
        R.id.EditTextNoManiobrasK03 to "AN41",
        R.id.EditTextNoManiobrasK04 to "AT41",
        R.id.spinnerRelesProteccionMod2 to "K48",
        R.id.spinnerEquiposMedidaMod2 to "K49",
        R.id.spinnerMandosMod2 to "K50",
        R.id.spinnerSenalizacionesMod2 to "K51",
        R.id.spinnerBornerasMod2 to "K52",
        R.id.spinnerCableadoMod2 to "K53",
        R.id.spinnerCablesPotenciaMod2 to "K54",
        R.id.spinnerAisladoresCuchillasMod2 to "K55",
        R.id.spinnerBreakerABRC1_13_8kv to "AB48",
        R.id.spinnerBreakerABRC2_13_8kv to "AH48",
        R.id.spinnerBreakerABRC3_13_8kv to "AM48",
        R.id.spinnerIluminacionABRC1_13_8kv to "AB49",
        R.id.spinnerIluminacionABRC2_13_8kv to "AH49",
        R.id.spinnerIluminacionABRC3_13_8kv to "AM49",
        R.id.spinnerResortesABRC1_13_8kv to "AB50",
        R.id.spinnerResortesABRC2_13_8kv to "AH50",
        R.id.spinnerResortesABRC3_13_8kv to "AM50",
        R.id.spinnerRuidosABRC1_13_8kv to "AB51",
        R.id.spinnerRuidosABRC2_13_8kv to "AH51",
        R.id.spinnerRuidosABRC3_13_8kv to "AM51",
        R.id.spinnerPilotosABRC1_13_8kv to "AB52",
        R.id.spinnerPilotosABRC2_13_8kv to "AH52",
        R.id.spinnerPilotosABRC3_13_8kv to "AM52",
        R.id.spinnerLimpiezaABRC1_13_8kv to "AB53",
        R.id.spinnerLimpiezaABRC2_13_8kv to "AH53",
        R.id.spinnerLimpiezaABRC3_13_8kv to "AM53",
        R.id.spinnerDpsABRC1_13_8kv to "AB54",
        R.id.spinnerDpsABRC2_13_8kv to "AH54",
        R.id.spinnerDpsABRC3_13_8kv to "AM54",
        R.id.spinnerConectoresCuchillasABRC1_13_8kv to "AB55",
        R.id.spinnerConectoresCuchillasABRC2_13_8kv to "AH55",
        R.id.spinnerConectoresCuchillasABRC3_13_8kv to "AM55",
        R.id.EditTextNoManiobrasABRC1_13_8kv to "AB56",
        R.id.EditTextNoManiobrasABRC2_13_8kv to "AH56",
        R.id.EditTextNoManiobrasABRC3_13_8kv to "AM56",
        R.id.spinnerConectores_13_8 to "BL61",
        R.id.spinnerBujesAlta_13_8 to "BL62",
        R.id.spinnerBujesBaja_13_8 to "BL63",
        R.id.spinnerIluminacion_13_8 to "BL64",
        R.id.spinnerLimpieza_13_8 to "BL65",
        R.id.spinnerPuestaTierra_13_8 to "BL66",
        R.id.spinnerCablePotencia_13_8 to "BL67"
    )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.abrego)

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
        radioGroupAseo = findViewById(R.id.radioGroupAseo)
        radioGroupConexionado = findViewById(R.id.radioGroupConexionado)
        radioGroupAlarmas = findViewById(R.id.radioGroupAlarmas)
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

            override fun getDropDownView(position: Int, convertView: View?, parent: ViewGroup): View {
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
                    setPadding(32, 16, 16, 16) // Más padding a la izquierda para mejor visualización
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


        // Listener para Aseo
        radioGroupAseo.setOnCheckedChangeListener { _, checkedId ->
            valoresSeleccionados[R.id.radioAseoOptimo] = if (checkedId == R.id.radioAseoOptimo) "X" else ""
            valoresSeleccionados[R.id.radioAseoRegular] = if (checkedId == R.id.radioAseoRegular) "X" else ""
        }

        // Listener para Conexionado
        radioGroupConexionado.setOnCheckedChangeListener { _, checkedId ->
            valoresSeleccionados[R.id.radioConexionadoOptimo] = if (checkedId == R.id.radioConexionadoOptimo) "X" else ""
            valoresSeleccionados[R.id.radioConexionadoRegular] = if (checkedId == R.id.radioConexionadoRegular) "X" else ""
        }

        // Listener para Alarmas
        radioGroupAlarmas.setOnCheckedChangeListener { _, checkedId ->
            valoresSeleccionados[R.id.radioAlarmasOptimo] = if (checkedId == R.id.radioAlarmasOptimo) "X" else ""
            valoresSeleccionados[R.id.radioAlarmasRegular] = if (checkedId == R.id.radioAlarmasRegular) "X" else ""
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
        DatePickerDialog(this,
            { _, year, monthOfYear, dayOfMonth ->
                editTextFecha.setText(String.format("%02d/%02d/%04d", dayOfMonth, monthOfYear + 1, year))
            },
            c.get(Calendar.YEAR), c.get(Calendar.MONTH), c.get(Calendar.DAY_OF_MONTH)
        ).show()
    }

    private fun showTimePickerDialog() {
        val c = Calendar.getInstance()
        TimePickerDialog(this,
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
                        R.id.editNumeroOT, R.id.editFecha, R.id.editHora, R.id.editEjecuto,
                        R.id.editObservaciones, R.id.aceite, R.id.devando,
                        R.id.etPosicionConmutador, R.id.editObservaciones2, R.id.editObservaciones3,
                        R.id.editObservaciones4, R.id.editTextVoltajeLeido, R.id.editTextVoltajeMedido,
                        R.id.editTextCorrienteLeida, R.id.editTextCorrienteMedida, R.id.editObservaciones5,
                        R.id.editVoltajeBancoBat, R.id.editExtractor, R.id.editObservaciones6, R.id.editObservaciones7,
                        R.id.editObservaciones8, R.id.editObservaciones9, R.id.editTextVoltBateriaPlandeTabajo4,
                        R.id.editTextHorasTrabajoPlandeTabajo4, R.id.editObservaciones10, R.id.EditTextNoMarniobrasK01, R.id.EditTextNoManiobrasK02,
                        R.id.EditTextNoManiobrasK03, R.id.EditTextNoManiobrasK04, R.id.EditTextNoManiobrasABRC1_13_8kv,
                        R.id.EditTextNoManiobrasABRC2_13_8kv, R.id.EditTextNoManiobrasABRC3_13_8kv, R.id.editObservaciones11,
                        R.id.editObservaciones12 -> {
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


                        R.id.radioAseoOptimo, R.id.radioAseoRegular,
                        R.id.radioConexionadoOptimo, R.id.radioConexionadoRegular,
                        R.id.radioAlarmasOptimo, R.id.radioAlarmasRegular, R.id.radioIluminationOptimo, R.id.radioIluminationRegular, R.id.radioAseoOptimoBattery,
                        R.id.radioAseoRegularBattery, R.id.radioConexionadoOptimo, R.id.radioConexionadoRegular,
                        R.id.radioNivelAguaNormal, R.id.radioNivelAguaBajo, R.id.radioSulfatoBornesSi,
                        R.id.radioSulfatoBornesNo, R.id.radioIluminacionOptimoModuloTransferencia_13_8,
                        R.id.radioIluminacionRegularModuloTransferencia_13_8, R.id.radioAseoOptimoModuloTransferencia_13_8,
                        R.id.radioAseoRegularModuloTransferencia_13_8, R.id.radioAireAcondicionadoOptimoModuloTransferencia_13_8,
                        R.id.radioAireAcondicionadoRegularModuloTransferencia_13_8, R.id.radioSensorRoedoresFuncionandoModuloTransferencia_13_8,
                        R.id.radioSensorRoedoresFueraServModuloTransferencia_13_8, R.id.radioIluminacionServiciosAuxiliares_Optimo,
                        R.id.radioIluminacionServiciosAuxiliares_Regular, R.id.radioAseoServiciosAuxiliares_Optimo,
                        R.id.radioAseoServiciosAuxiliares_Regular, R.id.radioAireAcondicionadoServiciosAuxiliares_Optimo,
                        R.id.radioAireAcondicionadoServiciosAuxiliares_Regular, R.id.radioSensorRoedoresServiciosAuxiliares_Funcionando,
                        R.id.radioSensorRoedoresServiciosAuxiliares_FueraServ, R.id.radioNivelAceiteNormalPlandeTabajo4,
                        R.id.radioNivelAceiteBajoPlandeTabajo4, R.id.radioNivelAguaNormalPlandeTabajo4, R.id.radioNivelAguaBajoPlandeTabajo4,
                        R.id.radioNivelCombustibleNormalPlandeTabajo4, R.id.radioNivelCombustibleBajoPlandeTabajo4,
                        R.id.radioIluminacionOptimoPlandeTabajo4, R.id.radioIluminacionRegularPlandeTabajo4,
                        R.id.radioAseoOptimoPlandeTabajo4, R.id.radioAseoRegularPlandeTabajo4, R.id.radioIluminacionOptimaPatio,
                        R.id.radioIluminacionRegularPatio, R.id.radioLumDefectuosaSiPatio, R.id.radioLumDefectuosaNoPatio, R.id.radioAseoOptimoPatio, R.id.radioAseoRegularPatio, R.id.radioMalezaAbundPatio, R.id.radioMalezaEscasaPatio, R.id.radioTapaCaramoOptimoPatio,
                        R.id.radioTapaCaramoMalEstPatio, R.id.radioExtintoresOptimoPatio, R.id.radioExtintoresMalEstPatio, R.id.radioAhuyentadorRoedoresOptimoPatio,
                        R.id.radioAhuyentadorRoedoresMalEstPatio, R.id.radioNivel20, R.id.radioNivel25, R.id.radioNivel80 -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
            val cellOTExtra = CellReference("I58")
            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())

            val cellFechaExtra = CellReference("AP58")
            val rowFechaExtra = sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
            rowFechaExtra.createCell(cellFechaExtra.col.toInt()).setCellValue(editTextFecha.text.toString())

            val cellEjecutoExtra = CellReference("K92")
            val rowEjecutoExtra = sheet.getRow(cellEjecutoExtra.row) ?: sheet.createRow(cellEjecutoExtra.row)
            rowEjecutoExtra.createCell(cellEjecutoExtra.col.toInt()).setCellValue(editTextEjecuto.text.toString())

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
                put(MediaStore.MediaColumns.MIME_TYPE, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS)
            }

            contentResolver.insert(MediaStore.Files.getContentUri("external"), contentValues)?.let { uri ->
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
            val downloadsDir = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS)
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