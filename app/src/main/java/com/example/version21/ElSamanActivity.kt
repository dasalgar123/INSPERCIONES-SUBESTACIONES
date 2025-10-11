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

class ElSamanActivity : AppCompatActivity() {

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


    private val excelFileName = "Saman.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101


    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinner_estado_fisico_tanque,
        R.id.spinner_estado_fisico_gabinete,
        R.id.spinner_breakers,
        R.id.spinner_display,
        R.id.spinner_aseo_gabinete,
        R.id.spinner_op_remota,
        R.id.spinner_prueba_ac,
        R.id.spinner_prueba_dc,
        R.id.spinner_estado_fisico_equipo,
        R.id.spinner_conexiones_entrada,
        R.id.spinner_conexionado_salida,
        R.id.spinner_conductores_puesta_tierra,
        R.id.spinner_conexiones_puesta_tierra,
        R.id.spinner_estado_fisico_equipo_2,
        R.id.spinner_conexiones_entrada_2,
        R.id.spinner_conexionado_salida_2,
        R.id.spinner_conductores_puesta_tierra_2,
        R.id.spinner_conexiones_puesta_tierra_2,
        R.id.spinner_silica_gel,
        R.id.spinner_estado_fisico_tanque_2,
        R.id.spinner_estado_fisico_gabinete_2,
        R.id.spinner_breakers_2,
        R.id.spinner_display_2,
        R.id.spinner_aseo_gabinete_2,
        R.id.spinner_op_remota_2,
        R.id.spinner_prueba_ac_2,
        R.id.spinner_prueba_dc_2,
        R.id.spinner_estado_fisico_tanque_3,
        R.id.spinner_estado_fisico_gabinete_3,
        R.id.spinner_breakers_3,
        R.id.spinner_display_3,
        R.id.spinner_aseo_gabinete_3,
        R.id.spinner_op_remota_3,
        R.id.spinner_prueba_ac_3,
        R.id.spinner_prueba_dc_3,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "K5",
        R.id.editFecha to "AP5",
        R.id.editHora to "BD5",
        R.id.editEjecuto to "K6",
        R.id.editText_no_maniobras to "P22",
        R.id.editObservaciones to "U20",
        R.id.edit_fase_r_alta to "G30",
        R.id.edit_fase_r_baja to "K30",
        R.id.edit_fase_s_alta to "G31",
        R.id.edit_fase_s_baja to "K31",
        R.id.edit_fase_t_alta to "G32",
        R.id.edit_fase_t_baja to "K32",
        R.id.edit_aceite to "Q26",
        R.id.edit_dev_at to "V26",
        R.id.edit_dev_bt to "AA26",
        R.id.edit_posicion_conmutador to "AP26",
        R.id.editObservaciones2 to "Q29",
        R.id.editText_no_maniobras_2 to "P45",
        R.id.editText_no_maniobras_3 to "AK45",
        R.id.editObservaciones3 to "AQ35",
        R.id.editObservaciones4 to "B55",
        R.id.editObservaciones5 to "AI59",
        R.id.editCargo to "I66",
        R.id.imageViewFirma to "J62",


                //Radio Buttons
        R.id.radioCuba20 to "BB31",
        R.id.radioCuba25 to "BB29",
        R.id.radioCuba80 to "BB27",
        R.id.radioIluminacionOptimo to "V49",
        R.id.radioIluminacionRegular to "AE49",
        R.id.radioAseoModuloOptimo to "V50",
        R.id.radioAseoModuloRegular to "AE50",
        R.id.radioEstadoEquiposOptimo to "V51",
        R.id.radioEstadoEquiposAnormal to "AE51",
        R.id.radioUPSOptimo to "V52",
        R.id.radioUPSAnormal to "AE52",
        R.id.radioBreakersBajaTensionOptimo to "V53",
        R.id.radioBreakersBajaTensionAnormal to "AE53",
        R.id.radioIluminacionIGOptimo to "BA49",
        R.id.radioIluminacionIGRegular to "BI49",
        R.id.radioAseoIGOptimo to "BA50",
        R.id.radioAseoIGRegular to "BI50",
        R.id.radioMalezaEscaza to "BA51",
        R.id.radioMalezaAbundante to "BI51",
        R.id.radioEncerramientoOptimo to "BA52",
        R.id.radioEncerramientoRegular to "BI52",
        R.id.radioLuminariasOptimo to "BA53",
        R.id.radioLuminariasRegular to "BI53",
        R.id.radioTapasCarcamosOptimo to "BA54",
        R.id.radioTapasCarcamosMalEst to "BI54",
        R.id.radioExtintoresOptimo to "BA55",
        R.id.radioExtintoresMalEst to "BI55",
        R.id.radioAhuyentadoresAvifaunaOptimo to "BA56",
        R.id.radioAhuyentadoresAvifaunaMalEst to "BI56",


        // Spinners
        R.id.spinner_estado_fisico_tanque to "P14",
        R.id.spinner_estado_fisico_gabinete to "P15",
        R.id.spinner_breakers to "P16",
        R.id.spinner_display to "P17",
        R.id.spinner_aseo_gabinete to "P18",
        R.id.spinner_op_remota to "P19",
        R.id.spinner_prueba_ac to "P20",
        R.id.spinner_prueba_dc to "P21",
        R.id.spinner_estado_fisico_equipo to "AK14",
        R.id.spinner_conexiones_entrada to "AK15",
        R.id.spinner_conexionado_salida to "AK16",
        R.id.spinner_conductores_puesta_tierra to "AK17",
        R.id.spinner_conexiones_puesta_tierra to "AK18",
        R.id.spinner_estado_fisico_equipo_2 to "BF14",
        R.id.spinner_conexiones_entrada_2 to "BF15",
        R.id.spinner_conexionado_salida_2 to "BF16",
        R.id.spinner_conductores_puesta_tierra_2 to "BF17",
        R.id.spinner_conexiones_puesta_tierra_2 to "BF18",
        R.id.spinner_silica_gel to "AG26",
        R.id.spinner_estado_fisico_tanque_2 to "P37",
        R.id.spinner_estado_fisico_gabinete_2 to "P38",
        R.id.spinner_breakers_2 to "P39",
        R.id.spinner_display_2 to "P40",
        R.id.spinner_aseo_gabinete_2 to "P41",
        R.id.spinner_op_remota_2 to "P42",
        R.id.spinner_prueba_ac_2 to "P43",
        R.id.spinner_prueba_dc_2 to "P44",
        R.id.spinner_estado_fisico_tanque_3 to "AK37",
        R.id.spinner_estado_fisico_gabinete_3 to "AK38",
        R.id.spinner_breakers_3 to "AK39",
        R.id.spinner_display_3 to "AK40",
        R.id.spinner_aseo_gabinete_3 to "AK42",
        R.id.spinner_op_remota_3 to "AK42",
        R.id.spinner_prueba_ac_3 to "AK43",
        R.id.spinner_prueba_dc_3 to "AK44",




        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.saman)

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
                        R.id.editText_no_maniobras,
                        R.id.editObservaciones,
                        R.id.edit_fase_r_alta,
                        R.id.edit_fase_r_baja,
                        R.id.edit_fase_s_alta,
                        R.id.edit_fase_s_baja,
                        R.id.edit_fase_t_alta,
                        R.id.edit_fase_t_baja,
                        R.id.edit_aceite,
                        R.id.edit_dev_at,
                        R.id.edit_dev_bt,
                        R.id.edit_posicion_conmutador,
                        R.id.editObservaciones2,
                        R.id.editText_no_maniobras_2,
                        R.id.editText_no_maniobras_3,
                        R.id.editObservaciones3,
                        R.id.editObservaciones4,
                        R.id.editObservaciones5,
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
                                        anchor.setRow2(cell.rowIndex + 2)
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
                        R.id.radioIluminacionOptimo,
                        R.id.radioIluminacionRegular,
                        R.id.radioAseoModuloOptimo,
                        R.id.radioAseoModuloRegular,
                        R.id.radioEstadoEquiposOptimo,
                        R.id.radioEstadoEquiposAnormal,
                        R.id.radioUPSOptimo,
                        R.id.radioUPSAnormal,
                        R.id.radioBreakersBajaTensionOptimo,
                        R.id.radioBreakersBajaTensionAnormal,
                        R.id.radioIluminacionIGOptimo,
                        R.id.radioIluminacionIGRegular,
                        R.id.radioAseoIGOptimo,
                        R.id.radioAseoIGRegular,
                        R.id.radioMalezaEscaza,
                        R.id.radioMalezaAbundante,
                        R.id.radioEncerramientoOptimo,
                        R.id.radioEncerramientoRegular,
                        R.id.radioLuminariasOptimo,
                        R.id.radioLuminariasRegular,
                        R.id.radioTapasCarcamosOptimo,
                        R.id.radioTapasCarcamosMalEst,
                        R.id.radioExtintoresOptimo,
                        R.id.radioExtintoresMalEst,
                        R.id.radioAhuyentadoresAvifaunaOptimo,
                        R.id.radioAhuyentadoresAvifaunaMalEst, -> {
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

//            val cellFechaExtra = CellReference("AR58")
//            val rowFechaExtra =
//                sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
//            rowFechaExtra.createCell(cellFechaExtra.col.toInt())
//                .setCellValue(editTextFecha.text.toString())

//            val cellHoraExtra = CellReference("BD60")
//            val rowHoraExtra =
//                sheet.getRow(cellHoraExtra.row) ?: sheet.createRow(cellHoraExtra.row)
//            rowHoraExtra.createCell(cellHoraExtra.col.toInt())
//                .setCellValue(editTextHora.text.toString())
//
            val cellEjecutoExtra = CellReference("I64")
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