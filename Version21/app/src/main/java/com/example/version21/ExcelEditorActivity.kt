package com.example.version21

import android.app.AlertDialog
import android.app.DatePickerDialog
import android.app.TimePickerDialog
import android.content.Intent
import android.graphics.Color
import android.net.Uri
import android.os.Bundle
import android.os.Environment
import android.text.InputType
import android.view.ViewGroup
import android.util.Log
import android.view.Gravity
import android.view.View
import android.widget.*
import androidx.appcompat.app.AppCompatActivity
import androidx.core.content.FileProvider
import kotlinx.coroutines.*
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.util.CellReference
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import java.io.*
import java.text.SimpleDateFormat
import android.graphics.Typeface
import java.util.*

class ExcelEditorActivity : AppCompatActivity() {
    private lateinit var contenedor: LinearLayout
    private lateinit var progressBar: ProgressBar
    private lateinit var editNumeroOT: EditText
    private lateinit var editFecha: EditText
    private lateinit var editHora: EditText
    private lateinit var editEjecuto: EditText
    private lateinit var excelFile: File
    private val opcionesEstado = arrayOf("✓", "X", "P", "U")

    private val componentes1 = listOf(
        "Porcelana", "Conectores", "Borneras", "Cableado",
        "Breaker", "Iluminacion", "Tablero de aceite hidraulico"
    )

    private val componentes2 = listOf(
        "Limpieza", "Sistema hidráulico", "Mandos", "Pilotos",
        "Sistema mecánico", "Nivel de aceite hidráulico", "Número Operaciones"
    )

    private val componentesTransformadores = listOf(
        "Conectores", "Porcelana", "Caja de agrupamiento", "Limpieza", "Cableado", "Puesta a tierra"
    )

    private val componentesSeccionadores = listOf(
        "Conectores", "Porcelana", "Mecanismo", "Accionamiento",
        "Gab. de Control", "Aisladores", "Puesta a tierra"
    )

    private val componentesAutotransformadores = listOf(
        "Conectores", "Bujes de alta", "Bujes de baja", "Siica gel", "Term. de aceite", "Term. Dev",
        "Cableado de Pot", "Breaker", "Bornera", "Cableado", "Iluminacion", "Limpieza", "Mandos", "DPS"
    )

    private val nombresSeccionadores = listOf("SL 23", "SL 13", "SA 14", "SA 18", "SA 24", "SA 28", "SA 34", "SA 38", "ST 33")
    private val nombresAutotransformadores = listOf("SIEMENS 50 MVA (R)", "ABB 50MVA", "SIEMENS 50 MVA (T)")
    private val tablaSpinners1 = mutableListOf<Triple<Spinner, Spinner, Spinner>>()
    private val tablaSpinners2 = mutableListOf<Triple<Spinner, Spinner, Spinner>>()
    private val tablaSpinnersTransformadores = mutableListOf<List<Spinner>>()
    private val tablaPresionSF6 = mutableListOf<Triple<EditText, EditText, EditText>>()
    private val tablaValoresDPS = mutableListOf<Triple<EditText, EditText, EditText>>()
    private lateinit var campoObservaciones: EditText
    private val tablaSpinnersSeccionadores = mutableListOf<List<Spinner>>()
    private lateinit var campoObservaciones2: EditText
    private val tablaSpinnersBancoautotransformadores = mutableListOf<List<Spinner>>()
    private lateinit var campoObservaciones3: EditText
    private val tablaAutotransformador = mutableListOf<Pair<EditText, EditText>>()
    private val tablatemperatura = mutableListOf<EditText>()
    private val tablatemperaturadevanados = mutableListOf<Triple<EditText, EditText, EditText>>()
    private var tablacolorsillagel  = mutableListOf<Pair<EditText, EditText>>()
    private var tablaconmutador = mutableListOf<Pair<EditText, EditText>>()
    private lateinit var campoObservaciones4: EditText
    private val tablaAutotransformador2 = mutableListOf<Pair<EditText, EditText>>()
    private val tablatemperatura2 = mutableListOf<EditText>()
    private val tablatemperaturadevanados2 = mutableListOf<Triple<EditText, EditText, EditText>>()
    private var tablacolorsillagel2  = mutableListOf<Pair<EditText, EditText>>()
    private var tablaconmutador2 = mutableListOf<Pair<EditText, EditText>>()
    private lateinit var campoObservaciones5: EditText
    private val tablaAutotransformador3 = mutableListOf<Pair<EditText, EditText>>()
    private val tablatemperatura3 = mutableListOf<EditText>()
    private val tablatemperaturadevanados3 = mutableListOf<Triple<EditText, EditText, EditText>>()
    private var tablacolorsillagel3  = mutableListOf<Pair<EditText, EditText>>()
    private var tablaconmutador3 = mutableListOf<Pair<EditText, EditText>>()
    private lateinit var campoObservaciones6: EditText
    private val tablaSpinnersinterruptores115 = mutableListOf<List<Spinner>>()
    private val presionsf6ymaniobras = mutableListOf<Pair<EditText, EditText>>()



    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.activity_excel_editor)

        contenedor = findViewById(R.id.contenedorFormulario)
        progressBar = findViewById(R.id.progressBar)

        val nombreArchivo = intent.getStringExtra("nombre_excel")
        if (nombreArchivo == "Belen.xlsx") {
            copiarYcargarFormulario(nombreArchivo!!)
        } else {
            Toast.makeText(this, "Excel no encontrado", Toast.LENGTH_SHORT).show()
        }
    }

    private fun copiarYcargarFormulario(nombreArchivo: String) {
        progressBar.visibility = View.VISIBLE
        contenedor.visibility = View.GONE

        CoroutineScope(Dispatchers.IO).launch {
            try {
                val downloadsDir = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS)
                excelFile = File(downloadsDir, nombreArchivo)

                val inputAsset = assets.open(nombreArchivo)
                val output = FileOutputStream(excelFile, false)
                inputAsset.copyTo(output)
                inputAsset.close()
                output.close()

                val inputStream = FileInputStream(excelFile)
                val workbook = XSSFWorkbook(BufferedInputStream(inputStream))
                val sheet = workbook.getSheetAt(0)

                val formatter = DataFormatter()
                val numeroOT = obtenerValorCelda(sheet, "I4", formatter)
                val fecha = obtenerValorCelda(sheet, "AQ4", formatter)
                val hora = obtenerValorCelda(sheet, "BJ4", formatter)
                val ejecuto = obtenerValorCelda(sheet, "I5", formatter)
                val observacionesIniciales = obtenerValorCelda(sheet, "AQ26", formatter)
                val observaciones2 = obtenerValorCelda(sheet, "AU31", formatter)

                withContext(Dispatchers.Main) {
                    contenedor.removeAllViews()

                    // 1. Campos principales
                    editNumeroOT = crearCampoNumerico("Número de OT", numeroOT)
                    editFecha = crearCampoFecha("Fecha", fecha)
                    editHora = crearCampoHora("Hora", hora)
                    editEjecuto = crearCampo("Ejecutó", ejecuto)

                    // 2. Tablas técnicas
                    agregarTablaInterruptores(componentes1, tablaSpinners1, "Interruptores Nivel 230 KV")
                    agregarTablaInterruptores(componentes2, tablaSpinners2, "Interruptores Nivel 230 KV")
                    agregarTablaPresionSF6()
                    agregarTablaTransformadores(sheet, formatter)
                    agregarTablaDPS()

                    // 3. Observaciones 1
                    val tituloObservaciones = TextView(this@ExcelEditorActivity).apply {
                        text = "OBSERVACIONES"
                        setPadding(0, 30, 0, 10)
                        textSize = 16f
                        setTextColor(Color.BLACK)
                    }
                    contenedor.addView(tituloObservaciones)

                    campoObservaciones = EditText(this@ExcelEditorActivity).apply {
                        layoutParams = LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT,
                            LinearLayout.LayoutParams.WRAP_CONTENT
                        )
                        inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_MULTI_LINE
                        hint = "Ingrese sus observaciones aquí"
                        setBackgroundColor(Color.WHITE)
                        setTextColor(Color.BLACK)
                        setPadding(15, 15, 15, 15)
                        gravity = Gravity.TOP or Gravity.START
                        minLines = 3
                        isVerticalScrollBarEnabled = true
                        setText(observacionesIniciales)
                    }
                    contenedor.addView(campoObservaciones)

                    // 4. Tabla de seccionadores
                    agregartablaSeccionadores(componentesSeccionadores, tablaSpinnersSeccionadores, nombresSeccionadores)

                    // 5. Observaciones 2
                    val tituloObservaciones2 = TextView(this@ExcelEditorActivity).apply {
                        text = "OBSERVACIONES"
                        setPadding(0, 30, 0, 10)
                        textSize = 16f
                        setTextColor(Color.BLACK)
                    }
                    contenedor.addView(tituloObservaciones2)

                    campoObservaciones2 = EditText(this@ExcelEditorActivity).apply {
                        layoutParams = LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT,
                            LinearLayout.LayoutParams.WRAP_CONTENT
                        )
                        inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_MULTI_LINE
                        hint = "Ingrese sus observaciones"
                        setBackgroundColor(Color.WHITE)
                        setTextColor(Color.BLACK)
                        setPadding(15, 15, 15, 15)
                        gravity = Gravity.TOP or Gravity.START
                        minLines = 3
                        isVerticalScrollBarEnabled = true
                        setText(observaciones2)
                    }
                    contenedor.addView(campoObservaciones2)

                    // 6. Tabla de Banco Autotransformadores
                    agregarTablaAutotransformadores(componentesAutotransformadores, tablaSpinnersBancoautotransformadores, nombresAutotransformadores)

                    // 7. Observaciones 3
                    val tituloObservaciones3 = TextView(this@ExcelEditorActivity).apply {
                        text = "OBSERVACIONES"
                        setPadding(0, 30, 0, 10)
                        textSize = 16f
                        setTextColor(Color.BLACK)
                    }
                    contenedor.addView(tituloObservaciones3)
                    campoObservaciones3 = EditText(this@ExcelEditorActivity).apply {
                        layoutParams = LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT,
                            LinearLayout.LayoutParams.WRAP_CONTENT
                        )
                        inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_MULTI_LINE
                        hint = "Ingrese sus observaciones aquí"
                        setBackgroundColor(Color.WHITE)
                        setTextColor(Color.BLACK)
                        setPadding(15, 15, 15, 15)
                        gravity = Gravity.TOP or Gravity.START
                        minLines = 3
                        isVerticalScrollBarEnabled = true
                        setText(observacionesIniciales)
                    }
                    contenedor.addView(campoObservaciones3)

                    // 8. Autotransformador FASE R
                    agregartablaAutotransformador()
                    agregartablaTemperatura()
                    agregarTablaTemperaturaDevanados()
                    agregartablacolorsillagel()
                    agregartablaconmutador()

                    // 9. Observaciones 4
                    val tituloObservaciones4 = TextView(this@ExcelEditorActivity).apply {
                        text = "OBSERVACIONES"
                        setPadding(0, 30, 0, 10)
                        textSize = 16f
                        setTextColor(Color.BLACK)
                    }
                    contenedor.addView(tituloObservaciones4)
                    campoObservaciones4 = EditText(this@ExcelEditorActivity).apply {
                        layoutParams = LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT,
                            LinearLayout.LayoutParams.WRAP_CONTENT
                        )
                        inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_MULTI_LINE
                        hint = "Ingrese sus observaciones aquí"
                        setBackgroundColor(Color.WHITE)
                        setTextColor(Color.BLACK)
                        setPadding(15, 15, 15, 15)
                        gravity = Gravity.TOP or Gravity.START
                        minLines = 3
                        isVerticalScrollBarEnabled = true
                        setText(observacionesIniciales)
                    }
                    contenedor.addView(campoObservaciones4)

                    // 10. Autotransformador FASE S
                    agregartablaTemperatura2()
                    agregartablaAutotransformador2()
                    agregarTablaTemperaturaDevanados2()
                    agregartablacolorsillagel2()
                    agregartablaconmutador2()

                    // 11. Observaciones 5
                    val tituloObservaciones5 = TextView(this@ExcelEditorActivity).apply {
                        text = "OBSERVACIONES"
                        setPadding(0, 30, 0, 10)
                        textSize = 16f
                        setTextColor(Color.BLACK)
                    }
                    contenedor.addView(tituloObservaciones5)
                    campoObservaciones5 = EditText(this@ExcelEditorActivity).apply {
                        layoutParams = LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT,
                            LinearLayout.LayoutParams.WRAP_CONTENT
                        )
                        inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_MULTI_LINE
                        hint = "Ingrese sus observaciones aquí"
                        setBackgroundColor(Color.WHITE)
                        setTextColor(Color.BLACK)
                        setPadding(15, 15, 15, 15)
                        gravity = Gravity.TOP or Gravity.START
                        minLines = 3
                        isVerticalScrollBarEnabled = true
                        setText(observacionesIniciales)
                    }
                    contenedor.addView(campoObservaciones5)

                    // 12. Autotransformador FASE T
                    agregartablaAutotransformador3()
                    agregartablaTemperatura3()
                    agregarTablaTemperaturaDevanados3()
                    agregartablacolorsillagel3()
                    agregartablaconmutador3()

                    // 13. Observaciones 6
                    val tituloObservaciones6 = TextView(this@ExcelEditorActivity).apply {
                        text = "OBSERVACIONES"
                        setPadding(0, 30, 0, 10)
                        textSize = 16f
                        setTextColor(Color.BLACK)
                    }
                    contenedor.addView(tituloObservaciones6)
                    campoObservaciones6 = EditText(this@ExcelEditorActivity).apply {
                        layoutParams = LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT,
                            LinearLayout.LayoutParams.WRAP_CONTENT
                        )
                        inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_MULTI_LINE
                        hint = "Ingrese sus observaciones aquí"
                        setBackgroundColor(Color.WHITE)
                        setTextColor(Color.BLACK)
                        setPadding(15, 15, 15, 15)
                        gravity = Gravity.TOP or Gravity.START
                        minLines = 3
                        isVerticalScrollBarEnabled = true
                        setText(observacionesIniciales)
                    }
                    contenedor.addView(campoObservaciones6)

                    // 14. tabla interruptores 115KV
                    agregartablaSpinnersinterruptores115()

                    //15. tabla presion sf6 y maniobras
                    agregartablaPresionSF6yManiobras()

                    // 15. Botón Guardar
                    val btnGuardar = Button(this@ExcelEditorActivity).apply {
                        text = "GUARDAR"
                        setBackgroundColor(Color.parseColor("#4CAF50"))
                        setTextColor(Color.WHITE)
                        setOnClickListener {
                            guardarDatos()
                        }
                    }
                    contenedor.addView(btnGuardar)

                    progressBar.visibility = View.GONE
                    contenedor.visibility = View.VISIBLE
                }

                inputStream.close()
                workbook.close()
            } catch (e: Exception) {
                withContext(Dispatchers.Main) {
                    progressBar.visibility = View.GONE
                    Toast.makeText(
                        this@ExcelEditorActivity,
                        "Error: ${e.message}",
                        Toast.LENGTH_LONG
                    ).show()
                }
            }
        }
    }

    private fun agregarTablaInterruptores(
        componentes: List<String>,
        tablaSpinners: MutableList<Triple<Spinner, Spinner, Spinner>>,
        titulo: String
    ) {
        val tituloTabla = TextView(this).apply {
            text = titulo
            setTextColor(Color.BLACK)
            setPadding(0, 20, 0, 10)
            textSize = 16f
        }
        contenedor.addView(tituloTabla)

        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("Componente", "IA S10", "IA S20", "IA S30").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Filas de componentes
        componentes.forEach { nombre ->
            val fila = TableRow(this).apply {
                setBackgroundColor(Color.WHITE)
            }

            TextView(this).apply {
                text = nombre
                setPadding(8, 8, 8, 8)
                setTextColor(Color.BLACK)
                fila.addView(this)
            }

            val sp1 = crearSpinner()
            val sp2 = crearSpinner()
            val sp3 = crearSpinner()
            tablaSpinners.add(Triple(sp1, sp2, sp3))

            fila.addView(sp1)
            fila.addView(sp2)
            fila.addView(sp3)

            tablaLayout.addView(fila)
        }

        val scroll = HorizontalScrollView(this)
        scroll.addView(tablaLayout)
        contenedor.addView(scroll)
    }

    private fun agregartablaSpinnersinterruptores115() {
        // Title
        val tituloTabla = TextView(this).apply {
            text = "INTERRUPTORES DE 115 KV"
            setTextColor(Color.BLACK)
            setTypeface(null, Typeface.BOLD)
            textSize = 18f
            gravity = Gravity.CENTER
            setPadding(0, 20, 0, 30)
        }
        contenedor.addView(tituloTabla)

        // Horizontal scroll container
        val horizontalScrollView = HorizontalScrollView(this).apply {
            layoutParams = ViewGroup.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT
            )
        }

        // Main table
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.WRAP_CONTENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Header row
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        // Column headers
        listOf(
            "INTERRUPTORES", "IA 320", "IA 420", "IA 520", "IA 620",
            "IA 720", "IA 120", "IA 920", "IA 220", "IA 820"
        ).forEach { headerText ->
            TextView(this).apply {
                text = headerText
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                setTypeface(null, Typeface.BOLD)
                layoutParams = TableRow.LayoutParams(150, TableRow.LayoutParams.WRAP_CONTENT)
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Component rows with cell references
        val componentes = listOf(
            "Estado", "Porcelana", "Conectores", "Presion de SF6", "Borneras",
            "Cableado", "Breaker", "Iluminacion", "Limpieza", "Sistema hidraulico",
            "Nivel hidraulico", "Mandos", "Pilotos", "Sistema mecanico", "Gab. Control",
            "Aisladores", "Puesta a tierra", "DPS"
        )

        val referenciasCeldas = listOf(
            listOf(), // Estado doesn't have specific cells in your image
            listOf("L85", "P85", "T85", "X85", "AB85", "AF85", "AJ85", "AN85", "AR85"), // Porcelana
            listOf("L86", "P86", "T86", "X86", "AB86", "AF86", "AJ86", "AN86", "AR86"), // Conectores
            listOf("L87", "P87", "T87", "X87", "AB87", "AF87", "AJ87", "AN87", "AR87"), // Presion SF6
            listOf("L88", "P88", "T88", "X88", "AB88", "AF88", "AJ88", "AN88", "AR88"), // Borneras
            listOf("L89", "P89", "T89", "X89", "AB89", "AF89", "AJ89", "AN89", "AR89"), // Cableado
            listOf("L90", "P90", "T90", "X90", "AB90", "AF90", "AJ90", "AN90", "AR90"), // Breaker
            listOf("L91", "P91", "T91", "X91", "AB91", "AF91", "AJ91", "AN91", "AR91"), // Iluminacion
            listOf("L92", "P92", "T92", "X92", "AB92", "AF92", "AJ92", "AN92", "AR92"), // Limpieza
            listOf("L93", "P93", "T93", "X93", "AB93", "AF93", "AJ93", "AN93", "AR93"), // Sistema hidraulico
            listOf("L94", "P94", "T94", "X94", "AB94", "AF94", "AJ94", "AN94", "AR94"), // Nivel hidraulico
            listOf("L95", "P95", "T95", "X95", "AB95", "AF95", "AJ95", "AN95", "AR95"), // Mandos
            listOf("L96", "P96", "T96", "X96", "AB96", "AF96", "AJ96", "AN96", "AR96"), // Pilotos
            listOf("L97", "P97", "T97", "X97", "AB97", "AF97", "AJ97", "AN97", "AR97"), // Sistema mecanico
            listOf("L98", "P98", "T98", "X98", "AB98", "AF98", "AJ98", "AN98", "AR98"), // Gab. Control
            listOf("L99", "P99", "T99", "X99", "AB99", "AF99", "AJ99", "AN99", "AR99"), // Aisladores
            listOf("L100", "P100", "T100", "X100", "AB100", "AF100", "AJ100", "AN100", "AR100"), // Puesta a tierra
            listOf("L101", "P101", "T101", "X101", "AB101", "AF101", "AJ101", "AN101", "AR101")  // DPS
        )

        componentes.forEachIndexed { index, componente ->
            val fila = TableRow(this).apply {
                layoutParams = TableRow.LayoutParams(
                    TableRow.LayoutParams.WRAP_CONTENT,
                    TableRow.LayoutParams.WRAP_CONTENT
                )
                setBackgroundColor(Color.WHITE)
            }

            // Component name
            TextView(this).apply {
                text = componente
                setPadding(8, 8, 8, 8)
                setTextColor(Color.BLACK)
                gravity = Gravity.START
                layoutParams = TableRow.LayoutParams(200, TableRow.LayoutParams.WRAP_CONTENT)
                fila.addView(this)
            }

            // Spinners for each column
            val spinnersFila = mutableListOf<Spinner>()
            repeat(9) { colIndex ->
                val spinner = crearSpinner().apply {
                    layoutParams = TableRow.LayoutParams(150, TableRow.LayoutParams.WRAP_CONTENT)
                    // Store cell reference as tag if available
                    if (index > 0 && colIndex < referenciasCeldas[index-1].size) {
                        tag = referenciasCeldas[index-1][colIndex]
                    }
                }
                fila.addView(spinner)
                spinnersFila.add(spinner)
            }

            tablaSpinnersinterruptores115.add(spinnersFila)
            tablaLayout.addView(fila)
        }

        horizontalScrollView.addView(tablaLayout)
        contenedor.addView(horizontalScrollView)
    }



    private fun agregarTablaTransformadores(
        sheet: org.apache.poi.ss.usermodel.Sheet,
        formatter: DataFormatter
    ) {
        val tituloTabla = TextView(this).apply {
            text = "Transformadores de tension, corriente 230KV"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado de la tabla
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        val encabezadoDetalle = TextView(this).apply {
            text = "DETALLE"
            setPadding(12, 12, 12, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
        }
        filaEncabezado.addView(encabezadoDetalle)

        val encabezadoTCs = TextView(this).apply {
            text = "TC'S"
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
        }
        val layoutParamsTCs = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 3f)
        encabezadoTCs.layoutParams = layoutParamsTCs
        filaEncabezado.addView(encabezadoTCs)

        val encabezadoTPs = TextView(this).apply {
            text = "TP'S"
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
        }
        val layoutParamsTPs = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 2f)
        encabezadoTPs.layoutParams = layoutParamsTPs
        filaEncabezado.addView(encabezadoTPs)

        val encabezadoDPS = TextView(this).apply {
            text = "DPS"
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
        }
        val layoutParamsDPS = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 2f)
        encabezadoDPS.layoutParams = layoutParamsDPS
        filaEncabezado.addView(encabezadoDPS)

        tablaLayout.addView(filaEncabezado)

        // Línea de separación
        val separadorPrincipal = View(this).apply {
            layoutParams = TableRow.LayoutParams(TableRow.LayoutParams.MATCH_PARENT, 2)
            setBackgroundColor(Color.DKGRAY)
        }
        tablaLayout.addView(TableRow(this).apply { addView(separadorPrincipal) })

        // Subencabezado
        val filaSubEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        val detalleVacio = TextView(this).apply {
            setPadding(12, 12, 12, 12)
        }
        filaSubEncabezado.addView(detalleVacio)

        val subencabezados =
            listOf("TI S10", "TI S20", "TI S30", "TU S10", "TU S20", "TU S10", "TU S20")
        subencabezados.forEach {
            val txt = TextView(this).apply {
                text = it
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 12f
                setPadding(8, 8, 8, 8)
            }
            filaSubEncabezado.addView(txt)
        }
        tablaLayout.addView(filaSubEncabezado)

        // Línea de separación
        val separadorSubencabezado = View(this).apply {
            layoutParams = TableRow.LayoutParams(TableRow.LayoutParams.MATCH_PARENT, 1)
            setBackgroundColor(Color.GRAY)
        }
        tablaLayout.addView(TableRow(this).apply { addView(separadorSubencabezado) })

        // Filas de componentes
        componentesTransformadores.forEachIndexed { index, nombre ->
            val fila = TableRow(this).apply {
                setBackgroundColor(Color.WHITE)
            }

            val txtNombre = TextView(this).apply {
                text = nombre
                setPadding(8, 8, 8, 8)
                setTextColor(Color.BLACK)
            }
            fila.addView(txtNombre)
            val spinnersFila = mutableListOf<Spinner>()
            for (i in 0..6) {
                val spinner = crearSpinner()
                fila.addView(spinner)
                spinnersFila.add(spinner)
            }

            // Cargar valores iniciales desde Excel
            val valorTIS10 = obtenerValorCelda(
                sheet, when (index) {
                    0 -> "H23" // Conectores
                    1 -> "H24" // Porcelana
                    2 -> "H25" // Caja de agrupamiento
                    3 -> "H26" // Limpieza
                    4 -> "H27" // Cableado
                    5 -> "H28" // Puesta a tierra
                    else -> ""
                }, formatter
            )

            val valorTIS20 = obtenerValorCelda(
                sheet, when (index) {
                    0 -> "L23"
                    1 -> "L24"
                    2 -> "L25"
                    3 -> "L26"
                    4 -> "L27"
                    5 -> "L28"
                    else -> ""
                }, formatter
            )

            val indiceTIS10 = opcionesEstado.indexOf(valorTIS10)
            if (indiceTIS10 != -1 && spinnersFila.isNotEmpty()) {
                spinnersFila[0].setSelection(indiceTIS10)
            }

            val indiceTIS20 = opcionesEstado.indexOf(valorTIS20)
            if (indiceTIS20 != -1 && spinnersFila.size > 1) {
                spinnersFila[1].setSelection(indiceTIS20)
            }

            tablaSpinnersTransformadores.add(spinnersFila)
            tablaLayout.addView(fila)
        }

        val scroll = HorizontalScrollView(this)
        scroll.addView(tablaLayout)
        contenedor.addView(scroll)
    }

    private fun agregarTablaDPS() {
        val tituloTablaDPS = TextView(this).apply {
            text = "DPS 230KV"
            setPadding(0, 30, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTablaDPS)

        val tablaLayoutDPS = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        val filaEncabezadoDPS = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("CONT. DESC. DPS", "FASE R", "FASE S", "FASE T").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezadoDPS.addView(this)
            }
        }
        tablaLayoutDPS.addView(filaEncabezadoDPS)

        listOf("LINEA SAN MATEO", "LINEA TERMOTAS.").forEach { descripcion ->
            val fila = TableRow(this).apply {
                setBackgroundColor(Color.WHITE)
            }

            TextView(this).apply {
                text = descripcion
                setPadding(8, 8, 8, 8)
                setTextColor(Color.BLACK)
                fila.addView(this)
            }

            val campoFaseR = crearEditTextDecimal()
            val campoFaseS = crearEditTextDecimal()
            val campoFaseT = crearEditTextDecimal()

            tablaValoresDPS.add(Triple(campoFaseR, campoFaseS, campoFaseT))

            fila.addView(campoFaseR)
            fila.addView(campoFaseS)
            fila.addView(campoFaseT)

            tablaLayoutDPS.addView(fila)
        }

        val scrollDPS = HorizontalScrollView(this)
        scrollDPS.addView(tablaLayoutDPS)
        contenedor.addView(scrollDPS)
    }

    private fun agregarTablaPresionSF6() {
        val titulo = TextView(this).apply {
            text = "Presión SF6 (kPa)"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(titulo)

        val fases = listOf("R", "S", "T")
        val inspecciones = listOf("IA S10", "IA S20", "IA S30")
        inspecciones.forEachIndexed { i, inspeccion ->
            val fila = LinearLayout(this).apply {
                orientation = LinearLayout.HORIZONTAL
                setPadding(0, 5, 0, 5)
            }

            val tituloFila = TextView(this).apply {
                text = inspeccion
                setPadding(10, 0, 30, 0)
                setTextColor(Color.BLACK)
            }
            fila.addView(tituloFila)

            val campoR = crearEditTextNumerico("R")
            val campoS = crearEditTextNumerico("S")
            val campoT = crearEditTextNumerico("T")

            tablaPresionSF6.add(Triple(campoR, campoS, campoT))

            fila.addView(campoR)
            fila.addView(campoS)
            fila.addView(campoT)

            contenedor.addView(fila)
        }
    }

    private fun agregartablaSeccionadores(
        componentes: List<String>,
        tablaSpinners: MutableList<List<Spinner>>,
        nombresSeccionadores: List<String>
    ) {
        val tituloTabla = TextView(this).apply {
            text = "Seccionadores Asociados 230KV"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        TextView(this).apply {
            setPadding(12, 12, 12, 12)
            filaEncabezado.addView(this)
        }

        nombresSeccionadores.forEach { nombre ->
            TextView(this).apply {
                text = nombre
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Filas de componentes
        componentes.forEach { componente ->
            val fila = TableRow(this).apply {
                setBackgroundColor(Color.WHITE)
            }

            TextView(this).apply {
                text = componente
                setPadding(8, 8, 8, 8)
                setTextColor(Color.BLACK)
                fila.addView(this)
            }

            val spinnersFila = mutableListOf<Spinner>()
            nombresSeccionadores.forEach { _ ->
                val spinner = crearSpinner()
                fila.addView(spinner)
                spinnersFila.add(spinner)
            }

            tablaSpinnersSeccionadores.add(spinnersFila)
            tablaLayout.addView(fila)
        }

        val scroll = HorizontalScrollView(this)
        scroll.addView(tablaLayout)
        contenedor.addView(scroll)
    }

    private fun agregarTablaAutotransformadores(
        componentes: List<String>,
        tablaSpinners: MutableList<List<Spinner>>,
        nombresAutotransformadores: List<String>
    ) {
        val tituloTabla = TextView(this).apply {
            text = "Banco Autotransformadores"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        TextView(this).apply {
            setPadding(12, 12, 12, 12)
            filaEncabezado.addView(this)
        }

        nombresAutotransformadores.forEach { nombre ->
            TextView(this).apply {
                text = nombre
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Filas de componentes
        componentes.forEach { componente ->
            val fila = TableRow(this).apply {
                setBackgroundColor(Color.WHITE)
            }

            TextView(this).apply {
                text = componente
                setPadding(8, 8, 8, 8)
                setTextColor(Color.BLACK)
                fila.addView(this)
            }

            val spinnersFila = mutableListOf<Spinner>()
            nombresAutotransformadores.forEach { _ ->
                val spinner = crearSpinner()
                fila.addView(spinner)
                spinnersFila.add(spinner)
            }

            tablaSpinnersBancoautotransformadores.add(spinnersFila)
            tablaLayout.addView(fila)
        }

        val scroll = HorizontalScrollView(this)
        scroll.addView(tablaLayout)
        contenedor.addView(scroll)
    }

    private fun crearSpinner(): Spinner {
        val spinner = Spinner(this)
        val adaptador = object : ArrayAdapter<String>(
            this,
            android.R.layout.simple_spinner_item,
            opcionesEstado
        ) {
            override fun getView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getView(position, convertView, parent)
                val textView = view.findViewById<TextView>(android.R.id.text1)
                textView.setTextColor(Color.BLACK)
                return view
            }

            override fun getDropDownView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getDropDownView(position, convertView, parent)
                val textView = view.findViewById<TextView>(android.R.id.text1)
                textView.setTextColor(Color.BLACK)
                view.setBackgroundColor(Color.WHITE)
                return view
            }
        }

        adaptador.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)
        spinner.adapter = adaptador
        return spinner
    }

    private fun crearEditTextDecimal(): EditText {
        return EditText(this).apply {
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 1f).apply {
                setMargins(8, 0, 8, 0)
            }
            gravity = Gravity.CENTER
        }
    }

    private fun crearEditTextNumerico(hint: String): EditText {
        return EditText(this).apply {
            this.hint = hint
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setTextColor(Color.BLACK)
            layoutParams = LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f).apply {
                setMargins(8, 0, 8, 0)
            }
        }
    }

    private fun obtenerValorCelda(
        sheet: org.apache.poi.ss.usermodel.Sheet,
        referencia: String,
        formatter: DataFormatter
    ): String {
        val ref = CellReference(referencia)
        val row = sheet.getRow(ref.row.toInt()) ?: return ""
        val cell = row.getCell(ref.col.toInt()) ?: return ""
        return formatter.formatCellValue(cell)
    }

    private fun crearCampo(etiqueta: String, valor: String): EditText {
        val texto = TextView(this).apply {
            text = etiqueta
            setTextColor(Color.BLACK)
        }
        contenedor.addView(texto)

        return EditText(this).apply {
            setText(valor)
            setTextColor(Color.BLACK)
            setHintTextColor(Color.GRAY)
            contenedor.addView(this)
        }
    }

    private fun crearCampoNumerico(etiqueta: String, valor: String): EditText {
        val texto = TextView(this).apply {
            text = etiqueta
            setTextColor(Color.BLACK)
        }
        contenedor.addView(texto)

        return EditText(this).apply {
            setText(valor)
            inputType = InputType.TYPE_CLASS_NUMBER
            setTextColor(Color.BLACK)
            contenedor.addView(this)
        }
    }

    private fun crearCampoFecha(etiqueta: String, valor: String): EditText {
        val texto = TextView(this).apply {
            text = etiqueta
            setTextColor(Color.BLACK)
        }
        contenedor.addView(texto)

        return EditText(this).apply {
            setText(valor)
            isFocusable = false
            isClickable = true
            setTextColor(Color.BLACK)
            setOnClickListener {
                val calendario = Calendar.getInstance()
                DatePickerDialog(
                    this@ExcelEditorActivity,
                    { _, year, month, dayOfMonth ->
                        val fechaFormateada = String.format("%02d/%02d/%04d", dayOfMonth, month + 1, year)
                        setText(fechaFormateada)
                    },
                    calendario.get(Calendar.YEAR),
                    calendario.get(Calendar.MONTH),
                    calendario.get(Calendar.DAY_OF_MONTH)
                ).show()
            }
            contenedor.addView(this)
        }
    }

    private fun agregartablaAutotransformador() {
        // Título principal
        val tituloPrincipal = TextView(this).apply {
            text = "AUTOTRANSFORMADOR"
            setPadding(0, 20, 0, 10)
            textSize = 18f
            setTextColor(Color.BLACK)
            gravity = Gravity.CENTER
            setTypeface(null, Typeface.BOLD)
        }
        contenedor.addView(tituloPrincipal)

        // Subtítulo
        val subtitulo = TextView(this).apply {
            text = "Autotrafo 230/115KV - 50 MVA - Siemens"
            setPadding(0, 5, 0, 10)
            textSize = 16f
            setTextColor(Color.DKGRAY)
            gravity = Gravity.CENTER
        }
        contenedor.addView(subtitulo)

        // Subtítulo 2
        val contDescargas = TextView(this).apply {
            text = "Cont. Descargas"
            setPadding(0, 10, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
            gravity = Gravity.START
        }
        contenedor.addView(contDescargas)

        // Tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
            setPadding(0, 10, 0, 10)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("FASE", "PRIM.", "SECUND").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(16, 12, 16, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                setTypeface(null, Typeface.BOLD)
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos: FASE R
        val filaDatos = TableRow(this)

        // Columna 1: FASE R
        TextView(this).apply {
            text = "FASE R"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Columnas 2 y 3: campos de entrada (ahora usando la función unificada con usarTableRow=true)
        val campoPrim = crearEditTextNumerico("", true)  // <- Cambio importante aquí
        val campoSecund = crearEditTextNumerico("", true) // <- Cambio importante aquí
        tablaAutotransformador.add(Pair(campoPrim, campoSecund))
        filaDatos.addView(campoPrim)
        filaDatos.addView(campoSecund)

        tablaLayout.addView(filaDatos)

        val scroll = HorizontalScrollView(this)
        scroll.addView(tablaLayout)
        contenedor.addView(scroll)
    }

    private fun agregartablaAutotransformador2() {
        // Título principal
        val tituloPrincipal = TextView(this).apply {
            text = "AUTOTRANSFORMADOR"
            setPadding(0, 20, 0, 10)
            textSize = 18f
            setTextColor(Color.BLACK)
            gravity = Gravity.CENTER
            setTypeface(null, Typeface.BOLD)
        }
        contenedor.addView(tituloPrincipal)

        // Subtítulo
        val subtitulo = TextView(this).apply {
            text = "Autotrafo 230/115KV - 50 MVA - Siemens"
            setPadding(0, 5, 0, 10)
            textSize = 16f
            setTextColor(Color.DKGRAY)
            gravity = Gravity.CENTER
        }
        contenedor.addView(subtitulo)

        // Subtítulo 2
        val contDescargas = TextView(this).apply {
            text = "Cont. Descargas"
            setPadding(0, 10, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
            gravity = Gravity.START
        }
        contenedor.addView(contDescargas)

        // Tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
            setPadding(0, 10, 0, 10)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("FASE", "PRIM.", "SECUND").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(16, 12, 16, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                setTypeface(null, Typeface.BOLD)
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos: FASE R
        val filaDatos = TableRow(this)

        // Columna 1: FASE R
        TextView(this).apply {
            text = "FASE S"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Columnas 2 y 3: campos de entrada (ahora usando la función unificada con usarTableRow=true)
        val campoPrim = crearEditTextNumerico("", true)  // <- Cambio importante aquí
        val campoSecund = crearEditTextNumerico("", true) // <- Cambio importante aquí
        tablaAutotransformador2.add(Pair(campoPrim, campoSecund))
        filaDatos.addView(campoPrim)
        filaDatos.addView(campoSecund)

        tablaLayout.addView(filaDatos)

        val scroll = HorizontalScrollView(this)
        scroll.addView(tablaLayout)
        contenedor.addView(scroll)
    }

    private fun agregartablaAutotransformador3() {
        // Título principal
        val tituloPrincipal = TextView(this).apply {
            text = "AUTOTRANSFORMADOR"
            setPadding(0, 20, 0, 10)
            textSize = 18f
            setTextColor(Color.BLACK)
            gravity = Gravity.CENTER
            setTypeface(null, Typeface.BOLD)
        }
        contenedor.addView(tituloPrincipal)

        // Subtítulo
        val subtitulo = TextView(this).apply {
            text = "Autotrafo 230/115KV - 50 MVA - Siemens"
            setPadding(0, 5, 0, 10)
            textSize = 16f
            setTextColor(Color.DKGRAY)
            gravity = Gravity.CENTER
        }
        contenedor.addView(subtitulo)

        // Subtítulo 2
        val contDescargas = TextView(this).apply {
            text = "Cont. Descargas"
            setPadding(0, 10, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
            gravity = Gravity.START
        }
        contenedor.addView(contDescargas)

        // Tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
            setPadding(0, 10, 0, 10)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("FASE", "PRIM.", "SECUND").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(16, 12, 16, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                setTypeface(null, Typeface.BOLD)
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos: FASE R
        val filaDatos = TableRow(this)

        // Columna 1: FASE R
        TextView(this).apply {
            text = "FASE S"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Columnas 2 y 3: campos de entrada (ahora usando la función unificada con usarTableRow=true)
        val campoPrim = crearEditTextNumerico("", true)  // <- Cambio importante aquí
        val campoSecund = crearEditTextNumerico("", true) // <- Cambio importante aquí
        tablaAutotransformador3.add(Pair(campoPrim, campoSecund))
        filaDatos.addView(campoPrim)
        filaDatos.addView(campoSecund)

        tablaLayout.addView(filaDatos)

        val scroll = HorizontalScrollView(this)
        scroll.addView(tablaLayout)
        contenedor.addView(scroll)
    }

    private fun agregartablaTemperatura() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Temperatura del Aceite"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        // Layout principal para la tabla
        val layoutTabla = LinearLayout(this).apply {
            orientation = LinearLayout.HORIZONTAL
            layoutParams = LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT,
                LinearLayout.LayoutParams.WRAP_CONTENT
            )
            setPadding(0, 0, 0, 20)
        }

        // Etiqueta
        val etiqueta = TextView(this).apply {
            text = "Temperatura (°C):"
            setPadding(0, 0, 16, 0)
            setTextColor(Color.BLACK)
        }
        layoutTabla.addView(etiqueta)

        // Campo de entrada numérico
        val editTextTemperatura = EditText(this).apply {
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            hint = "Ingrese temperatura"
            setTextColor(Color.BLACK)
            layoutParams = LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.WRAP_CONTENT,
                LinearLayout.LayoutParams.WRAP_CONTENT
            ).apply {
                weight = 1f
            }
        }
        tablatemperatura.add(editTextTemperatura)
        layoutTabla.addView(editTextTemperatura)

        contenedor.addView(layoutTabla)
    }

    private fun agregartablaTemperatura2() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Temperatura del Aceite"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        // Layout principal para la tabla
        val layoutTabla = LinearLayout(this).apply {
            orientation = LinearLayout.HORIZONTAL
            layoutParams = LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT,
                LinearLayout.LayoutParams.WRAP_CONTENT
            )
            setPadding(0, 0, 0, 20)
        }

        // Etiqueta
        val etiqueta = TextView(this).apply {
            text = "Temperatura (°C):"
            setPadding(0, 0, 16, 0)
            setTextColor(Color.BLACK)
        }
        layoutTabla.addView(etiqueta)

        // Campo de entrada numérico
        val editTextTemperatura = EditText(this).apply {
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            hint = "Ingrese temperatura"
            setTextColor(Color.BLACK)
            layoutParams = LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.WRAP_CONTENT,
                LinearLayout.LayoutParams.WRAP_CONTENT
            ).apply {
                weight = 1f
            }
        }
        tablatemperatura2.add(editTextTemperatura)
        layoutTabla.addView(editTextTemperatura)

        contenedor.addView(layoutTabla)
    }

    private fun agregartablaTemperatura3() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Temperatura del Aceite"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        // Layout principal para la tabla
        val layoutTabla = LinearLayout(this).apply {
            orientation = LinearLayout.HORIZONTAL
            layoutParams = LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT,
                LinearLayout.LayoutParams.WRAP_CONTENT
            )
            setPadding(0, 0, 0, 20)
        }

        // Etiqueta
        val etiqueta = TextView(this).apply {
            text = "Temperatura (°C):"
            setPadding(0, 0, 16, 0)
            setTextColor(Color.BLACK)
        }
        layoutTabla.addView(etiqueta)

        // Campo de entrada numérico
        val editTextTemperatura = EditText(this).apply {
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            hint = "Ingrese temperatura"
            setTextColor(Color.BLACK)
            layoutParams = LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.WRAP_CONTENT,
                LinearLayout.LayoutParams.WRAP_CONTENT
            ).apply {
                weight = 1f
            }
        }
        tablatemperatura3.add(editTextTemperatura)
        layoutTabla.addView(editTextTemperatura)

        contenedor.addView(layoutTabla)
    }

    //guardar temperatura devanados
    private fun agregarTablaTemperaturaDevanados() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "T° de devanados"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        // Crear tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("", "AT", "MT", "BT").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Etiqueta (puedes cambiarla según necesites)
        TextView(this).apply {
            text = "Valor:"
            setPadding(12, 12, 12, 12)
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Campos de entrada para AT, MT, BT
        val campoAT = crearEditTextNumerico("AT", true)
        val campoMT = crearEditTextNumerico("MT", true)
        val campoBT = crearEditTextNumerico("BT", true)

        // Agregar a la lista para luego guardar
        tablatemperaturadevanados.add(Triple(campoAT, campoMT, campoBT))

        filaDatos.addView(campoAT)
        filaDatos.addView(campoMT)
        filaDatos.addView(campoBT)

        tablaLayout.addView(filaDatos)

        contenedor.addView(tablaLayout)
    }

    //guardar temperatura devanados 2
    private fun agregarTablaTemperaturaDevanados2() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "T° de devanados"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)


        // Crear tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("", "AT", "MT", "BT").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Etiqueta (puedes cambiarla según necesites)
        TextView(this).apply {
            text = "Valor:"
            setPadding(12, 12, 12, 12)
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Campos de entrada para AT, MT, BT
        val campoAT = crearEditTextNumerico("AT", true)
        val campoMT = crearEditTextNumerico("MT", true)
        val campoBT = crearEditTextNumerico("BT", true)

        // Agregar a la lista para luego guardar
        tablatemperaturadevanados2.add(Triple(campoAT, campoMT, campoBT))

        filaDatos.addView(campoAT)
        filaDatos.addView(campoMT)
        filaDatos.addView(campoBT)

        tablaLayout.addView(filaDatos)

        contenedor.addView(tablaLayout)
    }

    private fun agregarTablaTemperaturaDevanados3() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "T° de devanados"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        // Crear tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("", "AT", "MT", "BT").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Etiqueta (puedes cambiarla según necesites)
        TextView(this).apply {
            text = "Valor:"
            setPadding(12, 12, 12, 12)
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Campos de entrada para AT, MT, BT
        val campoAT = crearEditTextNumerico("AT", true)
        val campoMT = crearEditTextNumerico("MT", true)
        val campoBT = crearEditTextNumerico("BT", true)

        // Agregar a la lista para luego guardar
        tablatemperaturadevanados3.add(Triple(campoAT, campoMT, campoBT))

        filaDatos.addView(campoAT)
        filaDatos.addView(campoMT)
        filaDatos.addView(campoBT)

        tablaLayout.addView(filaDatos)

        contenedor.addView(tablaLayout)
    }

    private fun agregartablaPresionSF6yManiobras() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "PRESIONES DE SF6 Y MANIOBRAS"
            setPadding(0, 20, 0, 10)
            textSize = 18f
            setTextColor(Color.BLACK)
            gravity = Gravity.CENTER
            setTypeface(null, Typeface.BOLD)
        }
        contenedor.addView(tituloTabla)

        // Horizontal scroll container
        val horizontalScrollView = HorizontalScrollView(this).apply {
            layoutParams = ViewGroup.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT
            )
        }

        // Main table
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.WRAP_CONTENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Header row
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        // Column headers
        listOf("Interruptor", "Presión Nominal", "Presión Leída", "N° Maniobra").forEach { headerText ->
            TextView(this).apply {
                text = headerText
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                setTypeface(null, Typeface.BOLD)
                layoutParams = TableRow.LayoutParams(200, TableRow.LayoutParams.WRAP_CONTENT)
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Datos de la tabla con sus respectivas celdas Excel
        val datos = listOf(
            Triple("IA 320", "0,6 Mpa", Pair("BK84", "BP84")),
            Triple("IA 420", "0,6 Mpa", Pair("BK86", "BP86")),
            Triple("IA 920", "0,68 Mpa", Pair("BK88", "BP88")),
            Triple("IA 520", "0,74 Mpa", Pair("BK90", "BP90")),
            Triple("IA 620", "0,74 Mpa", Pair("BK92", "BP92")),
            Triple("IA 220", "0,68 Mpa", Pair("BK94", "BP94")),
            Triple("IA 120", "0,7 Mpa", Pair("BK96", "BP96")),
            Triple("IA 820", "0,68 Mpa", Pair("BK98", "BP98")),
            Triple("IA 720", "0,74 Mpa", Pair("BK100", "BP100"))
        )

        // Añadir filas de datos
        datos.forEach { (nombre, presionNominal, celdasExcel) ->
            val fila = TableRow(this).apply {
                layoutParams = TableRow.LayoutParams(
                    TableRow.LayoutParams.WRAP_CONTENT,
                    TableRow.LayoutParams.WRAP_CONTENT
                )
                setBackgroundColor(Color.WHITE)
            }

            // Columna 1: Nombre del interruptor
            TextView(this).apply {
                text = nombre
                setPadding(8, 8, 8, 8)
                setTextColor(Color.BLACK)
                gravity = Gravity.START
                layoutParams = TableRow.LayoutParams(200, TableRow.LayoutParams.WRAP_CONTENT)
                fila.addView(this)
            }

            // Columna 2: Presión Nominal (no editable)
            TextView(this).apply {
                text = presionNominal
                setPadding(8, 8, 8, 8)
                setTextColor(Color.BLACK)
                gravity = Gravity.CENTER
                layoutParams = TableRow.LayoutParams(200, TableRow.LayoutParams.WRAP_CONTENT)
                fila.addView(this)
            }

            // Columna 3: Presión Leída (editable)
            val editPresion = EditText(this).apply {
                hint = "0,00"
                inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
                setTextColor(Color.BLACK)
                setPadding(8, 8, 8, 8)
                gravity = Gravity.CENTER
                layoutParams = TableRow.LayoutParams(200, TableRow.LayoutParams.WRAP_CONTENT)
                tag = celdasExcel.first // Guardamos la referencia de celda Excel como tag
            }

            // Columna 4: Número de Maniobra (editable)
            val editManiobra = EditText(this).apply {
                hint = "0"
                inputType = InputType.TYPE_CLASS_NUMBER
                setTextColor(Color.BLACK)
                setPadding(8, 8, 8, 8)
                gravity = Gravity.CENTER
                layoutParams = TableRow.LayoutParams(200, TableRow.LayoutParams.WRAP_CONTENT)
                tag = celdasExcel.second // Guardamos la referencia de celda Excel como tag
            }

            fila.addView(editPresion)
            fila.addView(editManiobra)

            // Guardar referencias para persistencia
            presionsf6ymaniobras.add(Pair(editPresion, editManiobra))

            tablaLayout.addView(fila)
        }

        horizontalScrollView.addView(tablaLayout)
        contenedor.addView(horizontalScrollView)
    }

    private fun crearEditTextNumerico(hint: String, usarTableRow: Boolean = false): EditText {
        return EditText(this).apply {
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setHint(hint)
            setTextColor(Color.BLACK)

            if (usarTableRow) {
                // Estilo para TableRow (usado en agregartablaAutotransformador)
                setPadding(12, 8, 12, 8)
                gravity = Gravity.CENTER
                layoutParams = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 1f)
            } else {
                // Estilo por defecto para LinearLayout
                layoutParams = LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f).apply {
                    setMargins(8, 0, 8, 0)
                }
            }
        }

    }

    //guardar color de silla gel
    private fun agregartablacolorsillagel() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Color de Silica Gel"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        // Layout de la tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("Componente", "Trafo", "Conmutador").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Componente
        TextView(this).apply {
            text = "Color"
            setPadding(8, 8, 8, 8)
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Campos para Trafo y Conmutador
        val editTrafo = EditText(this).apply {
            hint = "trafo"
            inputType = InputType.TYPE_CLASS_TEXT
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 1f).apply {
                setMargins(8, 0, 8, 0)
            }
        }

        val editConmutador = EditText(this).apply {
            hint = "conmutador"
            inputType = InputType.TYPE_CLASS_TEXT
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 1f).apply {
                setMargins(8, 0, 8, 0)
            }
        }

        // Agregar a la lista para guardar después
        tablacolorsillagel.add(Pair(editTrafo, editConmutador))

        filaDatos.addView(editTrafo)
        filaDatos.addView(editConmutador)

        tablaLayout.addView(filaDatos)

        // Agregar tabla al contenedor principal
        contenedor.addView(tablaLayout)
    }



    // Guardar datos silla gel 2
    private fun agregartablacolorsillagel2() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Color de Silica Gel"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        // Layout de la tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("Componente", "Trafo", "Conmutador").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Componente
        TextView(this).apply {
            text = "Color"
            setPadding(8, 8, 8, 8)
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Campos para Trafo y Conmutador
        val editTrafo = EditText(this).apply {
            hint = "trafo"
            inputType = InputType.TYPE_CLASS_TEXT
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 1f).apply {
                setMargins(8, 0, 8, 0)
            }
        }

        val editConmutador = EditText(this).apply {
            hint = "conmutador"
            inputType = InputType.TYPE_CLASS_TEXT
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 1f).apply {
                setMargins(8, 0, 8, 0)
            }
        }

        // Agregar a la lista para guardar después
        tablacolorsillagel2.add(Pair(editTrafo, editConmutador))


        filaDatos.addView(editTrafo)
        filaDatos.addView(editConmutador)

        tablaLayout.addView(filaDatos)

        // Agregar tabla al contenedor principal
        contenedor.addView(tablaLayout)
    }

    private fun agregartablacolorsillagel3() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Color de Silica Gel"
            setPadding(0, 20, 0, 10)
            textSize = 16f
            setTextColor(Color.BLACK)
        }
        contenedor.addView(tituloTabla)

        // Layout de la tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Encabezado
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        listOf("Componente", "Trafo", "Conmutador").forEach { texto ->
            TextView(this).apply {
                text = texto
                setPadding(12, 12, 12, 12)
                gravity = Gravity.CENTER
                setTextColor(Color.BLACK)
                textSize = 14f
                filaEncabezado.addView(this)
            }
        }
        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Componente
        TextView(this).apply {
            text = "Color"
            setPadding(8, 8, 8, 8)
            setTextColor(Color.BLACK)
            filaDatos.addView(this)
        }

        // Campos para Trafo y Conmutador
        val editTrafo = EditText(this).apply {
            hint = "trafo"
            inputType = InputType.TYPE_CLASS_TEXT
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 1f).apply {
                setMargins(8, 0, 8, 0)
            }
        }

        val editConmutador = EditText(this).apply {
            hint = "conmutador"
            inputType = InputType.TYPE_CLASS_TEXT
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(0, TableRow.LayoutParams.WRAP_CONTENT, 1f).apply {
                setMargins(8, 0, 8, 0)
            }
        }

        // Agregar a la lista para guardar después
        tablacolorsillagel3.add(Pair(editTrafo, editConmutador))


        filaDatos.addView(editTrafo)
        filaDatos.addView(editConmutador)

        tablaLayout.addView(filaDatos)

        // Agregar tabla al contenedor principal
        contenedor.addView(tablaLayout)
    }

    //agregar tabla conmutador
    private fun agregartablaconmutador() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Commutador"
            setPadding(0, 20, 0, 10)
            textSize = 18f
            setTextColor(Color.BLACK)
            gravity = Gravity.CENTER
            setTypeface(null, Typeface.BOLD)
        }
        contenedor.addView(tituloTabla)

        // Crear tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Fila de encabezados
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        // Encabezado Posicion
        TextView(this).apply {
            text = "Posicion"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
            setTypeface(null, Typeface.BOLD)
            filaEncabezado.addView(this)
        }

        // Encabezado No. Man
        TextView(this).apply {
            text = "No. Man"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
            setTypeface(null, Typeface.BOLD)
            filaEncabezado.addView(this)
        }

        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Campo Posicion
        val editPosicion = EditText(this).apply {
            hint = "Ingrese posición"
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(
                0,
                TableRow.LayoutParams.WRAP_CONTENT,
                1f
            ).apply {
                setMargins(8, 8, 8, 8)
            }
            gravity = Gravity.CENTER
        }

        // Campo No. Man
        val editNoMan = EditText(this).apply {
            hint = "Ingrese número"
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(
                0,
                TableRow.LayoutParams.WRAP_CONTENT,
                1f
            ).apply {
                setMargins(8, 8, 8, 8)
            }
            gravity = Gravity.CENTER
        }

        filaDatos.addView(editPosicion)
        filaDatos.addView(editNoMan)
        tablaLayout.addView(filaDatos)

        // Agregar tabla al contenedor principal
        contenedor.addView(tablaLayout)

        // Guardar referencias para persistencia
        tablaconmutador.add(Pair(editPosicion, editNoMan))
    }

    //agregar tabla conmutador
    private fun agregartablaconmutador2() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Conmutador"
            setPadding(0, 20, 0, 10)
            textSize = 18f
            setTextColor(Color.BLACK)
            gravity = Gravity.CENTER
            setTypeface(null, Typeface.BOLD)
        }
        contenedor.addView(tituloTabla)

        // Crear tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Fila de encabezados
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        // Encabezado Posicion
        TextView(this).apply {
            text = "Posicion"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
            setTypeface(null, Typeface.BOLD)
            filaEncabezado.addView(this)
        }

        // Encabezado No. Man
        TextView(this).apply {
            text = "No. Man"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
            setTypeface(null, Typeface.BOLD)
            filaEncabezado.addView(this)
        }

        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Campo Posicion
        val editPosicion2 = EditText(this).apply {
            hint = "Ingrese posición"
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(
                0,
                TableRow.LayoutParams.WRAP_CONTENT,
                1f
            ).apply {
                setMargins(8, 8, 8, 8)
            }
            gravity = Gravity.CENTER
        }

        // Campo No. Man
        val editNoMan2 = EditText(this).apply {
            hint = "Ingrese número"
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(
                0,
                TableRow.LayoutParams.WRAP_CONTENT,
                1f
            ).apply {
                setMargins(8, 8, 8, 8)
            }
            gravity = Gravity.CENTER
        }

        filaDatos.addView(editPosicion2)
        filaDatos.addView(editNoMan2)
        tablaLayout.addView(filaDatos)

        // Agregar tabla al contenedor principal
        contenedor.addView(tablaLayout)

        // Guardar referencias para persistencia
        tablaconmutador2.add(Pair(editPosicion2, editNoMan2))
    }

    private fun agregartablaconmutador3() {
        // Título de la tabla
        val tituloTabla = TextView(this).apply {
            text = "Conmutador"
            setPadding(0, 20, 0, 10)
            textSize = 18f
            setTextColor(Color.BLACK)
            gravity = Gravity.CENTER
            setTypeface(null, Typeface.BOLD)
        }
        contenedor.addView(tituloTabla)

        // Crear tabla
        val tablaLayout = TableLayout(this).apply {
            layoutParams = TableLayout.LayoutParams(
                TableLayout.LayoutParams.MATCH_PARENT,
                TableLayout.LayoutParams.WRAP_CONTENT
            )
            setBackgroundColor(Color.WHITE)
        }

        // Fila de encabezados
        val filaEncabezado = TableRow(this).apply {
            setBackgroundColor(Color.LTGRAY)
        }

        // Encabezado Posicion
        TextView(this).apply {
            text = "Posicion"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
            setTypeface(null, Typeface.BOLD)
            filaEncabezado.addView(this)
        }

        // Encabezado No. Man
        TextView(this).apply {
            text = "No. Man"
            setPadding(16, 12, 16, 12)
            gravity = Gravity.CENTER
            setTextColor(Color.BLACK)
            textSize = 14f
            setTypeface(null, Typeface.BOLD)
            filaEncabezado.addView(this)
        }

        tablaLayout.addView(filaEncabezado)

        // Fila de datos
        val filaDatos = TableRow(this).apply {
            setBackgroundColor(Color.WHITE)
        }

        // Campo Posicion
        val editPosicion3 = EditText(this).apply {
            hint = "Ingrese posición"
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(
                0,
                TableRow.LayoutParams.WRAP_CONTENT,
                1f
            ).apply {
                setMargins(8, 8, 8, 8)
            }
            gravity = Gravity.CENTER
        }

        // Campo No. Man
        val editNoMan3 = EditText(this).apply {
            hint = "Ingrese número"
            inputType = InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            setTextColor(Color.BLACK)
            layoutParams = TableRow.LayoutParams(
                0,
                TableRow.LayoutParams.WRAP_CONTENT,
                1f
            ).apply {
                setMargins(8, 8, 8, 8)
            }
            gravity = Gravity.CENTER
        }

        filaDatos.addView(editPosicion3)
        filaDatos.addView(editNoMan3)
        tablaLayout.addView(filaDatos)

        // Agregar tabla al contenedor principal
        contenedor.addView(tablaLayout)

        // Guardar referencias para persistencia
        tablaconmutador3.add(Pair(editPosicion3, editNoMan3))
    }


    private fun crearCampoHora(etiqueta: String, valor: String): EditText {
        val texto = TextView(this).apply {
            text = etiqueta
            setTextColor(Color.BLACK)
        }
        contenedor.addView(texto)


        return EditText(this).apply {
            setText(valor)
            isFocusable = false
            isClickable = true
            setTextColor(Color.BLACK)
            setOnClickListener {
                val calendario = Calendar.getInstance()
                TimePickerDialog(
                    this@ExcelEditorActivity,
                    { _, hourOfDay, minute ->
                        val formato = SimpleDateFormat("hh:mm a", Locale.getDefault())
                        calendario.set(Calendar.HOUR_OF_DAY, hourOfDay)
                        calendario.set(Calendar.MINUTE, minute)
                        setText(formato.format(calendario.time))
                    },
                    calendario.get(Calendar.HOUR_OF_DAY),
                    calendario.get(Calendar.MINUTE),
                    false
                ).show()
            }
            contenedor.addView(this)
        }
    }

    private fun guardarDatos() {
        CoroutineScope(Dispatchers.IO).launch {
            try {
                if (editNumeroOT.text.isNullOrBlank() || editFecha.text.isNullOrBlank() ||
                    editHora.text.isNullOrBlank() || editEjecuto.text.isNullOrBlank()
                ) {
                    withContext(Dispatchers.Main) {
                        Toast.makeText(
                            this@ExcelEditorActivity,
                            "Por favor, diligencia todos los campos principales.",
                            Toast.LENGTH_LONG
                        ).show()
                    }
                    return@launch
                }


                val inputStream = FileInputStream(excelFile)
                val workbook = XSSFWorkbook(BufferedInputStream(inputStream))
                val sheet = workbook.getSheetAt(0)

                fun setValorEnCelda(referencia: String, valor: String) {
                    val ref = CellReference(referencia)
                    val row = sheet.getRow(ref.row.toInt()) ?: sheet.createRow(ref.row.toInt())
                    val cell = row.getCell(ref.col.toInt()) ?: row.createCell(ref.col.toInt())
                    cell.setCellValue(valor)
                    Log.d("GUARDAR_DATOS", "Guardando '$valor' en la celda $referencia")
                }

                setValorEnCelda("I4", editNumeroOT.text.toString())
                setValorEnCelda("AQ4", editFecha.text.toString())
                setValorEnCelda("BJ4", editHora.text.toString())
                setValorEnCelda("I5", editEjecuto.text.toString())

                // Guardar interruptores (Parte 1)
                val columnas1 = listOf("N", "R", "V")
                tablaSpinners1.forEachIndexed { index, triple ->
                    val filaExcel = 12 + index
                    listOf(triple.first, triple.second, triple.third).forEachIndexed { i, spinner ->
                        setValorEnCelda(
                            "${columnas1[i]}$filaExcel",
                            spinner.selectedItem.toString()
                        )
                    }
                }

                // Guardar interruptores (Parte 2)
                val columnas2 = listOf("AM", "AQ", "AU")
                tablaSpinners2.forEachIndexed { index, triple ->
                    val filaExcel = 12 + index
                    listOf(triple.first, triple.second, triple.third).forEachIndexed { i, spinner ->
                        setValorEnCelda(
                            "${columnas2[i]}$filaExcel",
                            spinner.selectedItem.toString()
                        )
                    }
                }

                // Guardar transformadores
                tablaSpinnersTransformadores.forEachIndexed { index, spinnerList ->
                    val valorTIS10 = spinnerList.getOrNull(0)?.selectedItem?.toString() ?: ""
                    val valorTIS20 = spinnerList.getOrNull(1)?.selectedItem?.toString() ?: ""
                    val valorTIS30 = spinnerList.getOrNull(2)?.selectedItem?.toString() ?: ""
                    val valorTUS10_TP = spinnerList.getOrNull(3)?.selectedItem?.toString() ?: ""
                    val valorTUS20_TP = spinnerList.getOrNull(4)?.selectedItem?.toString() ?: ""
                    val valorTUS10_DPS = spinnerList.getOrNull(5)?.selectedItem?.toString() ?: ""
                    val valorTUS20_DPS = spinnerList.getOrNull(6)?.selectedItem?.toString() ?: ""

                    when (index) {
                        0 -> {
                            setValorEnCelda("H23", valorTIS10)
                            setValorEnCelda("L23", valorTIS20)
                            setValorEnCelda("Q23", valorTIS30)
                            setValorEnCelda("V23", valorTUS10_TP)
                            setValorEnCelda("AA23", valorTUS20_TP)
                            setValorEnCelda("AF23", valorTUS10_DPS)
                            setValorEnCelda("AK23", valorTUS20_DPS)
                        }

                        1 -> {
                            setValorEnCelda("H24", valorTIS10)
                            setValorEnCelda("L24", valorTIS20)
                            setValorEnCelda("Q24", valorTIS30)
                            setValorEnCelda("V24", valorTUS10_TP)
                            setValorEnCelda("AA24", valorTUS20_TP)
                            setValorEnCelda("AF24", valorTUS10_DPS)
                            setValorEnCelda("AK24", valorTUS20_DPS)
                        }

                        2 -> {
                            setValorEnCelda("H25", valorTIS10)
                            setValorEnCelda("L25", valorTIS20)
                            setValorEnCelda("Q25", valorTIS30)
                            setValorEnCelda("V25", valorTUS10_TP)
                            setValorEnCelda("AA25", valorTUS20_TP)
                            setValorEnCelda("AF25", valorTUS10_DPS)
                            setValorEnCelda("AK25", valorTUS20_DPS)
                        }

                        3 -> {
                            setValorEnCelda("H26", valorTIS10)
                            setValorEnCelda("L26", valorTIS20)
                            setValorEnCelda("Q26", valorTIS30)
                            setValorEnCelda("V26", valorTUS10_TP)
                            setValorEnCelda("AA26", valorTUS20_TP)
                            setValorEnCelda("AF26", valorTUS10_DPS)
                            setValorEnCelda("AK26", valorTUS20_DPS)
                        }

                        4 -> {
                            setValorEnCelda("H27", valorTIS10)
                            setValorEnCelda("L27", valorTIS20)
                            setValorEnCelda("Q27", valorTIS30)
                            setValorEnCelda("V27", valorTUS10_TP)
                            setValorEnCelda("AA27", valorTUS20_TP)
                            setValorEnCelda("AF27", valorTUS10_DPS)
                            setValorEnCelda("AK27", valorTUS20_DPS)
                        }

                        5 -> {
                            setValorEnCelda("H28", valorTIS10)
                            setValorEnCelda("L28", valorTIS20)
                            setValorEnCelda("Q28", valorTIS30)
                            setValorEnCelda("V28", valorTUS10_TP)
                            setValorEnCelda("AA28", valorTUS20_TP)
                            setValorEnCelda("AF28", valorTUS10_DPS)
                            setValorEnCelda("AK28", valorTUS20_DPS)
                        }
                    }
                }

                // Guardar presiones SF6 y maniobras
                presionsf6ymaniobras.forEach { pair ->
                    val editPresion = pair.first
                    val editManiobra = pair.second

                    // Obtenemos las referencias de celda desde los tags
                    val celdaPresion = editPresion.tag as? String ?: ""
                    val celdaManiobra = editManiobra.tag as? String ?: ""

                    if (celdaPresion.isNotEmpty()) {
                        setValorEnCelda(celdaPresion, editPresion.text.toString())
                    }
                    if (celdaManiobra.isNotEmpty()) {
                        setValorEnCelda(celdaManiobra, editManiobra.text.toString())
                    }
                }

                // Guardar interruptores 115KV
                tablaSpinnersinterruptores115.forEachIndexed { filaIndex, filaSpinners ->
                    filaSpinners.forEachIndexed { colIndex, spinner ->
                        val valor = spinner.selectedItem.toString()
                        val celda = when (filaIndex) {
                            0 -> when (colIndex) { // Estado
                                0 -> "L85"; 1 -> "P85"; 2 -> "T85"; 3 -> "X85"
                                4 -> "AB85"; 5 -> "AF85"; 6 -> "AJ85"; 7 -> "AN85"
                                8 -> "AR85"; else -> ""
                            }
                            1 -> when (colIndex) { // Porcelana
                                0 -> "L86"; 1 -> "P86"; 2 -> "T86"; 3 -> "X86"
                                4 -> "AB86"; 5 -> "AF86"; 6 -> "AJ86"; 7 -> "AN86"
                                8 -> "AR86"; else -> ""
                            }
                            2 -> when (colIndex) { // Conectores
                                0 -> "L87"; 1 -> "P87"; 2 -> "T87"; 3 -> "X87"
                                4 -> "AB87"; 5 -> "AF87"; 6 -> "AJ87"; 7 -> "AN87"
                                8 -> "AR87"; else -> ""
                            }
                            3 -> when (colIndex) { // Presion de SF6
                                0 -> "L88"; 1 -> "P88"; 2 -> "T88"; 3 -> "X88"
                                4 -> "AB88"; 5 -> "AF88"; 6 -> "AJ88"; 7 -> "AN88"
                                8 -> "AR88"; else -> ""
                            }
                            4 -> when (colIndex) { // Borneras
                                0 -> "L89"; 1 -> "P89"; 2 -> "T89"; 3 -> "X89"
                                4 -> "AB89"; 5 -> "AF89"; 6 -> "AJ89"; 7 -> "AN89"
                                8 -> "AR89"; else -> ""
                            }
                            5 -> when (colIndex) { // Cableado
                                0 -> "L90"; 1 -> "P90"; 2 -> "T90"; 3 -> "X90"
                                4 -> "AB90"; 5 -> "AF90"; 6 -> "AJ90"; 7 -> "AN90"
                                8 -> "AR90"; else -> ""
                            }
                            6 -> when (colIndex) { // Breaker
                                0 -> "L91"; 1 -> "P91"; 2 -> "T91"; 3 -> "X91"
                                4 -> "AB91"; 5 -> "AF91"; 6 -> "AJ91"; 7 -> "AN91"
                                8 -> "AR91"; else -> ""
                            }
                            7 -> when (colIndex) { // Iluminacion
                                0 -> "L92"; 1 -> "P92"; 2 -> "T92"; 3 -> "X92"
                                4 -> "AB92"; 5 -> "AF92"; 6 -> "AJ92"; 7 -> "AN92"
                                8 -> "AR92"; else -> ""
                            }
                            8 -> when (colIndex) { // Limpieza
                                0 -> "L93"; 1 -> "P93"; 2 -> "T93"; 3 -> "X93"
                                4 -> "AB93"; 5 -> "AF93"; 6 -> "AJ93"; 7 -> "AN93"
                                8 -> "AR93"; else -> ""
                            }
                            9 -> when (colIndex) { // Sistema hidraulico
                                0 -> "L94"; 1 -> "P94"; 2 -> "T94"; 3 -> "X94"
                                4 -> "AB94"; 5 -> "AF94"; 6 -> "AJ94"; 7 -> "AN94"
                                8 -> "AR94"; else -> ""
                            }
                            10 -> when (colIndex) { // Nivel hidraulico
                                0 -> "L95"; 1 -> "P95"; 2 -> "T95"; 3 -> "X95"
                                4 -> "AB95"; 5 -> "AF95"; 6 -> "AJ95"; 7 -> "AN95"
                                8 -> "AR95"; else -> ""
                            }
                            11 -> when (colIndex) { // Mandos
                                0 -> "L96"; 1 -> "P96"; 2 -> "T96"; 3 -> "X96"
                                4 -> "AB96"; 5 -> "AF96"; 6 -> "AJ96"; 7 -> "AN96"
                                8 -> "AR96"; else -> ""
                            }
                            12 -> when (colIndex) { // Pilotos
                                0 -> "L97"; 1 -> "P97"; 2 -> "T97"; 3 -> "X97"
                                4 -> "AB97"; 5 -> "AF97"; 6 -> "AJ97"; 7 -> "AN97"
                                8 -> "AR97"; else -> ""
                            }
                            13 -> when (colIndex) { // Sistema mecanico
                                0 -> "L98"; 1 -> "P98"; 2 -> "T98"; 3 -> "X98"
                                4 -> "AB98"; 5 -> "AF98"; 6 -> "AJ98"; 7 -> "AN98"
                                8 -> "AR98"; else -> ""
                            }
                            14 -> when (colIndex) { // Gab. Control
                                0 -> "L99"; 1 -> "P99"; 2 -> "T99"; 3 -> "X99"
                                4 -> "AB99"; 5 -> "AF99"; 6 -> "AJ99"; 7 -> "AN99"
                                8 -> "AR99"; else -> ""
                            }
                            15 -> when (colIndex) { // Aisladores
                                0 -> "L100"; 1 -> "P100"; 2 -> "T100"; 3 -> "X100"
                                4 -> "AB100"; 5 -> "AF100"; 6 -> "AJ100"; 7 -> "AN100"
                                8 -> "AR100"; else -> ""
                            }
                            16 -> when (colIndex) { // Puesta a tierra
                                0 -> "L101"; 1 -> "P101"; 2 -> "T101"; 3 -> "X101"
                                4 -> "AB101"; 5 -> "AF101"; 6 -> "AJ101"; 7 -> "AN101"
                                8 -> "AR101"; else -> ""
                            }
                            17 -> when (colIndex) { // DPS
                                0 -> "L102"; 1 -> "P102"; 2 -> "T102"; 3 -> "X102"
                                4 -> "AB102"; 5 -> "AF102"; 6 -> "AJ102"; 7 -> "AN102"
                                8 -> "AR102"; else -> ""
                            }
                            else -> ""
                        }
                        if (celda.isNotEmpty()) {
                            setValorEnCelda(celda, valor)
                        }
                    }
                }

                // Guardar presión SF6
                val columnasPresion = listOf("BF", "BK", "BP")
                tablaPresionSF6.forEachIndexed { index, triple ->
                    val fila = 13 + (index * 2)
                    val campos = listOf(triple.first, triple.second, triple.third)
                    campos.forEachIndexed { i, campo ->
                        val referencia = columnasPresion[i] + fila
                        setValorEnCelda(referencia, campo.text.toString())
                    }
                }

                // Guardar DPS
                if (tablaValoresDPS.size >= 2) {
                    val lineaSanMateo = tablaValoresDPS[0]
                    setValorEnCelda("AZ23", lineaSanMateo.first.text.toString())
                    setValorEnCelda("BG23", lineaSanMateo.second.text.toString())
                    setValorEnCelda("BN23", lineaSanMateo.third.text.toString())

                    val lineaTermotas = tablaValoresDPS[1]
                    setValorEnCelda("AZ24", lineaTermotas.first.text.toString())
                    setValorEnCelda("BG24", lineaTermotas.second.text.toString())
                    setValorEnCelda("BN24", lineaTermotas.third.text.toString())
                }

                // Guardar observaciones
                setValorEnCelda("AQ26", campoObservaciones.text.toString())
                setValorEnCelda("AU31", campoObservaciones2.text.toString())
                setValorEnCelda("BA41", campoObservaciones3.text.toString())
                setValorEnCelda("Q55", campoObservaciones4.text.toString())
                setValorEnCelda("Q64", campoObservaciones5.text.toString())
                setValorEnCelda("Q74", campoObservaciones6.text.toString())

                // Guardar seccionadores
                tablaSpinnersSeccionadores.forEachIndexed { filaIndex, filaSpinners ->
                    filaSpinners.forEachIndexed { colIndex, spinner ->
                        val valor = spinner.selectedItem.toString()
                        val celda = when (filaIndex) {
                            0 -> when (colIndex) { // Conectores
                                0 -> "K32"; 1 -> "O32"; 2 -> "S32"; 3 -> "W32"
                                4 -> "AA32"; 5 -> "AE32"; 6 -> "AI32"; 7 -> "AM32"
                                8 -> "AQ32"; else -> ""
                            }
                            1 -> when (colIndex) { // Porcelana
                                0 -> "K33"; 1 -> "O33"; 2 -> "S33"; 3 -> "W33"
                                4 -> "AA33"; 5 -> "AE33"; 6 -> "AI33"; 7 -> "AM33"
                                8 -> "AQ33"; else -> ""
                            }
                            2 -> when (colIndex) { // Mecanismo
                                0 -> "K34"; 1 -> "O34"; 2 -> "S34"; 3 -> "W34"
                                4 -> "AA34"; 5 -> "AE34"; 6 -> "AI34"; 7 -> "AM34"
                                8 -> "AQ34"; else -> ""
                            }
                            3 -> when (colIndex) { // Accionamiento
                                0 -> "K35"; 1 -> "O35"; 2 -> "S35"; 3 -> "W35"
                                4 -> "AA35"; 5 -> "AE35"; 6 -> "AI35"; 7 -> "AM35"
                                8 -> "AQ35"; else -> ""
                            }
                            4 -> when (colIndex) { // Gab. de Control
                                0 -> "K36"; 1 -> "O36"; 2 -> "S36"; 3 -> "W36"
                                4 -> "AA36"; 5 -> "AE36"; 6 -> "AI36"; 7 -> "AM36"
                                8 -> "AQ36"; else -> ""
                            }
                            5 -> when (colIndex) { // Aisladores
                                0 -> "K37"; 1 -> "O37"; 2 -> "S37"; 3 -> "W37"
                                4 -> "AA37"; 5 -> "AE37"; 6 -> "AI37"; 7 -> "AM37"
                                8 -> "AQ37"; else -> ""
                            }
                            6 -> when (colIndex) { // Puesta a tierra
                                0 -> "K38"; 1 -> "O38"; 2 -> "S38"; 3 -> "W38"
                                4 -> "AA38"; 5 -> "AE38"; 6 -> "AI38"; 7 -> "AM38"
                                8 -> "AQ38"; else -> ""
                            }
                            else -> ""
                        }
                        if (celda.isNotEmpty()) {
                            setValorEnCelda(celda, valor)
                        }
                    }
                }

                tablacolorsillagel.forEachIndexed { index, pair ->
                    val valorTrafo = pair.first.text.toString()
                    val valorConmutador = pair.second.text.toString()
                    // Guardar en AK52 y AP52
                    setValorEnCelda("AK52", valorTrafo)
                    setValorEnCelda("AP52", valorConmutador)
                }

                tablacolorsillagel2.forEachIndexed { index, pair ->
                    val valorTrafo2 = pair.first.text.toString()
                    val valorConmutador2 = pair.second.text.toString()
                    // Guardar en AK52 y AP52
                    setValorEnCelda("AK61", valorTrafo2)
                    setValorEnCelda("AP61", valorConmutador2)
                }

                tablacolorsillagel3.forEachIndexed { index, pair ->
                    val valorTrafo3 = pair.first.text.toString()
                    val valorConmutador3 = pair.second.text.toString()
                    // Guardar en AK52 y AP52
                    setValorEnCelda("AK71", valorTrafo3)
                    setValorEnCelda("AP71", valorConmutador3)
                }

                // Guardar bancoautotransformadores
                tablaSpinnersBancoautotransformadores.forEachIndexed { filaIndex, filaSpinners ->
                    filaSpinners.forEachIndexed { colIndex, spinner ->
                        val valor = spinner.selectedItem.toString()
                        val celda = when (filaIndex) {
                            0 -> when (colIndex) { // Conectores
                                0 -> "I42"; 1 -> "O42"; 2 -> "U42"; else -> ""
                            }
                            1 -> when (colIndex) { // Bujes de alta
                                0 -> "I43"; 1 -> "O43"; 2 -> "U43"; else -> ""
                            }
                            2 -> when (colIndex) { // Bujes de baja
                                0 -> "I44"; 1 -> "O44"; 2 -> "U44"; else -> ""
                            }
                            3 -> when (colIndex) { // Siica gel
                                0 -> "I45"; 1 -> "O45"; 2 -> "U45"; else -> ""
                            }
                            4 -> when (colIndex) { // Term. de aceite
                                0 -> "I46"; 1 -> "O46"; 2 -> "U46"; else -> ""
                            }
                            5 -> when (colIndex) { // Term. Dev
                                0 -> "I47"; 1 -> "O47"; 2 -> "U47"; else -> ""
                            }
                            6 -> when (colIndex) { // Cableado de Pot
                                0 -> "I48"; 1 -> "O48"; 2 -> "U48"; else -> ""
                            }
                            7 -> when (colIndex) { // Breaker
                                0 -> "AI42"; 1 -> "AO42"; 2 -> "AU42"; else -> ""
                            }
                            8 -> when (colIndex) { // Bornera
                                0 -> "AI43"; 1 -> "AO43"; 2 -> "AU43"; else -> ""
                            }
                            9 -> when (colIndex) { // Cableado
                                0 -> "AI44"; 1 -> "AO44"; 2 -> "AU44"; else -> ""
                            }
                            10 -> when (colIndex) { // Iluminacion
                                0 -> "AI45"; 1 -> "AO45"; 2 -> "AU45"; else -> ""
                            }
                            11 -> when (colIndex) { // Limpieza
                                0 -> "AI46"; 1 -> "AO46"; 2 -> "AU46"; else -> ""
                            }
                            12 -> when (colIndex) { // Mandos
                                0 -> "AI47"; 1 -> "AO47"; 2 -> "AU47"; else -> ""
                            }
                            13 -> when (colIndex) { // DPS
                                0 -> "AI48"; 1 -> "AO48"; 2 -> "AU48"; else -> ""
                            }
                            else -> ""
                        }
                        if (celda.isNotEmpty()) {
                            setValorEnCelda(celda, valor)
                        }
                    }

                    tablaAutotransformador.forEachIndexed { index, pair ->
                        val valor1 = pair.first.text.toString()
                        val valor2 = pair.second.text.toString()

                        setValorEnCelda("F56", valor1)
                        setValorEnCelda("J56", valor2)
                    }

                    tablaAutotransformador2.forEachIndexed { index, pair ->
                        val valor1 = pair.first.text.toString()
                        val valor2 = pair.second.text.toString()

                        setValorEnCelda("F65", valor1)
                        setValorEnCelda("J65", valor2)
                    }

                    tablaAutotransformador3.forEachIndexed { index, pair ->
                        val valor1 = pair.first.text.toString()
                        val valor2 = pair.second.text.toString()

                        setValorEnCelda("F75", valor1)
                        setValorEnCelda("J75", valor2)
                    }

                    tablatemperatura.forEach { editText ->
                        val valor = editText.text.toString()
                        setValorEnCelda("Q52", valor)
                    }
                    val columnasPresion = listOf("V", "AA", "AF")

                    tablatemperaturadevanados.forEachIndexed { index, triple ->

                        val fila = 52

                        val campos = listOf(triple.first, triple.second, triple.third)

                        campos.forEachIndexed { i, campo ->

                            val referencia = columnasPresion[i] + fila

                            setValorEnCelda(referencia, campo.text.toString())

                        }
                    }

                    tablatemperatura2.forEach { editText ->
                        val valor = editText.text.toString()
                        setValorEnCelda("Q61", valor)
                    }

                    val columnasPresion2 = listOf("V", "AA", "AF")

                    tablatemperaturadevanados2.forEachIndexed { index, triple ->

                        val fila = 61

                        val campos = listOf(triple.first, triple.second, triple.third)

                        campos.forEachIndexed { i, campo ->

                            val referencia = columnasPresion2[i] + fila

                            setValorEnCelda(referencia, campo.text.toString())

                        }
                    }

                    tablatemperatura3.forEach { editText ->
                        val valor = editText.text.toString()
                        setValorEnCelda("Q71", valor)
                    }

                    // Lista de valores que quieres establecer
                    val valoresDePrueba = listOf("BK", "BP")

                    // Asegúrate de que presionsf6ymaniobras contiene los EditText
                    presionsf6ymaniobras.forEachIndexed { index, pairOfEditTexts ->
                        val editTextPresion = pairOfEditTexts.first
                        val editTextManiobra = pairOfEditTexts.second

                        if (index < valoresDePrueba.size) {
                            val valor = valoresDePrueba[index]
                            if (index == 0) {
                                setValorEnCelda("BK84", valor)
                                editTextPresion.setText(valor)
                            } else if (index == 1) {
                                setValorEnCelda("BP84", valor)
                                editTextManiobra.setText(valor)
                            }
                        }
                    }

                    val columnasPresion3 = listOf("V", "AA", "AF")

                    tablatemperaturadevanados3.forEachIndexed { index, triple ->

                        val fila = 71

                        val campos = listOf(triple.first, triple.second, triple.third)

                        campos.forEachIndexed { i, campo ->

                            val referencia = columnasPresion3[i] + fila

                            setValorEnCelda(referencia, campo.text.toString())

                        }
                    }

                }

                if (tablaconmutador.isNotEmpty()) {
                    val (posicion, noMan) = tablaconmutador[0]
                    setValorEnCelda("Aw52", posicion.text.toString())
                    setValorEnCelda("BC52", noMan.text.toString())
                }

                if (tablaconmutador2.isNotEmpty()) {
                    val (posicion2, noMan2) = tablaconmutador2[0]
                    setValorEnCelda("Aw61", posicion2.text.toString())
                    setValorEnCelda("BC61", noMan2.text.toString())
                }

                if (tablaconmutador3.isNotEmpty()) {
                    val (posicion3, noMan3) = tablaconmutador3[0]
                    setValorEnCelda("Aw71", posicion3.text.toString())
                    setValorEnCelda("BC71", noMan3.text.toString())
                }

                inputStream.close()
                val outputStream = FileOutputStream(excelFile)
                workbook.write(outputStream)
                outputStream.close()
                workbook.close()

                withContext(Dispatchers.Main) {
                    Toast.makeText(
                        this@ExcelEditorActivity,
                        "Guardado correctamente",
                        Toast.LENGTH_LONG
                    ).show()
                    abrirArchivo(excelFile)
                }

            }
            catch (e: Exception) {
                withContext(Dispatchers.Main) {
                    Toast.makeText(
                        this@ExcelEditorActivity,
                        "Error al guardar: ${e.message}",
                        Toast.LENGTH_LONG
                    ).show()
                    Log.e("ExcelError", "Error: ${e.stackTraceToString()}")
                }
            }
        }



        // Guardar temperatura del aceite
        if (tablatemperatura.isNotEmpty()) {
            val temperatura = tablatemperatura[0].text.toString()
        }




    }
    private fun abrirArchivo(file: File) {
        try {
            val uri: Uri = FileProvider.getUriForFile(
                this,
                "$packageName.fileprovider",
                file
            )
            val intent = Intent(Intent.ACTION_VIEW).apply {
                setDataAndType(
                    uri,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                flags = Intent.FLAG_GRANT_READ_URI_PERMISSION
            }
            startActivity(intent)
        } catch (e: Exception) {
            Toast.makeText(
                this,
                "No se pudo abrir el archivo: ${e.message}",
                Toast.LENGTH_LONG
            ).show()
        }
    }

    override fun onBackPressed() {
        AlertDialog.Builder(this)
            .setTitle("Confirmar salida")
            .setMessage("¿Deseas volver a Subestaciones? Los cambios no guardados se perderán.")
            .setPositiveButton("Sí") { _, _ ->
                super.onBackPressed()
            }
            .setNegativeButton("No", null)
            .show()
    }
}