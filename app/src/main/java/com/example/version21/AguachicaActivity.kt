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

class AguachicaActivity : AppCompatActivity() {

    // Declaración de variables
    private lateinit var editTextOT: EditText
    private lateinit var editTextFecha: EditText
    private lateinit var editTextHora: EditText
    private lateinit var editTextEjecuto: EditText
    private lateinit var btnGuardar: Button
    private lateinit var editObservaciones: EditText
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

    private val excelFileName = "Aguachica.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101

    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerPorcelanaIA1,
        R.id.spinnerConectoresIA1,
        R.id.spinnerPresionSF6IA1,
        R.id.spinnerBornerasIA1,
        R.id.spinnerCableadoIA1,
        R.id.spinnerBreakerIA1,
        R.id.spinnerIluminacionIA1,
        R.id.spinnerLimpiezaIA1,
        R.id.spinnerMandosIA1,
        R.id.spinnerPilotosIA1,
        R.id.spinnerSistemaMecanicoIA1,
        R.id.spinnerGabControlIA1,
        R.id.spinnerAisladoresIA1,
        R.id.spinnerPuestaTierraIA1,
        R.id.spinnerContactosS201,
        R.id.spinnerContactosS301,
        R.id.spinnerConectoresS201,
        R.id.spinnerConectoresS301,
        R.id.spinnerPorcelanaS201,
        R.id.spinnerPorcelanaS301,
        R.id.spinnerMecanismoS201,
        R.id.spinnerMecanismoS301,
        R.id.spinnerAccionamientoS201,
        R.id.spinnerAccionamientoS301,
        R.id.spinnerGabineteS201,
        R.id.spinnerGabineteS301,
        R.id.spinnerAisladoresS201,
        R.id.spinnerAisladoresS301,
        R.id.spinnerTierraS201,
        R.id.spinnerTierraS301,
        R.id.spinnerConectoresTIA1R,
        R.id.spinnerConectoresTIA1S,
        R.id.spinnerConectoresTIA1T,
        R.id.spinnerConectoresTUA1R,
        R.id.spinnerConectoresTUA1S,
        R.id.spinnerConectoresTUA1T,
        R.id.spinnerPorcelanaTIA1R,
        R.id.spinnerPorcelanaTIA1S,
        R.id.spinnerPorcelanaTIA1T,
        R.id.spinnerPorcelanaTUA1R,
        R.id.spinnerPorcelanaTUA1S,
        R.id.spinnerPorcelanaTUA1T,
        R.id.spinnerCajaTIA1R,
        R.id.spinnerCajaTIA1S,
        R.id.spinnerCajaTIA1T,
        R.id.spinnerCajaTUA1R,
        R.id.spinnerCajaTUA1S,
        R.id.spinnerCajaTUA1T,
        R.id.spinnerLimpiezaTIA1R,
        R.id.spinnerLimpiezaTIA1S,
        R.id.spinnerLimpiezaTIA1T,
        R.id.spinnerLimpiezaTUA1R,
        R.id.spinnerLimpiezaTUA1S,
        R.id.spinnerLimpiezaTUA1T,
        R.id.spinnerCableadoTIA1R,
        R.id.spinnerCableadoTIA1S,
        R.id.spinnerCableadoTIA1T,
        R.id.spinnerCableadoTUA1R,
        R.id.spinnerCableadoTUA1S,
        R.id.spinnerCableadoTUA1T,
        R.id.spinnerTierraTIA1R,
        R.id.spinnerTierraTIA1S,
        R.id.spinnerTierraTIA1T,
        R.id.spinnerTierraTUA1R,
        R.id.spinnerTierraTUA1S,
        R.id.spinnerTierraTUA1T,
        R.id.spinnerConectoresFPA1R,
        R.id.spinnerConectoresFPA1S,
        R.id.spinnerConectoresFPA1T,
        R.id.spinnerPorcelanaFPA1R,
        R.id.spinnerPorcelanaFPA1S,
        R.id.spinnerPorcelanaFPA1T,
        R.id.spinnerCajaAgrupFPA1R,
        R.id.spinnerCajaAgrupFPA1S,
        R.id.spinnerCajaAgrupFPA1T,
        R.id.spinnerConectoresSiemens115,
        R.id.spinnerBujesAltaSiemens115,
        R.id.spinnerBujesBajaSiemens115,
        R.id.spinnerTermometroAceiteSiemens115,
        R.id.spinnerTermometroDevanadoSiemens115,
        R.id.spinnerCablePotenciaSiemens115,
        R.id.spinnerBreakerSiemens115,
        R.id.spinnerBorneraSiemens115,
        R.id.spinnerCableadoSiemens115,
        R.id.spinnerIluminacionSiemens115,
        R.id.spinnerLimpiezaSiemens115,
        R.id.spinnerMandosSiemens115,
        R.id.spinnerConectoresSiemens,
        R.id.spinnerConectoresAbb,
        R.id.spinnerBujesAltaSiemens,
        R.id.spinnerBujesAltaAbb,
        R.id.spinnerBujesBajaSiemens,
        R.id.spinnerBujesBajaAbb,
        R.id.spinnerTermometroAceiteSiemens,
        R.id.spinnerTermometroAceiteAbb,
        R.id.spinnerTermometroDevanadoSiemens,
        R.id.spinnerTermometroDevanadoAbb,
        R.id.spinnerCablePotenciaSiemens,
        R.id.spinnerCablePotenciaAbb,
        R.id.spinnerBreakerSiemens,
        R.id.spinnerBreakerAbb,
        R.id.spinnerBorneraSiemens,
        R.id.spinnerBorneraAbb,
        R.id.spinnerCableadoSiemens,
        R.id.spinnerCableadoAbb,
        R.id.spinnerIluminacionSiemens,
        R.id.spinnerIluminacionAbb,
        R.id.spinnerLimpiezaSiemens,
        R.id.spinnerLimpiezaAbb,
        R.id.spinnerMandosSiemens,
        R.id.spinnerMandosAbb,
        R.id.spinnerPorcelanaIB5,
        R.id.spinnerPorcelanaIC15,
        R.id.spinnerPorcelanaIC11,
        R.id.spinnerPorcelanaIG5,
        R.id.spinnerConectoresIB5,
        R.id.spinnerConectoresIC15,
        R.id.spinnerConectoresIC11,
        R.id.spinnerConectoresIG5,
        R.id.spinnerPresionSF6IB5,
        R.id.spinnerPresionSF6IC15,
        R.id.spinnerPresionSF6IC11,
        R.id.spinnerPresionSF6IG5,
        R.id.spinnerBornerasIB5,
        R.id.spinnerBornerasIC15,
        R.id.spinnerBornerasIC11,
        R.id.spinnerBornerasIG5,
        R.id.spinnerCableadoIB5,
        R.id.spinnerCableadoIC15,
        R.id.spinnerCableadoIC11,
        R.id.spinnerCableadoIG5,
        R.id.spinnerBreakerIB5,
        R.id.spinnerBreakerIC15,
        R.id.spinnerBreakerIC11,
        R.id.spinnerBreakerIG5,
        R.id.spinnerIluminacionIB5,
        R.id.spinnerIluminacionIC15,
        R.id.spinnerIluminacionIC11,
        R.id.spinnerIluminacionIG5,
        R.id.spinnerLimpiezaIB5,
        R.id.spinnerLimpiezaIC15,
        R.id.spinnerLimpiezaIC11,
        R.id.spinnerLimpiezaIG5,
        R.id.spinnerMandosIB5,
        R.id.spinnerMandosIC15,
        R.id.spinnerMandosIC11,
        R.id.spinnerMandosIG5,
        R.id.spinnerPilotosIB5,
        R.id.spinnerPilotosIC15,
        R.id.spinnerPilotosIC11,
        R.id.spinnerPilotosIG5,
        R.id.spinnerSistemaMecanicoIB5,
        R.id.spinnerSistemaMecanicoIC15,
        R.id.spinnerSistemaMecanicoIC11,
        R.id.spinnerSistemaMecanicoIG5,
        R.id.spinnerGabControlIB5,
        R.id.spinnerGabControlIC15,
        R.id.spinnerGabControlIC11,
        R.id.spinnerGabControlIG5,
        R.id.spinnerAisladoresIB5,
        R.id.spinnerAisladoresIC15,
        R.id.spinnerAisladoresIC11,
        R.id.spinnerAisladoresIG5,
        R.id.spinnerPuestaTierraIB5,
        R.id.spinnerPuestaTierraIC15,
        R.id.spinnerPuestaTierraIC11,
        R.id.spinnerPuestaTierraIG5,
        R.id.spinnerConectoresSP35,
        R.id.spinnerConectoresSC11,
        R.id.spinnerConectoresSC15,
        R.id.spinnerConectoresSG3,
        R.id.spinnerConectoresSG4,
        R.id.spinnerPorcelanaSP35,
        R.id.spinnerPorcelanaSC11,
        R.id.spinnerPorcelanaSC15,
        R.id.spinnerPorcelanaSG3,
        R.id.spinnerPorcelanaSG4,
        R.id.spinnerCajaSP35,
        R.id.spinnerCajaSC11,
        R.id.spinnerCajaSC15,
        R.id.spinnerCajaSG3,
        R.id.spinnerCajaSG4,
        R.id.spinnerMecanismoSP35,
        R.id.spinnerMecanismoSC11,
        R.id.spinnerMecanismoSC15,
        R.id.spinnerMecanismoSG3,
        R.id.spinnerMecanismoSG4,
        R.id.spinnerAccionamientoSP35,
        R.id.spinnerAccionamientoSC11,
        R.id.spinnerAccionamientoSC15,
        R.id.spinnerAccionamientoSG3,
        R.id.spinnerAccionamientoSG4,
        R.id.spinnerGabineteSP35,
        R.id.spinnerGabineteSC11,
        R.id.spinnerGabineteSC15,
        R.id.spinnerGabineteSG3,
        R.id.spinnerGabineteSG4,
        R.id.spinnerAisladoresSP35,
        R.id.spinnerAisladoresSC11,
        R.id.spinnerAisladoresSC15,
        R.id.spinnerAisladoresSG3,
        R.id.spinnerAisladoresSG4,
        R.id.spinnerTierraSP35,
        R.id.spinnerTierraSC11,
        R.id.spinnerTierraSC15,
        R.id.spinnerTierraSG3,
        R.id.spinnerTierraSG4,
        R.id.spinnerConectoresB5R,
        R.id.spinnerConectoresB5S,
        R.id.spinnerConectoresB5T,
        R.id.spinnerConectoresC15R,
        R.id.spinnerConectoresC15S,
        R.id.spinnerConectoresC15T,
        R.id.spinnerConectoresC11R,
        R.id.spinnerConectoresC11S,
        R.id.spinnerConectoresC11T,
        R.id.spinnerConectoresG5R,
        R.id.spinnerConectoresG5S,
        R.id.spinnerConectoresG5T,
        R.id.spinnerPorcelanaB5R,
        R.id.spinnerPorcelanaB5S,
        R.id.spinnerPorcelanaB5T,
        R.id.spinnerPorcelanaC15R,
        R.id.spinnerPorcelanaC15S,
        R.id.spinnerPorcelanaC15T,
        R.id.spinnerPorcelanaC11R,
        R.id.spinnerPorcelanaC11S,
        R.id.spinnerPorcelanaC11T,
        R.id.spinnerPorcelanaG5R,
        R.id.spinnerPorcelanaG5S,
        R.id.spinnerPorcelanaG5T,
        R.id.spinnerCajaB5R,
        R.id.spinnerCajaB5S,
        R.id.spinnerCajaB5T,
        R.id.spinnerCajaC15R,
        R.id.spinnerCajaC15S,
        R.id.spinnerCajaC15T,
        R.id.spinnerCajaC11R,
        R.id.spinnerCajaC11S,
        R.id.spinnerCajaC11T,
        R.id.spinnerCajaG5R,
        R.id.spinnerCajaG5S,
        R.id.spinnerCajaG5T,
        R.id.spinnerLimpiezaB5R,
        R.id.spinnerLimpiezaB5S,
        R.id.spinnerLimpiezaB5T,
        R.id.spinnerLimpiezaC15R,
        R.id.spinnerLimpiezaC15S,
        R.id.spinnerLimpiezaC15T,
        R.id.spinnerLimpiezaC11R,
        R.id.spinnerLimpiezaC11S,
        R.id.spinnerLimpiezaC11T,
        R.id.spinnerLimpiezaG5R,
        R.id.spinnerLimpiezaG5S,
        R.id.spinnerLimpiezaG5T,
        R.id.spinnerCableadoB5R,
        R.id.spinnerCableadoB5S,
        R.id.spinnerCableadoB5T,
        R.id.spinnerCableadoC15R,
        R.id.spinnerCableadoC15S,
        R.id.spinnerCableadoC15T,
        R.id.spinnerCableadoC11R,
        R.id.spinnerCableadoC11S,
        R.id.spinnerCableadoC11T,
        R.id.spinnerCableadoG5R,
        R.id.spinnerCableadoG5S,
        R.id.spinnerCableadoG5T,
        R.id.spinnerTierraB5R,
        R.id.spinnerTierraB5S,
        R.id.spinnerTierraB5T,
        R.id.spinnerTierraC15R,
        R.id.spinnerTierraC15S,
        R.id.spinnerTierraC15T,
        R.id.spinnerTierraC11R,
        R.id.spinnerTierraC11S,
        R.id.spinnerTierraC11T,
        R.id.spinnerTierraG5R,
        R.id.spinnerTierraG5S,
        R.id.spinnerTierraG5T,
        R.id.spinnerConectoresB5R_2,
        R.id.spinnerConectoresB5S_2,
        R.id.spinnerConectoresB5T_2,
        R.id.spinnerPorcelanaB5R_2,
        R.id.spinnerPorcelanaB5S_2,
        R.id.spinnerPorcelanaB5T_2,
        R.id.spinnerCajaB5R_2,
        R.id.spinnerCajaB5S_2,
        R.id.spinnerCajaB5T_2,
        R.id.spinnerLimpiezaB5R_2,
        R.id.spinnerLimpiezaB5S_2,
        R.id.spinnerLimpiezaB5T_2,
        R.id.spinnerCableadoB5R_2,
        R.id.spinnerCableadoB5S_2,
        R.id.spinnerCableadoB5T_2,
        R.id.spinnerTierraB5R_2,
        R.id.spinnerTierraB5S_2,
        R.id.spinnerTierraB5T_2,
        R.id.spinnerConectoresBR,
        R.id.spinnerConectoresBS,
        R.id.spinnerConectoresBT,
        R.id.spinnerPorcelanaBR,
        R.id.spinnerPorcelanaBS,
        R.id.spinnerPorcelanaBT,
        R.id.spinnerCajaBR,
        R.id.spinnerCajaBS,
        R.id.spinnerCajaBT,
        R.id.spinnerReleAGU1,
        R.id.spinnerReleAGU2,
        R.id.spinnerReleAGU3,
        R.id.spinnerReleAGU4,
        R.id.spinnerReleAGU5,
        R.id.spinnerReleAGU6,
        R.id.spinnerReleAGU7,
        R.id.spinnerReleAGUR,
        R.id.spinnerReleAUX,
        R.id.spinnerMedidaAGU1,
        R.id.spinnerMedidaAGU2,
        R.id.spinnerMedidaAGU3,
        R.id.spinnerMedidaAGU4,
        R.id.spinnerMedidaAGU5,
        R.id.spinnerMedidaAGU6,
        R.id.spinnerMedidaAGU7,
        R.id.spinnerMedidaAGUR,
        R.id.spinnerMedidaAUX,
        R.id.spinnerMandosAGU1,
        R.id.spinnerMandosAGU2,
        R.id.spinnerMandosAGU3,
        R.id.spinnerMandosAGU4,
        R.id.spinnerMandosAGU5,
        R.id.spinnerMandosAGU6,
        R.id.spinnerMandosAGU7,
        R.id.spinnerMandosAGUR,
        R.id.spinnerMandosAUX,
        R.id.spinnerSenalAGU1,
        R.id.spinnerSenalAGU2,
        R.id.spinnerSenalAGU3,
        R.id.spinnerSenalAGU4,
        R.id.spinnerSenalAGU5,
        R.id.spinnerSenalAGU6,
        R.id.spinnerSenalAGU7,
        R.id.spinnerSenalAGUR,
        R.id.spinnerSenalAUX,
        R.id.spinnerBornenasAGU1,
        R.id.spinnerBornenasAGU2,
        R.id.spinnerBornenasAGU3,
        R.id.spinnerBornenasAGU4,
        R.id.spinnerBornenasAGU5,
        R.id.spinnerBornenasAGU6,
        R.id.spinnerBornenasAGU7,
        R.id.spinnerBornenasAGUR,
        R.id.spinnerBornenasAUX,
        R.id.spinnerCableadoAGU1,
        R.id.spinnerCableadoAGU2,
        R.id.spinnerCableadoAGU3,
        R.id.spinnerCableadoAGU4,
        R.id.spinnerCableadoAGU5,
        R.id.spinnerCableadoAGU6,
        R.id.spinnerCableadoAGU7,
        R.id.spinnerCableadoAGUR,
        R.id.spinnerCableadoAUX,
        R.id.spinnerPotenciaAGU1,
        R.id.spinnerPotenciaAGU2,
        R.id.spinnerPotenciaAGU3,
        R.id.spinnerPotenciaAGU4,
        R.id.spinnerPotenciaAGU5,
        R.id.spinnerPotenciaAGU6,
        R.id.spinnerPotenciaAGU7,
        R.id.spinnerPotenciaAGUR,
        R.id.spinnerPotenciaAUX,
        R.id.spinnerAisladoresAGU1,
        R.id.spinnerAisladoresAGU2,
        R.id.spinnerAisladoresAGU3,
        R.id.spinnerAisladoresAGU4,
        R.id.spinnerAisladoresAGU5,
        R.id.spinnerAisladoresAGU6,
        R.id.spinnerAisladoresAGU7,
        R.id.spinnerAisladoresAGUR,
        R.id.spinnerAisladoresAUX,
        R.id.spinnerConectoresAux,
        R.id.spinnerBujesAltaAux,
        R.id.spinnerCablePotenciaAux,
        R.id.spinnerBujesBajaAux,
        R.id.spinnerIluminacionAux,
        R.id.spinnerTierraAux,
        R.id.spinnerLimpiezaAux,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "I5",
        R.id.editFecha to "AP6",
        R.id.editHora to "BJ6",
        R.id.editEjecuto to "I6",
        R.id.editTextPresionNominalIA1 to "AQ14",
        R.id.editTextPresionLeidaIA1 to "BA14",
        R.id.editTextNumeroManiobrasIA1 to "BK14",
        R.id.editObservaciones to "AG16",
        R.id.editObservaciones2 to "AE22",
        R.id.editObservaciones3 to "Z28",
        R.id.editFpA1 to "T39",
        R.id.editFaseR to "Y39",
        R.id.editFaseS to "AD39",
        R.id.editFaseT to "AI39",
        R.id.editObservaciones4 to "AN37",
        R.id.editObservaciones5 to "AL44",
        R.id.editAceiteSiemens to "O53",
        R.id.editATSiemens to "T53",
        R.id.editBTsiemens to "Y53",
        R.id.editSilicaTrafoSiemens to "AE53",
        R.id.editSilicaCommSiemens to "AL53",
        R.id.editPosicionSiemens to "AS53",
        R.id.editNoManSiemens to "AZ53",
        R.id.editObservaciones6 to "A56",
        R.id.editObservaciones7 to "BC64",
        R.id.editAceiteAbb to "O73",
        R.id.editAtAbb to "T73",
        R.id.editBtAbb to "Y73",
        R.id.editColorTrafoAbb to "AE73",
        R.id.editColorCommAbb to "AL73",
        R.id.editPosicionAbb to "AS73",
        R.id.editNumManAbb to "AZ73",
        R.id.editObservaciones8 to "A76",
        R.id.editAceiteABB to "O82",
        R.id.editATABB to "T82",
        R.id.editBTABB to "Y82",
        R.id.editSilicaTrafoABB to "AE82",
        R.id.editSilicaCommABB to "AL82",
        R.id.editPosicionABB to "AS82",
        R.id.editNoManABB to "AZ82",
        R.id.editObservaciones9 to "A85",
        R.id.editPresionLeidaIB5 to "AY93",
        R.id.editNumManiobrasIB5 to "BJ93",
        R.id.editPresionLeidaIC15 to "AY95",
        R.id.editNumManiobrasIC15 to "BJ95",
        R.id.editPresionLeidaIC11 to "AY97",
        R.id.editNumManiobrasIC11 to "BJ97",
        R.id.editPresionLeidaIG5 to "AY99",
        R.id.editNumManiobrasIG5 to "BJ99",
        R.id.editObservaciones10 to "AA102",
        R.id.editObservaciones11 to "AN109",
        R.id.editObservaciones12 to "BD120",
        R.id.editObservaciones13 to "T129",
        R.id.editObservaciones14 to "T137",
        R.id.editObservaciones15 to "A155",
        R.id.editVoltBateria to "J169",
        R.id.editHorasTrabajo to "W169",
        R.id.editObservaciones16 to "A171",
        R.id.editVoltajeCargador to "AI169",
        R.id.editExtractor to "AV169",
        R.id.editObservaciones17 to "Z171",
        R.id.editObservaciones18 to "AY168",
        R.id.editObservaciones19 to "A181",
        R.id.editObservaciones20 to "AK181",
        R.id.imageViewFirma to "L185",


        //Rdio Buttons
        R.id.radioNivel20 to "BI58",
        R.id.radioNivel25 to "BI56",
        R.id.radioNivel80 to "BI54",
        R.id.radioOLTC20 to "BR58",
        R.id.radioOLTC25 to "BR56",
        R.id.radioOLTC80 to "BR54",
        R.id.radioNivel20_2 to "BI78",
        R.id.radioNivel25_2 to "BI76",
        R.id.radioNivel80_2 to "BI74",
        R.id.radioOLTC20_2 to "BR78",
        R.id.radioOLTC25_2 to "BR76",
        R.id.radioOLTC80_2 to "BR74",
        R.id.radioNivel20_3 to "BI87",
        R.id.radioNivel25_3 to "BI85",
        R.id.radioNivel80_3 to "BI83",
        R.id.radioOLTC20_3 to "BR87",
        R.id.radioOLTC25_3 to "BR85",
        R.id.radioOLTC80_3 to "BR83",
        R.id.rbAceiteNormal to "O164",
        R.id.rbAceiteBajo to "w164",
        R.id.rbAguaNormal to "O165",
        R.id.rbAguaBajo to "w165",
        R.id.rbCombustibleNormal to "O166",
        R.id.rbCombustibleBajo to "W166",
        R.id.rbIluminacionOptimo to "O167",
        R.id.rbIluminacionRegular to "w167",
        R.id.rbAseoOptimo to "O168",
        R.id.rbAseoRegular to "w168",
        R.id.rbIluminacionOptimoBanco to "AN164",
        R.id.rbIluminacionRegularBanco to "AV164",
        R.id.rbAseoOptimoBanco to "AN165",
        R.id.rbAseoRegularBanco to "AV165",
        R.id.rbAguaNormalBanco to "AN166",
        R.id.rbAguaBajoBanco to "AV166",
        R.id.rbSulfatoSi to "AN167",
        R.id.rbSulfatoNo to "AV167",
        R.id.rbCargadorSi to "AN168",
        R.id.rbCargadorNo to "AV168",
        R.id.rbIluminacionOptimaPatio to "BK164",
        R.id.rbIluminacionRegularPatio to "BR164",
        R.id.rbLumDefectuosaSiPatio to "BK165",
        R.id.rbLumDefectuosaNoPatio to "BR165",
        R.id.rbAseoOptimoPatio to "BK166",
        R.id.rbAseoRegularPatio to "BR166",
        R.id.rbIluminacionOptimoModulo to "V176",
        R.id.rbIluminacionRegularModulo to "AG176",
        R.id.rbAseoOptimoModulo to "V177",
        R.id.rbAseoRegularModulo to "AG177",
        R.id.rbAireOptimoModulo to "V178",
        R.id.rbAireRegularModulo to "AG178",
        R.id.rbSensorFuncModulo to "V179",
        R.id.rbSensorFueraModulo to "AG179",
        R.id.rbIluminacionOptimoServicios to "BF176",
        R.id.rbIluminacionRegularServicios to "BQ176",
        R.id.rbAseoOptimoServicios to "BF177",
        R.id.rbAseoRegularServicios to "BQ177",
        R.id.rbAireOptimoServicios to "BF178",
        R.id.rbAireRegularServicios to "BQ178",
        R.id.rbSensorFuncServicios to "BF179",
        R.id.rbSensorFueraServicios to "BQ179",




        // Spinners
        R.id.spinnerPorcelanaIA1 to "K13",
        R.id.spinnerConectoresIA1 to "K14",
        R.id.spinnerPresionSF6IA1 to "K15",
        R.id.spinnerBornerasIA1 to "K16",
        R.id.spinnerCableadoIA1 to "K17",
        R.id.spinnerBreakerIA1 to "K18",
        R.id.spinnerIluminacionIA1 to "K19",
        R.id.spinnerLimpiezaIA1 to "AA13",
        R.id.spinnerMandosIA1 to "AA14",
        R.id.spinnerPilotosIA1 to "AA15",
        R.id.spinnerSistemaMecanicoIA1 to "AA16",
        R.id.spinnerGabControlIA1 to "AA17",
        R.id.spinnerAisladoresIA1 to "AA18",
        R.id.spinnerPuestaTierraIA1 to "AA19",
        R.id.spinnerContactosS201 to "J22",
        R.id.spinnerContactosS301 to "M22",
        R.id.spinnerConectoresS201 to "J23",
        R.id.spinnerConectoresS301 to "M23",
        R.id.spinnerPorcelanaS201 to "J24",
        R.id.spinnerPorcelanaS301 to "M24",
        R.id.spinnerMecanismoS201 to "J25",
        R.id.spinnerMecanismoS301 to "M25",
        R.id.spinnerAccionamientoS201 to "Y22",
        R.id.spinnerAccionamientoS301 to "AB22",
        R.id.spinnerGabineteS201 to "Y23",
        R.id.spinnerGabineteS301 to "AB23",
        R.id.spinnerAisladoresS201 to "Y24",
        R.id.spinnerAisladoresS301 to "AB24",
        R.id.spinnerTierraS201 to "Y25",
        R.id.spinnerTierraS301 to "AB25",
        R.id.spinnerConectoresTIA1R to "H29",
        R.id.spinnerConectoresTIA1S to "K29",
        R.id.spinnerConectoresTIA1T to "N29",
        R.id.spinnerConectoresTUA1R to "Q29",
        R.id.spinnerConectoresTUA1S to "T29",
        R.id.spinnerConectoresTUA1T to "W29",
        R.id.spinnerPorcelanaTIA1R to "H30",
        R.id.spinnerPorcelanaTIA1S to "K30",
        R.id.spinnerPorcelanaTIA1T to "N30",
        R.id.spinnerPorcelanaTUA1R to "Q30",
        R.id.spinnerPorcelanaTUA1S to "T30",
        R.id.spinnerPorcelanaTUA1T to "W30",
        R.id.spinnerCajaTIA1R to "H31",
        R.id.spinnerCajaTIA1S to "K31",
        R.id.spinnerCajaTIA1T to "N31",
        R.id.spinnerCajaTUA1R to "Q31",
        R.id.spinnerCajaTUA1S to "T31",
        R.id.spinnerCajaTUA1T to "W31",
        R.id.spinnerLimpiezaTIA1R to "H32",
        R.id.spinnerLimpiezaTIA1S to "K32",
        R.id.spinnerLimpiezaTIA1T to "N32",
        R.id.spinnerLimpiezaTUA1R to "Q32",
        R.id.spinnerLimpiezaTUA1S to "T32",
        R.id.spinnerLimpiezaTUA1T to "W32",
        R.id.spinnerCableadoTIA1R to "H33",
        R.id.spinnerCableadoTIA1S to "K33",
        R.id.spinnerCableadoTIA1T to "N33",
        R.id.spinnerCableadoTUA1R to "Q33",
        R.id.spinnerCableadoTUA1S to "T33",
        R.id.spinnerCableadoTUA1T to "W33",
        R.id.spinnerTierraTIA1R to "H34",
        R.id.spinnerTierraTIA1S to "K34",
        R.id.spinnerTierraTIA1T to "N34",
        R.id.spinnerTierraTUA1R to "Q34",
        R.id.spinnerTierraTUA1S to "T34",
        R.id.spinnerTierraTUA1T to "W34",
        R.id.spinnerConectoresFPA1R to "H39",
        R.id.spinnerConectoresFPA1S to "L39",
        R.id.spinnerConectoresFPA1T to "P39",
        R.id.spinnerPorcelanaFPA1R to "H40",
        R.id.spinnerPorcelanaFPA1S to "L40",
        R.id.spinnerPorcelanaFPA1T to "P40",
        R.id.spinnerCajaAgrupFPA1R to "H41",
        R.id.spinnerCajaAgrupFPA1S to "L41",
        R.id.spinnerCajaAgrupFPA1T to "P41",
        R.id.spinnerConectoresSiemens115 to "M44",
        R.id.spinnerBujesAltaSiemens115 to "M45",
        R.id.spinnerBujesBajaSiemens115 to "M46",
        R.id.spinnerTermometroAceiteSiemens115 to "M47",
        R.id.spinnerTermometroDevanadoSiemens115 to "M48",
        R.id.spinnerCablePotenciaSiemens115 to "M49",
        R.id.spinnerBreakerSiemens115 to "AE44",
        R.id.spinnerBorneraSiemens115 to "AE45",
        R.id.spinnerCableadoSiemens115 to "AE46",
        R.id.spinnerIluminacionSiemens115 to "AE47",
        R.id.spinnerLimpiezaSiemens115 to "AE48",
        R.id.spinnerMandosSiemens115 to "AE49",
        R.id.spinnerConectoresSiemens to "M64",
        R.id.spinnerConectoresAbb to "T64",
        R.id.spinnerBujesAltaSiemens to "M65",
        R.id.spinnerBujesAltaAbb to "T65",
        R.id.spinnerBujesBajaSiemens to "M66",
        R.id.spinnerBujesBajaAbb to "T66",
        R.id.spinnerTermometroAceiteSiemens to "M67",
        R.id.spinnerTermometroAceiteAbb to "T67",
        R.id.spinnerTermometroDevanadoSiemens to "M68",
        R.id.spinnerTermometroDevanadoAbb to "T68",
        R.id.spinnerCablePotenciaSiemens to "M69",
        R.id.spinnerCablePotenciaAbb to "T69",
        R.id.spinnerBreakerSiemens to "AN64",
        R.id.spinnerBreakerAbb to "AU64",
        R.id.spinnerBorneraSiemens to "AN65",
        R.id.spinnerBorneraAbb to "AU65",
        R.id.spinnerCableadoSiemens to "AN66",
        R.id.spinnerCableadoAbb to "AU66",
        R.id.spinnerIluminacionSiemens to "AN67",
        R.id.spinnerIluminacionAbb to "AU67",
        R.id.spinnerLimpiezaSiemens to "AN68",
        R.id.spinnerLimpiezaAbb to "AU68",
        R.id.spinnerMandosSiemens to "AN69",
        R.id.spinnerMandosAbb to "AU69",
        R.id.spinnerPorcelanaIB5 to "K93",
        R.id.spinnerPorcelanaIC15 to "O93",
        R.id.spinnerPorcelanaIC11 to "S93",
        R.id.spinnerPorcelanaIG5 to "W93",
        R.id.spinnerConectoresIB5 to "K94",
        R.id.spinnerConectoresIC15 to "O94",
        R.id.spinnerConectoresIC11 to "S94",
        R.id.spinnerConectoresIG5 to "W94",
        R.id.spinnerPresionSF6IB5 to "K95",
        R.id.spinnerPresionSF6IC15 to "O95",
        R.id.spinnerPresionSF6IC11 to "S95",
        R.id.spinnerPresionSF6IG5 to "W95",
        R.id.spinnerBornerasIB5 to "K96",
        R.id.spinnerBornerasIC15 to "O96",
        R.id.spinnerBornerasIC11 to "S96",
        R.id.spinnerBornerasIG5 to "W96",
        R.id.spinnerCableadoIB5 to "K97",
        R.id.spinnerCableadoIC15 to "O97",
        R.id.spinnerCableadoIC11 to "S97",
        R.id.spinnerCableadoIG5 to "W97",
        R.id.spinnerBreakerIB5 to "K98",
        R.id.spinnerBreakerIC15 to "O98",
        R.id.spinnerBreakerIC11 to "S98",
        R.id.spinnerBreakerIG5 to "W98",
        R.id.spinnerIluminacionIB5 to "K99",
        R.id.spinnerIluminacionIC15 to "O99",
        R.id.spinnerIluminacionIC11 to "S99",
        R.id.spinnerIluminacionIG5 to "W99",
        R.id.spinnerLimpiezaIB5 to "K100",
        R.id.spinnerLimpiezaIC15 to "O100",
        R.id.spinnerLimpiezaIC11 to "S100",
        R.id.spinnerLimpiezaIG5 to "W100",
        R.id.spinnerMandosIB5 to "K101",
        R.id.spinnerMandosIC15 to "O101",
        R.id.spinnerMandosIC11 to "S101",
        R.id.spinnerMandosIG5 to "W101",
        R.id.spinnerPilotosIB5 to "K102",
        R.id.spinnerPilotosIC15 to "O102",
        R.id.spinnerPilotosIC11 to "S102",
        R.id.spinnerPilotosIG5 to "W102",
        R.id.spinnerSistemaMecanicoIB5 to "K103",
        R.id.spinnerSistemaMecanicoIC15 to "O103",
        R.id.spinnerSistemaMecanicoIC11 to "S103",
        R.id.spinnerSistemaMecanicoIG5 to "W103",
        R.id.spinnerGabControlIB5 to "K104",
        R.id.spinnerGabControlIC15 to "O104",
        R.id.spinnerGabControlIC11 to "S104",
        R.id.spinnerGabControlIG5 to "W104",
        R.id.spinnerAisladoresIB5 to "K105",
        R.id.spinnerAisladoresIC15 to "O105",
        R.id.spinnerAisladoresIC11 to "S105",
        R.id.spinnerAisladoresIG5 to "W105",
        R.id.spinnerPuestaTierraIB5 to "K106",
        R.id.spinnerPuestaTierraIC15 to "O106",
        R.id.spinnerPuestaTierraIC11 to "S106",
        R.id.spinnerPuestaTierraIG5 to "W106",
        R.id.spinnerConectoresSP35 to "J110",
        R.id.spinnerConectoresSC11 to "P110",
        R.id.spinnerConectoresSC15 to "V110",
        R.id.spinnerConectoresSG3 to "AB110",
        R.id.spinnerConectoresSG4 to "AH110",
        R.id.spinnerPorcelanaSP35 to "J111",
        R.id.spinnerPorcelanaSC11 to "P111",
        R.id.spinnerPorcelanaSC15 to "V111",
        R.id.spinnerPorcelanaSG3 to "AB111",
        R.id.spinnerPorcelanaSG4 to "AH111",
        R.id.spinnerCajaSP35 to "J112",
        R.id.spinnerCajaSC11 to "P112",
        R.id.spinnerCajaSC15 to "V112",
        R.id.spinnerCajaSG3 to "AB112",
        R.id.spinnerCajaSG4 to "AH112",
        R.id.spinnerMecanismoSP35 to "J113",
        R.id.spinnerMecanismoSC11 to "P113",
        R.id.spinnerMecanismoSC15 to "V113",
        R.id.spinnerMecanismoSG3 to "AB113",
        R.id.spinnerMecanismoSG4 to "AH113",
        R.id.spinnerAccionamientoSP35 to "J114",
        R.id.spinnerAccionamientoSC11 to "P114",
        R.id.spinnerAccionamientoSC15 to "V114",
        R.id.spinnerAccionamientoSG3 to "AB114",
        R.id.spinnerAccionamientoSG4 to "AH114",
        R.id.spinnerGabineteSP35 to "J115",
        R.id.spinnerGabineteSC11 to "P115",
        R.id.spinnerGabineteSC15 to "V115",
        R.id.spinnerGabineteSG3 to "AB115",
        R.id.spinnerGabineteSG4 to "AH115",
        R.id.spinnerAisladoresSP35 to "J116",
        R.id.spinnerAisladoresSC11 to "P116",
        R.id.spinnerAisladoresSC15 to "V116",
        R.id.spinnerAisladoresSG3 to "AB116",
        R.id.spinnerAisladoresSG4 to "AH116",
        R.id.spinnerTierraSP35 to "J117",
        R.id.spinnerTierraSC11 to "P117",
        R.id.spinnerTierraSC15 to "V117",
        R.id.spinnerTierraSG3 to "AB117",
        R.id.spinnerTierraSG4 to "AH117",
        R.id.spinnerConectoresB5R to "H121",
        R.id.spinnerConectoresB5S to "L121",
        R.id.spinnerConectoresB5T to "P121",
        R.id.spinnerConectoresC15R to "T121",
        R.id.spinnerConectoresC15S to "X121",
        R.id.spinnerConectoresC15T to "AB121",
        R.id.spinnerConectoresC11R to "AF121",
        R.id.spinnerConectoresC11S to "AJ121",
        R.id.spinnerConectoresC11T to "AN121",
        R.id.spinnerConectoresG5R to "AR121",
        R.id.spinnerConectoresG5S to "AV121",
        R.id.spinnerConectoresG5T to "AZ121",
        R.id.spinnerPorcelanaB5R to "H122",
        R.id.spinnerPorcelanaB5S to "L122",
        R.id.spinnerPorcelanaB5T to "P122",
        R.id.spinnerPorcelanaC15R to "T122",
        R.id.spinnerPorcelanaC15S to "X122",
        R.id.spinnerPorcelanaC15T to "AB122",
        R.id.spinnerPorcelanaC11R to "AF122",
        R.id.spinnerPorcelanaC11S to "AJ122",
        R.id.spinnerPorcelanaC11T to "AN122",
        R.id.spinnerPorcelanaG5R to "AR122",
        R.id.spinnerPorcelanaG5S to "AV122",
        R.id.spinnerPorcelanaG5T to "AZ122",
        R.id.spinnerCajaB5R to "H123",
        R.id.spinnerCajaB5S to "L123",
        R.id.spinnerCajaB5T to "P123",
        R.id.spinnerCajaC15R to "T123",
        R.id.spinnerCajaC15S to "X123",
        R.id.spinnerCajaC15T to "AB123",
        R.id.spinnerCajaC11R to "AF123",
        R.id.spinnerCajaC11S to "AJ123",
        R.id.spinnerCajaC11T to "AN123",
        R.id.spinnerCajaG5R to "AR123",
        R.id.spinnerCajaG5S to "AV123",
        R.id.spinnerCajaG5T to "AZ123",
        R.id.spinnerLimpiezaB5R to "H124",
        R.id.spinnerLimpiezaB5S to "L124",
        R.id.spinnerLimpiezaB5T to "P124",
        R.id.spinnerLimpiezaC15R to "T124",
        R.id.spinnerLimpiezaC15S to "X124",
        R.id.spinnerLimpiezaC15T to "AB124",
        R.id.spinnerLimpiezaC11R to "AF124",
        R.id.spinnerLimpiezaC11S to "AJ124",
        R.id.spinnerLimpiezaC11T to "AN124",
        R.id.spinnerLimpiezaG5R to "AR124",
        R.id.spinnerLimpiezaG5S to "AV124",
        R.id.spinnerLimpiezaG5T to "AZ124",
        R.id.spinnerCableadoB5R to "H125",
        R.id.spinnerCableadoB5S to "L125",
        R.id.spinnerCableadoB5T to "P125",
        R.id.spinnerCableadoC15R to "T125",
        R.id.spinnerCableadoC15S to "X125",
        R.id.spinnerCableadoC15T to "AB125",
        R.id.spinnerCableadoC11R to "AF125",
        R.id.spinnerCableadoC11S to "AJ125",
        R.id.spinnerCableadoC11T to "AN125",
        R.id.spinnerCableadoG5R to "AR125",
        R.id.spinnerCableadoG5S to "AV125",
        R.id.spinnerCableadoG5T to "AZ125",
        R.id.spinnerTierraB5R to "H126",
        R.id.spinnerTierraB5S to "L126",
        R.id.spinnerTierraB5T to "P126",
        R.id.spinnerTierraC15R to "T126",
        R.id.spinnerTierraC15S to "X126",
        R.id.spinnerTierraC15T to "AB126",
        R.id.spinnerTierraC11R to "AF126",
        R.id.spinnerTierraC11S to "AJ126",
        R.id.spinnerTierraC11T to "AN126",
        R.id.spinnerTierraG5R to "AR126",
        R.id.spinnerTierraG5S to "AV126",
        R.id.spinnerTierraG5T to "AZ126",
        R.id.spinnerConectoresB5R_2 to "H129",
        R.id.spinnerConectoresB5S_2 to "L129",
        R.id.spinnerConectoresB5T_2 to "P129",
        R.id.spinnerPorcelanaB5R_2 to "H130",
        R.id.spinnerPorcelanaB5S_2 to "L130",
        R.id.spinnerPorcelanaB5T_2 to "P130",
        R.id.spinnerCajaB5R_2 to "H131",
        R.id.spinnerCajaB5S_2 to "L131",
        R.id.spinnerCajaB5T_2 to "P131" ,
        R.id.spinnerLimpiezaB5R_2 to "H132",
        R.id.spinnerLimpiezaB5S_2 to "L132",
        R.id.spinnerLimpiezaB5T_2 to "P132",
        R.id.spinnerCableadoB5R_2 to "H133",
        R.id.spinnerCableadoB5S_2 to "L133",
        R.id.spinnerCableadoB5T_2 to "P133",
        R.id.spinnerTierraB5R_2 to "H134",
        R.id.spinnerTierraB5S_2 to "L134",
        R.id.spinnerTierraB5T_2 to "P134",
        R.id.spinnerConectoresBR to "H139",
        R.id.spinnerConectoresBS to "L139",
        R.id.spinnerConectoresBT to "P139",
        R.id.spinnerPorcelanaBR to "H140",
        R.id.spinnerPorcelanaBS to "L140",
        R.id.spinnerPorcelanaBT to "P140",
        R.id.spinnerCajaBR to "H141",
        R.id.spinnerCajaBS to "L141",
        R.id.spinnerCajaBT to "P141",
        R.id.spinnerReleAGU1 to "J146",
        R.id.spinnerReleAGU2 to "O146",
        R.id.spinnerReleAGU3 to "S146",
        R.id.spinnerReleAGU4 to "W146",
        R.id.spinnerReleAGU5 to "AA146",
        R.id.spinnerReleAGU6 to "AE146",
        R.id.spinnerReleAGU7 to "AI146",
        R.id.spinnerReleAGUR to "AM146",
        R.id.spinnerReleAUX  to "AQ146",
        R.id.spinnerMedidaAGU1 to "J147",
        R.id.spinnerMedidaAGU2 to "O147",
        R.id.spinnerMedidaAGU3 to "S147",
        R.id.spinnerMedidaAGU4 to "W147",
        R.id.spinnerMedidaAGU5 to "AA147",
        R.id.spinnerMedidaAGU6 to "AE147",
        R.id.spinnerMedidaAGU7 to "AI147",
        R.id.spinnerMedidaAGUR to "AM147",
        R.id.spinnerMedidaAUX  to "AQ147",
        R.id.spinnerMandosAGU1 to "J148",
        R.id.spinnerMandosAGU2 to "O148",
        R.id.spinnerMandosAGU3 to "S148",
        R.id.spinnerMandosAGU4 to "W148",
        R.id.spinnerMandosAGU5 to "AA148",
        R.id.spinnerMandosAGU6 to "AE148",
        R.id.spinnerMandosAGU7 to "AI148",
        R.id.spinnerMandosAGUR to "AM148",
        R.id.spinnerMandosAUX  to "AQ148",
        R.id.spinnerSenalAGU1 to "J149",
        R.id.spinnerSenalAGU2 to "O149",
        R.id.spinnerSenalAGU3 to "S149",
        R.id.spinnerSenalAGU4 to "W149",
        R.id.spinnerSenalAGU5 to "AA149",
        R.id.spinnerSenalAGU6 to "AE149",
        R.id.spinnerSenalAGU7 to "AI149",
        R.id.spinnerSenalAGUR to "AM149",
        R.id.spinnerSenalAUX  to "AQ149",
        R.id.spinnerBornenasAGU1 to "J150",
        R.id.spinnerBornenasAGU2 to "O150",
        R.id.spinnerBornenasAGU3 to "S150",
        R.id.spinnerBornenasAGU4 to "W150",
        R.id.spinnerBornenasAGU5 to "AA150",
        R.id.spinnerBornenasAGU6 to "AE150",
        R.id.spinnerBornenasAGU7 to "AI150",
        R.id.spinnerBornenasAGUR to "AM150",
        R.id.spinnerBornenasAUX  to "AQ150",
        R.id.spinnerCableadoAGU1 to "J151",
        R.id.spinnerCableadoAGU2 to "O151",
        R.id.spinnerCableadoAGU3 to "S151",
        R.id.spinnerCableadoAGU4 to "W151",
        R.id.spinnerCableadoAGU5 to "AA151",
        R.id.spinnerCableadoAGU6 to "AE151",
        R.id.spinnerCableadoAGU7 to "AI151",
        R.id.spinnerCableadoAGUR to "AM151",
        R.id.spinnerCableadoAUX  to "AQ151",
        R.id.spinnerPotenciaAGU1 to "J153",
        R.id.spinnerPotenciaAGU2 to "O153",
        R.id.spinnerPotenciaAGU3 to "S153",
        R.id.spinnerPotenciaAGU4 to "W153",
        R.id.spinnerPotenciaAGU5 to "AA153",
        R.id.spinnerPotenciaAGU6 to "AE153",
        R.id.spinnerPotenciaAGU7 to "AI153",
        R.id.spinnerPotenciaAGUR to "AM153",
        R.id.spinnerPotenciaAUX  to "AQ153",
        R.id.spinnerAisladoresAGU1 to "J154",
        R.id.spinnerAisladoresAGU2 to "O154",
        R.id.spinnerAisladoresAGU3 to "S154",
        R.id.spinnerAisladoresAGU4 to "W154",
        R.id.spinnerAisladoresAGU5 to "AA154",
        R.id.spinnerAisladoresAGU6 to "AE154",
        R.id.spinnerAisladoresAGU7 to "AI154",
        R.id.spinnerAisladoresAGUR to "AM154",
        R.id.spinnerAisladoresAUX  to "AQ154",
        R.id.spinnerConectoresAux to "BJ146",
        R.id.spinnerBujesAltaAux to "BJ147",
        R.id.spinnerCablePotenciaAux to "BJ148",
        R.id.spinnerBujesBajaAux to "BJ149",
        R.id.spinnerIluminacionAux to "BJ150",
        R.id.spinnerTierraAux to "BJ151",
        R.id.spinnerLimpiezaAux to "BJ152",

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.aguachica_contenedor)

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
                        R.id.editNumeroOT,
                        R.id.editFecha,
                        R.id.editHora,
                        R.id.editEjecuto,
                        R.id.editTextPresionNominalIA1,
                        R.id.editTextPresionLeidaIA1,
                        R.id.editTextNumeroManiobrasIA1,
                        R.id.editObservaciones,
                        R.id.editObservaciones2,
                        R.id.editObservaciones3,
                        R.id.editFpA1,
                        R.id.editFaseR,
                        R.id.editFaseS,
                        R.id.editFaseT,
                        R.id.editObservaciones4,
                        R.id.editObservaciones5,
                        R.id.editAceiteSiemens,
                        R.id.editATSiemens,
                        R.id.editBTsiemens,
                        R.id.editSilicaTrafoSiemens,
                        R.id.editSilicaCommSiemens,
                        R.id.editPosicionSiemens,
                        R.id.editNoManSiemens,
                        R.id.editObservaciones6,
                        R.id.editObservaciones7,
                        R.id.editAceiteAbb,
                        R.id.editAtAbb,
                        R.id.editBtAbb,
                        R.id.editColorTrafoAbb,
                        R.id.editColorCommAbb,
                        R.id.editPosicionAbb,
                        R.id.editNumManAbb,
                        R.id.editObservaciones8,
                        R.id.editAceiteABB,
                        R.id.editATABB,
                        R.id.editBTABB,
                        R.id.editSilicaTrafoABB,
                        R.id.editSilicaCommABB,
                        R.id.editPosicionABB,
                        R.id.editNoManABB,
                        R.id.editObservaciones9,
                        R.id.editPresionLeidaIB5,
                        R.id.editNumManiobrasIB5,
                        R.id.editPresionLeidaIC15,
                        R.id.editNumManiobrasIC15,
                        R.id.editPresionLeidaIC11,
                        R.id.editNumManiobrasIC11,
                        R.id.editPresionLeidaIG5,
                        R.id.editNumManiobrasIG5,
                        R.id.editObservaciones10,
                        R.id.editObservaciones11,
                        R.id.editObservaciones12,
                        R.id.editObservaciones13,
                        R.id.editObservaciones14,
                        R.id.editObservaciones15,
                        R.id.editVoltBateria,
                        R.id.editHorasTrabajo,
                        R.id.editObservaciones16,
                        R.id.editVoltajeCargador,
                        R.id.editExtractor,
                        R.id.editObservaciones17,
                        R.id.editObservaciones18,
                        R.id.editObservaciones19,
                        R.id.editObservaciones20, -> {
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


                        R.id.radioNivel20,
                        R.id.radioNivel25,
                        R.id.radioNivel80,
                        R.id.radioOLTC20,
                        R.id.radioOLTC25,
                        R.id.radioOLTC80,
                        R.id.radioNivel20_2,
                        R.id.radioNivel25_2,
                        R.id.radioNivel80_2,
                        R.id.radioOLTC20_2,
                        R.id.radioOLTC25_2,
                        R.id.radioOLTC80_2,
                        R.id.radioNivel20_3,
                        R.id.radioNivel25_3,
                        R.id.radioNivel80_3,
                        R.id.radioOLTC20_3,
                        R.id.radioOLTC25_3,
                        R.id.radioOLTC80_3,
                        R.id.rbAceiteNormal,
                        R.id.rbAceiteBajo,
                        R.id.rbAguaNormal,
                        R.id.rbAguaBajo,
                        R.id.rbCombustibleNormal,
                        R.id.rbCombustibleBajo,
                        R.id.rbIluminacionOptimo,
                        R.id.rbIluminacionRegular,
                        R.id.rbAseoOptimo,
                        R.id.rbAseoRegular,
                        R.id.rbIluminacionOptimoBanco,
                        R.id.rbIluminacionRegularBanco,
                        R.id.rbAseoOptimoBanco,
                        R.id.rbAseoRegularBanco,
                        R.id.rbAguaNormalBanco,
                        R.id.rbAguaBajoBanco,
                        R.id.rbSulfatoSi,
                        R.id.rbSulfatoNo,
                        R.id.rbCargadorSi,
                        R.id.rbCargadorNo,
                        R.id.rbIluminacionOptimaPatio,
                        R.id.rbIluminacionRegularPatio,
                        R.id.rbLumDefectuosaSiPatio,
                        R.id.rbLumDefectuosaNoPatio,
                        R.id.rbAseoOptimoPatio,
                        R.id.rbAseoRegularPatio,
                        R.id.rbIluminacionOptimoModulo,
                        R.id.rbIluminacionRegularModulo,
                        R.id.rbAseoOptimoModulo,
                        R.id.rbAseoRegularModulo,
                        R.id.rbAireOptimoModulo,
                        R.id.rbAireRegularModulo,
                        R.id.rbSensorFuncModulo,
                        R.id.rbSensorFueraModulo,
                        R.id.rbIluminacionOptimoServicios,
                        R.id.rbIluminacionRegularServicios,
                        R.id.rbAseoOptimoServicios,
                        R.id.rbAseoRegularServicios,
                        R.id.rbAireOptimoServicios,
                        R.id.rbAireRegularServicios,
                        R.id.rbSensorFuncServicios,
                        R.id.rbSensorFueraServicios, -> {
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