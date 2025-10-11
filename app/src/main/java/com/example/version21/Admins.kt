package com.example.version21

object Admins {

    // Lista de correos electrónicos de administradores
    val adminEmails = listOf(
        "yeimer.torres@cens.com.co",

    )

    // Lista de UIDs de administradores (más seguro que email)
    val adminUids = listOf(
        "0q62P3FFoCdczgYilh66BnU6LXr1",
    )

    // Método auxiliar para verificar si un UID es administrador
    fun esAdminPorUid(uid: String?): Boolean {
        return uid != null && uid in adminUids
    }

    // Método auxiliar para verificar si un correo es administrador
    fun esAdminPorEmail(email: String?): Boolean {
        return email != null && email in adminEmails
    }
}
