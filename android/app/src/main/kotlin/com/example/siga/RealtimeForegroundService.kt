package com.example.siga  // ✅ CORRETO PARA SUA ESTRUTURA

import android.app.*
import android.content.Intent
import android.os.Build
import android.os.IBinder

class RealtimeForegroundService : Service() {
    private val NOTIFICATION_ID = 1
    private val CHANNEL_ID = "siga_foreground_channel"

    override fun onStartCommand(intent: Intent?, flags: Int, startId: Int): Int {
        createNotificationChannel()
        
        val notification = if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.O) {
            Notification.Builder(this, CHANNEL_ID)
                .setContentTitle("SIGA")
                .setContentText("Conectado à rede corporativa")
                .setSmallIcon(R.drawable.ic_notification)
                .setOngoing(true)
                .setPriority(Notification.PRIORITY_LOW)
                .build()
        } else {
            Notification.Builder(this)
                .setContentTitle("SIGA")
                .setContentText("Conectado à rede corporativa")
                .setSmallIcon(R.drawable.ic_notification)
                .setOngoing(true)
                .build()
        }

        startForeground(NOTIFICATION_ID, notification)
        return START_STICKY
    }

    private fun createNotificationChannel() {
        if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.O) {
            val channel = NotificationChannel(
                CHANNEL_ID,
                "Conexão SIGA",
                NotificationManager.IMPORTANCE_LOW
            ).apply {
                description = "Mantém o chat conectado em background"
                enableVibration(false)
                setSound(null, null)
            }
            val manager = getSystemService(NotificationManager::class.java)
            manager?.createNotificationChannel(channel)
        }
    }

    override fun onBind(intent: Intent?): IBinder? = null
    override fun onDestroy() {
        super.onDestroy()
        stopForeground(true)
    }
}