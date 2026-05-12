# Radar financiero automático

Este proyecto corre un scanner financiero automático con:

- Análisis técnico de acciones volátiles
- Análisis técnico de acciones grandes y líquidas
- Noticias desde Google News RSS
- Clasificación de sentimiento
- Cruce técnico + noticias
- Exportación a Excel
- Envío opcional por email

## Archivos principales

- `radar_financiero.py`: código principal
- `requirements.txt`: librerías necesarias
- `.github/workflows/radar.yml`: automatización de GitHub Actions

## Cómo correr localmente

```bash
pip install -r requirements.txt
python radar_financiero.py
```

## Cómo correr en GitHub Actions

1. Subir estos archivos al repositorio.
2. Ir a la pestaña `Actions`.
3. Entrar al workflow `Radar financiero automatico`.
4. Presionar `Run workflow`.

El Excel quedará como artifact descargable.

## Email opcional

Para enviar email, crear estos secrets en GitHub:

- SMTP_HOST
- SMTP_PORT
- SMTP_USER
- SMTP_PASSWORD
- EMAIL_TO

Ejemplo Gmail:
- SMTP_HOST: smtp.gmail.com
- SMTP_PORT: 587
- SMTP_USER: tu correo
- SMTP_PASSWORD: contraseña de aplicación de Gmail
- EMAIL_TO: correo destino
