# Usamos la imagen oficial de Playwright que ya trae los navegadores y dependencias
# Esto ahorra MUCHOS dolores de cabeza con librerías faltantes.
FROM mcr.microsoft.com/playwright/python:v1.40.0-jammy

# Directorio de trabajo
WORKDIR /app

# Copiar requirements y reinstalar dependencias de Python
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Instalar Gunicorn para producción
RUN pip install gunicorn

# Copiar todo el código
COPY . .

# (Opcional) Instalar navegadores si la imagen base no los trajera, 
# pero la imagen mcr...python ya trae lo básico. 
# Por seguridad ejecutamos install de nuevo para asegurar consistencia.
RUN playwright install chromium
RUN playwright install-deps

# Exponer puerto 5000 (Back4App health check busca aquí)
ENV PORT 5000
EXPOSE 5000

# Comando de inicio
# Forzamos puerto 5000 para coincidir con el health check
CMD ["gunicorn", "--bind", "0.0.0.0:5000", "app:app", "--timeout", "120"]
