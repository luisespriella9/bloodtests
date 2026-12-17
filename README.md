# Proyecto - Analisis resultados laboratorio de Sangre

La idea es conseguir crear un sheet excel documentando los cambios de los resultados de sangre de prueba en prueba. Usamos un servidor en casa para el website ya que el uso es unicamente en casa y mantiene el proyecto seguro.

## Setup

#### TODO: separarlo por usuario

Lo primero es montar todos los archivos en el disco duro. La direccion dependera del servidor. Ejemplo 

```sudo mkdir -p /mnt/disk/labresults```

```sudo chown $USER:$USER /mnt/disk```

Adicionalmente debe abrir puerto para subir PDF's

```sudo ufw allow from 192.168.68.0/24 to any port 8000 proto tcp```

```sudo apt install -y python3-flask```