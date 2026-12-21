-- 1. Creacion de base de datos
CREATE DATABASE IF NOT EXISTS gastos_familiares;
USE gastos_familiares;

-- 2. TABLAS INDEPENDIENTES (Nivel 1 - No tienen Foreign Keys)
CREATE TABLE personas (
    id_persona INT AUTO_INCREMENT PRIMARY KEY,
    nombre VARCHAR(50) NOT NULL UNIQUE,
    telefono VARCHAR(20)
);

CREATE TABLE facturas (
    id_factura INT AUTO_INCREMENT PRIMARY KEY,
    fecha_cierre DATE NOT NULL,
    fecha_vencimiento DATE NOT NULL
);

-- 3. TABLAS DEPENDIENTES DE NIVEL 2 (Apuntan al Nivel 1)
CREATE TABLE tarjetas (
    id_tarjeta INT AUTO_INCREMENT PRIMARY KEY,
    id_persona INT NOT NULL,
    banco VARCHAR(50) NOT NULL,
    marca VARCHAR(30) NOT NULL,
    ultimos_numeros CHAR(4) NOT NULL UNIQUE,
    FOREIGN KEY (id_persona) REFERENCES personas(id_persona)
);

-- 4. TABLAS DEPENDIENTES DE NIVEL 3 (Apuntan al Nivel 1 y 2)
CREATE TABLE detalles_factura (
    id_detalle INT AUTO_INCREMENT PRIMARY KEY,
    id_factura INT NOT NULL,
    id_tarjeta INT NOT NULL,
    fecha_compra DATE NOT NULL,
    comercio VARCHAR(100) NOT NULL,
    cuotas VARCHAR(20) DEFAULT '1 de 1',
    comprobante VARCHAR(30),
    monto_pesos DECIMAL(12,2) NOT NULL DEFAULT 0.00,
    monto_dolares DECIMAL(12,2) NOT NULL DEFAULT 0.00,
    FOREIGN KEY (id_factura) REFERENCES facturas(id_factura),
    FOREIGN KEY (id_tarjeta) REFERENCES tarjetas(id_tarjeta)
);

-- 5. TABLA INTERMEDIA / DE ASIGNACIÓN (Nivel 4 - Conecta Detalles con Personas)
CREATE TABLE gastos_asignados (
    id_asignacion INT AUTO_INCREMENT PRIMARY KEY,
    id_detalle INT NOT NULL,
    id_persona INT NOT NULL,
    monto_pesos_asignado DECIMAL(12,2) NOT NULL DEFAULT 0.00,
    monto_dolares_asignado DECIMAL(12,2) NOT NULL DEFAULT 0.00,
    FOREIGN KEY (id_detalle) REFERENCES detalles_factura(id_detalle),
    FOREIGN KEY (id_persona) REFERENCES personas(id_persona)
);


#Idenpontencia Solo pongo esto para que quede documentado
USE gastos_familiares;

-- Agregamos una restricción UNIQUE a la fecha de cierre
ALTER TABLE facturas 
ADD CONSTRAINT uq_fecha_cierre UNIQUE (fecha_cierre);