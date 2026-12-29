using System;
using System.Collections.Generic;

namespace Recepcion_Bascula
{
    // Cajas por tarima de cada presentacion, segun el listado que envio bascula (18-dic-2026).
    // Los codigos que no estan aqui no se autocompletan: las tarimas se capturan a mano.
    // Fuera a proposito: las presentaciones con dos valores posibles ("35 o 40") y 03COFR12CH (venia con 5).
    internal static class CajasPorTarima
    {
        private static readonly Dictionary<string, int> Tabla = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            { "01001A30H", 35 }, // APIO 30 S STD (HEB)
            { "01001APC24", 35 }, // APIO 24 S MR LUCKY RPCS WALMART
            { "01001APH30", 35 }, // APIO 30S STD RPC HEB
            { "01001ASR24", 35 }, // APIO 24S STD RPC
            { "01001ASR30", 35 }, // APIO 30S STD RPC
            { "01001ASTRH", 35 }, // APIO 24 S STD RPC (HEB)
            { "01001ML24", 40 }, // APIO MR LUCKY 24 S
            { "01001ML30", 32 }, // APIO MR LUCKY 30 S
            { "01001ML36", 32 }, // APIO MR LUCKY 36 S
            { "01001MLST2", 32 }, // APIO 24 S STD MR LUCKY
            { "01001ST30S", 32 }, // APIO 30 S STD MR LUCKY
            { "01001ST36S", 40 }, // APIO 36 S STD MR LUCKY
            { "01APIOML14", 60 }, // APIO MR LUCKY 14 S
            { "01APML24PL", 40 }, // APIO MR.LUCKY 24S PLU 4583
            { "01APML30PL", 40 }, // APIO MR.LUCKY 30S PLU 4583
            { "01APML30WA", 35 }, // APIO MR.LUCKY 30S RPCS WALMART
            { "01APMLST48", 48 }, // APIO MR.LUCK 48S STD.
            { "020002BROC", 50 }, // BROCOLI CORONAS CANASTILLAS
            { "02002BRICH", 64 }, // BROCOLI MR LUCKY CORONAS ICELESS HH
            { "02002BROCC", 45 }, // BROCOLI CORONAS RPCS-WALMART
            { "02002ML00", 48 }, // BROCCOLI MR LUCKY CORONAS EXP
            { "02BRCO2025", 56 }, // BROCOLI MR.LUCKY CORONAS 20-25
            { "02BRCOML20", 64 }, // BROCOLI MR.LUCKY CORONAS 20-25S ICELES
            { "02BRCOML2N", 48 }, // BROCCOLI MR LUCKY CORONAS 20-25S ICELES 10 KILOS
            { "02BRMLCOIC", 64 }, // BROCOLI MR.LUCKY CORONAS ICELES
            { "03001ML09", 52 }, // COLIFLOR MR LUCKY 9 S
            { "03001MLM09", 52 }, // COLIFLOR MR.LUCKY 9S MORADO
            { "03002ML12", 52 }, // COLIFLOR MR LUCKY 12 S
            { "03002MLM12", 52 }, // COLIFLOR MR LUCKY 12 S MORADO
            { "03002MLN12", 52 }, // COLIFLOR MR.LUCKY 12S NARANJA
            { "03002MLPB", 52 }, // COLIFLOR MR.LUCKY 12S POLY BURBUJA
            { "03003CO12U", 52 }, // COLIFLOR MR LUCKY 12 S UPC
            { "03003ML16", 52 }, // COLIFLOR MR LUCKY 16 S
            { "03004FR09", 52 }, // COLIFLOR FRESCO 9 S
            { "03004FR16C", 52 }, // COLIFLOR FRESCO 16 S
            { "03005FR12", 52 }, // COLIFLOR FRESCO 12 S
            { "03COCARR12", 52 }, // COLIFLOR CARROUSEL 12S
            { "03COCARR9S", 52 }, // COLIFLOR CARROUSEL 9S
            { "03COFR9SSI", 52 }, // COLIFLOR FRESCO 9S SIN BOLSA
            { "03COLMLSB9", 52 }, // COLIFLOR MR.LUCKY 9 S S/B
            { "03COML125C", 52 }, // COLIFLOR MR.LUCKY 12S CAJA SIN CERA
            { "03COML12JU", 48 }, // COLIFLOR MR LUCKY UPC 12 S JUMBO
            { "03COML12SC", 52 }, // COLIFLOR FRESCO 12S CAJA SIN CERA
            { "03COML12SJ", 48 }, // COLIFLOR MR LUCKY 12S JUMBO
            { "03COMLJU12", 48 }, // COLIFLOR MR.LUCKY 12S JUMBO
            { "03COMLNA9S", 52 }, // COLIFLOR MR.LUCKY 9S NARANJA
            { "03COMLSA9S", 52 }, // COLIFLOR MR.LUCKY 9S SAMS
            { "03COMLSB12", 52 }, // COLIFLOR MR.LUCKY 12 S S/B
            { "03COMLSCCH", 52 }, // COLIFLOR MR.LUCKY 12S CAJA SIN CERA CHEP
            { "03COMLVE12", 52 }, // COLIFLOR MR.LUCKY 12S VERDE
            { "03COMLVE9S", 52 }, // COLIFLOR MR.LUCKY 9S VERDE
            { "03COWARP16", 35 }, // COLIFLOR 16S RPCS-WALMART
            { "03ML12UPCJ", 48 }, // COLIFLOR ML 12UPC JUMBO CAJA SIN CERA
            { "05001ML24E", 35 }, // LECHUGA MR LUCKY 24 S EXP
            { "05003ML3P", 35 }, // LECHUGA MR LUCKY 3 PZAS
            { "05005LEINA", 40 }, // LECHUGA ITALIANA MR LUCKY NAKED 24 S
            { "05005LSANA", 40 }, // LECHUGA SANGRIA MR LUCKY NAKED 24 S
            { "05005MLCBO", 40 }, // LECHUGA OREJONAS 24 S C/B MR LUCKY
            { "05006MLNA2", 40 }, // LECHUGA NAKED 24 S MR LUCKY
            { "05012CAR12", 35 }, // LECHUGA BOLA CARROUSEL 24S
            { "05LEML24CC", 40 }, // LECHUGA MR.LUCKY 24S UPC EXP. CAJA CERRADA
            { "05LEMLBO12", 52 }, // LECHUGA BOLA MR.LUCKY 12 S
            { "05LOMLRP18", 35 }, // LECHUGA OREJONA MR LUCKY 18S RPC WALMART
            { "07LESAN24S", 56 }, // LECHUGA SANGRIAS 24 S MR LUCKY
            { "16001AOML3", 32 }, // APIO ORGANICO MR LUCKY 30 S
            { "16001AML3S", 32 }, // APIO ORGANICO MR LUCKY 30 S STD
            { "16001LEO12", 56 }, // LECHUGA ORGANICA MR LUCKY BOLA 12 S
            { "16APOML30C", 32 }, // APIO ORGANICO MR.LUCKY 30S CINTILLA AMARILLA
            { "16APORMK15", 35 }, // APIO ORGANICO 15S WALMART MARKETSIDE
            { "16APORML15", 35 }, // APIO ORGANICO MR.LUCKY 15S WALMART RPCS
            { "16APORPC15", 35 }, // APIO ORGANICO 15S RPC MARKETSIDE WALMART
            { "16COMLOR12", 52 }, // COLIFLOR MR.LUCKY ORGANICO 12S
            { "16COORCA12", 52 }, // COLIFLOR ORGANICO CARROUSEL 12S
            { "16COORMK8S", 35 }, // COLIFLOR ORGANICO MARKETSIDE 8S RPCS
            { "16LBOLOR12", 52 }, // LECHUGA BOLA ORGANICA MRLUCKY 12S CARRUSEL
            { "16LBOLOR24", 35 }, // LECHUGA BOLA ORGANICA MRLUCKY 24S CARRUSEL
            { "16LOCA12CT", 52 }, // LECHUGA BOLA ORGANICA CARROUSEL 12S CARTON
            { "1APMS15WA", 35 }, // APIO ORGANICO 15S RPC MARKETSIDE WALMART
        };

        public static bool TryCalcular(string codigo, int cajas, out int tarimas, out int cajasPorTarima)
        {
            tarimas = 0;
            if (!Tabla.TryGetValue((codigo ?? "").Trim(), out cajasPorTarima) || cajas <= 0)
                return false;
            // la tarima incompleta tambien cuenta
            tarimas = (cajas + cajasPorTarima - 1) / cajasPorTarima;
            return true;
        }
    }
}