import { useState } from 'react';
import { View, Text, Pressable, StyleSheet } from 'react-native';

export default function Home() {
  const [reportes, setReportes] = useState(0);

  const reiniciar = () => setReportes(0);

  return (
    <View style={styles.container}>
      <Text style={styles.title}>EcoReporte UNIPAZ</Text>
      <Text style={styles.count}>Reportes registrados: {reportes}</Text>

      <View style={{ flexDirection: 'row', gap: 12 }}>
        <Pressable style={styles.btn} onPress={() => setReportes(reportes + 1)}>
          <Text style={styles.btnText}>Registrar reporte</Text>
        </Pressable>

        <Pressable style={[styles.btn, styles.btnAlt]} onPress={reiniciar}>
          <Text style={styles.btnText}>Reiniciar</Text>
        </Pressable>
      </View>
    </View>
  );
}

const styles = StyleSheet.create({
  container: {
    flex: 1,
    alignItems: 'center',
    justifyContent: 'center',
    gap: 16,
  },
  title: { fontSize: 28, fontWeight: '700' },
  count: { fontSize: 16, opacity: 0.7 },
  btn: {
    backgroundColor: '#61dafb',
    paddingVertical: 12,
    paddingHorizontal: 24,
    borderRadius: 10,
  },
  btnAlt: { backgroundColor: '#e3e7ea' },
  btnText: { color: '#0e1621', fontWeight: '600' },
});
