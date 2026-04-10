#include <Wire.h>
#include "Adafruit_TCS34725.h"

// =====================================================
// ================= PIN DEFINITIONS ===================
// =====================================================

const int PIN_PWM    = 3;    // PWM -> RC Filter -> Current Sink
const int PIN_PD     = A0;   // Photodiode analog input
const int PIN_VF     = A1;   // LED Forward Voltage
const int PIN_TCSLED = 4;    // Color sensor LED control

// =====================================================
// ================ USER CONFIG SECTION ================
// ========== Change these for your instruments =========
// =====================================================

// ---------- ADC / Reference ----------
const float ADC_VREF = 5.0;
const float ADC_MAX  = 1023.0;

// ---------- Current sink sense resistor ----------
const float RESISTOR_SENSE = 10.0;   // (ohm)

// NOTE: All physics constants (RESISTOR_PD_OHM, PD_AREA_MM2, K_UI_PER_mWCM2,
//       LAMBDA_REF_NM, W_RED/GRN/BLU, LAM_R/G/B_NM, SENS_X_NM, SENS_Y_REL)
//       are now configured in the Python app — Sensor/PD Configuration panel.
//       The measurement sequence, timing, and all raw readings are identical
//       to the original sketch. Only the final computation moved to the app.

// =====================================================
// =============== COLOR SENSOR SETTINGS ===============
// =====================================================

Adafruit_TCS34725 tcs = Adafruit_TCS34725(
  TCS34725_INTEGRATIONTIME_154MS,
  TCS34725_GAIN_16X
);

bool tcsFound = false;

// =====================================================
// ================= SET CURRENT =======================
// =====================================================

void setCurrent(float target_mA)
{
  float amps            = target_mA / 1000.0;
  float requiredVoltage = amps * RESISTOR_SENSE;
  int   pwmValue        = (int)((requiredVoltage / ADC_VREF) * 255.0);
  pwmValue = constrain(pwmValue, 0, 255);
  analogWrite(PIN_PWM, pwmValue);
}

// =====================================================
// ====================== SETUP ========================
// =====================================================

void setup()
{
  Serial.begin(9600);
  delay(2000);

  Serial.println("CLEARDATA");
  // 13 fields — mirrors every raw value the original sketch used:
  // (PD+RGB) at 10mA, (PD+RGB) at 30mA, Vf, (RGB) for output lambda/%
  Serial.println("Time_ms,PD_ADC_10,R_10,G_10,B_10,PD_ADC_30,R_30,G_30,B_30,Vf_ADC,R_out,G_out,B_out");

  pinMode(PIN_PWM,    OUTPUT);
  pinMode(PIN_TCSLED, OUTPUT);
  pinMode(PIN_VF,     INPUT);

  digitalWrite(PIN_TCSLED, LOW);

  tcsFound = tcs.begin();
}

// =====================================================
// ====================== LOOP =========================
// =====================================================

void loop()
{
  unsigned long timeNow = millis();

  // ── Mirrors measureTrueL(10.0) exactly ───────────────────────────
  // Original: setCurrent -> delay(1000) -> getRGB -> readPhotodiodeCurrent_uA
  setCurrent(10.0);
  delay(1000);
  float r_10, g_10, b_10;
  tcs.getRGB(&r_10, &g_10, &b_10);
  int pd_adc_10 = analogRead(PIN_PD);

  delay(2000);

  // ── Mirrors measureTrueL(30.0) exactly ───────────────────────────
  setCurrent(30.0);
  delay(1000);
  float r_30, g_30, b_30;
  tcs.getRGB(&r_30, &g_30, &b_30);
  int pd_adc_30 = analogRead(PIN_PD);

  delay(2000);

  // ── Mirrors loop() body after measureTrueL calls — exactly ───────
  // Original order: analogRead(PIN_VF) -> getRGB (LED still at 30mA)
  int   vf_adc = analogRead(PIN_VF);

  float r_out, g_out, b_out;
  tcs.getRGB(&r_out, &g_out, &b_out);   // third getRGB — for reported lambda/%

  setCurrent(0.0);   // turn off after all readings done

  // ── Send 13 fields ────────────────────────────────────────────────
  Serial.print(timeNow);    Serial.print(",");
  Serial.print(pd_adc_10);  Serial.print(",");
  Serial.print(r_10, 2);    Serial.print(",");
  Serial.print(g_10, 2);    Serial.print(",");
  Serial.print(b_10, 2);    Serial.print(",");
  Serial.print(pd_adc_30);  Serial.print(",");
  Serial.print(r_30, 2);    Serial.print(",");
  Serial.print(g_30, 2);    Serial.print(",");
  Serial.print(b_30, 2);    Serial.print(",");
  Serial.print(vf_adc);     Serial.print(",");
  Serial.print(r_out, 2);   Serial.print(",");
  Serial.print(g_out, 2);   Serial.print(",");
  Serial.println(b_out, 2);
}
