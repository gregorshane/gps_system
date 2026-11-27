import unittest
from telematics_system.engine.direction_engine import (
    classify_oor_direction,
    resolve_telematics_direction,
    parse_lat_lon,
    determine_direction_from_angle
)

class TestDirectionEngine(unittest.TestCase):
    def test_determine_direction_from_angle(self):
        # Northward azimuths
        self.assertEqual(determine_direction_from_angle(0), "NB")
        self.assertEqual(determine_direction_from_angle(347), "NB")
        self.assertEqual(determine_direction_from_angle(360), "NB")
        self.assertEqual(determine_direction_from_angle(45), "NB")
        self.assertEqual(determine_direction_from_angle(90), "NB")
        self.assertEqual(determine_direction_from_angle(270), "NB")

        # Southward azimuths
        self.assertEqual(determine_direction_from_angle(180), "SB")
        self.assertEqual(determine_direction_from_angle(227), "SB")
        self.assertEqual(determine_direction_from_angle(135), "SB")
        self.assertEqual(determine_direction_from_angle(91), "SB")
        self.assertEqual(determine_direction_from_angle(269), "SB")

    def test_case_3_dagupan_3501_tplex_angle_347(self):
        # Case 3: Dagupan 3501 at TPLEX, Gerona with angle 347° should be NB
        res = classify_oor_direction(
            route="Dagupan 3501",
            position="15.627460 °, 120.628978 °",
            date="Nov 26",
            time="03:06:55",
            angle=347
        )
        self.assertEqual(res, "NB")

    def test_case_2_cabanatuan_3588_angle_227(self):
        # Case 2: Cabanatuan 3588 with angle 227° should be SB
        res = classify_oor_direction(
            route="Cabanatuan 3588",
            position="15.552075 °, 120.937475 °",
            date="Nov 20",
            time="09:58:28",
            angle=227
        )
        self.assertEqual(res, "SB")

    def test_case_1_baguio_destination(self):
        # Case 1: Trip towards Baguio from Pangasinan (e.g. Anda-Baguio, Dagupan-Baguio)
        self.assertEqual(classify_oor_direction(route="Anda - Baguio"), "NB")
        self.assertEqual(classify_oor_direction(route="Dagupan - Baguio"), "NB")
        self.assertEqual(classify_oor_direction(route="Baguio - Dagupan"), "SB")
        self.assertEqual(classify_oor_direction(route="Baguio - Pasay"), "SB")

    def test_resolve_telematics_direction_with_angle(self):
        bus_events = [
            {"time": "03:06:55", "coords": "15.627460 °, 120.628978 °", "angle": 347}
        ]
        res = resolve_telematics_direction(
            bus_no="3501",
            peak_time="03:06:55",
            bus_events=bus_events,
            route="Dagupan 3501",
            fleet="FIVE STAR"
        )
        self.assertEqual(res, "NB")

    def test_resolve_telematics_direction_cabanatuan_angle_227(self):
        bus_events = [
            {"time": "09:58:28", "coords": "15.552075 °, 120.937475 °", "angle": 227}
        ]
        res = resolve_telematics_direction(
            bus_no="3588",
            peak_time="09:58:28",
            bus_events=bus_events,
            route="Cabanatuan 3588",
            fleet="FIVE STAR"
        )
        self.assertEqual(res, "SB")

    def test_position_string_with_embedded_angle(self):
        # Angle embedded in popup/position string
        popup_text = "Position: 15.627460 °, 120.628978 °\nAltitude: 26 m\nAngle: 347 °\nSpeed: 96 kph"
        res = classify_oor_direction(
            route="Dagupan 3501",
            position=popup_text,
            date="Nov 26",
            time="03:06:55"
        )
        self.assertEqual(res, "NB")

    def test_sibling_events_with_angle(self):
        siblings = [
            {"time": "09:58:28", "coords": "15.552075 °, 120.937475 °", "angle": 227}
        ]
        res = classify_oor_direction(
            route="Cabanatuan 3588",
            position="15.552075 °, 120.937475 °",
            date="Nov 20",
            time="09:58:28",
            sibling_events=siblings
        )
        self.assertEqual(res, "SB")

    def test_compound_manila_routes(self):
        self.assertEqual(classify_oor_direction(route="Cubao - Dagupan"), "NB")
        self.assertEqual(classify_oor_direction(route="Avenida - Laoag"), "NB")
        self.assertEqual(classify_oor_direction(route="Dagupan - Cubao"), "SB")
        self.assertEqual(classify_oor_direction(route="Laoag - Avenida"), "SB")

if __name__ == "__main__":
    unittest.main()
