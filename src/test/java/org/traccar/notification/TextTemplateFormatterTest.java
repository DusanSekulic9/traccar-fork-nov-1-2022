package org.traccar.notification;

import org.junit.Test;
import org.traccar.MainModule;
import org.traccar.config.Config;
import org.traccar.config.Keys;
import org.traccar.model.Device;
import org.traccar.model.Event;

import java.util.Date;
import java.util.Locale;
import java.util.TimeZone;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertTrue;

public class TextTemplateFormatterTest {

    @Test
    public void testOnlineTemplates() {
        Config config = new Config();
        config.setString(Keys.WEB_URL, "http://localhost:8082");
        var formatter = new TextTemplateFormatter(MainModule.provideVelocityEngine(config), null);
        var context = formatter.prepareContext(null, null);
        Device device = new Device();
        device.setName("Vozilo Č");
        Event event = new Event(Event.TYPE_DEVICE_ONLINE, 1);
        event.setEventTime(new Date(1685620800000L));
        context.put("device", device);
        context.put("event", event);
        context.put("locale", Locale.ROOT);
        context.put("timezone", TimeZone.getTimeZone("UTC"));
        context.put("token", "test");
        for (String path : new String[]{"short", "full"}) {
            var message = formatter.formatMessage(context, "deviceOnline", path);
            assertEquals("Vozilo Č: online", message.getSubject());
            assertTrue(message.getBody().contains("Vozilo Č"));
            assertTrue(message.getBody().contains("2023-06-01 12:00:00"));
        }
    }
}
