package org.traccar;

import io.netty.channel.Channel;
import io.netty.util.Timeout;
import io.netty.util.Timer;
import io.netty.util.TimerTask;
import org.junit.Before;
import org.junit.Test;
import org.mockito.ArgumentCaptor;
import org.traccar.broadcast.BroadcastService;
import org.traccar.config.Config;
import org.traccar.database.CommandsManager;
import org.traccar.database.DeviceLookupService;
import org.traccar.database.NotificationManager;
import org.traccar.model.Device;
import org.traccar.model.Event;
import org.traccar.model.Position;
import org.traccar.protocol.OsmAndProtocolDecoder;
import org.traccar.session.ConnectionManager;
import org.traccar.session.DeviceSession;
import org.traccar.session.cache.CacheManager;
import org.traccar.storage.Storage;

import java.net.InetSocketAddress;
import java.util.Date;
import java.util.List;

import static org.junit.Assert.assertEquals;
import static org.mockito.ArgumentMatchers.*;
import static org.mockito.Mockito.*;

public class DeviceStatusTest {

    private final Device device = new Device();
    private final Timer timer = mock(Timer.class);
    private final Timeout timeout = mock(Timeout.class);
    private final NotificationManager notifications = mock(NotificationManager.class);
    private final BaseProtocolDecoder decoder = spy(new OsmAndProtocolDecoder(null));
    private final CacheManager cache = mock(CacheManager.class);
    private final DeviceLookupService lookup = mock(DeviceLookupService.class);
    private ConnectionManager manager;

    @Before
    public void setup() {
        device.setId(1);
        when(cache.getObject(Device.class, 1L)).thenReturn(device);
        when(timer.newTimeout(any(), anyLong(), any())).thenReturn(timeout);
        manager = new ConnectionManager(mock(Config.class), cache, mock(Storage.class),
                notifications, timer, mock(BroadcastService.class), lookup);
        decoder.setConnectionManager(manager);
        decoder.setCommandsManager(mock(CommandsManager.class));
    }

    private Position position(Object ignition, long time) {
        Position position = new Position();
        position.setDeviceId(1);
        position.setFixTime(new Date(time));
        if (ignition != null) {
            position.getAttributes().put(Position.KEY_IGNITION, ignition);
        }
        return position;
    }

    @Test
    public void testReconnectDuringDisconnect() throws Exception {
        device.setUniqueId("test");
        device.setStatus(Device.STATUS_ONLINE);
        when(lookup.lookup(new String[]{"test"})).thenReturn(device);
        Channel first = mock(Channel.class);
        Channel second = mock(Channel.class);
        when(first.remoteAddress()).thenReturn(new InetSocketAddress(10001));
        when(second.remoteAddress()).thenReturn(new InetSocketAddress(10002));
        manager.getDeviceSession(null, first, first.remoteAddress(), "test");
        when(cache.getObject(Device.class, 1L)).thenAnswer(call -> {
            manager.getDeviceSession(null, second, second.remoteAddress(), "test");
            return device;
        });
        manager.deviceDisconnected(first, true);
        assertEquals(second, manager.getDeviceSession(1).getChannel());
        verify(cache, times(2)).addDevice(1);
        verify(cache).removeDevice(1);
    }

    @Test
    public void testIgnitionValues() {
        device.set(Position.KEY_IGNITION, false);
        for (Object value : List.of(false, 0, 0.0, "0", "false")) {
            device.setStatus(Device.STATUS_ONLINE);
            decoder.onMessageEvent(null, null, null, position(value, 1));
            assertEquals(Device.STATUS_OFFLINE, device.getStatus());
        }
        for (Object value : List.of(true, 1, 1.0, "1", "true")) {
            device.setStatus(Device.STATUS_OFFLINE);
            decoder.onMessageEvent(null, null, null, position(value, 3));
            assertEquals(Device.STATUS_ONLINE, device.getStatus());
        }
    }

    @Test
    public void testIgnitionOffSurvivesSessionTimeout() throws Exception {
        device.setStatus(Device.STATUS_ONLINE);
        decoder.onMessageEvent(null, null, null, position(false, 1));
        ArgumentCaptor<TimerTask> task = ArgumentCaptor.forClass(TimerTask.class);
        verify(timer).newTimeout(task.capture(), anyLong(), any());
        task.getValue().run(timeout);
        assertEquals(Device.STATUS_OFFLINE, device.getStatus());
        verify(notifications).updateEvents(argThat(events ->
                Event.TYPE_DEVICE_OFFLINE.equals(events.keySet().iterator().next().getType())));
        verifyNoMoreInteractions(notifications);
    }

    @Test
    public void testLatestFixAndStatusTransitions() {
        device.setStatus(Device.STATUS_ONLINE);
        decoder.onMessageEvent(null, null, null, List.of(position(null, 2), position(true, 1)));
        assertEquals(Device.STATUS_REDOVNO, device.getStatus());
        doReturn(new DeviceSession(1, "test", null, null, null)).when(decoder).getDeviceSession(null, null);
        decoder.onMessageEvent(null, null, null, null);
        assertEquals(Device.STATUS_REDOVNO, device.getStatus());
        verify(notifications).updateEvents(argThat(events ->
                Event.TYPE_DEVICE_REDOVNO.equals(events.keySet().iterator().next().getType())));
        verifyNoMoreInteractions(notifications);
        verify(timer, times(2)).newTimeout(any(), anyLong(), any());

        decoder.onMessageEvent(null, null, null, position(true, 3));
        assertEquals(Device.STATUS_ONLINE, device.getStatus());
        decoder.onMessageEvent(null, null, null, position(false, 4));
        assertEquals(Device.STATUS_OFFLINE, device.getStatus());
        decoder.onMessageEvent(null, null, null, position(null, 5));
        assertEquals(Device.STATUS_OFFLINE, device.getStatus());
        manager.deviceUnknown(1);
        decoder.onMessageEvent(null, null, null, position(null, 6));
        assertEquals(Device.STATUS_UNKNOWN, device.getStatus());
        manager.updateDevice(1, Device.STATUS_OFFLINE, null);
        assertEquals(Device.STATUS_OFFLINE, device.getStatus());
    }
}
