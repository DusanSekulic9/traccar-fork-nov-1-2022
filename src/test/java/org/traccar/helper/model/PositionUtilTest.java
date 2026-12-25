package org.traccar.helper.model;

import org.junit.Test;
import org.traccar.model.Device;
import org.traccar.model.Position;
import org.traccar.storage.Storage;
import org.traccar.storage.StorageException;
import org.traccar.storage.query.Request;

import java.util.List;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.mockito.ArgumentMatchers.any;
import static org.mockito.ArgumentMatchers.eq;
import static org.mockito.Mockito.mock;
import static org.mockito.Mockito.when;

public class PositionUtilTest {

    @Test
    public void testLatestPositionsPreserveIo16ForAccessibleDevices() throws StorageException {
        Device first = new Device();
        first.setId(7);
        Device second = new Device();
        second.setId(8);
        Position measured = new Position();
        measured.setDeviceId(first.getId());
        measured.set("io16", 123456L);
        Position missing = new Position();
        missing.setDeviceId(second.getId());
        Position inaccessible = new Position();
        inaccessible.setDeviceId(9);

        Storage storage = mock(Storage.class);
        when(storage.getObjects(eq(Device.class), any(Request.class))).thenReturn(List.of(first, second));
        when(storage.getObjects(eq(Position.class), any(Request.class)))
                .thenReturn(List.of(measured, missing, inaccessible));

        var positions = PositionUtil.getLatestPositions(storage, 1);
        assertEquals(List.of(measured, missing), positions);
        assertEquals(123456L, positions.get(0).getAttributes().get("io16"));
        assertFalse(positions.get(1).getAttributes().containsKey("io16"));
    }
}
